import io
import json
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import Mock, patch
import openpyxl
import bot_parameters as editor
import telegram_bot
from analysis_core import run_analysis, gen_excel, UA_MO
from supplier_allocation import allocate_orders


class FixedDate(date):
    @classmethod
    def today(cls):
        return cls(2026, 12, 9)


class ParameterTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.settings = self.root / 'bot_settings.json'
        self.settings.write_bytes(Path(__file__).with_name('bot_settings.json').read_bytes())

    def analyze(self, params):
        labels = [f'{name} 2026 р' for name, month in UA_MO.items() if 6 <= month <= 11]
        with patch('analysis_core.date', FixedDate):
            return run_analysis({'X': {'name': 'Product', 'months': {m: [30,35] for m in labels}}},
                                labels, {'X': (1,9,'Product')}, {}, {'X': (450,True,0)}, params)

    def test_edit_survives_restart_and_changes_calculation(self):
        api = Mock()
        def message(text):
            return {'chat': {'id': 1, 'type': 'private'}, 'from': {'id': 1}, 'text': text}
        old = json.loads(self.settings.read_text())
        self.assertTrue(self.analyze(old)['regular'])
        editor.handle_parameters(api, message(editor.SETTINGS_BUTTON), self.root)
        editor.handle_parameters(api, message(editor.SPECS['mg_min'][0]), self.root)
        editor.handle_parameters(api, message('40'), self.root)
        params = json.loads(self.settings.read_text())
        self.assertEqual(params['mg_min'], 40)
        self.assertFalse(self.analyze(params)['regular'])
        self.assertTrue(self.analyze(params)['excl_mg'])
        self.assertEqual(json.loads((self.root/'telegram_data/parameter_edit.json').read_text()), {})

    def test_invalid_values_preserve_settings_and_dependent_safety_is_visible(self):
        original = self.settings.read_bytes()
        for value in ('nan', 'inf', '-1', '101', 'text'):
            with self.assertRaises(ValueError):
                editor.update_parameter(self.settings, 'mg_min', value)
            self.assertEqual(self.settings.read_bytes(), original)
        editor.update_parameter(self.settings, 'avail_alpha', '0,5')
        self.assertEqual(json.loads(self.settings.read_text())['avail_alpha'], .5)
        old = json.loads(self.settings.read_text())
        editor.update_parameter(self.settings, 'safety', '100')
        params = json.loads(self.settings.read_text())
        self.assertTrue(params['safety90'] >= params['safety60'] >= 100)
        self.assertGreater(self.analyze(params)['regular'][0]['rec'], self.analyze(old)['regular'][0]['rec'])

    def test_other_user_cannot_edit(self):
        original = self.settings.read_bytes()
        api = Mock()
        with patch.object(telegram_bot, 'ROOT', self.root):
            telegram_bot.handle_message(api, {'chat': {'id': 2, 'type': 'private'}, 'from': {'id': 2}, 'text': '/settings'}, 1)
        self.assertFalse(api.mock_calls)
        self.assertEqual(self.settings.read_bytes(), original)

    def test_all_export_prices_usd_and_removed_columns(self):
        params = json.loads(self.settings.read_text())
        data = self.analyze(params)
        raw_mi = data['regular'][0]['mi_day']
        prices = {name: {'X': dict(price=price, in_stock=True, available_qty=2, promo_list_price=price)}
                  for name, price in [('iHerb',540),('ДСН',450),('Atletikvit',495)]}
        configs = [{'name': name} for name in prices]
        result = allocate_orders([{'sku': 'X', 'name': 'Product', 'days_left': 1, 'order_qty': 6}], prices, configs, {'strategy':'lowest_price'})
        data.update(supplier_orders=result['orders'], supplier_configs=configs, exchange_rate=45)
        wb = openpyxl.load_workbook(io.BytesIO(gen_excel(data, params).getvalue()))
        try:
            self.assertIn('USD', wb['Загальна потреба']['M3'].value)
            self.assertAlmostEqual(wb['Аналіз SKU']['F4'].value, raw_mi/45)
            self.assertEqual(data['regular'][0]['mi_day'], raw_mi)
            for index, name in enumerate(prices,1):
                ws = wb[f'Замовл {index} {name}']
                headers = [c.value for c in ws[3]]
                self.assertNotIn('Маржа закупівлі %', headers)
                self.assertNotIn('Lead time', headers)
                self.assertIn('USD', headers[4])
                self.assertIn('USD', headers[6])
                self.assertAlmostEqual(ws['G4'].value, ws['D4'].value*ws['F4'].value)
            self.assertEqual(wb['Замовл 1 iHerb']['J4'].value, 1)
        finally:
            wb.close()


if __name__ == '__main__':
    unittest.main()
