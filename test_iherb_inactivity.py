import io
import json
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch
import openpyxl
from analysis_core import run_analysis, gen_excel, UA_MO
from supplier_allocation import allocate_orders


class FixedDate(date):
    @classmethod
    def today(cls):
        return cls(2026, 12, 1)


class InactivityTests(unittest.TestCase):
    def analyze(self, last_month, recent_low_margin=False):
        params = json.loads(Path(__file__).with_name('bot_settings.json').read_text(encoding='utf-8'))
        labels = [f'{name} {year} р' for year in (2025, 2026) for name, month in UA_MO.items()
                  if (year, month) >= (2025, 9) and (year, month) <= (2026, 11)]
        months = {label: [30, 40] if i < 6 else [0, None] for i, label in enumerate(labels)}
        if last_month == 3:
            months['Березень 2026 р'] = [1, 40]
        if recent_low_margin:
            months['Листопад 2026 р'] = [1, 10]
        with patch('analysis_core.date', FixedDate):
            data = run_analysis({'X': {'name': 'Test', 'months': months}}, list(reversed(labels)), {},
                                {'X': {label: 30 for label in labels}}, {}, params)
        return data, params

    def test_more_than_nine_and_boundary_and_recent_low_margin_sale(self):
        data, _ = self.analyze(2)
        row = data['regular'][0]
        self.assertEqual(row['months_without_sales'], 10)
        self.assertTrue(row['iherb_blocked'])
        boundary, _ = self.analyze(3)
        self.assertEqual(boundary['regular'][0]['months_without_sales'], 9)
        self.assertFalse(boundary['regular'][0]['iherb_blocked'])
        recent, _ = self.analyze(2, True)
        self.assertFalse(recent['regular'][0]['iherb_blocked'])

    def test_allocation_never_falls_back_to_blocked_iherb(self):
        prices = {'iHerb': {'X': {'price': 1, 'in_stock': True}},
                  'ДСН': {'X': {'price': 2, 'in_stock': True, 'available_qty': 2}}}
        configs = [{'name': 'iHerb'}, {'name': 'ДСН'}]
        line = {'sku': 'X', 'order_qty': 5, 'supplier_exclusions': {'iHerb': 'Понад 9 місяців без продажів'}}
        for strategy in ('lowest_price', 'balanced', 'priority_within_tolerance', 'secondary_first_primary_fallback'):
            with self.subTest(strategy=strategy):
                result = allocate_orders([line], prices, configs, {'strategy': strategy})
                self.assertFalse(result['orders'].get('iHerb'))
                self.assertEqual(sum(r['quantity'] for r in result['orders']['ДСН']), 2)
                self.assertEqual(result['unallocated'][0]['unallocated_qty'], 3)
                self.assertIn('9', result['unallocated'][0]['reason'])

    def test_report_explains_block(self):
        data, params = self.analyze(2)
        book = openpyxl.load_workbook(io.BytesIO(gen_excel(data, params).getvalue()), read_only=True)
        try:
            self.assertIn('Виключення iHerb', book.sheetnames)
            self.assertEqual(book['Виключення iHerb']['D4'].value, 10)
        finally:
            book.close()

    def test_century_brand_excluded_even_with_recent_sales(self):
        params = json.loads(Path(__file__).with_name('bot_settings.json').read_text(encoding='utf-8'))
        labels = [f'{name} 2026 р' for name, month in UA_MO.items() if 6 <= month <= 11]
        for sku, name, blocked in [('CEN-21002', 'Product', True),
                                   ('OTHER', 'Century Health Care, Vitamin C', True),
                                   ('OTHER', '21st Century, Vitamin C', True),
                                   ('NOW-00001', 'NOW Foods, Vitamin C', False)]:
            with self.subTest(sku=sku, name=name), patch('analysis_core.date', FixedDate):
                data = run_analysis({sku: {'name': name, 'months': {label: [30, 40] for label in labels}}},
                                    labels, {}, {}, {}, params)
                row = data['regular'][0]
                self.assertEqual(row['iherb_blocked'], blocked)
                if blocked:
                    self.assertIn('Century', row['iherb_block_reason'])


if __name__ == '__main__':
    unittest.main()
