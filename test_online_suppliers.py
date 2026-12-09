import unittest
from unittest.mock import patch
from online_suppliers import parse_rows, exchange_rate, resolve_settings
from supplier_allocation import allocate_orders


class OnlineSupplierTests(unittest.TestCase):
    def test_estimated_retail_cannot_block_swv_19057(self):
        prices = {'Atletikvit': {'SWV-19057': {'price': 148.1375, 'available_qty': 1, 'in_stock': True}},
                  'iHerb': {'SWV-19057': {'price': 410.12, 'in_stock': True}}}
        configs = [{'name': name} for name in prices]
        line = {'sku': 'SWV-19057', 'order_qty': 2, 'sell_price': 260.3471,
                'estimated_sell_price': 260.3471}
        result = allocate_orders([line], prices, configs, {'strategy': 'lowest_price'})
        self.assertFalse(result['unallocated'])
        self.assertEqual(result['orders']['iHerb'][0]['quantity'], 1)
        self.assertEqual(result['orders']['Atletikvit'][0]['quantity'], 1)
        self.assertIsNone(result['orders']['iHerb'][0]['margin_pct'])
        # Independent real retail still enables the margin gate.
        result = allocate_orders([dict(line, actual_sell_price=260.3471)], prices, configs,
                                 {'strategy': 'lowest_price'})
        self.assertEqual(result['unallocated'][0]['unallocated_qty'], 1)
        self.assertIn('маржа', result['unallocated'][0]['reason'])

    def test_discount_currency_and_split(self):
        settings = {'usd_uah': 40}
        dsn, _, _ = parse_rows([
            ['Код', 'Штрихкод', 'Назва товару', 'Ціна з ПДВ', 'Кількість'],
            ['X', '001', 'Product', '500', '3']],
            {'name': 'ДСН', 'kind': 'dsn', 'currency': 'UAH'}, settings, {}, {'X'})
        atletik, _, _ = parse_rows([
            ['Артикул', 'Штрихкод', 'Назва', 'Ціна', 'Ціна зі знижкою', 'Валюта', 'Кількість на складі'],
            ['X', '001', 'Product', '20', '10', 'USD', '2']],
            {'name': 'Atletikvit', 'kind': 'atletikvit'}, settings, {}, {'X'})
        self.assertEqual(atletik['X']['price'], 400)
        self.assertEqual(atletik['X']['discount_pct'], 50)
        iherb = {'X': dict(atletik['X'], price=600, available_qty=100)}
        prices = {'iHerb': iherb, 'ДСН': dsn, 'Atletikvit': atletik}
        result = allocate_orders([{'sku': 'X', 'order_qty': 7}], prices,
                                 [{'name': n} for n in prices], {'strategy': 'lowest_price'})
        self.assertEqual({n: sum(r['quantity'] for r in rows) for n, rows in result['orders'].items()},
                         {'iHerb': 2, 'ДСН': 3, 'Atletikvit': 2})
        self.assertFalse(result['unallocated'])

    def test_barcode_conflict_and_missing_discount_price(self):
        offers, audit, notes = parse_rows([
            ['Артикул', 'Штрихкод', 'Назва', 'Ціна', 'Ціна зі знижкою', 'Валюта', 'Кількість на складі'],
            ['X', '123', 'Conflict', '20', '10', 'USD', '2'],
            ['Y', '', 'Valid', '20', '10', 'USD', '2'],
            ['Z', '', 'Missing discounted price', '20', '', 'USD', '2']],
            {'name': 'Atletikvit', 'kind': 'atletikvit'}, {'usd_uah': 40}, {'123': 'Y'}, {'X', 'Y', 'Z'})
        self.assertEqual(set(offers), {'Y'})
        self.assertTrue(notes)
        self.assertTrue(audit['unknown_codes'])

    def test_rate_failure_does_not_use_stale_rate(self):
        with patch('online_suppliers.urlopen', side_effect=OSError):
            with self.assertRaisesRegex(ValueError, 'НБУ'):
                resolve_settings({'usd_uah': 'NBU'})
        with self.assertRaises(ValueError):
            exchange_rate('EUR', {'usd_uah': 40})


if __name__ == '__main__':
    unittest.main()
