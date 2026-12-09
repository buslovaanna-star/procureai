import unittest
from datetime import datetime
import openpyxl
from iherb_promotions import read_prices, apply_promotions, prioritize_orders, workbook_role
from supplier_allocation import allocate_orders
from analysis_core import supplier_currency_view


def workbook(sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        sheet = wb.create_sheet(name)
        for row in rows:
            sheet.append(row)
    return wb


class PromotionTests(unittest.TestCase):
    def test_usd_output_does_not_change_allocation_and_totals_reconcile(self):
        lines = [dict(quantity=3, unit_price=450.45, landed_unit_price=450.45,
                      promo_original_price=900, order_value=1351.35, promo_code='CODE')]
        output, currency = supplier_currency_view('iHerb', lines, 45)
        self.assertEqual(currency, 'USD')
        self.assertEqual(output[0]['unit_price'], 10.01)
        self.assertEqual(output[0]['order_value'], 30.03)
        self.assertEqual(output[0]['promo_original_price'], 20)
        self.assertEqual(lines[0]['unit_price'], 450.45)
        dsn, currency = supplier_currency_view('ДСН', lines, 45)
        self.assertEqual(currency, 'USD')
        self.assertEqual(dsn[0]['unit_price'], 10.01)

    def promotions(self, end='2026-12-31 23:59:00', conditions='Знижка 20%.'):
        return workbook({
            'Акції': [['Акція', 'Механіка', 'Промокод', 'Діє до', 'Умови'], ['Brand sale', 'CODE20', 'CODE20', end, conditions]],
            'Промокоди': [['Промокод', 'Артикул', 'Ціна з кодом, UAH', 'Ціна без коду, UAH'], ['CODE20', 'X', 80, 100]]})

    def test_dual_currency_uses_uah_once_and_role(self):
        wb = workbook({'Ціни': [['Артикул', 'Назва', 'Ціна, UAH', 'Ціна, USD', 'Наявність', 'Знижка, %'], ['X', 'Product', 100, 2, 'так', 15]]})
        self.assertEqual(workbook_role(wb), 'iherb')
        offers, _ = read_prices(wb)
        self.assertEqual((offers['X']['price'], offers['X']['currency']), (100, 'UAH'))

    def test_promo_price_and_code_reach_supplier_order_without_stacking(self):
        base = {'X': {'price': 100, 'in_stock': True, 'discount_pct': 15}}
        prices, _, _ = apply_promotions(base, self.promotions(), datetime(2026, 12, 9))
        self.assertEqual(prices['X']['price'], 80)
        self.assertEqual(prices['X']['promo_code'], 'CODE20')
        result = allocate_orders([{'sku': 'X', 'order_qty': 2}], {'iHerb': prices}, [{'name': 'iHerb'}], {'strategy': 'lowest_price'})
        self.assertEqual(result['orders']['iHerb'][0]['promo_code'], 'CODE20')
        self.assertEqual(result['orders']['iHerb'][0]['order_value'], 160)

    def test_expired_threshold_and_stale_snapshot_not_applied(self):
        for wb, price in [(self.promotions('2026-12-08 10:00:00'), 100),
                          (self.promotions(conditions='Знижка від $100'), 100),
                          (self.promotions(), 120)]:
            base = {'X': {'price': price, 'in_stock': True}}
            result, _, _ = apply_promotions(base, wb, datetime(2026, 12, 9))
            self.assertEqual(result['X']['price'], price)
            self.assertFalse(result['X'].get('promo_requires_code'))

    def test_priorities_preserve_quantities(self):
        orders = {'iHerb': [{'sku': 'A', 'quantity': 2},
                            {'sku': 'B', 'quantity': 3, 'promo_active': True, 'promo_end': '2026-12-31'},
                            {'sku': 'C', 'quantity': 1, 'promo_active': True, 'promo_end': '2026-12-20'}]}
        prioritize_orders(orders)
        self.assertEqual([r['sku'] for r in orders['iHerb']], ['C', 'B', 'A'])
        self.assertEqual(sum(r['quantity'] for r in orders['iHerb']), 6)

    def test_promotion_does_not_override_cheaper_supplier_or_inactivity(self):
        prices, _, _ = apply_promotions({'X': {'price': 100, 'in_stock': True}}, self.promotions(), datetime(2026, 12, 9))
        other = {'X': {'price': 70, 'in_stock': True}}
        configs = [{'name': 'iHerb'}, {'name': 'ДСН'}]
        for exclusions in ({}, {'iHerb': 'понад 9 місяців'}):
            result = allocate_orders([{'sku': 'X', 'order_qty': 2, 'supplier_exclusions': exclusions}],
                                     {'iHerb': prices, 'ДСН': other}, configs, {'strategy': 'lowest_price'})
            self.assertFalse(result['orders'].get('iHerb'))
            self.assertEqual(result['orders']['ДСН'][0]['quantity'], 2)


if __name__ == '__main__':
    unittest.main()
