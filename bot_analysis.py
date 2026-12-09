"""Bridge the Telegram inbox to the same calculation and export as the web app."""
import json
from pathlib import Path
import openpyxl
from analysis_core import parse_template, run_analysis, gen_excel
from supplier_allocation import parse_supplier_prices, build_reference_price_map, allocate_orders
from online_suppliers import resolve_settings, exchange_rate, load_online_prices
from iherb_promotions import workbook_role, read_prices, apply_promotions, prioritize_orders

ROOT = Path(__file__).resolve().parent


def identify(path):
    if path.suffix.lower() != '.xlsx':
        return None
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = [s.lower() for s in wb.sheetnames]
        if all(any(key in s for s in names) for key in ('продаж', 'наявн', 'залиш')):
            return 'template'
        # Require a recognizable iHerb sheet, not a legacy parser guess on arbitrary data.
        return workbook_role(wb)
    finally:
        wb.close()


def latest_inputs(inbox):
    result = {}
    for path in sorted(inbox.glob('*.xlsx'), key=lambda p: p.stat().st_mtime):
        try:
            role = identify(path)
        except Exception:
            continue
        if role:
            result[role] = path
    return result


def calculate(template, price_file, params=None, promotions_file=None):
    params = params or json.loads((ROOT / 'bot_settings.json').read_text(encoding='utf-8'))
    supplier_settings = json.loads((ROOT / 'supplier_sources.json').read_text(encoding='utf-8'))
    supplier_settings = resolve_settings(supplier_settings)
    wb = openpyxl.load_workbook(template, read_only=True, data_only=True)
    try:
        sku_data, months, stocks, availability, errors = parse_template(wb)
    finally:
        wb.close()
    if errors:
        raise ValueError('; '.join(errors))
    if not sku_data or not months or not stocks or not availability:
        raise ValueError('Шаблон має містити продажі, поточні залишки та дні наявності.')
    wb = openpyxl.load_workbook(price_file, read_only=True, data_only=True)
    try:
        offers, warnings = read_prices(wb, supplier_settings['iherb_currency'])
    finally:
        wb.close()
    if not offers:
        raise ValueError('У прайсі iHerb не знайдено товарів із ціною.')
    offers = {sku: dict(offer, original_price=offer['price'], original_currency=offer['currency'],
                       promo_list_price=(round(offer['promo_list_price'] * exchange_rate(offer['currency'], supplier_settings), 4)
                                         if offer.get('promo_list_price') else None),
                       price=round(offer['price'] * exchange_rate(offer['currency'], supplier_settings), 4))
              for sku, offer in offers.items()}
    promo_overview = []
    if promotions_file:
        wb = openpyxl.load_workbook(promotions_file, read_only=True, data_only=True)
        try:
            offers, promo_overview, promo_warnings = apply_promotions(offers, wb)
            warnings.extend(promo_warnings)
        finally:
            wb.close()
    price_maps, audits, notes = load_online_prices(set(sku_data) | set(offers), supplier_settings)
    price_maps['iHerb'] = offers
    warnings.extend(notes)
    data = run_analysis(sku_data, months, stocks, availability,
                        build_reference_price_map(price_maps), params)
    configs = [dict(name=name, lead_time_days=params['lead'],
                    price_adjustment_pct=supplier_settings['adjustment_pct'][name])
               for name in ('iHerb', 'ДСН', 'Atletikvit')]
    lines = [dict(sku=r['sku'], name=r['name'], days_left=r['days_left'],
                  order_qty=r['rec_60'] if r['rec_60'] > 0 else r['rec'], estimated_sell_price=r['sell_price'],
                  supplier_exclusions={'iHerb': r['iherb_block_reason']} if r['iherb_blocked'] else {})
             for r in data['regular'] if r['rec'] > 0 or r['rec_60'] > 0]
    rules = dict(strategy='lowest_price', allow_split=True)
    allocation = allocate_orders(lines, price_maps, configs, rules)
    if lines:
        warnings.append('Маржа закупівлі не перевіряється без фактичної ціни продажу. '
                        f"Історичний поріг маржі {params['mg_min']}% залишається чинним.")
    prioritize_orders(allocation['orders'])
    data.update(supplier_orders=allocation['orders'], supplier_summary=allocation['summary'],
                unallocated=allocation['unallocated'], excluded_suppliers=allocation['excluded_suppliers'],
                supplier_configs=configs, allocation_rules=rules, barcode_mapping_audits=audits)
    data['iherb_promotion_overview'] = promo_overview
    data['exchange_rate'] = supplier_settings['usd_uah']
    data['exchange_rate_date'] = supplier_settings.get('rate_date', '')
    data['source_info'] = [('Прайс iHerb', price_file.name), ('Шаблон 1С', template.name),
                           ('USD→UAH, НБУ', supplier_settings['usd_uah']),
                           ('Дата курсу', supplier_settings.get('rate_date', '')),
                           ('Валюта порівняння', 'UAH'), ('Валюта замовлення iHerb', 'USD'),
                           ('Валюта всіх цін та сум у звіті', 'USD'),
                           ('Маржа закупівлі', 'Не перевіряється без незалежної фактичної ціни продажу'),
                           ('Мінімальна історична маржа, %', params['mg_min']),
                           ('Доставка/мито (%)', '0 для всіх постачальників')]
    template_meta = template.with_suffix('.json')
    if promotions_file:
        data['source_info'].append(('Акції iHerb', promotions_file.name))
    if template_meta.exists():
        metadata = json.loads(template_meta.read_text(encoding='utf-8'))
        data['source_info'].append(('Оригінальна назва звіту', metadata.get('name', template.name)))
        if metadata.get('source') == 'mail_archive':
            data['source_info'].extend([
                ('Джерело звіту 1С', 'Поштовий архів'), ('Тема листа', metadata.get('subject', '')),
                ('Відправник', metadata.get('sender', '')), ('Дата листа', metadata.get('received_at', '')),
                ('ID листа в архіві', metadata.get('message_id', ''))])
    for source in supplier_settings['sources']:
        data['source_info'].append((source['name'], f"https://docs.google.com/spreadsheets/d/{source['spreadsheet_id']}"))
    from bot_parameters import SPECS
    data['source_info'].extend((spec[0], params[key]) for key, spec in SPECS.items())
    return gen_excel(data, params).getvalue(), data, warnings
