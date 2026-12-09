"""Read versioned iHerb price and promotion exports without stacking discounts."""
from datetime import datetime, time
import math
from supplier_allocation import clean_text, safe_number, parse_percent, parse_availability, parse_supplier_prices


def table(sheet):
    rows = sheet.iter_rows(values_only=True)
    headers = [clean_text(v) for v in next(rows, ())]
    return headers, (dict(zip(headers, row)) for row in rows)


def workbook_role(workbook):
    headers = [set(clean_text(v) for v in next(s.iter_rows(max_row=1, values_only=True), ())) for s in workbook]
    if any({'Промокод', 'Артикул', 'Ціна з кодом, UAH'}.issubset(h) for h in headers):
        return 'promotions'
    if any({'Артикул', 'Ціна, UAH', 'Ціна, USD', 'Наявність'}.issubset(h) for h in headers):
        return 'iherb'
    if any('iherb' in s.lower() for s in workbook.sheetnames):
        return 'iherb'
    return None


def read_prices(workbook, default_currency='USD'):
    for sheet in workbook:
        headers, rows = table(sheet)
        if not {'Артикул', 'Ціна, UAH', 'Ціна, USD', 'Наявність'}.issubset(headers):
            continue
        offers, invalid = {}, 0
        for row in rows:
            sku = clean_text(row.get('Артикул'))
            if not sku:
                continue
            # These UAH values are already prices; USD in this export is derived.
            price, currency = safe_number(row.get('Ціна, UAH')), 'UAH'
            if not price or price <= 0:
                price, currency = safe_number(row.get('Ціна, USD')), 'USD'
            if not price or price <= 0:
                invalid += 1
                continue
            discount = parse_percent(row.get('Знижка, %'))
            list_price = safe_number(row.get('Ціна без знижки, ' + currency))
            if not list_price and not discount:
                list_price = price
            offers[sku] = dict(sku=sku, supplier='iHerb', name=clean_text(row.get('Назва')),
                               promo_list_price=list_price,
                               price=price, currency=currency, in_stock=parse_availability(row.get('Наявність')),
                               available_qty=None, discount_pct=discount,
                               promo_active=discount > 0, promo_name='Знижка в прайсі' if discount > 0 else '',
                               promo_conditions='Ціна з прайсу; перевірити актуальність перед купівлею.' if discount > 0 else '',
                               lead_time_days=None, min_order_qty=1, product_url=clean_text(row.get('Посилання')))
        return offers, ([f'iHerb: пропущено {invalid} рядків без коректної ціни.'] if invalid else [])
    sheet = next((s for s in workbook.sheetnames if 'iherb' in s.lower()), None)
    if sheet is None:
        raise ValueError('Формат прайсу iHerb не розпізнано.')
    offers, warnings = parse_supplier_prices(workbook, 'iHerb', sheet_name=sheet)
    _, rows = table(workbook[sheet])
    for row in rows:
        sku = clean_text(row.get('Артикул') or row.get('SKU'))
        if sku in offers:
            old = next((safe_number(row.get(key)) for key in ('Старая цена', 'Стара ціна', 'Old price')
                        if safe_number(row.get(key)) and safe_number(row.get(key)) > 0), None)
            offers[sku]['promo_list_price'] = old or (offers[sku]['price'] if not offers[sku].get('discount_pct') else None)
    return {sku: dict(offer, currency=default_currency) for sku, offer in offers.items()}, warnings


def expiry(value):
    if isinstance(value, datetime):
        return value
    text = clean_text(value)
    for fmt in ('%Y-%m-%d %H:%M:%S', '%d.%m.%Y %H:%M:%S', '%d.%m.%Y', '%Y-%m-%d'):
        try:
            parsed = datetime.strptime(text, fmt)
            return datetime.combine(parsed.date(), time.max) if len(text) == 10 else parsed
        except ValueError:
            pass
    return None


def apply_promotions(offers, workbook, now=None):
    now = now or datetime.now()
    result = {sku: dict(offer) for sku, offer in offers.items()}
    overview, codes, product_promos = [], {}, {}
    tables = []
    for sheet in workbook:
        headers, rows = table(sheet)
        rows = list(rows)
        tables.append((headers, rows))
        if {'Акція', 'Механіка', 'Діє до', 'Умови'}.issubset(headers):
            for row in rows:
                end = expiry(row.get('Діє до'))
                item = dict(name=clean_text(row.get('Акція')), code=clean_text(row.get('Промокод')),
                            end=end, conditions=clean_text(row.get('Умови')), url=clean_text(row.get('Посилання')),
                            active=end is not None and end >= now)
                overview.append(item)
                if item['code']:
                    codes[item['code']] = item
        if {'Код акції', 'Діє до', 'Знижка, %'}.issubset(headers) and 'Артикул' not in headers:
            for row in rows:
                product_promos[clean_text(row.get('Код акції'))] = expiry(row.get('Діє до'))
    warnings = []
    candidates = {}
    for headers, rows in tables:
        coupon_table = {'Промокод', 'Артикул', 'Ціна з кодом, UAH'}.issubset(headers)
        product_table = {'Артикул', 'Тип знижки', 'Ціна зі знижкою, UAH'}.issubset(headers)
        if not coupon_table and not product_table:
            continue
        for row in rows:
            sku = clean_text(row.get('Артикул'))
            if sku not in result:
                continue
            offer = result[sku]
            code = clean_text(row.get('Промокод')) if coupon_table else ''
            summary = codes.get(code, {})
            end = summary.get('end') if coupon_table else expiry(row.get('Акція до'))
            if product_table and end is None:
                end = product_promos.get(clean_text(row.get('Код акції')))
            # Undated clearance rows cannot prove a sale is active today.
            if end is not None and end < now and product_table:
                offer['promo_active'] = False
                offer['promo_conditions'] = 'Строк акції у файлі завершився; перевірити поточну ціну.'
            if end is None or end < now:
                continue
            key = 'Ціна з кодом, ' if coupon_table else 'Ціна зі знижкою, '
            before_key = 'Ціна без коду, ' if coupon_table else 'Ціна без знижки, '
            target = safe_number(row.get(key + 'UAH'))
            before = safe_number(row.get(before_key + 'UAH'))
            if target is None or target <= 0 or before is None or target >= before:
                continue
            conditions = summary.get('conditions', '')
            if coupon_table and re_conditional(conditions):
                continue  # Basket/new-customer requirements are shown in the overview only.
            if product_table and clean_text(row.get('Знижка в кошику')).lower() in ('так', 'yes', 'true'):
                continue
            # Compare snapshots, rather than copying an older promotion's stale price.
            compatible = any(math.isclose(offer['price'], p, abs_tol=.03, rel_tol=.005) for p in (before, target))
            if not compatible:
                warnings.append(f'{sku}: ціна акції відрізняється від прайсу; промокод/акцію не застосовано.')
                continue
            if target > offer['price'] + .03:
                continue
            if coupon_table and target >= offer['price'] - .005:
                continue  # A code is unnecessary when the current price is already as low.
            promo = dict(promo_active=True, promo_name=summary.get('name') or clean_text(row.get('Тип знижки')),
                         promo_code=code, promo_requires_code=bool(code), promo_end=end.strftime('%Y-%m-%d %H:%M:%S'),
                         promo_conditions=conditions, promo_original_price=offer['price'],
                         promo_url=clean_text(row.get('Посилання')),
                         price=round(min(target, offer['price']), 4),
                         discount_pct=max(offer.get('discount_pct', 0), round((1-target/before)*100, 2)))
            candidates.setdefault(sku, []).append(promo)
    for sku, choices in candidates.items():
        best = min(choices, key=lambda p: (p['price'], p['promo_requires_code'], p['promo_end']))
        result[sku].update(best)
    warnings = sorted(set(warnings))
    if warnings:
        warnings = [f'Акції iHerb: для {len(warnings)} позицій ціна не збігається з прайсом; '
                    'такі акційні ціни не застосовано. Перевірте свіжість обох файлів.']
    return result, overview, warnings


def re_conditional(text):
    import re
    return bool(re.search(r'від\s*\$?\s*\d|нов\w*\s+(?:клієн|покуп)|перш\w*\s+замов|мінімальн', text.lower()))


def prioritize_orders(orders):
    for lines in orders.values():
        lines.sort(key=lambda line: (not line.get('promo_active', False), line.get('promo_end') or '9999',
                                     line.get('days_left', 999), line.get('sku', '')))
