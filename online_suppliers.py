"""Read the two agreed supplier Google Sheets; normalize purchase prices to UAH."""
import csv
import io
import json
import math
from pathlib import Path
from urllib.request import Request, urlopen
from supplier_allocation import clean_text, safe_number, normalise_product_code

ROOT = Path(__file__).resolve().parent


def resolve_settings(settings):
    settings = dict(settings)
    if settings.get('usd_uah') == 'NBU':
        try:
            request = Request('https://bank.gov.ua/NBUStatService/v1/statdirectory/exchange?valcode=USD&json',
                              headers={'User-Agent': 'ProcureAI/1.0'})
            with urlopen(request, timeout=30) as response:
                rows = json.load(response)
            item = next(row for row in rows if row.get('cc') == 'USD')
            settings['usd_uah'] = float(item['rate'])
            settings['rate_date'] = item['exchangedate']
        except Exception:
            raise ValueError('Не вдалося отримати поточний курс НБУ. Спробуйте пізніше; старий курс не використано.') from None
    validate_settings(settings)
    return settings


def exchange_rate(currency, settings):
    currency = clean_text(currency).upper()
    if currency in ('UAH', 'ГРН', '₴'):
        return 1.0
    if currency in ('USD', '$'):
        rate = safe_number(settings.get('usd_uah'))
        if rate and math.isfinite(rate) and rate > 0:
            return rate
        raise ValueError('Потрібен курс USD→грн у supplier_sources.json.')
    raise ValueError(f'Не налаштована валюта: {currency or "не вказана"}.')


def validate_settings(settings):
    exchange_rate(settings.get('iherb_currency'), settings)
    exchange_rate('USD', settings)
    for name in ('iHerb', 'ДСН', 'Atletikvit'):
        adjustment = safe_number(settings.get('adjustment_pct', {}).get(name))
        if adjustment is None or not math.isfinite(adjustment) or adjustment <= -100:
            raise ValueError(f'Уточніть доплату доставки/мита (%) для {name} у supplier_sources.json; 0 — без доплат.')


def fetch_rows(source):
    url = (f'https://docs.google.com/spreadsheets/d/{source["spreadsheet_id"]}/export'
           f'?format=csv&gid={source["gid"]}')
    with urlopen(Request(url, headers={'User-Agent': 'ProcureAI/1.0'}), timeout=60) as response:
        content = response.read(15 * 1024 * 1024 + 1)
    if len(content) > 15 * 1024 * 1024:
        raise ValueError(f'{source["name"]}: прайс завеликий.')
    text = content.decode('utf-8-sig')
    if text.lstrip().lower().startswith(('<!doctype', '<html')):
        raise ValueError(f'{source["name"]}: Google-таблиця недоступна для читання без входу.')
    return list(csv.reader(io.StringIO(text)))


def parse_rows(rows, source, settings, barcode_map, known_skus):
    if source['kind'] == 'dsn':
        article_col, name_col, price_col, qty_col = 'Код', 'Назва товару', 'Ціна з ПДВ', 'Кількість'
    else:
        article_col, name_col, price_col, qty_col = 'Артикул', 'Назва', 'Ціна зі знижкою', 'Кількість на складі'
    required = {article_col, 'Штрихкод', price_col, qty_col}
    header_index = next((i for i, row in enumerate(rows[:10]) if required.issubset({clean_text(c) for c in row})), None)
    if header_index is None:
        raise ValueError(f'{source["name"]}: змінилася структура прайсу.')
    headers = [clean_text(c) for c in rows[header_index]]
    offers = {}
    unknown = []
    duplicates = []
    invalid = 0
    conflicts = 0
    source_offers = 0
    for row in rows[header_index + 1:]:
        data = dict(zip(headers, row))
        article = clean_text(data.get(article_col))
        barcode = normalise_product_code(data.get('Штрихкод'))
        if not article and not barcode:
            continue
        source_offers += 1
        matched_barcode = barcode_map.get(barcode)
        if matched_barcode and article in known_skus and matched_barcode != article:
            conflicts += 1
            unknown.append(f'{article} / {barcode}: конфлікт артикула та штрихкоду')
            continue
        sku = matched_barcode or (article if article in known_skus else None)
        if not sku:
            unknown.append(barcode or article)
            continue
        price = safe_number(data.get(price_col))
        qty = safe_number(data.get(qty_col))
        if price is None or not math.isfinite(price) or price <= 0 or qty is None or not math.isfinite(qty) or qty < 0:
            invalid += 1
            continue
        currency = source.get('currency') or data.get('Валюта')
        rate = exchange_rate(currency, settings)
        base_price = safe_number(data.get('Ціна'))
        discount = max(0, (1 - price / base_price) * 100) if source['kind'] == 'atletikvit' and base_price and base_price > 0 else 0
        offer = dict(supplier=source['name'], sku=sku, supplier_sku=article,
                     barcode=barcode, name=clean_text(data.get(name_col)), price=round(price * rate, 4),
                     original_price=price, original_currency=currency, in_stock=qty >= 1,
                     available_qty=math.floor(qty), discount_pct=discount,
                     lead_time_days=None, min_order_qty=1)
        if sku in offers:
            # A duplicated SKU must not multiply the reported supplier stock.
            duplicates.append({'article': sku, 'supplier_codes': [offers[sku]['supplier_sku'], article]})
            offer = min([offers[sku], offer], key=lambda o: (not o['in_stock'], o['price'], -o['available_qty']))
        offers[sku] = offer
    audit = dict(source_offers=source_offers, mapped_by_barcode=0, direct_sku=0,
                 unknown_codes=sorted(set(unknown)), duplicate_articles=duplicates)
    warnings = []
    if invalid or conflicts:
        warnings.append(f'{source["name"]}: пропущено рядків із некоректною ціною/кількістю: {invalid}; конфлікти кодів: {conflicts}.')
    if not offers:
        raise ValueError(f'{source["name"]}: не знайдено зіставлених пропозицій.')
    return offers, audit, warnings


def load_online_prices(known_skus, settings):
    from supplier_allocation import parse_barcode_mapping_rows
    with (ROOT / 'barcode_mapping.csv').open(encoding='utf-8-sig', newline='') as stream:
        mapping, _ = parse_barcode_mapping_rows(csv.reader(stream))
    price_maps, audits, warnings = {}, {}, []
    for source in settings['sources']:
        try:
            rows = fetch_rows(source)
        except Exception:
            raise ValueError(f'{source["name"]}: не вдалося оновити онлайн-прайс. Перевірте доступ за посиланням.') from None
        offers, audit, notes = parse_rows(rows, source, settings, mapping, known_skus)
        price_maps[source['name']] = offers
        audits[source['name']] = audit
        warnings.extend(notes)
    return price_maps, audits, warnings


def load_pricing_snapshots(settings, today=None):
    """Stock-only input for price proposals; missing prices never imply absence."""
    from datetime import date
    today = today or date.today()
    snapshots = []
    for source in settings['sources']:
        rows = fetch_rows(source)
        if source['kind'] == 'dsn':
            article, quantity = 'Код', 'Кількість'
        elif source['kind'] == 'atletikvit':
            article, quantity = 'Артикул', 'Кількість на складі'
        else:
            article, quantity = source['article_column'], source['quantity_column']
        required = {article, 'Штрихкод', quantity}
        index = next((i for i, row in enumerate(rows[:10]) if required.issubset({clean_text(c) for c in row})), None)
        if index is None:
            raise ValueError(f"{source['name']}: не розпізнано колонки залишків")
        headers = [clean_text(c) for c in rows[index]]
        products = []
        for row in rows[index+1:]:
            values = dict(zip(headers, row))
            sku, bar = clean_text(values.get(article)), clean_text(values.get('Штрихкод'))
            if not sku and not bar:
                continue
            qty = safe_number(values.get(quantity))
            if qty is None or not math.isfinite(qty) or qty < 0:
                raise ValueError(f"{source['name']}: некоректний залишок для {sku or bar}; висновки про відсутність зупинено")
            products.append(dict(sku=sku, barcode=bar, qty=qty))
        if not products:
            raise ValueError(f"{source['name']}: порожній прайс не є підтвердженням відсутності товарів")
        snapshots.append(dict(name=source['name'], observed_date=today.isoformat(), complete=True, products=products))
    return snapshots
