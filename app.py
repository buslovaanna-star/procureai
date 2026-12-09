from analysis_core import (BUILT_IN_K, UA_MO, assign_demand_abc, calculate_price_stats, cs, gen_excel, mo_num, mo_year, parse_disc, parse_template, run_analysis, sn)
import streamlit as st
import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import csv, math, io, re, os
from datetime import date, timedelta
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

import supplier_allocation as supplier_logic

allocate_orders = supplier_logic.allocate_orders
build_reference_price_map = supplier_logic.build_reference_price_map
google_sheet_csv_url = supplier_logic.google_sheet_csv_url
google_sheet_xlsx_url = getattr(
    supplier_logic,
    "google_sheet_xlsx_url",
    lambda url: re.sub(r"/export.*$", "/export?format=xlsx", google_sheet_csv_url(url)),
)
_supplier_price_parser = supplier_logic.parse_supplier_prices

# Compatibility with an older supplier_allocation.py that may still be cached on
# Streamlit Cloud. The current module provides these functions directly; the local
# versions keep app.py importable while the second file is being refreshed.
def _normalise_product_code(value):
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return ""
        return str(int(value)) if value.is_integer() else format(value, "f").rstrip("0").rstrip(".")
    text = str(value).replace("\xa0", " ").strip().strip("'\"")
    text = re.sub(r"\s+", "", text)
    return text[:-2] if re.fullmatch(r"[+-]?\d+\.0", text) else text


def _fallback_parse_barcode_mapping_rows(rows):
    values = [tuple(row) for row in rows]
    article_col = barcode_col = header_index = None
    for row_index, row in enumerate(values[:10]):
        for col_index, value in enumerate(row):
            header = re.sub(r"\s+", " ", str(value or "").strip().lower().replace("_", " "))
            if header in ("артикул", "sku", "код товару", "код товара", "article"):
                article_col = col_index
            if header in ("штрихкод", "штрих-код", "штрих код", "barcode", "ean", "upc"):
                barcode_col = col_index
        if article_col is not None and barcode_col is not None:
            header_index = row_index
            break
    if header_index is None:
        return {}, {"error": "Не знайдено колонки «Артикул» і «Штрихкод»"}
    mapping = {}; conflicts = []; article_barcodes = {}; empty_rows = 0; valid_pairs = 0
    for row in values[header_index + 1:]:
        article = str(row[article_col] or "").strip() if article_col < len(row) else ""
        barcode = _normalise_product_code(row[barcode_col] if barcode_col < len(row) else None)
        if not article or not barcode:
            empty_rows += 1; continue
        if barcode in mapping and mapping[barcode] != article:
            conflicts.append({"barcode": barcode, "articles": sorted({mapping[barcode], article})})
            continue
        mapping[barcode] = article
        article_barcodes.setdefault(article, set()).add(barcode)
        valid_pairs += 1
    return mapping, {
        "total_rows": max(0, len(values) - header_index - 1), "valid_pairs": valid_pairs,
        "unique_barcodes": len(mapping), "unique_articles": len(article_barcodes),
        "articles_with_multiple_barcodes": sum(len(codes) > 1 for codes in article_barcodes.values()),
        "empty_rows": empty_rows, "conflicts": conflicts, "error": "",
    }


def _fallback_apply_barcode_mapping(offers, barcode_map):
    remapped = {}; mapped = 0; direct = 0; unknown = []; duplicates = []
    for source_code, source_offer in offers.items():
        code = _normalise_product_code(source_code)
        article = barcode_map.get(code)
        if article:
            mapped += 1
        elif re.search(r"[A-Za-zА-Яа-яІіЇїЄє]", code):
            article = str(source_code).strip(); direct += 1
        else:
            unknown.append(code); continue
        offer = dict(source_offer, sku=article, supplier_sku=str(source_code).strip(),
                     barcode=code if code in barcode_map else "")
        if article in remapped:
            duplicates.append({"article": article, "supplier_codes": [remapped[article].get("supplier_sku", ""), offer["supplier_sku"]]})
            offer = min([remapped[article], offer], key=lambda item: (0 if item.get("in_stock") else 1, item.get("price", math.inf), -(item.get("available_qty") or 0)))
        remapped[article] = offer
    return remapped, {"source_offers": len(offers), "mapped_by_barcode": mapped, "direct_sku": direct,
                      "unknown_codes": sorted(set(filter(None, unknown))), "duplicate_articles": duplicates}


parse_barcode_mapping_rows = getattr(
    supplier_logic, "parse_barcode_mapping_rows", _fallback_parse_barcode_mapping_rows)
apply_barcode_mapping = getattr(
    supplier_logic, "apply_barcode_mapping", _fallback_apply_barcode_mapping)

# Prevent the empty-candidate crash present in one earlier deployed version.
if hasattr(supplier_logic, "_rank_candidates"):
    _original_rank_candidates = supplier_logic._rank_candidates
    def _safe_rank_candidates(candidates, rules):
        return _original_rank_candidates(candidates, rules) if candidates else []
    supplier_logic._rank_candidates = _safe_rank_candidates


def parse_supplier_prices(workbook, supplier_name, sheet_name=None):
    """Prefer a barcode column even when the deployed parser is an older version."""
    sheet = workbook[sheet_name] if sheet_name else workbook[workbook.sheetnames[0]]
    for row in sheet.iter_rows(min_row=1, max_row=min(10, sheet.max_row)):
        barcode_cell = None
        sku_cells = []
        for cell in row:
            header = re.sub(r"\s+", " ", str(cell.value or "").strip().lower().replace("_", " "))
            if header in ("штрихкод", "штрих-код", "штрих код", "barcode", "ean", "upc"):
                barcode_cell = cell
            elif header in ("артикул", "sku", "код товару", "код товара", "item code", "product code"):
                sku_cells.append(cell)
        if barcode_cell:
            for cell in sku_cells:
                cell.value = "Код постачальника"
            barcode_cell.value = "SKU"
            break
    try:
        return _supplier_price_parser(workbook, supplier_name, sheet_name=sheet.title)
    except TypeError:
        # Older deployed parser accepts only the first tab. Copy the selected tab
        # to a temporary workbook so it can still be scanned.
        if sheet.title == workbook.sheetnames[0]:
            return _supplier_price_parser(workbook, supplier_name)
        temporary = Workbook(); target = temporary.active; target.title = sheet.title[:31]
        for row in sheet.iter_rows(values_only=True):
            target.append(list(row))
        return _supplier_price_parser(temporary, supplier_name)

st.set_page_config(
    page_title="ProcureAI — Аналіз закупівель",
    page_icon="📦", layout="wide",
    initial_sidebar_state="expanded",
)


# ── Хелпери ──────────────────────────────────





# ── Завантаження Excel ────────────────────────
@st.cache_data(show_spinner=False)
def load_wb(file_bytes):
    return openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)


@st.cache_data(show_spinner=False)
def load_barcode_mapping():
    """Load the repository copy converted from the user's legacy XLS table."""
    path = Path(__file__).with_name("barcode_mapping.csv")
    if not path.exists():
        return {}, {"error": "Файл barcode_mapping.csv відсутній"}
    with path.open("r", encoding="utf-8-sig", newline="") as source:
        return parse_barcode_mapping_rows(csv.reader(source))


@st.cache_data(show_spinner=False, ttl=300)
def load_google_sheet_prices(sheet_url, supplier_name):
    """Read every tab of a public Google Sheet and select the actual price tab."""
    export_url = google_sheet_xlsx_url(sheet_url)
    request = Request(export_url, headers={"User-Agent": "ProcureAI/1.0"})
    try:
        with urlopen(request, timeout=20) as response:
            payload = response.read()
            content_type = response.headers.get("Content-Type", "")
    except HTTPError as exc:
        raise ValueError(f"Google Sheets повернув помилку HTTP {exc.code}") from exc
    except URLError as exc:
        raise ValueError("Не вдалося підключитися до Google Sheets") from exc

    text_preview = payload[:500].decode("utf-8-sig", errors="replace")
    if "text/html" in content_type.lower() or text_preview.lstrip().lower().startswith("<!doctype html"):
        raise ValueError("Таблиця не опублікована для перегляду за посиланням")

    if payload[:2] == b"PK":
        try:
            workbook = openpyxl.load_workbook(io.BytesIO(payload), data_only=True)
        except Exception as exc:
            raise ValueError("Google Sheets повернув пошкоджений Excel-файл") from exc
        candidates = []
        for sheet_name in workbook.sheetnames:
            offers, warnings = parse_supplier_prices(workbook, supplier_name, sheet_name=sheet_name)
            recognised = not any("заголовки не розпізнано" in warning for warning in warnings)
            candidates.append((recognised, len(offers), sheet_name, offers, warnings))
        if not candidates:
            raise ValueError("Google Sheet не містить вкладок")
        _, _, selected_sheet, offers, warnings = max(candidates, key=lambda item: (item[0], item[1]))
        if len(workbook.sheetnames) > 1:
            warnings = [f"{supplier_name}: обрано вкладку «{selected_sheet}»"] + warnings
        if not offers:
            sheet = workbook[selected_sheet]
            preview_headers = []
            for row in sheet.iter_rows(min_row=1, max_row=min(20, sheet.max_row), values_only=True):
                filled = [str(value).strip() for value in row if value not in (None, "")]
                if filled:
                    preview_headers.append(" | ".join(filled[:8]))
                if len(preview_headers) >= 3:
                    break
            warnings.append(
                f"{supplier_name}: на вкладці «{selected_sheet}» не знайдено товарів. "
                f"Перші рядки: {' / '.join(preview_headers) or 'порожньо'}"
            )
        return offers, warnings

    # Compatibility fallback for servers or tests returning the selected tab as CSV.
    text = payload.decode("utf-8-sig", errors="replace")
    rows = list(csv.reader(io.StringIO(text)))
    if not rows:
        raise ValueError("Google Sheet не містить даних")
    workbook = Workbook(); worksheet = workbook.active
    for row in rows:
        worksheet.append(row)
    offers, warnings = parse_supplier_prices(workbook, supplier_name)
    if not offers:
        headers = " / ".join(" | ".join(cell for cell in row[:8] if cell) for row in rows[:3])
        warnings.append(f"{supplier_name}: не знайдено товарів. Перші рядки: {headers or 'порожньо'}")
    return offers, warnings

# ── Парсинг шаблону ───────────────────────────

# ── Парсинг файлу цін ─────────────────────────
def parse_prices(wb, supplier_name="iHerb"):
    """Compatibility wrapper around the configurable supplier price parser."""
    return parse_supplier_prices(wb, supplier_name)









# ── Основний аналіз ───────────────────────────

# ── Генерація Excel ───────────────────────────

# ── UI ───────────────────────────────────────
st.title("📦 ProcureAI — Аналіз закупівель")
st.caption("Розрахунок потреби → доступне замовляємо в ДСН → решту замовляємо в iHerb")

with st.sidebar:
    st.header("⚙️ Параметри")
    with st.expander("💰 Маржа та ABC", expanded=True):
        mg_min = st.slider("Мінімальна маржа (%)", 5, 50, 35)
        mg_a   = st.slider("A-клас: маржа ≥ (%)", mg_min, 70, max(mg_min+10, 50))
        a_mult = st.slider("Бонус запасу A-класу (×)", 1.0, 2.0, 1.3, 0.05)
    with st.expander("📅 Замовлення", expanded=True):
        lead    = st.slider("Lead time (дні)", 1, 30, 14)
        safety  = st.slider("Страховий запас (дні)", 7, 60, 30)
        st.markdown("**Знижки постачальника:**")
        disc_thr  = st.slider("Поріг знижки 1 (%)", 5, 60, 10, help="Знижка ≥ цього % → запас на N днів")
        safety60  = st.slider("Запас при знижці 1 (дні)", 30, 90, 60)
        disc_thr2 = st.slider("Поріг знижки 2 (%)", 15, 70, 40, help="Знижка ≥ цього % → більший запас")
        safety90  = st.slider("Запас при знижці 2 (дні)", 60, 180, 90)
        if disc_thr2 <= disc_thr:   disc_thr2 = disc_thr + 1
        if safety90  <= safety60:   safety90  = safety60 + 1
        st.caption("Для товарів зі знижкою діє запас за відповідним порогом знижки замість звичайного страхового запасу. Lead time додається в обох випадках.")
    with st.expander("📊 Попит", expanded=True):
        min_months = st.slider("Мін. місяців з продажами", 2, 9, 6)
        min_qty    = st.slider("Мін. продано штук", 1, 30, 12)
        low_avail  = st.slider("Поріг низької наявності (%)", 10, 40, 20)
    with st.expander("🔢 Коефіцієнти", expanded=False):
        avail_alpha = st.slider("Коефіцієнт наявності α", 0.3, 1.5, 0.7, 0.05,
                                help="avail_K = (наявн%)^α")
        lambda_val  = st.slider("Часові ваги λ", 0.05, 0.5, 0.25, 0.05,
                                help="Більше λ = більша вага останніх місяців")

    with st.expander("⚖️ Правила вибору постачальника", expanded=True):
        strategy_label = st.selectbox(
            "Стратегія",
            ["Спочатку ДСН, решта — iHerb", "Пріоритет у межах допуску", "Найнижча ціна", "Баланс ціни та строку"],
            help="Основне правило: усе доступне беремо в ДСН, решту включаємо в замовлення iHerb.",
        )
        strategy = {
            "Спочатку ДСН, решта — iHerb": "secondary_first_primary_fallback",
            "Пріоритет у межах допуску": "priority_within_tolerance",
            "Найнижча ціна": "lowest_price",
            "Баланс ціни та строку": "balanced",
        }[strategy_label]
        if strategy == "secondary_first_primary_fallback":
            st.info("ДСН: беремо доступні позиції. iHerb: автоматично отримує весь залишок, навіть без ціни в прайсі.")
            price_tolerance = 0
        else:
            price_tolerance = st.slider("Допустима різниця ціни (%)", 0, 30, 5)
        min_purchase_margin = st.slider("Мін. маржа після вибору прайсу (%)", 0, 60, 0)
        max_supplier_lead = st.slider("Макс. lead time постачальника (дні, 0 = без межі)", 0, 120, 0)

    with st.expander("🏪 Постачальник 1", expanded=False):
        supplier_1_name = st.text_input("Назва", "iHerb", key="supplier_1_name")
        supplier_1_priority = st.number_input("Пріоритет", 1, 10, 1, key="supplier_1_priority")
        supplier_1_lead = st.number_input("Lead time (дні)", 0, 180, int(lead), key="supplier_1_lead")
        supplier_1_adjustment = st.number_input(
            "Коригування ціни: доставка/мито (%)", -50.0, 200.0, 0.0, 0.5, key="supplier_1_adjustment")
        supplier_1_moq = st.number_input("MOQ за SKU (шт)", 1, 10000, 1, key="supplier_1_moq")
        supplier_1_min_value = st.number_input(
            "Мінімальна сума замовлення (0 = немає)", 0.0, 100000000.0, 0.0, 100.0, key="supplier_1_min_value")
        supplier_1_limit = st.number_input(
            "Ліміт замовлення (0 = без ліміту)", 0.0, 100000000.0, 0.0, 100.0, key="supplier_1_limit")

    with st.expander("🏬 Постачальник 2", expanded=False):
        supplier_2_name = st.text_input("Назва", "ДСН", key="supplier_2_name")
        supplier_2_source = st.selectbox(
            "Джерело прайсу", ["Google Sheets (автоматично)", "Excel-файл"],
            key="supplier_2_source")
        supplier_2_google_url = st.text_input(
            "Посилання Google Sheets",
            os.environ.get('DSN_PRICE_URL', ''),
            key="supplier_2_google_url",
            help="Таблиця повинна мати доступ: усі, хто має посилання — читач.")
        supplier_2_priority = st.number_input("Пріоритет", 1, 10, 2, key="supplier_2_priority")
        supplier_2_lead = st.number_input("Lead time (дні)", 0, 180, 7, key="supplier_2_lead")
        supplier_2_adjustment = st.number_input(
            "Коригування ціни: доставка/мито (%)", -50.0, 200.0, 0.0, 0.5, key="supplier_2_adjustment")
        supplier_2_moq = st.number_input("MOQ за SKU (шт)", 1, 10000, 1, key="supplier_2_moq")
        supplier_2_min_value = st.number_input(
            "Мінімальна сума замовлення (0 = немає)", 0.0, 100000000.0, 0.0, 100.0, key="supplier_2_min_value")
        supplier_2_limit = st.number_input(
            "Ліміт замовлення (0 = без ліміту)", 0.0, 100000000.0, 0.0, 100.0, key="supplier_2_limit")

params = dict(mg_min=mg_min, mg_a=mg_a, a_mult=a_mult,
              lead=lead, safety=safety, safety60=safety60, safety90=safety90,
              disc_thr=disc_thr, disc_thr2=disc_thr2,
              min_months=min_months, min_qty=min_qty, low_avail=low_avail,
              avail_alpha=avail_alpha, lambda_val=lambda_val)

if supplier_2_name.strip() == supplier_1_name.strip():
    supplier_2_name = f"{supplier_2_name.strip()} 2"

supplier_configs = [
    dict(name=supplier_1_name.strip() or "iHerb", priority=supplier_1_priority,
         lead_time_days=supplier_1_lead, price_adjustment_pct=supplier_1_adjustment,
         min_order_qty=supplier_1_moq, min_order_value=supplier_1_min_value,
         order_limit_value=supplier_1_limit),
    dict(name=supplier_2_name.strip() or "ДСН", priority=supplier_2_priority,
         lead_time_days=supplier_2_lead, price_adjustment_pct=supplier_2_adjustment,
         min_order_qty=supplier_2_moq, min_order_value=supplier_2_min_value,
         order_limit_value=supplier_2_limit),
]
allocation_rules = dict(
    strategy=strategy,
    price_tolerance_pct=price_tolerance,
    min_purchase_margin_pct=min_purchase_margin,
    max_lead_time_days=max_supplier_lead,
    price_weight=0.7,
    lead_time_weight=0.2,
)

# ── Завантаження файлів ──
col1, col2, col3 = st.columns(3)
with col1:
    f_template = st.file_uploader(
        "📋 **Файл 1 — Шаблон**",
        type=["xlsx","xls"], key="template",
        help="Вкладки: 'продажі дані', 'наявність на складі', 'Залишки'")
with col2:
    f_prices_1 = st.file_uploader(
        f"💰 **Прайс — {supplier_configs[0]['name']}**",
        type=["xlsx","xls"], key="prices_1",
        help="Обов'язкові колонки: SKU/Артикул і Ціна. Порядок колонок довільний.")
with col3:
    if supplier_2_source == "Excel-файл":
        f_prices_2 = st.file_uploader(
            f"💰 **Прайс — {supplier_configs[1]['name']}**",
            type=["xlsx","xls"], key="prices_2",
            help="Підтримуються Наявність, Доступна кількість, Знижка, Lead time та MOQ.")
    else:
        f_prices_2 = None
        st.info(f"🔄 {supplier_configs[1]['name']}: прайс читається з Google Sheets кожні 5 хвилин")
        if st.button("Оновити онлайн-прайс зараз", use_container_width=True):
            load_google_sheet_prices.clear()

if f_template:
    with st.spinner("Читаємо шаблон..."):
        wb_t = load_wb(f_template.read())
        sku_data, months_labels, stock_map, avail_map, errors = parse_template(wb_t)

    if errors:
        for e in errors: st.error(e)
        st.stop()

    price_maps = {supplier_configs[0]['name']: {}, supplier_configs[1]['name']: {}}
    barcode_map, barcode_map_info = load_barcode_mapping()
    mapping_audits = {}
    if barcode_map_info.get("error"):
        st.warning(f"Таблиця штрихкодів: {barcode_map_info['error']}")
    else:
        st.caption(
            f"🔗 Таблиця відповідності: {barcode_map_info['unique_barcodes']:,} штрихкодів → "
            f"{barcode_map_info['unique_articles']:,} артикулів"
        )

    def show_price_result(supplier_name, offers, price_warnings, source_label, map_barcodes=False):
        if map_barcodes and barcode_map:
            offers, mapping_audit = apply_barcode_mapping(offers, barcode_map)
            mapping_audits[supplier_name] = mapping_audit
            if mapping_audit['mapped_by_barcode']:
                price_warnings.append(
                    f"{supplier_name}: зіставлено {mapping_audit['mapped_by_barcode']} штрихкодів з артикулами"
                )
            if mapping_audit['unknown_codes']:
                examples = ", ".join(mapping_audit['unknown_codes'][:8])
                price_warnings.append(
                    f"{supplier_name}: не знайдено {len(mapping_audit['unknown_codes'])} кодів "
                    f"у таблиці відповідності ({examples})"
                )
        price_maps[supplier_name] = offers
        stats = calculate_price_stats(offers)
        st.success(
            f"✅ {supplier_name} ({source_label}): {stats['total_sku']} SKU, "
            f"в наявності {stats['in_stock_sku']}, "
            f"зі знижкою {stats['discounted_in_stock_sku']} SKU — "
            f"{stats['discounted_pct']:.1f}% від наявних")
        for warning in price_warnings:
            st.warning(warning)

    if f_prices_1:
        with st.spinner(f"Читаємо прайс: {supplier_configs[0]['name']}..."):
            wb_p = load_wb(f_prices_1.read())
            offers, price_warnings = parse_prices(wb_p, supplier_configs[0]['name'])
        show_price_result(supplier_configs[0]['name'], offers, price_warnings, "Excel")

    if supplier_2_source == "Google Sheets (автоматично)":
        try:
            with st.spinner(f"Оновлюємо онлайн-прайс: {supplier_configs[1]['name']}..."):
                offers, price_warnings = load_google_sheet_prices(
                    supplier_2_google_url, supplier_configs[1]['name'])
            show_price_result(
                supplier_configs[1]['name'], offers, price_warnings, "Google Sheets", map_barcodes=True)
        except ValueError as exc:
            st.error(f"❌ Не вдалося прочитати онлайн-прайс: {exc}")
            st.caption("У Google Sheets встановіть доступ: Усі, хто має посилання → Читач.")
    elif f_prices_2:
        with st.spinner(f"Читаємо прайс: {supplier_configs[1]['name']}..."):
            wb_p = load_wb(f_prices_2.read())
            offers, price_warnings = parse_prices(wb_p, supplier_configs[1]['name'])
        show_price_result(supplier_configs[1]['name'], offers, price_warnings, "Excel", map_barcodes=True)
    if not any(price_maps.values()):
        st.info("💡 Прайси не завантажено — потреба буде розрахована, але SKU залишаться нерозподіленими")

    # Для прогнозу ціни/знижки потрібна одна референсна пропозиція; фактичний
    # постачальник визначається окремим алгоритмом нижче.
    price_map = build_reference_price_map(price_maps)

    # Зведення по вкладках
    with st.expander("🔍 Статистика завантажених даних", expanded=False):
        c1,c2,c3,c4 = st.columns(4)
        c1.metric("SKU в продажах", len(sku_data))
        c2.metric("SKU в наявності", len(stock_map))
        c3.metric("SKU в залишках", len(avail_map))
        c4.metric("Місяців даних", len(months_labels) if months_labels else 0)
        st.write(f"**Місяці:** {', '.join(months_labels) if months_labels else '—'}")

    with st.spinner("Аналізуємо..."):
        data = run_analysis(sku_data, months_labels, stock_map, avail_map, price_map, params)

    demand_lines = [
        dict(
            sku=row['sku'], name=row['name'], days_left=row['days_left'],
            order_qty=row['rec_60'] if row.get('rec_60', 0) > 0 else row['rec'],
            estimated_sell_price=row.get('sell_price'),
            supplier_exclusions={supplier_configs[0]['name']: row['iherb_block_reason']} if row['iherb_blocked'] else {},
        )
        for row in data['regular']
        if row['rec'] > 0 or row.get('rec_60', 0) > 0
    ]
    allocation = allocate_orders(demand_lines, price_maps, supplier_configs, allocation_rules)
    data['supplier_orders'] = allocation['orders']
    data['supplier_summary'] = allocation['summary']
    data['unallocated'] = allocation['unallocated']
    data['excluded_suppliers'] = allocation['excluded_suppliers']
    data['supplier_configs'] = supplier_configs
    data['allocation_rules'] = allocation_rules
    data['barcode_mapping_audits'] = mapping_audits
    meta     = data['meta']
    regular  = data['regular']
    sporadic = data['sporadic']
    excl_mg  = data['excl_mg']
    total    = len(regular)+len(sporadic)+len(excl_mg)

    # KPI
    st.subheader("📊 Зведення")
    c1,c2,c3,c4,c5,c6 = st.columns(6)
    c1.metric("Всього SKU", total)
    c2.metric("Постійний попит", len(regular))
    c3.metric("Разовий попит", len(sporadic))
    c4.metric("Критично (<5дн)", sum(1 for r in regular if r['status']=='Критично'))
    c5.metric("Розподілено, шт", sum(v['quantity'] for v in data['supplier_summary'].values()))
    c6.metric("Нерозподілено SKU", len(data['unallocated']))

    st.subheader("📅 Дата нуля залишків")
    buckets = [("🔴 Вже 0",0,1),("🔴 1-7 дн",1,8),("🟡 8-14 дн",8,15),
               ("🟡 15-30 дн",15,31),("🟢 31-60 дн",31,61),("🔵 >60 дн",61,999)]
    cols_b = st.columns(len(buckets))
    for i,(lbl,lo,hi) in enumerate(buckets):
        cols_b[i].metric(lbl, sum(1 for r in regular if lo<=r['days_left']<hi))

    tab1,tab2,tab3,tab4,tab5 = st.tabs([
        "🏪 Розподіл", "🛒 Загальна потреба", "📋 Аналіз SKU",
        "⚠️ Ручне рішення", "📦 Разовий попит",
    ])

    with tab1:
        if data['supplier_summary']:
            summary_cols = st.columns(len(data['supplier_summary']))
            for index, (supplier, summary) in enumerate(data['supplier_summary'].items()):
                unknown_note = f" · без ціни {summary.get('unknown_price_sku', 0)}" if summary.get('unknown_price_sku') else ""
                summary_cols[index].metric(
                    supplier,
                    f"{summary['quantity']} шт",
                    f"{summary['sku_count']} SKU · відома сума {summary['order_value']:,.2f}{unknown_note}",
                )
        for supplier in [item['name'] for item in supplier_configs]:
            lines = data['supplier_orders'].get(supplier, [])
            st.markdown(f"#### {supplier}")
            if not lines:
                st.info("Немає позицій для цього постачальника")
                continue
            supplier_df = pd.DataFrame([{
                'Артикул': line['sku'],
                'Код у постачальника': line.get('supplier_sku', line['sku']),
                'Назва': line['name'][:60],
                'Кількість': line['quantity'],
                'Ціна прайсу': line['unit_price'],
                'Ціна з коригуванням': line['landed_unit_price'],
                'Сума': line['order_value'] if line.get('price_known', True) else None,
                'Маржа %': line['margin_pct'],
                'Lead time': line['lead_time_days'],
                'Дні до 0': line['days_left'],
                'Причина вибору': line.get('selection_reason', ''),
            } for line in lines])
            st.dataframe(supplier_df, use_container_width=True, hide_index=True)

        if data['excluded_suppliers']:
            for excluded in data['excluded_suppliers']:
                st.warning(
                    f"{excluded['supplier']} виключено: сума {excluded['order_value']:,.2f} "
                    f"менша за мінімальне замовлення {excluded['min_order_value']:,.2f}")

        if data['unallocated']:
            st.markdown("#### ⚠️ Нерозподілені SKU")
            unallocated_df = pd.DataFrame([{
                'SKU': line['sku'], 'Назва': line['name'][:60],
                'Потрібно': line['requested_qty'], 'Не розподілено': line['unallocated_qty'],
                'Дні до 0': line['days_left'], 'Причина': line['reason'],
            } for line in data['unallocated']])
            st.dataframe(unallocated_df, use_container_width=True, hide_index=True)
        elif demand_lines:
            st.success("Усю потребу розподілено між постачальниками")

    with tab2:
        order = sorted([r for r in regular if r['rec']>0 or r['rec_60']>0],
                       key=lambda x: x['days_left'])
        if order:
            df = pd.DataFrame([{
                'SKU':       ('⚑ ' if r['low_avail'] else '')+r['sku'],
                'Назва':     r['name'][:50],
                'ABC':       r['abc'], 'ABC_MI': r.get('abc_mi','?'),
                'Маржа %':   r['avg_margin'],
                'MI/день':   r.get('mi_day'),
                'Залишок':   r['eff_stock'],
                'Дата нуля': r.get('zero_date','∞'),
                'Дні до 0':  r['days_left'] if r['days_left']<999 else '∞',
                'Тренд':     r['trend'],
                'Замовити 14+30': r['rec'],
                'Замовити 60д (знижка)': r['rec_60'] if r.get('rec_60',0)>0 else None,
                'Сума замовл. (грн)': round((r['rec_60'] if r.get('rec_60',0)>0 else r['rec'])*(r.get('buy_price') or 0),2) if (r.get('buy_price') or 0)>0 else None,
                'Знижка %':  r.get('price_disc',0) or '—',
            } for r in order])
            st.dataframe(df, use_container_width=True, height=500)
            disc1 = [r for r in order if r.get('rec_60',0)>0 and not r.get('use_90')]
            disc2 = [r for r in order if r.get('rec_60',0)>0 and r.get('use_90')]
            st.caption(
                f"Всього: {len(order)} SKU | стандарт: {sum(r['rec'] for r in order)} шт | "
                f"знижка 1 ({params['safety60']}д): {sum(r.get('rec_60',0) for r in disc1)} шт / {len(disc1)} SKU | "
                f"знижка 2 ({params.get('safety90',90)}д): {sum(r.get('rec_60',0) for r in disc2)} шт / {len(disc2)} SKU")
        else:
            st.success("Всі залишки в нормі — замовлення не потрібні")

    with tab3:
        df2 = pd.DataFrame([{
            'SKU':       ('⚑ ' if r['low_avail'] else '')+r['sku'],
            'Назва':     r['name'][:50],
            'ABC':       r['abc'], 'ABC_MI': r.get('abc_mi','?'),
            'Маржа %':   r['avg_margin'],
            'MI/день':   r.get('mi_day'),
            'Наявн %':   r['avail_pct'],
            'Тренд':     r['trend'],
            'avg/день':  r['avg_day'],
            'Залишок':   r['stock'],
            'Транзит':   r['transit'],
            'Дата нуля': r.get('zero_date','∞'),
            'Дні до 0':  r['days_left'] if r['days_left']<999 else '∞',
            'Статус':    r['status'],
            'Замовити':  r['rec'],
        } for r in sorted(regular, key=lambda x: x['days_left'])])
        st.dataframe(df2, use_container_width=True, height=500)

    with tab4:
        low_rows = sorted([r for r in regular if r.get('low_avail')], key=lambda x: x['avail_pct'])
        if low_rows:
            df3 = pd.DataFrame([{'SKU':r['sku'],'Назва':r['name'][:50],'ABC':r['abc'],
                                  'Маржа %':r['avg_margin'],'Наявн %':r['avail_pct'],
                                  'Тренд':r['trend'],'Дата нуля':r.get('zero_date','∞')}
                                 for r in low_rows])
            st.warning(f"⚑ {len(low_rows)} SKU мали наявність <{params['low_avail']}%")
            st.dataframe(df3, use_container_width=True, height=400)
        else:
            st.success("Немає SKU з низькою наявністю")

    with tab5:
        if sporadic:
            df4 = pd.DataFrame([{'SKU':r['sku'],'Назва':r['name'][:50],
                                  'Маржа %':r.get('avg_margin'),'Причина':r.get('sporadic_reason','')}
                                 for r in sorted(sporadic, key=lambda x:-(x.get('avg_margin') or 0))[:300]])
            st.info(f"🔵 {len(sporadic)} SKU з нерегулярним попитом")
            st.dataframe(df4, use_container_width=True, height=400)
        else:
            st.success("Всі SKU мають постійний попит")

    st.divider()
    with st.spinner("Генеруємо Excel..."):
        excel_buf = gen_excel(data, params)
    st.download_button(
        "📥 Завантажити Excel-звіт з двома замовленнями",
        data=excel_buf,
        file_name=f"ProcureAI_{date.today().strftime('%d%m%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True)

else:
    st.info("👆 Завантажте Файл 1 (Шаблон) щоб почати аналіз")
    with st.expander("📖 Структура файлів"):
        st.markdown("""
**Файл 1 — Шаблон** (оновлюєте щодня):
| Вкладка | Структура |
|---|---|
| `продажі дані` | Блоки по 5 колонок на місяць: Назва | Артикул | Кількість | Рентаб% | _ |
| `наявність на складі` | Номенклатура | Артикул | Залишок | Замовлено у постачальників |
| `Залишки` | Блоки по 4 колонки на місяць: Артикул | Назва | Дні на складі | _ |

**Прайси постачальників 1 і 2** (окремі файли Excel):
- Обов'язково: `SKU`/`Артикул` та `Ціна`/`Цена`/`Price`
- Необов'язково: `Назва`, `Наявність`, `Доступна кількість`, `Знижка`, `Lead time`, `MOQ`
- Порядок колонок довільний; старий формат каталогу iHerb також підтримується.
        """)
