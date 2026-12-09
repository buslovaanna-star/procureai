"""Shared ProcureAI calculations and existing Excel export; no Streamlit UI."""
import math, io, re
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

UA_MO = {'Січень':1,'Лютий':2,'Березень':3,'Квітень':4,'Травень':5,'Червень':6,
         'Липень':7,'Серпень':8,'Вересень':9,'Жовтень':10,'Листопад':11,'Грудень':12}


BUILT_IN_K = [1.1,1.15,1.18,1.05,0.95,1.34,1.34,0.9,0.92,1.2,1.5,1.56]


def cs(v):
    """clean string — прибирає \xa0 та зайві пробіли"""
    return str(v).replace('\xa0', ' ').strip() if v is not None else ''


def sn(v):
    """safe number — конвертує рядок з пробілами і комами"""
    if v is None: return None
    try:
        f = float(cs(v).replace(' ', '').replace(',', '.'))
        return f
    except: return None


def parse_disc(v):
    """'Знижка 15 %', '15%', 0.15, 15 → 15.0"""
    if v is None: return 0
    s = cs(v)
    if not s or s in ('-', ''): return 0
    nums = re.findall(r'\d+[.,]?\d*', s)
    if not nums: return 0
    try:
        val = float(nums[0].replace(',', '.'))
        if val < 1: val *= 100
        return round(val, 1) if val > 0 else 0
    except: return 0


def mo_num(label):
    return UA_MO.get(cs(label).split()[0], 0)


def mo_year(label):
    for p in cs(label).split():
        if p.isdigit() and len(p) == 4: return int(p)
    return 0


def parse_template(wb):
    """
    Шаблон має 3 вкладки:
      'продажі дані'      — блоки по 5 колонок: Назва|Артикул|Кількість|Рентаб|_
      'наявність на складі' — Номенклатура|Артикул|Залишок|Замовлено
      'Залишки'           — блоки по 4 колонки: Артикул|Назва|Дні|_ (по місяцях)
    """
    errors = []

    # Знаходимо вкладки (нечутливо до регістру)
    sheets = {n.lower(): n for n in wb.sheetnames}
    def find(key):
        for k, v in sheets.items():
            if key in k: return wb[v]
        return None

    ws_sales = find('продаж')
    ws_stock = find('наявн')
    ws_avail = find('залиш')

    if ws_sales is None: errors.append("Не знайдено вкладку 'продажі дані'")
    if ws_stock is None: errors.append("Не знайдено вкладку 'наявність на складі'")
    if ws_avail is None: errors.append("Не знайдено вкладку 'Залишки'")
    if errors: return None, None, None, None, errors

    # ── Продажі ──
    all_rows = list(ws_sales.iter_rows(values_only=True))
    # Рядок 2 (idx 1) містить місяці "Період: Місяць YYYY р."
    row2 = all_rows[1] if len(all_rows) > 1 else []
    month_blocks = []
    for i, v in enumerate(row2):
        label = cs(v)
        if 'Період' in label and mo_num(label.replace('Період:', '').replace('Період :', '').strip().rstrip('.')) > 0:
            clean_label = label.replace('Період:', '').replace('Період :', '').strip().rstrip('.').strip()
            month_blocks.append((i, clean_label))  # 0-indexed col offset

    if not month_blocks:
        errors.append("Не знайдено місяців у вкладці 'продажі дані'")
        return None, None, None, None, errors

    months_labels = [lbl for _, lbl in month_blocks]

    # Дані з рядка 14 (idx 13)
    sku_data = {}
    DATA_START = 13
    for row in all_rows[DATA_START:]:
        for ci, label in month_blocks:
            sku_val  = row[ci+1] if ci+1 < len(row) else None
            name_val = row[ci]   if ci   < len(row) else None
            qty_val  = row[ci+2] if ci+2 < len(row) else None
            rent_val = row[ci+3] if ci+3 < len(row) else None

            if not sku_val: continue
            sku = cs(sku_val)
            if not sku or sku in ('Артикул', 'IHERB', '1*', ''): continue

            name = cs(name_val) if name_val else sku
            qty  = max(sn(qty_val) or 0, 0)
            rent = sn(rent_val)

            if sku not in sku_data:
                sku_data[sku] = {'name': name, 'months': {}}
            if label not in sku_data[sku]['months']:
                sku_data[sku]['months'][label] = [0.0, None]
            sku_data[sku]['months'][label][0] += qty
            if rent is not None and qty > 0:
                sku_data[sku]['months'][label][1] = rent

    # ── Наявність (залишок + в дорозі) ──
    stock_map = {}
    all_stock = list(ws_stock.iter_rows(values_only=True))
    # Рядок 2: заголовки, Рядок 4+: дані
    for row in all_stock[3:]:
        if len(row) < 2 or not row[1]: continue
        sku = cs(row[1])
        if not sku or sku == '1*': continue
        nm  = cs(row[0]) if row[0] else sku
        st  = max(sn(row[2]) or 0, 0)
        tr  = max(sn(row[3]) or 0, 0) if len(row) > 3 and row[3] else 0
        stock_map[sku] = (st, tr, nm)

    # ── Залишки (дні на складі по місяцях) ──
    avail_map = {}
    all_av = list(ws_avail.iter_rows(values_only=True))
    # Рядок 2 (idx 1): місяці, кожні 4 колонки: Артикул|Назва|Дні|_
    row2_av = all_av[1] if len(all_av) > 1 else []
    av_blocks = []
    for i, v in enumerate(row2_av):
        label = cs(v)
        if 'Період' in label:
            clean = label.replace('Період:', '').replace('Період :', '').strip().rstrip('.').strip()
            av_blocks.append((i, clean))

    for row in all_av[3:]:  # з рядка 4
        for ci, label in av_blocks:
            sku_val  = row[ci]   if ci   < len(row) else None
            days_val = row[ci+2] if ci+2 < len(row) else None
            if not sku_val: continue
            sku = cs(sku_val)
            if not sku or sku in ('Артикул', '1*', ''): continue
            days = max(sn(days_val) or 0, 0)
            if sku not in avail_map: avail_map[sku] = {}
            avail_map[sku][label] = avail_map[sku].get(label, 0) + days

    return sku_data, months_labels, stock_map, avail_map, []


def calculate_price_stats(offers):
    """Return compact catalogue, availability and discount statistics."""
    total_sku = len(offers)
    in_stock_sku = sum(1 for offer in offers.values() if offer.get('in_stock'))
    discounted_in_stock_sku = sum(
        1 for offer in offers.values()
        if offer.get('in_stock') and float(offer.get('discount_pct') or 0) > 0
    )
    discounted_pct = (
        discounted_in_stock_sku / in_stock_sku * 100 if in_stock_sku else 0
    )
    return {
        'total_sku': total_sku,
        'in_stock_sku': in_stock_sku,
        'discounted_in_stock_sku': discounted_in_stock_sku,
        'discounted_pct': discounted_pct,
    }


def assign_demand_abc(rows):
    """Assign demand ABC by cumulative average daily demand (70/20/10)."""
    ranked = sorted(rows, key=lambda row: (-float(row.get('avg_day') or 0), row.get('sku', '')))
    total_demand = sum(max(0.0, float(row.get('avg_day') or 0)) for row in ranked)
    cumulative = 0.0
    for row in ranked:
        demand = max(0.0, float(row.get('avg_day') or 0))
        share_before = cumulative / total_demand if total_demand else 1.0
        row['abc_demand'] = 'A' if share_before < 0.70 else ('B' if share_before < 0.90 else 'C')
        cumulative += demand
    return rows






def run_analysis(sku_data, months_labels, stock_map, avail_map, price_map, params):
    # All time weights and trend windows must follow calendar order.
    months_labels = sorted(set(months_labels), key=lambda lbl: (mo_year(lbl), mo_num(lbl)))
    today     = date.today()
    CUR_MO    = today.month; CUR_YR = today.year; CUR_DAY = today.day
    cur_scale = 30.0 / CUR_DAY

    MG_MIN    = params['mg_min']; LEAD = params['lead']
    SAFETY    = params['safety']; SAFETY60 = params['safety60']
    SAFETY90  = params.get('safety90', 90)
    A_MULT    = params['a_mult']; MG_A = params['mg_a']
    MIN_MO    = params['min_months']; MIN_QTY = params['min_qty']
    AA        = params['avail_alpha']; LAM = params['lambda_val']
    LOW_AV    = params['low_avail']
    DISC_THR  = params['disc_thr']; DISC_THR2 = params.get('disc_thr2', 40)

    n = len(months_labels)

    def is_cur(lbl):  return mo_num(lbl) == CUR_MO and mo_year(lbl) == CUR_YR
    def is_done(lbl):
        mn, yr = mo_num(lbl), mo_year(lbl)
        return yr < CUR_YR or (yr == CUR_YR and mn < CUR_MO)

    mo_complete = [is_done(lbl) for lbl in months_labels]
    mo_is_cur   = [is_cur(lbl)  for lbl in months_labels]
    exp_w = [math.exp(LAM * (i - (n-1))) for i in range(n)]

    # Pass 1 — season K
    mo_cs = [0.0] * n; mo_cc = [0] * n
    for sku, sd in sku_data.items():
        for i, lbl in enumerate(months_labels):
            qty, rent = sd['months'].get(lbl, [0.0, None])
            inc = qty == 0 or rent is None or rent >= MG_MIN
            if inc and qty > 0 and mo_complete[i]:
                mo_cs[i] += qty; mo_cc[i] += 1

    ca_  = [mo_cs[i]/mo_cc[i] if mo_cc[i] > 0 else 0 for i in range(n)]
    cv   = [ca_[i] for i in range(n) if mo_complete[i] and ca_[i] > 0]
    global_avg = sum(cv)/len(cv) if cv else 1.0
    cur_ks = [ca_[i]/global_avg for i, lbl in enumerate(months_labels)
              if mo_complete[i] and mo_num(lbl) == CUR_MO and ca_[i] > 0]
    season_K = sum(cur_ks)/len(cur_ks) if cur_ks else BUILT_IN_K[CUR_MO-1]

    # Pass 2 — per SKU
    results = []; excl_mg = []; sporadic = []

    for sku, sd in sku_data.items():
        st_info = stock_map.get(sku)
        stock   = st_info[0] if st_info else 0
        transit = st_info[1] if st_info else 0
        nm      = st_info[2] if st_info and st_info[2] else sd['name']
        eff     = stock + transit
        av_mo   = avail_map.get(sku, {})

        # Зважений avg/день
        ws_ = 0.0; wd_ = 0.0; cd_clean = 0.0; rd = n * 30
        for i, lbl in enumerate(months_labels):
            qty, rent = sd['months'].get(lbl, [0.0, None])
            # Stocked months with no sales contribute days, even without margin.
            inc = qty == 0 or rent is None or rent >= MG_MIN
            if not inc: continue
            ad = av_mo.get(lbl, 30)
            wt = exp_w[i]
            q_ = qty * (cur_scale if mo_is_cur[i] else 1)
            a_ = min(ad  * (cur_scale if mo_is_cur[i] else 1), 30)
            if a_ > 0:
                ws_ += q_ * wt; wd_ += a_ * wt
            cd_clean += a_

        avg_day   = ws_ / wd_ if wd_ > 0 else 0
        avail_pct = round(cd_clean / rd * 100) if rd > 0 else 0
        avail_K   = math.pow(avail_pct/100, AA) if avail_pct > 0 else 0

        # Середня маржа (тільки чисті місяці)
        rents = [r for lbl in months_labels
                 for q, r in [sd['months'].get(lbl, [0, None])]
                 if r is not None and r >= MG_MIN]
        avg_margin = round(sum(rents)/len(rents), 1) if rents else None

        # Фільтр маржі
        sold_months = [(q, r) for q, r in sd['months'].values() if q > 0]
        if sold_months and all(r is not None and r < MG_MIN for q, r in sold_months):
            cmo = sum(1 for lbl in months_labels if sd['months'].get(lbl,[0,None])[0]>0)
            ts  = sum(sd['months'].get(lbl,[0,None])[0] for lbl in months_labels)
            excl_mg.append({'sku':sku,'name':nm,'avg_margin':round(sum(r for q, r in sold_months)/len(sold_months), 1),
                             'clean_months':cmo,'total_sold':round(ts,1)})
            continue

        # Постійний попит
        clean_sales = [(q, r) for lbl in months_labels
                       for q, r in [sd['months'].get(lbl, [0, None])]
                       if q > 0 and (r is None or r >= MG_MIN)]
        cmo = len(clean_sales)
        ts = sum(q for q, r in clean_sales)
        is_sp = not (cmo >= MIN_MO and ts >= MIN_QTY)
        reason = ''
        if is_sp:
            parts = []
            if cmo < MIN_MO:  parts.append(f"{cmo}<{MIN_MO}міс")
            if ts  < MIN_QTY: parts.append(f"{round(ts):.0f}<{MIN_QTY}шт")
            reason = ', '.join(parts)

        # ABC
        if avg_margin is None:    abc, am = '?', 1.0
        elif avg_margin >= MG_A:  abc, am = 'A', A_MULT
        else:                     abc, am = 'B', 1.0

        # Тренд
        clean_m = [(lbl, q) for lbl in months_labels
                   for q, r in [sd['months'].get(lbl,[0,None])]
                   if q > 0 and av_mo.get(lbl, 30) > 0]
        if len(clean_m) >= 6:
            f3 = sum(q for _,q in clean_m[:3])/3
            l3 = sum(q for _,q in clean_m[-3:])/3
            tr_r = round(l3/f3, 2) if f3 > 0 else None
            trend = ('↑ зростає' if tr_r and tr_r > 1.3 else
                     '↓ спадає'  if tr_r and tr_r < 0.7 else '→ стабільно')
        else:
            l3 = sum(q for _,q in clean_m[-3:])/3 if clean_m else 0
            trend = '↑ новий' if l3 > 0 else '—'

        # Ціни
        pi = price_map.get(sku)
        p_avail = pi[1] if pi else False
        p_disc  = pi[2] if pi else 0
        p_price = pi[0] if pi else None
        use_60  = not is_sp and p_avail and p_disc >= DISC_THR
        use_90  = not is_sp and p_avail and p_disc >= DISC_THR2
        safety_disc = SAFETY90 if use_90 else (SAFETY60 if use_60 else 0)

        # Маржинальний дохід
        mi_day = None; sell_price = None
        if p_price and avg_margin and 0 < avg_margin < 100:
            sell_price = p_price / (1 - avg_margin/100)
            mi_day = round(avg_day * (sell_price - p_price), 4)

        dl = round(stock/avg_day) if avg_day > 0 else 999
        st2 = ('Критично' if dl<5 else 'Низько' if dl<15
               else 'Надлишок' if dl>90 else 'Норма')
        # Потреба залежить від попиту, а не від наявності в конкретного постачальника.
        # Відсутні пропозиції потраплять у список нерозподілених SKU після алокації.
        rec   = max(0,round(avg_day*avail_K*am*(LEAD+SAFETY  )*season_K-eff)) if not is_sp else 0
        rec60 = max(0,round(avg_day*avail_K*am*(LEAD+safety_disc)*season_K-eff)) if safety_disc else 0
        zero_date = (today+timedelta(days=int(dl))).strftime('%d.%m.%Y') if 0<=dl<999 else None

        # Monthly exports have no exact sale dates: compare calendar month numbers.
        # Any positive sale counts here, including a low-margin sale.
        sale_months = [(mo_year(lbl), mo_num(lbl), lbl) for lbl in months_labels
                       if sd['months'].get(lbl, [0, None])[0] > 0
                       and 1 <= mo_num(lbl) <= 12 and 0 < mo_year(lbl)
                       and (mo_year(lbl), mo_num(lbl)) <= (CUR_YR, CUR_MO)]
        last_sale = max(sale_months) if sale_months else None
        months_without_sales = ((CUR_YR - last_sale[0]) * 12 + CUR_MO - last_sale[1]) if last_sale else None
        iherb_blocked = months_without_sales is not None and months_without_sales > 9
        iherb_block_reason = (f'iHerb: останній продаж — {last_sale[2]}; понад 9 місяців без продажів'
                              if iherb_blocked else '')
        brand_name = ' '.join(nm.casefold().split())
        excluded_brand = (sku.upper().startswith('CEN-') or any(
            brand_name == brand or brand_name.startswith(brand + ',') or brand_name.startswith(brand + ' —')
            for brand in ('century health care', '21st century', '21st century health care')))
        if excluded_brand:
            brand_reason = 'iHerb: бренд Century Health Care / 21st Century виключено із замовлення'
            iherb_block_reason = '; '.join(filter(None, [iherb_block_reason, brand_reason]))
            iherb_blocked = True

        row_d = dict(
            sku=sku, name=nm, abc=abc, avg_margin=avg_margin,
            avail_pct=avail_pct, avail_K=round(avail_K,3),
            trend=trend, avg_day=round(avg_day,4),
            stock=stock, transit=transit, eff_stock=eff,
            days_left=dl, zero_date=zero_date, status=st2,
            is_sporadic=is_sp, sporadic_reason=reason,
            season_K=round(season_K,3), rec=rec, rec_60=rec60,
            use_60=use_60, use_90=use_90, safety_disc=safety_disc,
            price_disc=round(p_disc,1), buy_price=p_price, sell_price=sell_price,
            mi_day=mi_day, low_avail=avail_pct < LOW_AV,
            last_sale_month=last_sale[2] if last_sale else None,
            months_without_sales=months_without_sales, iherb_blocked=iherb_blocked,
            iherb_block_reason=iherb_block_reason,
        )
        if is_sp: sporadic.append(row_d)
        else:     results.append(row_d)

    # ABC по MI (Pareto 70/90)
    mi_vals = sorted([r['mi_day'] for r in results if r['mi_day']], reverse=True)
    total_mi = sum(mi_vals); cum = 0; ta = tb = None
    for v in mi_vals:
        cum += v
        if ta is None and cum >= total_mi*0.70: ta = v
        if tb is None and cum >= total_mi*0.90: tb = v
    for r in results:
        mi = r['mi_day']
        if mi is None:          r['abc_mi'] = '?'
        elif ta and mi >= ta:   r['abc_mi'] = 'A'
        elif tb and mi >= tb:   r['abc_mi'] = 'B'
        else:                   r['abc_mi'] = 'C'

    # Окрема ABC-класифікація саме за швидкістю попиту (70/20/10).
    assign_demand_abc(results)

    meta = dict(season_K=season_K, global_avg=global_avg, n_months=n,
                cur_day=CUR_DAY, cur_scale=cur_scale,
                total_mi=total_mi, ta=ta, tb=tb, months=months_labels)
    return dict(regular=results, sporadic=sporadic, excl_mg=excl_mg, meta=meta)


def supplier_currency_view(supplier, lines, usd_uah=None):
    """Convert every supplier output to USD; allocation stays in UAH."""
    if not usd_uah or usd_uah <= 0:
        return lines, 'UAH'
    converted = []
    for line in lines:
        item = dict(line)
        for field in ('unit_price', 'landed_unit_price', 'promo_original_price', 'promo_list_price'):
            if item.get(field) is not None:
                item[field] = round(item[field] / usd_uah, 2)
        item['order_value'] = round(item['quantity'] * item['landed_unit_price'], 2) if item.get('landed_unit_price') is not None else 0
        converted.append(item)
    return converted, 'USD'


def gen_excel(data, params):
    results = data['regular']; sporadic = data['sporadic']
    meta    = data['meta']; today = date.today()
    rate = data.get('exchange_rate')
    report_currency = 'USD' if rate and rate > 0 else 'UAH'
    if report_currency == 'USD':
        def money_row(row):
            return {key: (value / rate if key in ('buy_price', 'sell_price', 'mi_day') and value is not None else value)
                    for key, value in row.items()}
        results = [money_row(row) for row in results]
        sporadic = [money_row(row) for row in sporadic]
        meta = {key: (value / rate if key in ('total_mi', 'ta', 'tb') and value is not None else value)
                for key, value in meta.items()}

    th = Side(style="thin", color="BFBFBF")
    def tb(): return Border(left=th,right=th,top=th,bottom=th)
    def fl(c): return PatternFill("solid",start_color=c,fgColor=c)
    def hf(color="FFFFFF",bold=True,sz=10): return Font(name="Arial",bold=bold,color=color,size=sz)
    def cf(bold=False,sz=10,color="000000"): return Font(name="Arial",bold=bold,size=sz,color=color)
    def ca(): return Alignment(horizontal="center",vertical="center",wrap_text=True)
    def la(): return Alignment(horizontal="left",vertical="center")

    C = dict(main="1F4E79",red="C62828",amber="E65100",green="1B5E20",blue="0D47A1",
             gray="546E7A",orange="BF360C",teal="006064",gold="F57F17",
             red_l="FFEBEE",amber_l="FFF3E0",green_l="E8F5E9",blue_l="E3F2FD",
             gray_l="ECEFF1",orange_l="FBE9E7",gold_l="FFFDE7",low_l="FCE4EC",
             row1="EBF3FB",row2="F2F9EC",white="FFFFFF")
    ST = {'Критично':(C['red'],C['red_l']),'Низько':(C['amber'],C['amber_l']),
          'Норма':(C['green'],C['green_l']),'Надлишок':(C['blue'],C['blue_l'])}
    AB    = {'A':C['green'],'B':C['blue'],'?':C['gray']}
    AB_MI = {'A':C['gold'],'B':C['blue'],'C':C['gray'],'?':C['gray']}
    TR    = {'↑ зростає':C['green'],'↑ новий':C['teal'],'↓ спадає':C['red'],
             '→ стабільно':C['gray'],'—':C['gray']}

    wb = Workbook()
    p = (f"Маржа≥{params['mg_min']}% | Lead {params['lead']}д | Safety {params['safety']}д | "
         f"α={params['avail_alpha']} | λ={params['lambda_val']} | K={meta['season_K']:.3f}")

    def ws_init(ws, title, warn, cols, wc="7F3F00", wb_="FFF9C4"):
        lc = get_column_letter(len(cols))
        ws.merge_cells(f"A1:{lc}1"); ws["A1"] = title
        ws["A1"].font=hf(sz=9); ws["A1"].fill=fl(C['main'])
        ws["A1"].alignment=la(); ws.row_dimensions[1].height=20
        ws.merge_cells(f"A2:{lc}2"); ws["A2"] = warn
        ws["A2"].font=Font(name="Arial",size=9,italic=True,color=wc)
        ws["A2"].fill=fl(wb_); ws["A2"].alignment=la(); ws.row_dimensions[2].height=18
        for col,(h,w) in enumerate(cols,1):
            c=ws.cell(row=3,column=col,value=h)
            c.font=hf(sz=9); c.fill=fl(C['main']); c.alignment=ca(); c.border=tb()
            ws.column_dimensions[get_column_letter(col)].width=w
        ws.row_dimensions[3].height=40

    # Sheet 1 — загальна потреба до розподілу
    ws1 = wb.active; ws1.title = "Загальна потреба"
    COLS1 = [("SKU",13),("Назва",42),("ABC\nмарж%",7),("ABC\nMI",7),
             ("Маржа %",10),(f"MI/день, {report_currency}",18),("Залишок+\nтранзит",10),
             ("Дата нуля",11),("Дні\nдо нуля",9),("Тренд",11),
             (f"Замовити\n{params['lead']}+{params['safety']}д",15),("Замовити\n(знижка)",15),(f"Сума замовл.\n({report_currency})",18)]
    ws_init(ws1, f"ЗАГАЛЬНА ПОТРЕБА | {today.strftime('%d.%m.%Y')} | {p}",
            f"⚑ = наявність <{params['low_avail']}%. "
            f"Золото ABC_MI=A (топ 70% маржинального доходу/день).", COLS1)

    order = sorted([r for r in results if r['rec']>0 or r['rec_60']>0],
                   key=lambda x: x['days_left'])
    for ri, r in enumerate(order):
        row = ri+4; dl = r['days_left']; low = r.get('low_avail', False)
        _, bg = ST.get(r['status'], (C['gray'],C['gray_l']))
        if low: bg = C['low_l']
        elif r['status']=='Норма': bg = C['row1'] if ri%2==0 else C['row2']
        tr = r.get('trend','—'); mi = r.get('mi_day'); abc_mi = r.get('abc_mi','?')
        sd_ = r.get('safety_disc',0)
        buy_p = r.get('buy_price') or 0
        qty_for_sum = r['rec_60'] if r['rec_60']>0 else r['rec']
        order_sum = round(qty_for_sum * buy_p, 2) if qty_for_sum > 0 and buy_p > 0 else None
        vals = [r['sku'],r['name'],r['abc'],abc_mi,r['avg_margin'],mi,r['eff_stock'],
                r.get('zero_date'),dl if dl<999 else None,tr,r['rec'],
                r['rec_60'] if r['rec_60']>0 else None,
                order_sum]
        for col, val in enumerate(vals, 1):
            c = ws1.cell(row=row,column=col,value=val); c.fill=fl(bg); c.border=tb()
            if col==1:
                c.value=("⚑ " if low else "")+str(r['sku'])
                c.font=Font(name="Arial",bold=True,size=10,color="880E4F" if low else "000000"); c.alignment=la()
            elif col==2: c.font=cf(sz=9); c.alignment=la()
            elif col==3: c.font=Font(name="Arial",bold=True,size=11,color=AB.get(r['abc'],C['gray'])); c.alignment=ca()
            elif col==4: c.font=Font(name="Arial",bold=True,size=11,color=AB_MI.get(abc_mi,C['gray'])); c.alignment=ca()
            elif col==5:
                if val: c.number_format='0.0"%"'
                c.font=Font(name="Arial",bold=True,size=10,color=C['green'] if (val or 0)>=params['mg_a'] else C['blue']); c.alignment=ca()
            elif col==6:
                if val: c.number_format='#,##0.00'
                ta_=meta.get('ta') or 0; tb__=meta.get('tb') or 0
                c.font=Font(name="Arial",bold=True,size=10,
                            color=C['gold'] if (val or 0)>=ta_ else C['blue'] if (val or 0)>=tb__ else C['gray']); c.alignment=ca()
            elif col==7: c.font=cf(bold=True,sz=10); c.alignment=ca()
            elif col==8:
                if val:
                    c.font=Font(name="Arial",bold=True,size=10,color=C['red'] if dl<5 else C['amber'] if dl<15 else "000000")
                else: c.value="∞"; c.font=cf(sz=10,color="AAAAAA")
                c.alignment=ca()
            elif col==9:
                c.font=Font(name="Arial",bold=True,size=11,
                            color=C['red'] if dl<5 else C['amber'] if dl<15 else C['green']); c.alignment=ca()
            elif col==10: c.font=Font(name="Arial",bold=True,size=10,color=TR.get(tr,C['gray'])); c.alignment=ca()
            elif col==11:
                if val and val>0: c.font=Font(name="Arial",bold=True,size=12,color=C['main'])
                else: c.value="—"; c.font=cf(sz=10,color="BBBBBB")
                c.alignment=ca()
            elif col==12:
                if val and val>0:
                    c.font=Font(name="Arial",bold=True,size=12,color=C['amber'])
                    c.fill=fl(C['amber_l'])
                else:
                    c.value="—"; c.font=cf(sz=10,color="BBBBBB")
                c.alignment=ca()
            elif col==13:
                if val and val>0:
                    c.number_format='#,##0.00'
                    c.font=Font(name="Arial",bold=True,size=10,color=C['main'])
                else:
                    c.value="—"; c.font=cf(sz=10,color="BBBBBB")
                c.alignment=ca()
                c.alignment=ca()
    ws1.freeze_panes="A4"; ws1.auto_filter.ref=f"A3:{get_column_letter(len(COLS1))}{len(order)+3}"
    # Підсумковий рядок суми
    sr = len(order)+4
    ws1.cell(row=sr,column=1,value="ВСЬОГО:").font=Font(name="Arial",bold=True,size=10,color=C['main'])
    ws1.cell(row=sr,column=11,value=sum(r['rec'] for r in order)).font=Font(name="Arial",bold=True,size=12,color=C['main'])
    td=sum(r['rec_60'] for r in order if r['rec_60']>0)
    ws1.cell(row=sr,column=12,value=td if td else None).font=Font(name="Arial",bold=True,size=12,color=C['amber'])
    ts_v=sum(round((r['rec_60'] if r['rec_60']>0 else r['rec'])*(r.get('buy_price') or 0), 2) for r in order)
    cs_v=ws1.cell(row=sr,column=13,value=round(ts_v,2) if ts_v>0 else None)
    cs_v.font=Font(name="Arial",bold=True,size=12,color=C['main']); cs_v.number_format='#,##0.00' 

    # Sheet 2 — Аналіз SKU
    ws2 = wb.create_sheet("Аналіз SKU")
    COLS2 = [("SKU",13),("Назва",42),("ABC\nмарж%",7),("ABC\nMI",7),
             ("Маржа %",10),(f"MI/день, {report_currency}",18),("Наявн %",8),("Тренд",10),
             ("avg/день",10),("Залишок",8),("Транзит",8),
             ("Дата нуля",11),("Дні\nдо нуля",9),(f"Замовити\n{params['lead']}+{params['safety']}д",15),("Замовити\n(знижка)",15)]
    ws_init(ws2, f"Аналіз SKU — {len(results)} регулярних | {today.strftime('%d.%m.%Y')} | {p}",
            f"ABC_MI: A=золото (топ 70% MI), B=синій, C=сірий. ⚑ = наявність <{params['low_avail']}%.", COLS2)
    for ri, r in enumerate(sorted(results, key=lambda x: x['days_left'])):
        row=ri+4; dl=r['days_left']; low=r.get('low_avail',False)
        _,bg=ST.get(r['status'],(C['gray'],C['gray_l']))
        if low: bg=C['low_l']
        elif r['status']=='Норма': bg=C['row1'] if ri%2==0 else C['row2']
        tr=r.get('trend','—'); mi=r.get('mi_day'); abc_mi=r.get('abc_mi','?'); sd_=r.get('safety_disc',0)
        rec60_str=f"{r['rec_60']} шт ({sd_}д)" if r['rec_60']>0 else "—"
        vals=[r['sku'],r['name'],r['abc'],abc_mi,r['avg_margin'],mi,r['avail_pct'],
              tr,r['avg_day'],r['stock'],r['transit'],r.get('zero_date'),
              dl if dl<999 else None,r['rec'],rec60_str]
        for col,val in enumerate(vals,1):
            c=ws2.cell(row=row,column=col,value=val); c.fill=fl(bg); c.border=tb()
            if col==1:
                c.value=("⚑ " if low else "")+str(r['sku'])
                c.font=Font(name="Arial",bold=True,size=10,color="880E4F" if low else "000000"); c.alignment=la()
            elif col==2: c.font=cf(sz=9); c.alignment=la()
            elif col==3: c.font=Font(name="Arial",bold=True,size=11,color=AB.get(r['abc'],C['gray'])); c.alignment=ca()
            elif col==4: c.font=Font(name="Arial",bold=True,size=11,color=AB_MI.get(abc_mi,C['gray'])); c.alignment=ca()
            elif col==5:
                if val: c.number_format='0.0"%"'
                c.font=Font(name="Arial",bold=True,size=10,color=C['green'] if (val or 0)>=params['mg_a'] else C['blue']); c.alignment=ca()
            elif col==6:
                if val: c.number_format='#,##0.00'
                c.font=cf(sz=10,color=C['gold'] if (val or 0)>=(meta.get('ta') or 0) else C['blue']); c.alignment=ca()
            elif col==7:
                if val: c.number_format='0"%"'
                bc=C['red'] if (val or 0)<params['low_avail'] else C['amber'] if (val or 0)<50 else C['green']
                c.font=Font(name="Arial",bold=low,size=10,color=bc); c.alignment=ca()
            elif col==8: c.font=Font(name="Arial",bold=True,size=10,color=TR.get(tr,C['gray'])); c.alignment=ca()
            elif col==9: c.number_format='0.0000'; c.font=Font(name="Arial",bold=True,size=10,color=C['blue']); c.alignment=ca()
            elif col in(10,11): c.font=cf(sz=10); c.alignment=ca()
            elif col==12:
                if val:
                    fc2,_=ST.get(r['status'],(C['gray'],C['gray_l']))
                    c.font=Font(name="Arial",bold=True,size=10,color=fc2)
                else: c.value="∞"; c.font=cf(sz=10,color="AAAAAA")
                c.alignment=ca()
            elif col==13:
                fc2,_=ST.get(r['status'],(C['gray'],C['gray_l']))
                c.font=Font(name="Arial",bold=True,size=11,color=fc2); c.alignment=ca()
            elif col==14:
                if val and val>0: c.font=Font(name="Arial",bold=True,size=11,color=C['main'])
                else: c.value="—"; c.font=cf(sz=10,color="BBBBBB")
                c.alignment=ca()
            else: c.font=cf(sz=10); c.alignment=ca()
    ws2.freeze_panes="A4"; ws2.auto_filter.ref=f"A3:{get_column_letter(len(COLS2))}{len(results)+3}"

    # Sheet 3 — Ручне рішення
    ws3 = wb.create_sheet("Ручне рішення")
    low_rows = sorted([r for r in results if r.get('low_avail')], key=lambda x: x['avail_pct'])
    COLS3 = [("SKU",13),("Назва",42),("ABC",7),("Маржа %",10),
             ("Наявн %",9),("Тренд",11),("Залишок",8),("Дата нуля",11)]
    ws_init(ws3, f"Ручне рішення — наявність <{params['low_avail']}% | {len(low_rows)} SKU",
            "Прогноз ненадійний. Вирішіть вручну.", COLS3, "880E4F", "FCE4EC")
    for ri,r in enumerate(low_rows):
        row=ri+4; bg="FCE4EC" if ri%2==0 else C['white']; dl=r['days_left']; tr=r.get('trend','—')
        for col,val in enumerate([r['sku'],r['name'],r['abc'],r['avg_margin'],
                                   r['avail_pct'],tr,r['stock'],r.get('zero_date')],1):
            c=ws3.cell(row=row,column=col,value=val); c.fill=fl(bg); c.border=tb()
            if col==1: c.font=cf(bold=True,sz=10); c.alignment=la()
            elif col==2: c.font=cf(sz=9); c.alignment=la()
            elif col==3: c.font=Font(name="Arial",bold=True,size=11,color=AB.get(r['abc'],C['gray'])); c.alignment=ca()
            elif col==4:
                if val: c.number_format='0.0"%"'
                c.font=Font(name="Arial",bold=True,size=10,color=C['blue']); c.alignment=ca()
            elif col==5:
                if val: c.number_format='0"%"'
                c.font=Font(name="Arial",bold=True,size=10,color=C['red']); c.alignment=ca()
            elif col==6: c.font=Font(name="Arial",bold=True,size=10,color=TR.get(tr,C['gray'])); c.alignment=ca()
            elif col==7: c.font=cf(sz=10); c.alignment=ca()
            elif col==8:
                if val:
                    c.font=Font(name="Arial",size=10,color=C['red'] if dl<5 else C['amber'] if dl<15 else "000000")
                else: c.value="∞"; c.font=cf(sz=10,color="AAAAAA")
                c.alignment=ca()

    # Sheet 4 — Разовий попит
    ws4 = wb.create_sheet("Разовий попит")
    COLS4 = [("SKU",13),("Назва",42),("Маржа %",10),("Чист. міс.",12),("Продано",12),("Причина",28)]
    ws_init(ws4, f"Разовий попит — {len(sporadic)} SKU",
            f"< {params['min_months']} міс. АБО < {params['min_qty']} шт — виключені з замовлень.",
            COLS4, "BF360C", "FBE9E7")
    for ri,r in enumerate(sorted(sporadic,key=lambda x:-(x.get('avg_margin') or 0))[:300]):
        row=ri+4; bg=C['orange_l'] if ri%2==0 else C['white']
        cmo=sum(1 for lbl in (data['meta']['months'] if 'meta' in data else []))
        ts=r.get('total_clean_sold', 0)
        for col,val in enumerate([r['sku'],r['name'],r.get('avg_margin'),
                                   r.get('clean_months',0),ts,r.get('sporadic_reason','')],1):
            c=ws4.cell(row=row,column=col,value=val); c.fill=fl(bg); c.border=tb()
            if col==1: c.font=cf(bold=True,sz=10); c.alignment=la()
            elif col==2: c.font=cf(sz=9); c.alignment=la()
            elif col==3:
                if val: c.number_format='0.0"%"'
                c.font=cf(sz=10,color=C['blue']); c.alignment=ca()
            elif col==6: c.font=Font(name="Arial",size=10,italic=True,color=C['orange']); c.alignment=la()
            else: c.font=cf(sz=10); c.alignment=ca()

    # Окремі замовлення постачальникам
    supplier_orders = data.get('supplier_orders', {})
    analysis_by_sku = {row['sku']: row for row in results + sporadic}
    supplier_configs = data.get('supplier_configs', [])
    supplier_cols = [
        ("Артикул",15),("Код у постачальника",20),("Назва",42),("Кількість",11),("Ціна прайсу",13),
        ("Ціна з кориг.",14),("Сума",14),("Знижка %",10),("Маржа закупівлі %",20),
        ("Lead time",10),("Дні до 0",10),("Причина вибору",44),
    ]
    used_sheet_names = set(wb.sheetnames)
    for supplier_index, supplier_config in enumerate(supplier_configs, 1):
        supplier = supplier_config['name']
        lines, currency = supplier_currency_view(supplier, supplier_orders.get(supplier, []), data.get('exchange_rate'))
        display_columns = [(f'{label}, {currency}', max(width,18)) if index in (4,5,6) else (label,width)
                           for index,(label,width) in enumerate(supplier_cols)]
        raw_name = re.sub(r'[\\/*?:\[\]]', '_', f"Замовл {supplier_index} {supplier}")[:31]
        sheet_name = raw_name or f"Замовлення {supplier_index}"
        suffix = 2
        while sheet_name in used_sheet_names:
            sheet_name = f"{raw_name[:28]} {suffix}"[:31]
            suffix += 1
        used_sheet_names.add(sheet_name)
        ws_supplier = wb.create_sheet(sheet_name)
        show_promos = supplier.lower() == 'iherb' or any(line.get('promo_active') for line in lines)
        extra_columns = [('Акція',32),('Промокод',18),('Потрібен код',15),('Акція до',23),
                         ('Умови акції',58),(f'Ціна без коду/акції, {currency}',25)] if show_promos else []
        iherb_layout = supplier.lower() == 'iherb'
        if iherb_layout:
            display_columns = [('Артикул',15),('Код у постачальника',20),('Назва',48),('Кількість',11),
                               (f'Ціна iHerb до знижки, {currency}',25),(f'Ціна iHerb зі знижкою, {currency}',25),
                               (f'Сума, {currency}',18),('Знижка %',10),('Маржа закупівлі %',20),('Lead time',10),('Дні до 0',10),
                               ('Залишок основного складу, шт.',25),('Акція',32),('Промокод',18),('Акція до',23),('Умови акції',58)]
            extra_columns = []
        export_columns = [column for index, column in enumerate(display_columns + extra_columns) if index not in (8,9)]
        ws_init(
            ws_supplier,
            f"ЗАМОВЛЕННЯ — {supplier} | {today.strftime('%d.%m.%Y')}",
            f"SKU: {len(lines)} | Кількість: {sum(line['quantity'] for line in lines)} | "
            f"Відома сума: {sum(line['order_value'] for line in lines):,.2f} {currency} | "
            f"Без ціни: {sum(not line.get('price_known', True) for line in lines)} SKU",
            export_columns,
        )
        for row_index, line in enumerate(lines, 4):
            price_known = line.get('price_known', True)
            values = [
                line['sku'], line.get('supplier_sku', line['sku']), line['name'], line['quantity'], line['unit_price'],
                line['landed_unit_price'], line['order_value'] if price_known else None, line['discount_pct'],
                line['margin_pct'], line['lead_time_days'], line['days_left'],
                line.get('selection_reason', ''),
            ]
            if show_promos:
                values.extend([line.get('promo_name', ''), line.get('promo_code', ''),
                               'ТАК' if line.get('promo_requires_code') else '', line.get('promo_end', ''),
                               line.get('promo_conditions', ''), line.get('promo_original_price')])
                if line.get('promo_conditions'):
                    ws_supplier.row_dimensions[row_index].height = 45
            if iherb_layout:
                values = [line['sku'], line.get('supplier_sku', line['sku']), line['name'], line['quantity'],
                          line.get('promo_list_price'), line['unit_price'], line['order_value'] if price_known else None,
                          line['discount_pct'], line['margin_pct'], line['lead_time_days'], line['days_left'],
                          analysis_by_sku.get(line['sku'], {}).get('stock'), line.get('promo_name', ''),
                          line.get('promo_code', ''), line.get('promo_end', ''), line.get('promo_conditions', '')]
            values = [value for index, value in enumerate(values) if index not in (8,9)]
            for column_index, value in enumerate(values, 1):
                cell = ws_supplier.cell(row=row_index, column=column_index, value=value)
                cell.fill = fl(C['row1'] if row_index % 2 == 0 else C['white'])
                cell.border = tb(); cell.font = cf(bold=column_index in (1,4,7), sz=10)
                label = export_columns[column_index-1][0]
                cell.alignment = la() if label in ('Артикул','Код у постачальника','Назва','Причина вибору','Акція','Умови акції') else ca()
                if label in ('Акція','Умови акції'):
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                if line.get('promo_requires_code') and label in ('Промокод','Потрібен код'):
                    cell.font = cf(bold=True, color=C['red'])
                if label.startswith(('Ціна','Сума')): cell.number_format = '#,##0.00'
                if label == 'Знижка %' and value is not None: cell.number_format = '0.0"%"'
        total_row = len(lines) + 4
        ws_supplier.cell(total_row, 1, "ВСЬОГО").font = hf(C['main'], sz=10)
        ws_supplier.cell(total_row, 4, sum(line['quantity'] for line in lines)).font = hf(C['main'], sz=10)
        total_cell = ws_supplier.cell(total_row, 7, round(sum(line['order_value'] for line in lines), 2))
        total_cell.font = hf(C['main'], sz=10); total_cell.number_format = '#,##0.00'
        ws_supplier.freeze_panes = "A4"
        ws_supplier.auto_filter.ref = f"A3:{get_column_letter(len(export_columns))}{max(3, len(lines)+3)}"

    overview = data.get('iherb_promotion_overview', [])
    if overview:
        ws_promos = wb.create_sheet('Умови акцій iHerb')
        ws_init(ws_promos, 'АКЦІЇ ТА ПРОМОКОДИ iHerb',
                'Кошикові коди й непідтверджені умови не включено автоматично в ціну. Знижки не підсумовуються.',
                [('Акція',36),('Промокод',20),('Діє до',24),('Статус',25),('Умови',85),('Посилання',65)])
        for index, promo in enumerate(overview, 4):
            values = [promo['name'], promo['code'], promo['end'].strftime('%Y-%m-%d %H:%M:%S') if promo['end'] else '',
                      'Діє' if promo['active'] else 'Завершена / дата невідома', promo['conditions'], promo['url']]
            for column, value in enumerate(values, 1):
                cell = ws_promos.cell(index, column, value)
                cell.font = cf()
                cell.alignment = Alignment(vertical='center', wrap_text=True)
            ws_promos.row_dimensions[index].height = 60
        ws_promos.freeze_panes = 'A4'
        ws_promos.auto_filter.ref = f'A3:F{len(overview)+3}'

    # SKU, які не вдалося замовити в жодного постачальника
    unallocated = data.get('unallocated', [])
    ws_unallocated = wb.create_sheet("Нерозподілені SKU")
    unallocated_cols = [
        ("SKU",13),("Назва",42),("Потрібно",11),("Не розподілено",15),
        ("Дні до 0",10),("Причина",48),
    ]
    ws_init(
        ws_unallocated,
        f"Нерозподілені SKU — {len(unallocated)}",
        "Перевірте наявність, ціну, MOQ, ліміти, lead time та мінімальну маржу.",
        unallocated_cols,
        "880E4F", "FCE4EC",
    )
    for row_index, line in enumerate(unallocated, 4):
        values = [line['sku'], line['name'], line['requested_qty'], line['unallocated_qty'],
                  line['days_left'], line['reason']]
        for column_index, value in enumerate(values, 1):
            cell = ws_unallocated.cell(row=row_index, column=column_index, value=value)
            cell.fill = fl(C['low_l'] if row_index % 2 == 0 else C['white'])
            cell.border = tb(); cell.font = cf(bold=column_index in (1,4), sz=10)
            cell.alignment = la() if column_index in (1,2,6) else ca()
    ws_unallocated.freeze_panes = "A4"
    ws_unallocated.auto_filter.ref = f"A3:F{max(3, len(unallocated)+3)}"

    # Аудит кодів другого постачальника, які не вдалося зіставити
    mapping_audits = data.get('barcode_mapping_audits', {})
    audit_rows = []
    for supplier, audit in mapping_audits.items():
        for code in audit.get('unknown_codes', []):
            audit_rows.append([supplier, "Не знайдено відповідність", code, ""])
        for duplicate in audit.get('duplicate_articles', []):
            audit_rows.append([
                supplier, "Кілька кодів одного артикулу",
                ", ".join(duplicate.get('supplier_codes', [])), duplicate.get('article', ""),
            ])
    ws_codes = wb.create_sheet("Контроль штрихкодів")
    code_cols = [("Постачальник",22),("Статус",31),("Код у прайсі",25),("Артикул",18)]
    ws_init(
        ws_codes,
        f"КОНТРОЛЬ ШТРИХКОДІВ — {len(audit_rows)} записів для перевірки",
        "Невідомі коди не включаються до замовлення, доки для них не додано відповідність.",
        code_cols,
        "880E4F", "FCE4EC",
    )
    for row_index, values in enumerate(audit_rows, 4):
        for column_index, value in enumerate(values, 1):
            cell = ws_codes.cell(row=row_index, column=column_index, value=value)
            cell.fill = fl(C['low_l'] if row_index % 2 == 0 else C['white'])
            cell.border = tb(); cell.font = cf(bold=column_index in (2,3), sz=10)
            cell.alignment = la()
    ws_codes.freeze_panes = "A4"
    ws_codes.auto_filter.ref = f"A3:D{max(3, len(audit_rows)+3)}"

    blocked_rows = [r for r in results + sporadic if r.get('iherb_blocked')]
    if blocked_rows:
        ws_blocked = wb.create_sheet('Виключення iHerb')
        ws_init(ws_blocked, 'НЕ ЗАМОВЛЯТИ ЧЕРЕЗ iHerb',
                'Понад 9 місяців без продажів або бренд Century Health Care / 21st Century. ДСН та Atletikvit не блокуються.',
                [('Артикул',16),('Назва',45),('Останній продаж',24),('Місяців без продажів',23),('Причина',85)])
        for index, row in enumerate(blocked_rows, 4):
            for column, value in enumerate([row['sku'], row['name'], row['last_sale_month'],
                                             row['months_without_sales'], row['iherb_block_reason']], 1):
                ws_blocked.cell(index, column, value)
        ws_blocked.freeze_panes = 'A4'
        ws_blocked.auto_filter.ref = f'A3:E{len(blocked_rows)+3}'

    if data.get('source_info'):
        ws_sources = wb.create_sheet('Джерела та курс')
        ws_sources.append(['Джерело / параметр', 'Значення'])
        for label, value in data['source_info']:
            ws_sources.append([label, value])
        ws_sources.column_dimensions['A'].width = 30
        ws_sources.column_dimensions['B'].width = 95
        ws_sources.freeze_panes = 'A2'
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf
