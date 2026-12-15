import io, re, pdfplumber, pandas as pd, streamlit as st
from openpyxl.styles import Font, Alignment, PatternFill

st.set_page_config(page_title="Сводка счетов PDF -> Excel", page_icon="📊", layout="wide")
st.title("📊 Автоматическая сводка счетов из PDF в Excel")
st.write("Загрузите один или несколько PDF-счетов — сервис сам извлечёт товары, рассчитает фактические единицы, доставку, каталог поставщиков и месячные затраты.")

COLS = ["№ п/п", "Наименование товара", "Количество", "Единицы (шт.)", "Цена за единицу, руб.", "Стоимость позиции, руб.", "ед. изм. по факту", "Количество единиц измерений", "Цена за штуку, руб.", "Номер счета", "Сокращенное наименование поставщика", "Дата счета"]
MONTHS = {'январ': '01', 'феврал': '02', 'март': '03', 'апрел': '04', 'ма': '05', 'июн': '06', 'июл': '07', 'август': '08', 'сентябр': '09', 'октябр': '10', 'ноябр': '11', 'декабр': '12'}
ALIASES = {'всеинструменты': 'Все инструменты', 'все инструменты': 'Все инструменты', 'петрович': 'Петрович'}

def fix_homoglyphs(s):
    return s.translate(str.maketrans("ABCEHKMOPTXYabcehkmoptxy", "АВСЕНКМОРТХУавсенкмортху"))

def norm_date(raw):
    if not raw: return "Не найдена"
    c = re.sub(r'\s*(?:г\.?|года)\s*$', '', raw.strip(), flags=re.I)
    m1 = re.match(r'^(\d{1,2})[\./-](\d{1,2})[\./-](\d{2,4})$', c)
    if m1:
        d, m, y = m1.group(1).zfill(2), m1.group(2).zfill(2), m1.group(3)
        return f"{d}.{m}.{'20'+y if len(y)==2 else y}"
    m2 = re.match(r'^(\d{1,2})\s+([а-яА-ЯёЁ]+)\s+(\d{2,4})$', c)
    if m2:
        d, mw, y = m2.group(1).zfill(2), m2.group(2).lower(), ('20'+m2.group(3) if len(m2.group(3))==2 else m2.group(3))
        for k, v in MONTHS.items():
            if mw.startswith(k): return f"{d}.{v}.{y}"
    return c

def is_bank(s):
    t = fix_homoglyphs(str(s)).lower()
    return bool(re.search(r"(?:банк|бик\s*\d{9}|к/с|корр\.?\s*сч|30101810)", t, re.I))

def get_short_sup(raw_sup):
    if not raw_sup or raw_sup == "Не найден": return "Не найден"
    s = fix_homoglyphs(re.sub(r'^\d+\.\s*', '', str(raw_sup)).strip())
    for key, val in ALIASES.items():
        if key in s.lower(): return val
    s = re.split(r',?\s*(?:ИНН|КПП|ОГРН|ОГРНИП|Р/с|р/с|адрес|тел\.?|\d{6}\b|г\.\s*[А-ЯЁ]|Город\s+[А-ЯЁ]|ул\.|улица\b|пр-кт|пер\.|ш\.|дом\b|д\.\s*\d)', s, flags=re.I)[0].strip(' ,;:')
    ip = re.search(r'(?:Индивидуальный\s+предприниматель|ИП)\s+([А-ЯЁ][а-яё]+)', s, re.I)
    if ip: return f"ИП {ip.group(1)}"
    parts = [p.strip(' ,;:') for p in re.split(r'[«»"„“]', s) if p.strip(' ,;:')]
    if len(parts) >= 2:
        b = re.sub(r'^(?:Строительный\s+)?Торговый\s+[Дд]ом\s+', '', parts[-1], flags=re.I).strip()
        if b: return b
    sc = re.sub(r'\b(?:Общество\s+с\s+ограниченной\s+ответственностью|Акционерное\s+общество|Публичное\s+акционерное\s+общество|ООО|АО|ПАО|ЗАО|НАО)\b', '', s, flags=re.I)
    return re.sub(r'\s+', ' ', sc).strip(' ,;:"«»') or s

def get_meta(text, tables):
    m = re.search(r'Счет(?:\s+на\s+оплату)?\s*№\s*([A-Za-zА-Яа-я0-9\-/]+)\s+от\s+(\d{1,2}[\./-]\d{1,2}[\./-]\d{2,4}|\d{1,2}\s+[а-яА-ЯёЁ]+\s+\d{2,4}(?:\s*г\.?)?)', text, re.I)
    num, dt = (m.group(1).strip(), norm_date(m.group(2))) if m else ("Не найден", "Не найдена")
    raw_sup = None
    for tbl in tables:
        for row in tbl:
            for idx, cell in enumerate(row):
                if cell and re.match(r'^\s*Поставщик\s*:?\s*$', str(cell), re.I):
                    for right_cell in row[idx+1:]:
                        if right_cell and str(right_cell).strip() and not is_bank(right_cell):
                            raw_sup = str(right_cell).replace('\n', ' ').strip()
                            break
                if raw_sup: break
            if raw_sup: break
        if raw_sup: break
    if not raw_sup:
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        for i, ln in enumerate(lines):
            if re.match(r'^Поставщик\s*:', ln, re.I):
                after = re.sub(r'^Поставщик\s*:\s*', '', ln, flags=re.I).strip()
                if after and 'использует id' not in after.lower() and not is_bank(after): raw_sup = after
                elif i > 0 and re.search(r'(?:ООО|АО|ПАО|ЗАО|ИП|Общество)', fix_homoglyphs(lines[i-1]), re.I) and not is_bank(lines[i-1]): raw_sup = lines[i-1]
                elif i + 1 < len(lines) and not is_bank(lines[i+1]): raw_sup = lines[i+1]
                break
    if not raw_sup or is_bank(raw_sup) or (re.search(r'(?:улица|ул\.|дом\b|корпус|использует id)', raw_sup, re.I) and not re.search(r'(?:ООО|АО|ПАО|ЗАО|ИП|Общество)', fix_homoglyphs(raw_sup), re.I)):
        zone = re.split(r'Покупатель\s*:', text, flags=re.I)[0]
        for m_org in re.finditer(r'((?:Общество\s+с\s+ограниченной\s+ответственностью|ООО|АО|ПАО|ЗАО|ИП)\s*[«"][^»"\n]+[»"])', fix_homoglyphs(zone)):
            if not is_bank(m_org.group(1)):
                raw_sup = m_org.group(1)
                break
    return num, dt, (get_short_sup(raw_sup) if raw_sup else "Не найден")

def to_num(val):
    if val is None: return None
    s = "".join(ch if ch.isdigit() else ("." if not ch.isspace() and not ch.isalpha() else "") for ch in str(val).replace("руб.", ""))
    if not s: return None
    if s.count(".") > 1:
        parts = s.split(".")
        s = "".join(parts[:-1]) + "." + parts[-1]
    try: return float(s)
    except ValueError: return None

def fmt_rub(val_str):
    if not val_str or val_str == "Не указана": return "Не указана"
    s = str(val_str).strip()
    return s if re.search(r'(?:руб|₽|р\.)', s, re.I) else f"{s} руб."

def find_cols(row):
    ni = qi = ui = pi = su_i = sq_i = sum_i = None
    for i, c in enumerate(row):
        if not c: continue
        s = str(c).lower().replace('\n', ' ')
        if any(w in s for w in ['наименование', 'товар', 'работ', 'услуг']) and ni is None: ni = i
        elif 'спецификац' in s and any(w in s for w in ['ед', 'изм']) and su_i is None: su_i = i
        elif 'спецификац' in s and any(w in s for w in ['кол', 'количество']) and sq_i is None: sq_i = i
        elif any(w in s for w in ['кол-во', 'количество']) and qi is None: qi = i
        elif any(w in s for w in ['ед.', 'единиц', 'изм']) and ui is None: ui = i
        elif 'цена' in s and 'сумм' not in s and pi is None: pi = i
        elif any(w in s for w in ['сумма', 'стоимость']) and 'ндс' not in s: sum_i = i
    return ni, qi, ui, pi, su_i, sq_i, sum_i

def parse_spec(name, qty_str, unit_str, pdf_spec_u="", pdf_spec_q=""):
    if pdf_spec_u and pdf_spec_q: return pdf_spec_u, pdf_spec_q
    q_num = to_num(qty_str) or 1.0
    low_n = fix_homoglyphs(str(name)).lower()
    if 'гипсокартон' in low_n:
        dim = re.search(r'(\d+(?:[.,]\d+)?)\s*[xх*×]\s*(\d+(?:[.,]\d+)?)', low_n)
        if dim:
            d1, d2 = float(dim.group(1).replace(',', '.')), float(dim.group(2).replace(',', '.'))
            if d1 > 100: d1 /= 1000.0
            if d2 > 100: d2 /= 1000.0
            area = d1 * d2
        else: area = 3.0
        total_q = round(q_num * area, 3)
        total_str = str(int(total_q)) if total_q.is_integer() else str(total_q).replace('.', ',')
        return 'м2', total_str
    for pattern in [
        r'(?<![\d\-–—])(\d+(?:[.,]\d+)?)\s*(кг|г|гр|т|л|мл|м2|м3|кв\.?\s*м|куб\.?\s*м)\b\.?',
        r'(?<![\d\-–—])(\d+(?:[.,]\d+)?)\s*(м|пог\.?\s*м|шт|пар|компл|уп)\b\.?'
    ]:
        matches = list(re.finditer(pattern, str(name), re.I))
        if matches:
            m = matches[-1]
            factor = float(m.group(1).replace(',', '.'))
            raw_u = m.group(2).lower().strip('.')
            spec_u = 'г' if raw_u == 'гр' else raw_u
            total_q = round(q_num * factor, 3)
            total_str = str(int(total_q)) if total_q.is_integer() else str(total_q).replace('.', ',')
            return (pdf_spec_u or spec_u), (pdf_spec_q or total_str)
    clean_q = str(int(q_num)) if q_num.is_integer() else str(qty_str).strip()
    return (pdf_spec_u or unit_str), (pdf_spec_q or clean_q)

def parse_pdf_bytes(file_bytes, smap, done_keys):
    txt, all_tbls, items = "", [], []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for pg in pdf.pages:
            txt += (pg.extract_text() or "") + "\n"
            all_tbls.extend(pg.extract_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines"}) or pg.extract_tables() or [])
        num, dt, sup = get_meta(txt, all_tbls)
        if sup != "Не найден":
            if sup not in smap: smap[sup] = max(smap.values(), default=0) + 1
            slbl = f"{smap[sup]}. {sup}"
        else: slbl = "Не найден"
        inv_key = (str(num).strip(), str(dt).strip(), str(slbl).strip())
        if num != "Не найден" and inv_key in done_keys: return []
        ni = qi = ui = pi = su_i = sq_i = sum_i = None
        for tbl in all_tbls:
            for r in tbl:
                if not r or all(c is None or str(c).strip()=='' for c in r): continue
                a1, a2, a3, a4, a5, a6, a7 = find_cols(r)
                if a1 is not None and a2 is not None: ni, qi, ui, pi, su_i, sq_i, sum_i = a1, a2, a3, a4, a5, a6, a7; continue
                active = [c for c in [ni, qi, ui, pi, su_i, sq_i, sum_i] if c is not None]
                if ni is not None and len(r) > max(active):
                    rn = r[ni]
                    if not rn: continue
                    nc = str(rn).replace('\n', ' ').strip()
                    rq = r[qi] if qi is not None else "1"
                    qc = str(rq).replace('\n', ' ').strip() if (rq and str(rq).strip()) else ("1" if "доставк" in nc.lower() else "")
                    ru = r[ui] if (ui is not None and r[ui] and str(r[ui]).strip()) else ("усл." if "доставк" in nc.lower() else "шт.")
                    uc = str(ru).replace('\n', ' ').strip()
                    rp = str(r[pi]).replace('\n', ' ').strip() if (pi is not None and r[pi] and str(r[pi]).strip()) else "Не указана"
                    rsum = str(r[sum_i]).replace('\n', ' ').strip() if (sum_i is not None and r[sum_i] and str(r[sum_i]).strip()) else ""
                    p_su = str(r[su_i]).replace('\n', ' ').strip() if (su_i is not None and r[su_i]) else ""
                    p_sq = str(r[sq_i]).replace('\n', ' ').strip() if (sq_i is not None and r[sq_i]) else ""
                    if any(k in nc.lower() for k in ['итого', 'всего к оплате', 'в том числе ндс', 'наименование', 'без налога (ндс)', 'сумма ндс']): continue
                    if not qc or (not re.search(r'\d', qc) and "доставк" not in nc.lower()): continue
                    spec_u, spec_q = parse_spec(nc, qc, uc, p_su, p_sq)
                    tot_cost = to_num(rsum)
                    if tot_cost is None and to_num(rp) is not None and to_num(qc) is not None:
                        tot_cost = to_num(rp) * to_num(qc)
                    tot_qty = to_num(spec_q)
                    unit_cost = fmt_rub(f"{tot_cost / tot_qty:.2f}".replace('.', ',')) if (tot_cost is not None and tot_qty and tot_qty > 0) else "Не указана"
                    pos_cost = fmt_rub(rsum) if rsum else (fmt_rub(f"{tot_cost:.2f}".replace('.', ',')) if tot_cost is not None else "Не указана")
                    items.append({"Наименование товара": nc, "Количество": qc, "Единицы (шт.)": uc, "Цена за единицу, руб.": fmt_rub(rp), "Стоимость позиции, руб.": pos_cost, "ед. изм. по факту": spec_u, "Количество единиц измерений": spec_q, "Цена за штуку, руб.": unit_cost, "Номер счета": num, "Сокращенное наименование поставщика": slbl, "Дата счета": dt})
        if items and num != "Не найден": done_keys.add(inv_key)
    return items

def build_excel(df, smap):
    cat, grand_total, grand_goods, grand_del = [], 0.0, 0.0, 0.0
    fmt_m = lambda v: f"{v:,.2f}".replace(",", " ").replace(".", ",") + " руб."
    for sn, sid in sorted(smap.items(), key=lambda x: x[1]):
        sub = df[df["Сокращенное наименование поставщика"] == f"{sid}. {sn}"]
        is_del = sub["Наименование товара"].astype(str).str.lower().str.contains("доставк")
        del_sum = sum(v for val in sub[is_del]["Стоимость позиции, руб."] if (v := to_num(val)) is not None)
        goods_sum = sum(v for val in sub[is_del == False]["Стоимость позиции, руб."] if (v := to_num(val)) is not None)
        tot_sum = goods_sum + del_sum
        grand_total += tot_sum; grand_goods += goods_sum; grand_del += del_sum
        cat.append({"№ поставщика": sid, "Сокращенное наименование поставщика": sn, "Количество счетов": sub["Номер счета"].nunique(), "Всего товарных позиций": len(sub), "Общая сумма позиций, руб.": fmt_m(tot_sum), "Стоимость товара, руб.": fmt_m(goods_sum), "Стоимость доставки, руб.": fmt_m(del_sum)})
    cat_df = pd.DataFrame(cat, columns=["№ поставщика", "Сокращенное наименование поставщика", "Количество счетов", "Всего товарных позиций", "Общая сумма позиций, руб.", "Стоимость товара, руб.", "Стоимость доставки, руб."])
    df_m = df.copy()
    df_m["_ym"] = df_m["Дата счета"].astype(str).apply(lambda s: f"{m[3]}.{m[2]}" if (m := re.match(r"^(\d{2})\.(\d{2})\.(\d{4})$", s.strip())) else "9999.99")
    m_rows = []
    for ym in sorted(df_m["_ym"].unique()):
        sub_m = df_m[df_m["_ym"] == ym]
        lbl_m = f"{ym.split('.')[1]}.{ym.split('.')[0]}" if ym != "9999.99" else "Дата не указана"
        tot_m = sum(v for val in sub_m["Стоимость позиции, руб."] if (v := to_num(val)) is not None)
        m_rows.append({"Месяц и год": lbl_m, "Затраты в этом месяце, руб.": fmt_m(tot_m)})
    m_df = pd.DataFrame(m_rows, columns=["Месяц и год", "Затраты в этом месяце, руб."])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Сводная_счетов", startrow=2)
        ws1 = w.sheets["Сводная_счетов"]
        ws1["D1"], ws1["E1"] = "Общая сумма затрат:", fmt_m(grand_total)
        ws1["D1"].font = ws1["E1"].font = Font(bold=True, size=11)
        ws1["E1"].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        for c in ws1[3]: c.font, c.alignment = Font(bold=True), Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in ws1.iter_rows(min_row=4, min_col=1, max_col=1):
            for c in r: c.alignment = Alignment(horizontal="center")
        for col in ws1.columns: ws1.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 4, 55)
        cat_df.to_excel(w, index=False, sheet_name="Каталог поставщиков", startrow=4)
        ws_s = w.sheets["Каталог поставщиков"]
        ws_s["A1"], ws_s["B1"] = "Общая сумма затрат по всем поставщикам:", fmt_m(grand_total)
        ws_s["A2"], ws_s["B2"] = "Общая сумма товаров без доставки:", fmt_m(grand_goods)
        ws_s["A3"], ws_s["B3"] = "Общая сумма доставок:", fmt_m(grand_del)
        for r_idx in (1, 2, 3): ws_s[f"A{r_idx}"].font = ws_s[f"B{r_idx}"].font = Font(bold=True, size=11)
        ws_s["B1"].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        for c in ws_s[5]: c.font, c.alignment = Font(bold=True), Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in ws_s.iter_rows(min_row=6, min_col=1, max_col=1):
            for c in r: c.alignment = Alignment(horizontal="center")
        for col in ws_s.columns: ws_s.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 4, 55)
        m_df.to_excel(w, index=False, sheet_name="Месячные затраты", startrow=2)
        ws_m = w.sheets["Месячные затраты"]
        ws_m["A1"], ws_m["B1"] = "Общая сумма затрат:", fmt_m(grand_total)
        ws_m["A1"].font = ws_m["B1"].font = Font(bold=True, size=11)
        ws_m["B1"].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        for c in ws_m[3]: c.font, c.alignment = Font(bold=True), Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in ws_m.iter_rows(min_row=4, min_col=1, max_col=1):
            for c in r: c.alignment = Alignment(horizontal="center")
        for col in ws_m.columns: ws_m.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 4, 55)
    return buf.getvalue(), cat_df, m_df, grand_total, grand_goods, grand_del

uploaded_files = st.file_uploader("Перетащите PDF-счета сюда", type=["pdf"], accept_multiple_files=True)
existing_xl = st.file_uploader("Опционально: загрузите прошлую Сводная_таблица_счетов.xlsx, чтобы дописать в неё новые счета", type=["xlsx"])

if uploaded_files:
    ex = pd.read_excel(existing_xl, sheet_name="Сводная_счетов", skiprows=2) if existing_xl else pd.DataFrame(columns=COLS)
    done_keys = set()
    if not ex.empty and all(c in ex.columns for c in ["Номер счета", "Дата счета", "Сокращенное наименование поставщика"]):
        for _, r in ex[["Номер счета", "Дата счета", "Сокращенное наименование поставщика"]].dropna().iterrows():
            done_keys.add((str(r["Номер счета"]).strip(), str(r["Дата счета"]).strip(), str(r["Сокращенное наименование поставщика"]).strip()))
    smap = {m.group(2).strip(): int(m.group(1)) for v in ex.get("Сокращенное наименование поставщика", pd.Series(dtype=str)).dropna().unique() if (m := re.match(r'^(\d+)\.\s*(.+)$', str(v).strip()))}
    rows = []
    for uf in sorted(uploaded_files, key=lambda x: x.name):
        for it in parse_pdf_bytes(uf.read(), smap, done_keys): rows.append(it)
    res = pd.concat([ex, pd.DataFrame(rows, columns=COLS)], ignore_index=True)
    if not res.empty:
        res["_sort_dt"] = pd.to_datetime(res["Дата счета"], format="%d.%m.%Y", errors="coerce")
        res = res.sort_values(by=["_sort_dt", "Номер счета"], kind="mergesort", na_position="last").drop(columns=["_sort_dt"]).reset_index(drop=True)
        res["№ п/п"] = range(1, len(res) + 1)
        xl_data, cat_df, m_df, g_tot, g_goods, g_del = build_excel(res, smap)
        c1, c2, c3 = st.columns(3)
        c1.metric("Общая сумма затрат", f"{g_tot:,.2f} руб.".replace(",", " "))
        c2.metric("Товары без доставки", f"{g_goods:,.2f} руб.".replace(",", " "))
        c3.metric("Доставка", f"{g_del:,.2f} руб.".replace(",", " "))
        st.download_button("📥 Скачать готовую таблицу Excel", data=xl_data, file_name="Сводная_таблица_счетов.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        t1, t2, t3 = st.tabs(["Сводная счетов", "Каталог поставщиков", "Месячные затраты"])
        with t1: st.dataframe(res, use_container_width=True, hide_index=True)
        with t2: st.dataframe(cat_df, use_container_width=True, hide_index=True)
        with t3: st.dataframe(m_df, use_container_width=True, hide_index=True)
    else:
        st.warning("Позиции в загруженных файлах не найдены.")
