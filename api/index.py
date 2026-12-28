
import os
import re
import datetime
import openpyxl
from flask import Flask, jsonify, request, send_from_directory

app = Flask(__name__)

MONTH_NAMES_RU = {
    1: ("Январь", "янв"),
    2: ("Февраль", "фев"),
    3: ("Март", "мар"),
    4: ("Апрель", "апр"),
    5: ("Май", "май"),
    6: ("Июнь", "июн"),
    7: ("Июль", "июл"),
    8: ("Август", "авг"),
    9: ("Сентябрь", "сен"),
    10: ("Октябрь", "окт"),
    11: ("Ноябрь", "ноя"),
    12: ("Декабрь", "дек"),
}

MONTH_STEMS = {
    "январ": 1, "jan": 1,
    "феврал": 2, "feb": 2,
    "март": 3, "mar": 3,
    "апрел": 4, "apr": 4,
    "май": 5, "мая": 5, "may": 5,
    "июн": 6, "jun": 6,
    "июл": 7, "jul": 7,
    "август": 8, "aug": 8,
    "сентябр": 9, "sep": 9,
    "октябр": 10, "oct": 10,
    "ноябр": 11, "nov": 11,
    "декабр": 12, "dec": 12,
}

DAYS_IN_MONTH = {
    1: 31, 2: 28, 3: 31, 4: 30, 5: 31, 6: 30,
    7: 31, 8: 31, 9: 30, 10: 31, 11: 30, 12: 31
}

WEEKDAY_NAMES = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


def safe_float(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except Exception:
        return 0.0


def f_rub(val):
    return f"{int(round(val)):,} ₽".replace(",", " ")


def f_pct(val):
    return f"{val:.1f}%".replace(".", ",")


def detect_month_meta(filepath):
    rel = filepath.lower()
    year = 2026
    y_match = re.search(r'(202\d)', rel)
    if y_match:
        year = int(y_match.group(1))

    month_num = None
    ym_match = re.search(r'202\d[-_](\d{1,2})', rel)
    if ym_match:
        m_cand = int(ym_match.group(1))
        if 1 <= m_cand <= 12:
            month_num = m_cand

    if month_num is None:
        for stem, m_idx in MONTH_STEMS.items():
            if stem in rel:
                month_num = m_idx
                break

    if month_num is None:
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
            ws2 = wb['2_Ввод_Данных'] if '2_Ввод_Данных' in wb.sheetnames else wb.active
            for r in range(6, 15):
                for c in range(1, min(25, ws2.max_column + 1)):
                    v = str(ws2.cell(row=r, column=c).value or "")
                    dm = re.search(r'\b\d{2}\.(\d{2})\b', v)
                    if dm:
                        m_cand = int(dm.group(1))
                        if 1 <= m_cand <= 12:
                            month_num = m_cand
                            break
                if month_num:
                    break
            wb.close()
        except Exception:
            pass

    if month_num is None:
        month_num = 12

    m_name, m_short = MONTH_NAMES_RU[month_num]
    days_cnt = DAYS_IN_MONTH.get(month_num, 30)
    if month_num == 2 and year % 4 == 0:
        days_cnt = 29

    return {
        "id": f"{year}-{month_num:02d}",
        "year": year,
        "month": month_num,
        "label": f"{m_name} {year}",
        "short_label": f"{m_short.capitalize()} {str(year)[2:]}",
        "month_name": m_name,
        "day_suffix": m_short,
        "days_in_month": days_cnt,
        "path": filepath
    }


def discover_month_files():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    parent_dir = os.path.abspath(os.path.join(base_dir, ".."))
    skip_dirs = {".git", ".github", "__pycache__", "node_modules", ".vercel", "venv", ".venv"}

    search_roots = [
        os.path.join(base_dir, "data"),
        base_dir,
        parent_dir,
        os.getcwd(),
        "/var/task/api",
        "/var/task",
    ]

    found_paths = []
    seen_real = set()

    for root_dir in search_roots:
        if not root_dir or not os.path.exists(root_dir):
            continue
        for cur_root, dirs, files in os.walk(root_dir):
            dirs[:] = [d for d in dirs if d not in skip_dirs]
            for f in sorted(files):
                if f.lower().endswith(".xlsx") and not f.startswith("~$"):
                    full_p = os.path.join(cur_root, f)
                    real_p = os.path.realpath(full_p)
                    if real_p not in seen_real:
                        seen_real.add(real_p)
                        found_paths.append(full_p)

    named_files = [p for p in found_paths if os.path.basename(p).lower() != "data.xlsx"]
    if named_files:
        found_paths = named_files

    months_map = {}
    for p in found_paths:
        meta = detect_month_meta(p)
        if meta["id"] not in months_map:
            months_map[meta["id"]] = meta

    return sorted(months_map.values(), key=lambda x: (x["year"], x["month"]))


def parse_month_workbook(meta, day_param='auto'):
    wb = openpyxl.load_workbook(meta["path"], data_only=True)
    ws1 = wb['1_Дашборд'] if '1_Дашборд' in wb.sheetnames else None
    ws2 = wb['2_Ввод_Данных'] if '2_Ввод_Данных' in wb.sheetnames else wb.active

    hdr_map = {}
    for c in range(1, ws2.max_column + 1):
        val = str(ws2.cell(row=5, column=c).value or "").strip().lower()
        if val and val not in hdr_map:
            hdr_map[val] = c

    def get_col(exact_names, default_idx):
        for name in exact_names:
            n_low = name.lower()
            if n_low in hdr_map:
                return hdr_map[n_low]
        for name in exact_names:
            n_low = name.lower()
            for h_text, c_idx in hdr_map.items():
                if "%" in h_text or "доля" in h_text:
                    continue
                if n_low in h_text:
                    return c_idx
        return default_idx

    def find_kiosk_cols():
        vr_col = None
        ch_col = None
        for h_text, c_idx in hdr_map.items():
            if "%" in h_text or "доля" in h_text:
                continue
            if any(k in h_text for k in ("киоск", "самообслуж", "ксо")):
                if "чек" in h_text and ch_col is None:
                    ch_col = c_idx
                elif "выручка" in h_text and vr_col is None:
                    vr_col = c_idx
        return vr_col, ch_col

    c_day = get_col(["день"], 1)
    c_zal_nal = get_col(["касса нал", "зал нал", "зал_нал"], 2)
    c_zal_bez = get_col(["касса безнал (сбер)", "касса безнал", "зал безнал", "зал_безнал"], 3)
    c_zal_ch = get_col(["касса чеки", "зал чеки", "зал_чеки"], 4)
    c_kiosk_vr, c_kiosk_ch = find_kiosk_cols()

    c_ye_gr = get_col(["яе заказы", "яе_выручка", "яе выручка"], 6)
    c_ye_ch = get_col(["яе чеки", "яе_чеки"], 7)
    c_ye_vip = get_col(["яе к выплате", "яе_к_выплате"], 8)
    c_ye_sht = get_col(["яе штрафы"], 9)
    c_ye_ud = get_col(["яе удержания", "яе_удержания"], 10)
    c_site_qr = get_col(["сайт qr"], 12)
    c_site_zal = get_col(["сайт в зале"], 13)
    c_site_sam = get_col(["сайт самовывоз"], 14)
    c_site_dost = get_col(["сайт доставка"], 15)
    c_site_ch = get_col(["сайт чеки", "сайт_чеки"], 16)
    c_bank = get_col(["банк сбер", "банк_приход"], 19)
    c_ye_kom = get_col(["яе комиссия"], 20)
    c_comment = get_col(["комментарий"], 21)

    is_old_format = ("сайт_выручка" in hdr_map)
    if is_old_format:
        c_site_dost = hdr_map["сайт_выручка"]
        c_site_qr = c_site_zal = c_site_sam = None

    m_plan = 2000000.0
    if ws1 is not None:
        p1 = safe_float(ws1.cell(row=2, column=4).value)
        p2 = safe_float(ws1.cell(row=6, column=2).value)
        if p1 > 0:
            m_plan = p1
        elif p2 > 0:
            m_plan = p2

    days_in_month = meta["days_in_month"]

    last_active_day = 1
    active_days = []
    rows_by_day = {}
    chart_days, chart_zal_rev, chart_online_rev, chart_zal_ch, chart_online_ch = [], [], [], [], []
    daily_records = []

    for r in range(6, 40):
        cell_val = ws2.cell(row=r, column=c_day).value
        if cell_val is not None:
            try:
                d = int(float(cell_val))
                rows_by_day[d] = r

                zn = safe_float(ws2.cell(row=r, column=c_zal_nal).value)
                zb = safe_float(ws2.cell(row=r, column=c_zal_bez).value)
                zk = safe_float(ws2.cell(row=r, column=c_kiosk_vr).value) if c_kiosk_vr else 0.0
                z_ch = int(round(safe_float(ws2.cell(row=r, column=c_zal_ch).value)))
                k_ch = int(round(safe_float(ws2.cell(row=r, column=c_kiosk_ch).value))) if c_kiosk_ch else 0

                y_gr = safe_float(ws2.cell(row=r, column=c_ye_gr).value)
                y_vip = safe_float(ws2.cell(row=r, column=c_ye_vip).value)
                y_ch = int(round(safe_float(ws2.cell(row=r, column=c_ye_ch).value)))

                s_qr = safe_float(ws2.cell(row=r, column=c_site_qr).value) if c_site_qr else 0.0
                s_zl = safe_float(ws2.cell(row=r, column=c_site_zal).value) if c_site_zal else 0.0
                s_sm = safe_float(ws2.cell(row=r, column=c_site_sam).value) if c_site_sam else 0.0
                s_ds = safe_float(ws2.cell(row=r, column=c_site_dost).value) if c_site_dost else 0.0
                s_ch = int(round(safe_float(ws2.cell(row=r, column=c_site_ch).value)))

                zal_v = zn + zb + zk
                site_v = s_qr + s_zl + s_sm + s_ds
                gross_v = zal_v + y_gr + site_v
                net_v = zal_v + y_vip + site_v
                tot_c = z_ch + k_ch + y_ch + s_ch

                if gross_v > 0 or tot_c > 0:
                    last_active_day = max(last_active_day, d)
                    active_days.append(d)
                    chart_days.append(d)
                    chart_zal_rev.append(int(round(zal_v)))
                    chart_online_rev.append(int(round(y_gr + site_v)))
                    chart_zal_ch.append(z_ch + k_ch)
                    chart_online_ch.append(y_ch + s_ch)
                    daily_records.append({
                        "day": d,
                        "gross": gross_v,
                        "net": net_v,
                        "checks": tot_c
                    })
            except Exception:
                pass

    if day_param == 'auto' or not str(day_param).isdigit():
        day_num = last_active_day
    else:
        day_num = int(day_param)

    if day_num not in rows_by_day:
        day_num = last_active_day

    day_row = rows_by_day[day_num]
    calc_day = min(day_num, last_active_day)

    # --- ПОКАЗАТЕЛИ ВЫБРАННОГО ДНЯ ---
    zal_nal = safe_float(ws2.cell(row=day_row, column=c_zal_nal).value)
    zal_bez = safe_float(ws2.cell(row=day_row, column=c_zal_bez).value)
    kassa_vr = zal_nal + zal_bez
    kassa_ch = int(round(safe_float(ws2.cell(row=day_row, column=c_zal_ch).value)))
    kassa_avg = (kassa_vr / kassa_ch) if kassa_ch > 0 else 0.0

    kiosk_vr = safe_float(ws2.cell(row=day_row, column=c_kiosk_vr).value) if c_kiosk_vr else 0.0
    kiosk_ch = int(round(safe_float(ws2.cell(row=day_row, column=c_kiosk_ch).value))) if c_kiosk_ch else 0
    kiosk_avg = (kiosk_vr / kiosk_ch) if kiosk_ch > 0 else 0.0

    zal_vr = kassa_vr + kiosk_vr
    zal_ch = kassa_ch + kiosk_ch
    zal_avg = (zal_vr / zal_ch) if zal_ch > 0 else 0.0

    ye_gr = safe_float(ws2.cell(row=day_row, column=c_ye_gr).value)
    ye_ch = int(round(safe_float(ws2.cell(row=day_row, column=c_ye_ch).value)))
    ye_vip = safe_float(ws2.cell(row=day_row, column=c_ye_vip).value)
    ye_sht_val = safe_float(ws2.cell(row=day_row, column=c_ye_sht).value)
    ye_ud_val = safe_float(ws2.cell(row=day_row, column=c_ye_ud).value) if c_ye_ud != c_ye_sht else 0.0
    ye_avg = (ye_gr / ye_ch) if ye_ch > 0 else 0.0

    ye_kom_cell = ws2.cell(row=day_row, column=c_ye_kom).value
    if ye_kom_cell is not None and ye_kom_cell != "" and not is_old_format:
        ye_kom_val = safe_float(ye_kom_cell)
    else:
        ye_kom_val = ye_gr - ye_vip - ye_sht_val - ye_ud_val

    ye_kom_str = f_rub(ye_kom_val)
    ye_pct_str = f_pct((ye_gr - ye_vip) / ye_gr * 100) if ye_gr > 0 else "0%"

    site_qr = safe_float(ws2.cell(row=day_row, column=c_site_qr).value) if c_site_qr else 0.0
    site_zal = safe_float(ws2.cell(row=day_row, column=c_site_zal).value) if c_site_zal else 0.0
    site_sam = safe_float(ws2.cell(row=day_row, column=c_site_sam).value) if c_site_sam else 0.0
    site_dost = safe_float(ws2.cell(row=day_row, column=c_site_dost).value) if c_site_dost else 0.0
    site_ch = int(round(safe_float(ws2.cell(row=day_row, column=c_site_ch).value)))
    site_vr = site_qr + site_zal + site_sam + site_dost
    site_avg = (site_vr / site_ch) if site_ch > 0 else 0.0

    bank_sber = safe_float(ws2.cell(row=day_row, column=c_bank).value)
    bank_delta = (zal_bez - bank_sber) if bank_sber > 0 else 0.0
    comment = str(ws2.cell(row=day_row, column=c_comment).value or "").strip()

    gross_rev = zal_vr + ye_gr + site_vr
    net_rev = zal_vr + ye_vip + site_vr
    tot_ch = zal_ch + ye_ch + site_ch
    tot_avg = (gross_rev / tot_ch) if tot_ch > 0 else 0.0

    kiosk_share_zal_rev = f_pct(kiosk_vr / zal_vr * 100) if zal_vr > 0 else "0,0%"
    kiosk_share_cafe_rev = f_pct(kiosk_vr / gross_rev * 100) if gross_rev > 0 else "0,0%"
    kiosk_share_zal_ch = f_pct(kiosk_ch / zal_ch * 100) if zal_ch > 0 else "0,0%"

    # --- НАКОПИТЕЛЬНЫЕ ИТОГИ ЗА МЕСЯЦ (до calc_day) ---
    m_zal_nal = m_zal_bez = m_kiosk_vr = 0.0
    m_kassa_ch = m_kiosk_ch = 0
    m_ye_gr = m_ye_vip = m_ye_sht = m_ye_ud = m_ye_kom = 0.0
    m_ye_ch = 0
    m_site_qr = m_site_zal = m_site_sam = m_site_dost = 0.0
    m_site_ch = 0
    m_bank_sber = 0.0
    actual_worked_days = 0

    for d, r in sorted(rows_by_day.items()):
        if d <= calc_day:
            zn = safe_float(ws2.cell(row=r, column=c_zal_nal).value)
            zb = safe_float(ws2.cell(row=r, column=c_zal_bez).value)
            zk = safe_float(ws2.cell(row=r, column=c_kiosk_vr).value) if c_kiosk_vr else 0.0
            zc = int(round(safe_float(ws2.cell(row=r, column=c_zal_ch).value)))
            kc = int(round(safe_float(ws2.cell(row=r, column=c_kiosk_ch).value))) if c_kiosk_ch else 0

            yg = safe_float(ws2.cell(row=r, column=c_ye_gr).value)
            yc = int(round(safe_float(ws2.cell(row=r, column=c_ye_ch).value)))
            yv = safe_float(ws2.cell(row=r, column=c_ye_vip).value)
            ys = safe_float(ws2.cell(row=r, column=c_ye_sht).value)
            yu = safe_float(ws2.cell(row=r, column=c_ye_ud).value) if c_ye_ud != c_ye_sht else 0.0

            kom_cell = ws2.cell(row=r, column=c_ye_kom).value
            if kom_cell is not None and kom_cell != "" and not is_old_format:
                ykom = safe_float(kom_cell)
            else:
                ykom = yg - yv - ys - yu

            sq = safe_float(ws2.cell(row=r, column=c_site_qr).value) if c_site_qr else 0.0
            sz = safe_float(ws2.cell(row=r, column=c_site_zal).value) if c_site_zal else 0.0
            ss = safe_float(ws2.cell(row=r, column=c_site_sam).value) if c_site_sam else 0.0
            sd = safe_float(ws2.cell(row=r, column=c_site_dost).value) if c_site_dost else 0.0
            sc = int(round(safe_float(ws2.cell(row=r, column=c_site_ch).value)))
            rb = safe_float(ws2.cell(row=r, column=c_bank).value)

            st_v = sq + sz + ss + sd
            gr_v = (zn + zb + zk) + yg + st_v
            ch_v = zc + kc + yc + sc

            if gr_v > 0 or ch_v > 0:
                actual_worked_days += 1
                m_zal_nal += zn
                m_zal_bez += zb
                m_kiosk_vr += zk
                m_kassa_ch += zc
                m_kiosk_ch += kc
                m_ye_gr += yg
                m_ye_vip += yv
                m_ye_sht += ys
                m_ye_ud += yu
                m_ye_kom += ykom
                m_ye_ch += yc
                m_site_qr += sq
                m_site_zal += sz
                m_site_sam += ss
                m_site_dost += sd
                m_site_ch += sc
                m_bank_sber += rb

    wb.close()

    m_kassa_vr = m_zal_nal + m_zal_bez
    m_kassa_avg = (m_kassa_vr / m_kassa_ch) if m_kassa_ch > 0 else 0.0
    m_kiosk_avg = (m_kiosk_vr / m_kiosk_ch) if m_kiosk_ch > 0 else 0.0

    m_zal_vr = m_kassa_vr + m_kiosk_vr
    m_zal_ch = m_kassa_ch + m_kiosk_ch
    m_zal_avg = (m_zal_vr / m_zal_ch) if m_zal_ch > 0 else 0.0

    m_ye_avg = (m_ye_gr / m_ye_ch) if m_ye_ch > 0 else 0.0
    m_ye_pct = f_pct((m_ye_gr - m_ye_vip) / m_ye_gr * 100) if m_ye_gr > 0 else "0%"
    m_site_vr = m_site_qr + m_site_zal + m_site_sam + m_site_dost
    m_site_avg = (m_site_vr / m_site_ch) if m_site_ch > 0 else 0.0

    m_gross = m_zal_vr + m_ye_gr + m_site_vr
    m_net = m_zal_vr + m_ye_vip + m_site_vr
    m_tot_ch = m_zal_ch + m_ye_ch + m_site_ch
    m_tot_avg = (m_gross / m_tot_ch) if m_tot_ch > 0 else 0.0

    m_perc_gross = (m_gross / m_plan * 100) if m_plan > 0 else 0.0
    m_prog_gross = (m_gross / actual_worked_days * days_in_month) if actual_worked_days > 0 else 0.0
    m_avg_daily_gross = (m_gross / actual_worked_days) if actual_worked_days > 0 else 0.0

    m_kiosk_share_zal_rev = f_pct(m_kiosk_vr / m_zal_vr * 100) if m_zal_vr > 0 else "0,0%"
    m_kiosk_share_cafe_rev = f_pct(m_kiosk_vr / m_gross * 100) if m_gross > 0 else "0,0%"
    m_kiosk_share_zal_ch = f_pct(m_kiosk_ch / m_zal_ch * 100) if m_zal_ch > 0 else "0,0%"

    return {
        "meta": meta,
        "has_kiosk": bool(c_kiosk_vr) or m_kiosk_vr > 0,
        "day": day_num,
        "calc_day": calc_day,
        "last_active_day": last_active_day,
        "active_days": active_days,
        "daily_records": daily_records,
        "raw_monthly": {
            "plan": m_plan,
            "gross": m_gross,
            "net": m_net,
            "worked_days": actual_worked_days,
            "tot_ch": m_tot_ch,
            "zal_vr": m_zal_vr,
            "kassa_vr": m_kassa_vr,
            "zal_nal": m_zal_nal,
            "zal_bez": m_zal_bez,
            "kiosk_vr": m_kiosk_vr,
            "kassa_ch": m_kassa_ch,
            "kiosk_ch": m_kiosk_ch,
            "zal_ch": m_zal_ch,
            "ye_gr": m_ye_gr,
            "ye_vip": m_ye_vip,
            "ye_kom": m_ye_kom,
            "ye_sht": m_ye_sht,
            "ye_ud": m_ye_ud,
            "ye_ch": m_ye_ch,
            "site_vr": m_site_vr,
            "site_qr": m_site_qr,
            "site_zal": m_site_zal,
            "site_sam": m_site_sam,
            "site_dost": m_site_dost,
            "site_ch": m_site_ch,
            "bank_sber": m_bank_sber,
        },
        "day_data": {
            "gross_rev": f_rub(gross_rev),
            "net_rev": f_rub(net_rev),
            "gross_num": int(round(gross_rev)),
            "tot_ch": tot_ch,
            "tot_avg": f_rub(tot_avg),
            "zal_vr": f_rub(zal_vr),
            "kassa_vr": f_rub(kassa_vr),
            "zal_nal": f_rub(zal_nal),
            "zal_bez": f_rub(zal_bez),
            "kassa_ch": kassa_ch,
            "kassa_avg": f_rub(kassa_avg),
            "kiosk_vr": f_rub(kiosk_vr),
            "kiosk_num": int(round(kiosk_vr)),
            "kiosk_ch": kiosk_ch,
            "kiosk_avg": f_rub(kiosk_avg),
            "kiosk_share_zal_rev": kiosk_share_zal_rev,
            "kiosk_share_cafe_rev": kiosk_share_cafe_rev,
            "kiosk_share_zal_ch": kiosk_share_zal_ch,
            "zal_ch": zal_ch,
            "zal_avg": f_rub(zal_avg),
            "ye_gr": f_rub(ye_gr),
            "ye_vip": f_rub(ye_vip),
            "ye_kom": ye_kom_str,
            "ye_sht": f_rub(ye_sht_val),
            "ye_ud": f_rub(ye_ud_val),
            "ye_pct": ye_pct_str,
            "ye_ch": ye_ch,
            "ye_avg": f_rub(ye_avg),
            "site_vr": f_rub(site_vr),
            "site_qr": f_rub(site_qr),
            "site_zal": f_rub(site_zal),
            "site_sam": f_rub(site_sam),
            "site_dost": f_rub(site_dost),
            "site_ch": site_ch,
            "site_avg": f_rub(site_avg),
            "bank_sber": f_rub(bank_sber),
            "bank_delta": f_rub(bank_delta),
            "comment": comment
        },
        "monthly_data": {
            "m_plan": f_rub(m_plan),
            "m_gross": f_rub(m_gross),
            "m_net": f_rub(m_net),
            "m_perc_gross": f_pct(m_perc_gross),
            "m_perc_gross_num": round(m_perc_gross, 1),
            "m_prog_gross": f_rub(m_prog_gross),
            "m_avg_daily": f_rub(m_avg_daily_gross),
            "m_worked_days": actual_worked_days,
            "m_tot_ch": m_tot_ch,
            "m_tot_avg": f_rub(m_tot_avg),
            "m_zal_vr": f_rub(m_zal_vr),
            "m_kassa_vr": f_rub(m_kassa_vr),
            "m_zal_nal": f_rub(m_zal_nal),
            "m_zal_bez": f_rub(m_zal_bez),
            "m_kassa_ch": m_kassa_ch,
            "m_kassa_avg": f_rub(m_kassa_avg),
            "m_kiosk_vr": f_rub(m_kiosk_vr),
            "m_kiosk_num": int(round(m_kiosk_vr)),
            "m_kiosk_ch": m_kiosk_ch,
            "m_kiosk_avg": f_rub(m_kiosk_avg),
            "m_kiosk_share_zal_rev": m_kiosk_share_zal_rev,
            "m_kiosk_share_cafe_rev": m_kiosk_share_cafe_rev,
            "m_kiosk_share_zal_ch": m_kiosk_share_zal_ch,
            "m_zal_ch": m_zal_ch,
            "m_zal_avg": f_rub(m_zal_avg),
            "m_ye_gr": f_rub(m_ye_gr),
            "m_ye_vip": f_rub(m_ye_vip),
            "m_ye_kom": f_rub(m_ye_kom),
            "m_ye_sht": f_rub(m_ye_sht),
            "m_ye_ud": f_rub(m_ye_ud),
            "m_ye_pct": m_ye_pct,
            "m_ye_ch": m_ye_ch,
            "m_ye_avg": f_rub(m_ye_avg),
            "m_site_vr": f_rub(m_site_vr),
            "m_site_qr": f_rub(m_site_qr),
            "m_site_zal": f_rub(m_site_zal),
            "m_site_sam": f_rub(m_site_sam),
            "m_site_dost": f_rub(m_site_dost),
            "m_site_ch": m_site_ch,
            "m_site_avg": f_rub(m_site_avg),
            "m_bank_sber": f_rub(m_bank_sber)
        },
        "charts": {
            "days": chart_days,
            "zal_rev": chart_zal_rev,
            "online_rev": chart_online_rev,
            "zal_ch": chart_zal_ch,
            "online_ch": chart_online_ch
        }
    }


def build_analytics_payload(all_months, months_list):
    parsed_all = [parse_month_workbook(m, 'auto') for m in all_months]

    weekday_acc = {i: {"rev_gross": 0.0, "rev_net": 0.0, "checks": 0, "count": 0} for i in range(7)}
    months_series = []

    tot_kiosk_vr = 0.0
    tot_kiosk_ch = 0
    tot_kassa_vr = 0.0
    tot_kassa_ch = 0

    for p in parsed_all:
        meta = p["meta"]
        rm = p["raw_monthly"]
        wdays = rm["worked_days"]

        daily_net = (rm["net"] / wdays) if wdays > 0 else 0.0
        daily_gross = (rm["gross"] / wdays) if wdays > 0 else 0.0
        daily_checks = (rm["tot_ch"] / wdays) if wdays > 0 else 0.0
        avg_check = (rm["gross"] / rm["tot_ch"]) if rm["tot_ch"] > 0 else 0.0

        zal_share = (rm["zal_vr"] / rm["gross"] * 100) if rm["gross"] > 0 else 0.0
        site_share = (rm["site_vr"] / rm["gross"] * 100) if rm["gross"] > 0 else 0.0
        ye_share = (rm["ye_gr"] / rm["gross"] * 100) if rm["gross"] > 0 else 0.0
        ye_ret_pct = ((rm["ye_gr"] - rm["ye_vip"]) / rm["ye_gr"] * 100) if rm["ye_gr"] > 0 else 0.0
        kiosk_share = (rm["kiosk_vr"] / rm["zal_vr"] * 100) if rm["zal_vr"] > 0 else 0.0
        cash_pct = (rm["zal_nal"] / rm["zal_vr"] * 100) if rm["zal_vr"] > 0 else 0.0

        tot_kiosk_vr += rm["kiosk_vr"]
        tot_kiosk_ch += rm["kiosk_ch"]
        if rm["kiosk_vr"] > 0:
            tot_kassa_vr += rm["kassa_vr"]
            tot_kassa_ch += rm["kassa_ch"]

        months_series.append({
            "id": meta["id"],
            "label": meta["label"],
            "short_label": meta["short_label"],
            "worked_days": wdays,
            "is_partial": wdays < meta["days_in_month"],
            "daily_net_num": int(round(daily_net)),
            "daily_net": f_rub(daily_net),
            "daily_gross_num": int(round(daily_gross)),
            "daily_gross": f_rub(daily_gross),
            "daily_checks_num": round(daily_checks, 1),
            "avg_check_num": int(round(avg_check)),
            "avg_check": f_rub(avg_check),
            "gross": f_rub(rm["gross"]),
            "net": f_rub(rm["net"]),
            "tot_ch": rm["tot_ch"],
            "zal_share": f_pct(zal_share),
            "site_share": f_pct(site_share),
            "ye_share": f_pct(ye_share),
            "ye_ret_pct": f_pct(ye_ret_pct),
            "ye_ret_num": round(ye_ret_pct, 1),
            "kiosk_share": f_pct(kiosk_share),
            "kiosk_num": int(round(rm["kiosk_vr"])),
            "zal_nal": f_rub(rm["zal_nal"]),
            "zal_noncash": f_rub(rm["zal_bez"] + rm["kiosk_vr"]),
            "cash_pct": f_pct(cash_pct),
            "bank_sber": f_rub(rm["bank_sber"]),
        })

        for rec in p["daily_records"]:
            try:
                wd_idx = datetime.date(meta["year"], meta["month"], rec["day"]).weekday()
                weekday_acc[wd_idx]["rev_gross"] += rec["gross"]
                weekday_acc[wd_idx]["rev_net"] += rec["net"]
                weekday_acc[wd_idx]["checks"] += rec["checks"]
                weekday_acc[wd_idx]["count"] += 1
            except ValueError:
                pass

    for i, item in enumerate(months_series):
        if i == 0 or months_series[i - 1]["daily_net_num"] == 0:
            item["mom_net_num"] = None
            item["mom_net_str"] = "—"
            item["mom_checks_num"] = None
            item["mom_checks_str"] = "—"
        else:
            prev = months_series[i - 1]
            diff_n = (item["daily_net_num"] - prev["daily_net_num"]) / prev["daily_net_num"] * 100
            item["mom_net_num"] = round(diff_n, 1)
            sign_n = "+" if diff_n > 0 else ""
            item["mom_net_str"] = f"{sign_n}{diff_n:.1f}%".replace(".", ",")

            if prev["daily_checks_num"] > 0:
                diff_c = (item["daily_checks_num"] - prev["daily_checks_num"]) / prev["daily_checks_num"] * 100
                item["mom_checks_num"] = round(diff_c, 1)
                sign_c = "+" if diff_c > 0 else ""
                item["mom_checks_str"] = f"{sign_c}{diff_c:.1f}%".replace(".", ",")
            else:
                item["mom_checks_num"] = None
                item["mom_checks_str"] = "—"

    weekdays = []
    for wd_idx in range(7):
        st = weekday_acc[wd_idx]
        cnt = st["count"]
        avg_net = (st["rev_net"] / cnt) if cnt > 0 else 0.0
        avg_gross = (st["rev_gross"] / cnt) if cnt > 0 else 0.0
        avg_ch = (st["checks"] / cnt) if cnt > 0 else 0.0
        weekdays.append({
            "day_idx": wd_idx,
            "name": WEEKDAY_NAMES[wd_idx],
            "shifts": cnt,
            "avg_net_num": int(round(avg_net)),
            "avg_net": f_rub(avg_net),
            "avg_gross_num": int(round(avg_gross)),
            "avg_gross": f_rub(avg_gross),
            "avg_checks_num": round(avg_ch, 1)
        })

    active_wd = [w for w in weekdays if w["shifts"] > 0]
    best_wd = max(active_wd, key=lambda x: x["avg_net_num"]) if active_wd else None
    worst_wd = min(active_wd, key=lambda x: x["avg_net_num"]) if active_wd else None
    best_month = max(months_series, key=lambda x: x["daily_net_num"]) if months_series else None
    latest_month = months_series[-1] if months_series else None

    total_days_all = sum(m["worked_days"] for m in months_series)
    avg_all_daily_net = (
        sum(p["raw_monthly"]["net"] for p in parsed_all) / total_days_all
        if total_days_all > 0 else 0.0
    )

    kiosk_avg_all = (tot_kiosk_vr / tot_kiosk_ch) if tot_kiosk_ch > 0 else 0.0
    kassa_avg_kiosk_months = (tot_kassa_vr / tot_kassa_ch) if tot_kassa_ch > 0 else 0.0
    kiosk_uplift = (
        ((kiosk_avg_all - kassa_avg_kiosk_months) / kassa_avg_kiosk_months * 100)
        if kassa_avg_kiosk_months > 0 and kiosk_avg_all > 0 else None
    )

    return {
        "status": "success",
        "mode": "analytics",
        "selected_month": "analytics",
        "months": months_list,
        "summary": {
            "months_count": len(months_series),
            "total_shifts": total_days_all,
            "avg_daily_net": f_rub(avg_all_daily_net),
            "latest_label": latest_month["short_label"] if latest_month else "—",
            "latest_daily_net": latest_month["daily_net"] if latest_month else "0 ₽",
            "latest_mom_str": latest_month["mom_net_str"] if latest_month else "—",
            "latest_mom_num": latest_month["mom_net_num"] if latest_month else None,
            "best_month_label": best_month["short_label"] if best_month else "—",
            "best_month_daily_net": best_month["daily_net"] if best_month else "0 ₽",
            "best_wd_name": best_wd["name"] if best_wd else "—",
            "best_wd_val": best_wd["avg_net"] if best_wd else "0 ₽",
            "worst_wd_name": worst_wd["name"] if worst_wd else "—",
            "worst_wd_val": worst_wd["avg_net"] if worst_wd else "0 ₽",
            "has_kiosk": tot_kiosk_ch > 0,
            "kiosk_avg": f_rub(kiosk_avg_all),
            "kassa_avg_cmp": f_rub(kassa_avg_kiosk_months),
            "kiosk_uplift_str": (f"+{kiosk_uplift:.1f}%" if kiosk_uplift > 0 else f"{kiosk_uplift:.1f}%").replace(".", ",") if kiosk_uplift is not None else "—"
        },
        "months_series": months_series,
        "weekdays": weekdays
    }


@app.route('/api/analytics')
def get_analytics_direct():
    try:
        all_months = discover_month_files()
        if not all_months:
            return jsonify({"status": "error", "message": "Не найдены файлы Excel в папке api/"}), 404
        months_list = [
            {
                "id": m["id"],
                "label": m["label"],
                "short_label": m["short_label"],
                "month_name": m["month_name"],
                "day_suffix": m["day_suffix"],
                "days_in_month": m["days_in_month"]
            }
            for m in all_months
        ]
        return jsonify(build_analytics_payload(all_months, months_list))
    except Exception as e:
        return jsonify({"status": "error", "message": f"Ошибка сервера: {str(e)}"}), 500


@app.route('/api/day-data')
def get_day_data():
    try:
        month_param = request.args.get('month', 'latest')
        day_param = request.args.get('day', 'auto')

        all_months = discover_month_files()
        if not all_months:
            return jsonify({"status": "error", "message": "Не найдены файлы Excel в папке api/"}), 404

        months_list = [
            {
                "id": m["id"],
                "label": m["label"],
                "short_label": m["short_label"],
                "month_name": m["month_name"],
                "day_suffix": m["day_suffix"],
                "days_in_month": m["days_in_month"]
            }
            for m in all_months
        ]

        if month_param == 'analytics':
            return jsonify(build_analytics_payload(all_months, months_list))

        if month_param == 'all':
            parsed_all = [parse_month_workbook(m, 'auto') for m in all_months]

            tot_plan = sum(p["raw_monthly"]["plan"] for p in parsed_all)
            tot_gross = sum(p["raw_monthly"]["gross"] for p in parsed_all)
            tot_net = sum(p["raw_monthly"]["net"] for p in parsed_all)
            tot_days = sum(p["raw_monthly"]["worked_days"] for p in parsed_all)
            tot_ch = sum(p["raw_monthly"]["tot_ch"] for p in parsed_all)

            z_vr = sum(p["raw_monthly"]["zal_vr"] for p in parsed_all)
            z_kassa_vr = sum(p["raw_monthly"]["kassa_vr"] for p in parsed_all)
            z_nal = sum(p["raw_monthly"]["zal_nal"] for p in parsed_all)
            z_bez = sum(p["raw_monthly"]["zal_bez"] for p in parsed_all)
            z_kiosk = sum(p["raw_monthly"]["kiosk_vr"] for p in parsed_all)
            z_kassa_ch = sum(p["raw_monthly"]["kassa_ch"] for p in parsed_all)
            z_kiosk_ch = sum(p["raw_monthly"]["kiosk_ch"] for p in parsed_all)
            z_ch = sum(p["raw_monthly"]["zal_ch"] for p in parsed_all)

            y_gr = sum(p["raw_monthly"]["ye_gr"] for p in parsed_all)
            y_vip = sum(p["raw_monthly"]["ye_vip"] for p in parsed_all)
            y_kom = sum(p["raw_monthly"]["ye_kom"] for p in parsed_all)
            y_sht = sum(p["raw_monthly"]["ye_sht"] for p in parsed_all)
            y_ud = sum(p["raw_monthly"]["ye_ud"] for p in parsed_all)
            y_ch = sum(p["raw_monthly"]["ye_ch"] for p in parsed_all)

            s_vr = sum(p["raw_monthly"]["site_vr"] for p in parsed_all)
            s_qr = sum(p["raw_monthly"]["site_qr"] for p in parsed_all)
            s_zal = sum(p["raw_monthly"]["site_zal"] for p in parsed_all)
            s_sam = sum(p["raw_monthly"]["site_sam"] for p in parsed_all)
            s_dost = sum(p["raw_monthly"]["site_dost"] for p in parsed_all)
            s_ch = sum(p["raw_monthly"]["site_ch"] for p in parsed_all)

            b_sber = sum(p["raw_monthly"]["bank_sber"] for p in parsed_all)

            perc_gross = (tot_gross / tot_plan * 100) if tot_plan > 0 else 0.0
            avg_daily = (tot_gross / tot_days) if tot_days > 0 else 0.0
            tot_avg = (tot_gross / tot_ch) if tot_ch > 0 else 0.0
            z_avg = (z_vr / z_ch) if z_ch > 0 else 0.0
            kassa_avg = (z_kassa_vr / z_kassa_ch) if z_kassa_ch > 0 else 0.0
            kiosk_avg = (z_kiosk / z_kiosk_ch) if z_kiosk_ch > 0 else 0.0
            y_avg = (y_gr / y_ch) if y_ch > 0 else 0.0
            y_pct = f_pct((y_gr - y_vip) / y_gr * 100) if y_gr > 0 else "0%"
            s_avg = (s_vr / s_ch) if s_ch > 0 else 0.0

            months_breakdown = []
            for p in parsed_all:
                rm = p["raw_monthly"]
                months_breakdown.append({
                    "id": p["meta"]["id"],
                    "label": p["meta"]["label"],
                    "short_label": p["meta"]["short_label"],
                    "worked_days": rm["worked_days"],
                    "gross": f_rub(rm["gross"]),
                    "net": f_rub(rm["net"]),
                    "gross_num": int(round(rm["gross"])),
                    "zal_num": int(round(rm["zal_vr"])),
                    "online_num": int(round(rm["ye_gr"] + rm["site_vr"])),
                    "zal_vr": f_rub(rm["zal_vr"]),
                    "kiosk_vr": f_rub(rm["kiosk_vr"]),
                    "kiosk_ch": rm["kiosk_ch"],
                    "kiosk_share": f_pct(rm["kiosk_vr"] / rm["zal_vr"] * 100) if rm["zal_vr"] > 0 else "0,0%",
                    "ye_gr": f_rub(rm["ye_gr"]),
                    "ye_vip": f_rub(rm["ye_vip"]),
                    "site_vr": f_rub(rm["site_vr"]),
                    "tot_ch": rm["tot_ch"],
                    "avg_check": f_rub((rm["gross"] / rm["tot_ch"]) if rm["tot_ch"] > 0 else 0.0)
                })

            return jsonify({
                "status": "success",
                "mode": "consolidated",
                "selected_month": "all",
                "months": months_list,
                "months_count": len(parsed_all),
                "has_kiosk": any(p["has_kiosk"] for p in parsed_all) or z_kiosk > 0,
                "consolidated_data": {
                    "c_plan": f_rub(tot_plan),
                    "c_gross": f_rub(tot_gross),
                    "c_net": f_rub(tot_net),
                    "c_perc": f_pct(perc_gross),
                    "c_perc_num": round(perc_gross, 1),
                    "c_avg_daily": f_rub(avg_daily),
                    "c_worked_days": tot_days,
                    "c_tot_ch": tot_ch,
                    "c_tot_avg": f_rub(tot_avg),
                    "c_zal_vr": f_rub(z_vr),
                    "c_zal_nal": f_rub(z_nal),
                    "c_zal_bez": f_rub(z_bez),
                    "c_kiosk_vr": f_rub(z_kiosk),
                    "c_kiosk_num": int(round(z_kiosk)),
                    "c_kiosk_ch": z_kiosk_ch,
                    "c_kiosk_avg": f_rub(kiosk_avg),
                    "c_kassa_avg": f_rub(kassa_avg),
                    "c_kiosk_share_zal_rev": f_pct(z_kiosk / z_vr * 100) if z_vr > 0 else "0,0%",
                    "c_kiosk_share_cafe_rev": f_pct(z_kiosk / tot_gross * 100) if tot_gross > 0 else "0,0%",
                    "c_kiosk_share_zal_ch": f_pct(z_kiosk_ch / z_ch * 100) if z_ch > 0 else "0,0%",
                    "c_zal_ch": z_ch,
                    "c_zal_avg": f_rub(z_avg),
                    "c_ye_gr": f_rub(y_gr),
                    "c_ye_vip": f_rub(y_vip),
                    "c_ye_kom": f_rub(y_kom),
                    "c_ye_sht": f_rub(y_sht),
                    "c_ye_ud": f_rub(y_ud),
                    "c_ye_pct": y_pct,
                    "c_ye_ch": y_ch,
                    "c_ye_avg": f_rub(y_avg),
                    "c_site_vr": f_rub(s_vr),
                    "c_site_qr": f_rub(s_qr),
                    "c_site_zal": f_rub(s_zal),
                    "c_site_sam": f_rub(s_sam),
                    "c_site_dost": f_rub(s_dost),
                    "c_site_ch": s_ch,
                    "c_site_avg": f_rub(s_avg),
                    "c_bank_sber": f_rub(b_sber)
                },
                "months_breakdown": months_breakdown
            })

        target_meta = all_months[-1]
        if month_param != 'latest':
            for m in all_months:
                if m["id"] == month_param:
                    target_meta = m
                    break

        parsed = parse_month_workbook(target_meta, day_param)
        return jsonify({
            "status": "success",
            "mode": "month",
            "selected_month": target_meta["id"],
            "month_meta": {
                "id": target_meta["id"],
                "label": target_meta["label"],
                "month_name": target_meta["month_name"],
                "day_suffix": target_meta["day_suffix"],
                "days_in_month": target_meta["days_in_month"]
            },
            "months": months_list,
            "has_kiosk": parsed["has_kiosk"],
            "day": parsed["day"],
            "calc_day": parsed["calc_day"],
            "last_active_day": parsed["last_active_day"],
            "active_days": parsed["active_days"],
            "day_data": parsed["day_data"],
            "monthly_data": parsed["monthly_data"],
            "charts": parsed["charts"]
        })
    except Exception as e:
        return jsonify({"status": "error", "message": f"Ошибка сервера: {str(e)}"}), 500


@app.route('/')
def serve_index():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    parent_dir = os.path.abspath(os.path.join(base_dir, ".."))
    if os.path.exists(os.path.join(parent_dir, 'index.html')):
        return send_from_directory(parent_dir, 'index.html')
    return send_from_directory(base_dir, 'index.html')


if __name__ == '__main__':
    app.run(debug=True)
