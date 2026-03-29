import streamlit as st
import pandas as pd
import numpy as np
import os
import io
import re
import warnings

# ปิดการแจ้งเตือนจาก Excel
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ==========================================
# Normalize Unicode: แปลง Ω ทุกรูปแบบให้เป็น U+03A9 (Greek Omega)
# เพราะ Template อาจใช้ U+2126 (Ohm Sign) ซึ่งหน้าตาเหมือนกันแต่ match ไม่ได้
# ==========================================
def normalize_col(name):
    """แปลง Ohm Sign (U+2126) → Greek Omega (U+03A9) ในชื่อคอลัมน์"""
    return str(name).replace('\u2126', '\u03A9')

def normalize_cols(cols):
    """normalize ทุกชื่อคอลัมน์ใน list"""
    return [normalize_col(c) for c in cols]

# ==========================================
# 1. การตั้งค่า Path (ปรับปรุงสำหรับ Cloud)
# ==========================================
# ใช้ Relative Path: อ้างอิงจากตำแหน่งของไฟล์ app.py นี้ แล้วค้นหาโฟลเดอร์ "Template"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "Template")

# ==========================================
# 2. ฟังก์ชันช่วยประมวลผล (Shared Utilities)
# ==========================================

def buddhist_to_christian(year_int):
    """แปลง พ.ศ. → ค.ศ. (ถ้าปี > 2400 ถือว่าเป็น พ.ศ.)"""
    if year_int > 2400:
        return year_int - 543
    elif year_int < 100:
        return year_int + 2000
    return year_int


def parse_and_convert_date(date_val):
    """
    แปลงวันที่จากหลายรูปแบบเป็น ว/ด/ปปปป (ค.ศ.)
    รองรับ:
      - D/M/YYYY หรือ DD/MM/YYYY (พ.ศ. หรือ ค.ศ.)
      - YYYY-MM-DD (ISO format)
      - M/D/YYYY (บางไฟล์ใช้รูปแบบ US)
    """
    if date_val is None or str(date_val).strip().lower() in ('', 'nan', 'none', 'nat'):
        return ""
    try:
        # ตัดส่วนเวลาออก และแปลงตัวคั่น - หรือ . ให้เป็น /
        date_str = str(date_val).strip().split()[0]
        date_str = re.sub(r'[-.]', '/', date_str)
        parts = date_str.split('/')
        if len(parts) != 3:
            return date_str

        # ระบุ Day / Month / Year จากตำแหน่ง
        if len(parts[0]) == 4:
            # รูปแบบ YYYY/MM/DD (ISO)
            year, month, day = int(parts[0]), int(parts[1]), int(parts[2])
        else:
            day, month, year = int(parts[0]), int(parts[1]), int(parts[2])

        year = buddhist_to_christian(year)

        # ตรวจความสมเหตุสมผล: month ต้องอยู่ใน 1-12
        if not (1 <= month <= 12):
            # สลับ day/month (รูปแบบ US เช่น 5/25/2025)
            day, month = month, day

        return f"{day}/{month}/{year}"
    except Exception:
        return str(date_val).strip()


def find_header_row(df, keywords):
    """ค้นหาแถวที่มี Keyword สำคัญเพื่อระบุหัวตาราง"""
    for idx, row in df.iterrows():
        row_str = " ".join(row.astype(str).values)
        if all(k.lower() in row_str.lower() for k in keywords):
            return idx
    return -1


def get_metadata(xls):
    """
    ดึง Serial Number และ Execution Date จากหน้า Job
    โครงสร้างจริงในไฟล์: Serial number / Execution date อยู่ใน row เดียวกัน
    และค่าอยู่ถัดไป 1 ช่อง (หลัง dropna)
    """
    sn, date = "", ""
    if 'Job' in xls.sheet_names:
        df = xls.parse('Job', header=None, dtype=str)
        for _, row in df.iterrows():
            # dropna เพื่อให้ index ต่อเนื่องและตรงกับโครงสร้างจริง
            r_vals = row.dropna().astype(str).tolist()
            for i, v in enumerate(r_vals):
                if 'Serial number' in v and i + 1 < len(r_vals):
                    sn = r_vals[i + 1].strip()
                if 'Execution date' in v and i + 1 < len(r_vals):
                    date = r_vals[i + 1].strip()
    if not sn and 'Asset' in xls.sheet_names:
        df_a = xls.parse('Asset', header=None, dtype=str)
        for _, row in df_a.iterrows():
            r_vals = row.dropna().astype(str).tolist()
            for i, v in enumerate(r_vals):
                if 'Serial number' in v and i + 1 < len(r_vals):
                    sn = r_vals[i + 1].strip()
    return sn.strip(), parse_and_convert_date(date)


def parse_substation_position(filename):
    """แยกชื่อสถานี (substation) และ position จากชื่อไฟล์"""
    name_clean = re.sub(r'\.xlsx?$', '', filename).strip()
    if 'TP' in name_clean:
        parts = name_clean.split('TP', 1)
        sub = parts[0].strip()
        pos = 'TP' + parts[1].strip()
    else:
        sub, pos = name_clean, ""
    return sub, pos


# ==========================================
# 3. ฟังก์ชันประมวลผลแต่ละ Module
# ==========================================

def process_turn_ratio(xls, row_data):
    """MODULE 1: Turn Ratio & Excitation"""
    sh_ttr = next((s for s in ['Turns Ratio Prim-Sec', 'Turns Ratio H-X', 'TTR H-X'] if s in xls.sheet_names), None)
    if not sh_ttr:
        return row_data, False

    df = xls.parse(sh_ttr, header=None).fillna("")
    found_any = False

    for _, row in df.iterrows():
        row_vals = list(row)
        if len(row_vals) <= 22: continue
        tap_str = str(row_vals[1]).strip().split('.')[0]
        if not tap_str.isdigit(): continue

        tap = tap_str
        def safe_iprim(val):
            try: return float(val) * 1000
            except: return None

        row_data[f'{tap},TTR(A-B)'] = row_vals[8]
        row_data[f'{tap},TTR(B-C)'] = row_vals[15]
        row_data[f'{tap},TTR(C-A)'] = row_vals[22]
        row_data[f'{tap},I prim  [B]'] = safe_iprim(row_vals[4])
        row_data[f'{tap},I prim  [C]'] = safe_iprim(row_vals[11])
        row_data[f'{tap},I prim  [A]'] = safe_iprim(row_vals[18])
        found_any = True
    return row_data, found_any


def process_single_phase(xls, row_data, template_cols=None):
    """MODULE 2: Single Phase Leakage Impedance"""
    import re as _re
    def find_sheet(phase_letter):
        pattern = _re.compile(r'\(' + phase_letter + r'\).*single.*phase.*leakag', _re.IGNORECASE)
        for s in xls.sheet_names:
            upper = s.upper()
            if 'TEST' in upper or 'SHORT' in upper: continue
            if pattern.search(s.replace(' ', '')): return s
        return None

    def extract_abs(sheet_name):
        df = xls.parse(sheet_name, header=None)
        raw = df.iloc[29:, 6]
        vals = pd.to_numeric(raw, errors='coerce').dropna().to_numpy().copy()
        vals.sort()
        return vals[::-1].tolist()

    sheets = {ph: find_sheet(ph) for ph in ('A', 'B', 'C')}
    abs_vals = {}
    for ph, sh in sheets.items():
        if sh:
            try: abs_vals[ph] = extract_abs(sh)
            except: abs_vals[ph] = []
        else: abs_vals[ph] = []

    if not any(abs_vals.values()):
        return row_data, False

    for ph in ('A', 'B', 'C'):
        for i, val in enumerate(abs_vals[ph]):
            col = normalize_col(f"{i + 1},({ph})[Ω]")
            if template_cols is None or col in template_cols:
                row_data[col] = round(val, 6)
    return row_data, True


def get_value_after_keyword(row_values, keyword):
    for i, val in enumerate(row_values):
        if str(val).strip() == keyword:
            for j in range(i + 1, len(row_values)):
                if pd.notna(row_values[j]) and str(row_values[j]).strip() != "":
                    return str(row_values[j]).strip()
    return ""


def process_3ph_short(xls, row_data):
    """MODULE 3: 3-Phase Short Circuit Impedance"""
    found_any = False
    for sheet in xls.sheet_names:
        if 'Short Circuit' not in sheet: continue
        df_tap = xls.parse(sheet, header=None)
        tap_num = ""
        for _, row in df_tap.iterrows():
            val = get_value_after_keyword(row.values, "OLTC position")
            if val:
                try: tap_num = str(int(float(val)))
                except: tap_num = str(val).strip()
                break
        if not tap_num: continue

        start_row = -1
        for idx, row in df_tap.iterrows():
            if any("Measurements: 3Ph equiv." in str(v) for v in row.values):
                start_row = idx
                break
        if start_row == -1: continue

        df_table = xls.parse(sheet, skiprows=start_row + 3)
        df_table.columns = [str(c).strip() for c in df_table.columns]
        if 'Phase' not in df_table.columns: continue

        df_phase = df_table[df_table['Phase'].isin(['A', 'B', 'C'])].drop_duplicates(subset=['Phase'])
        zk_cols = [c for c in df_phase.columns if 'Zk' in c]
        if not zk_cols: continue

        zk_col = zk_cols[0]
        for _, r in df_phase.iterrows():
            try:
                phase = r['Phase']
                zk_val = round(float(r[zk_col]), 4)
                row_data[f"{phase},Zk[Ω]({tap_num})"] = zk_val
                found_any = True
            except: pass
    return row_data, found_any


def get_insulation_sheet_df(xls, sheet_keywords, header_keywords):
    sheet_name = next((s for s in xls.sheet_names if any(k.lower() in s.lower() for k in sheet_keywords)), None)
    if not sheet_name: return None
    df_raw = xls.parse(sheet_name, header=None, dtype=str)
    header_idx = -1
    for i, row in df_raw.iterrows():
        row_str = " ".join(str(x).lower() for x in row.values)
        if all(k.lower() in row_str for k in header_keywords):
            header_idx = i
            break
    if header_idx == -1: return None
    df = xls.parse(sheet_name, skiprows=header_idx)
    df.columns = [str(c).replace('\n', ' ').replace('_x000D_', ' ').strip() for c in df.columns]
    return df


def extract_insulation_val(df, filter_col, filter_val, target_patterns, multiplier=1.0):
    if df is None: return None
    if isinstance(target_patterns, str): target_patterns = [target_patterns]
    target_col = None
    for pattern in target_patterns:
        cols = [c for c in df.columns if pattern.lower() in c.lower()]
        if cols:
            target_col = cols[0]
            break
    if not target_col: return None
    mask = df[filter_col].astype(str).str.strip() == str(filter_val)
    val = df.loc[mask, target_col]
    if val.empty or pd.isna(val.iloc[0]): return None
    try: return float(val.iloc[0]) * multiplier
    except: return None


def process_insulation_pf(xls, row_data):
    """MODULE 4: Insulation Power Factor 2WD"""
    corr_patterns = ['DF corr', 'PF corr']
    found_any = False

    oil_df = get_insulation_sheet_df(xls, ['Insulating Fluids', 'Oil DF', 'Oil PF'], ['Number', 'Specimen'])
    for specimen, col_prefix in [('MAIN TANK', 'MAIN TANK'), ('OLTC', 'OLTC')]:
        corr = extract_insulation_val(oil_df, 'Specimen', specimen, corr_patterns)
        cap_f = extract_insulation_val(oil_df, 'Specimen', specimen, 'Cap. meas')
        row_data[f"PF2wd,Oil,{col_prefix},DF corr.  [%]"] = corr
        row_data[f"PF2wd,Oil,{col_prefix},Cap. meas  [pF]"] = cap_f * 1e12 if cap_f is not None else None
        if corr is not None: found_any = True

    bushing_df = get_insulation_sheet_df(xls, ['Bushing Prim', 'Bushing H', 'Bushing DF', 'Bushing PF', 'C1'], ['Number', 'Measurement'])
    for i, phase in enumerate(['A', 'B', 'C'], 1):
        corr = extract_insulation_val(bushing_df, 'Number', f"{i}a", corr_patterns)
        cap_f = extract_insulation_val(bushing_df, 'Number', f"{i}a", 'Cap. meas')
        row_data[f"PF2wd,Bushing,{phase}:DF corr.  [%]"] = corr
        row_data[f"PF2wd,Bushing,{phase}:Cap. meas  [pF]"] = cap_f * 1e12 if cap_f is not None else None
        if corr is not None: found_any = True

    sa_df = get_insulation_sheet_df(xls, ['Surge Arrester'], ['Number', 'Measurement'])
    for i, phase in enumerate(['A', 'B', 'C'], 1):
        cap_f = extract_insulation_val(sa_df, 'Number', str(i), 'Cap. meas')
        watt = extract_insulation_val(sa_df, 'Number', str(i), 'Watt losses')
        row_data[f"PF2wd,Arestor,{phase},Cap(pF)"] = cap_f * 1e12 if cap_f is not None else None
        row_data[f"PF2wd,Arestor,{phase},Watt loss(mW)"] = watt * 1000 if watt is not None else None
        if cap_f is not None: found_any = True

    winding_df = get_insulation_sheet_df(xls, ['Winding DF', 'Winding PF', 'Overall DF', 'Overall PF'], ['Number', 'Measurement'])
    for test in ['ICH+ICHL', 'ICH', 'ICHL', 'ICL+ICLH', 'ICL', 'ICLH']:
        corr = extract_insulation_val(winding_df, 'Measurement', test, corr_patterns)
        cap_f = extract_insulation_val(winding_df, 'Measurement', test, 'Cap. meas')
        row_data[f"PF2wd,WD,{test},DF corr.  [%]"] = corr
        row_data[f"PF2wd,WD,{test},Cap. meas  [nF]"] = cap_f * 1e9 if cap_f is not None else None
        if corr is not None: found_any = True

    return row_data, found_any


def process_dc_resistance(xls, row_data):
    """MODULE 5: DC Winding Resistance"""
    found_any = False

    pri_sheet = next((s for s in xls.sheet_names if 'Dyn. OLTC-scan (DRM)' in s or 'DC Winding Resistance Prim' in s), None)
    if pri_sheet:
        try:
            drm_df = xls.parse(pri_sheet, header=17)
            r_corr_cols = [drm_df.columns[i] for i, val in enumerate(drm_df.iloc[1]) if 'R corr' in str(val)]
            tap_col = next((drm_df.columns[i] for i, val in enumerate(drm_df.iloc[1]) if str(val).strip() == 'Tap'), None)

            if tap_col and len(r_corr_cols) >= 3:
                data = drm_df.iloc[2:].copy()
                data[tap_col] = pd.to_numeric(data[tap_col], errors='coerce')
                data = data.dropna(subset=[tap_col])
                for col in r_corr_cols:
                    data[col] = pd.to_numeric(data[col], errors='coerce') * 1000

                grouped = data.groupby(tap_col)[r_corr_cols].mean().reset_index()
                for _, row in grouped.iterrows():
                    tap = int(row[tap_col])
                    row_data[f'DC,W,{tap},A-B'] = round(row[r_corr_cols[0]], 4)
                    row_data[f'DC,W,{tap},B-C'] = round(row[r_corr_cols[1]], 4)
                    row_data[f'DC,W,{tap},C-A'] = round(row[r_corr_cols[2]], 4)
                found_any = True
        except: pass

    sec_sheet = next((s for s in xls.sheet_names if 'DC Winding Resistance X' in s or 'DC Winding Resistance Sec' in s), None)
    if sec_sheet:
        try:
            secdc_df = xls.parse(sec_sheet, header=17)
            phase_A_idx = next((i for i, col in enumerate(secdc_df.columns) if any(k in str(col) for k in ['A (X1', 'A (a1'])), -1)
            phase_B_idx = next((i for i, col in enumerate(secdc_df.columns) if any(k in str(col) for k in ['B (X2', 'B (b1'])), -1)
            phase_C_idx = next((i for i, col in enumerate(secdc_df.columns) if any(k in str(col) for k in ['C (X3', 'C (c1'])), -1)

            if phase_A_idx == -1:
                for check_row in [0, 1]:
                    for i, val in enumerate(secdc_df.iloc[check_row]):
                        val_s = str(val)
                        if any(k in val_s for k in ['A (X1', 'A (a1']): phase_A_idx = i
                        elif any(k in val_s for k in ['B (X2', 'B (b1']): phase_B_idx = i
                        elif any(k in val_s for k in ['C (X3', 'C (c1']): phase_C_idx = i
                    if phase_A_idx != -1: break

            r_corr_indices = [i for i, val in enumerate(secdc_df.iloc[0]) if 'R corr' in str(val)]

            def get_r_corr_idx(phase_idx, r_corr_list):
                if phase_idx == -1: return None
                valid = [idx for idx in r_corr_list if idx >= phase_idx]
                return valid[0] if valid else None

            idx_A = get_r_corr_idx(phase_A_idx, r_corr_indices)
            idx_B = get_r_corr_idx(phase_B_idx, r_corr_indices)
            idx_C = get_r_corr_idx(phase_C_idx, r_corr_indices)

            if idx_A is None and len(r_corr_indices) >= 1: idx_A = r_corr_indices[0]
            if idx_B is None and len(r_corr_indices) >= 2: idx_B = r_corr_indices[1]
            if idx_C is None and len(r_corr_indices) >= 3: idx_C = r_corr_indices[2]

            data_sec = secdc_df.iloc[1:].copy()
            for key, idx in [('SecDC,W,9,X1-X0', idx_A), ('SecDC,W,9,X2-X0', idx_B), ('SecDC,W,9,X3-X0', idx_C)]:
                if idx is not None:
                    col = secdc_df.columns[idx]
                    val = pd.to_numeric(data_sec[col], errors='coerce').mean() * 1000
                    if not pd.isna(val):
                        row_data[key] = round(val, 4)
            found_any = True
        except: pass

    return row_data, found_any


# ==========================================
# 4. UI Layout
# ==========================================

st.set_page_config(
    page_title="Transformer Dashboard",
    layout="wide",
    page_icon="⚡"
)

st.title("⚡ Transformer Assessment Dashboard")

# Sidebar Menu
menu = [
    "1. Turn Ratio & Excite",
    "2. Single Phase Leakage Impedance",
    "3. 3-Phase Short Circuit Impedance",
    "4. Insulation Power Factor 2WD",
    "5. DC Winding Resistance",
]
choice = st.sidebar.radio("📌 เลือกระบบประมวลผล", menu)
st.sidebar.info("☁️ **ระบบพร้อมใช้งานบน Cloud**\n\nพร้อมดึง Template จากโฟลเดอร์ใน Repository อัตโนมัติ")

# Map choice -> template file & sheet
MODULE_CONFIG = {
    menu[0]: {"file": "Turn ratio &Excite.xlsx",  "sheet": 0},
    menu[1]: {"file": "single A B C.xlsx",         "sheet": "singleA"},
    menu[2]: {"file": "3ph short.xlsx",            "sheet": "3 ph short(1)(9)(17)"},
    menu[3]: {"file": "Insulation test.xlsx",      "sheet": "DF Appent"},
    menu[4]: {"file": "Dynamic Dc resis.xlsx",     "sheet": 0},
}
cfg = MODULE_CONFIG[choice]
t_file = cfg["file"]
s_target = cfg["sheet"]

# File Uploader
raw_files = st.file_uploader(
    f"📥 อัพโหลดไฟล์สำหรับ **{choice.split('.', 1)[1].strip()}**",
    type="xlsx",
    accept_multiple_files=True,
)

# ==========================================
# 5. Processing
# ==========================================

if raw_files and st.button("🚀 เริ่มประมวลผลข้อมูล", type="primary"):

    # ตรวจสอบ Template
    filepath = os.path.join(TEMPLATE_DIR, t_file)
    if not os.path.exists(filepath):
        st.error(f"❌ ไม่พบไฟล์ Template: `{t_file}`\nกรุณาเพิ่มไฟล์ไว้ในโฟลเดอร์: `Template` (บน GitHub)")
        st.stop()

    # โหลด Template
    try:
        df_temp = pd.read_excel(filepath, sheet_name=s_target)
    except Exception as e:
        st.error(f"❌ ไม่สามารถโหลด Template ได้: {e}")
        st.stop()

    new_rows = []
    process_status = []

    progress_bar = st.progress(0)
    total_files = len(raw_files)

    with st.spinner("กำลังดึงข้อมูล..."):
        for file_idx, file in enumerate(raw_files):
            progress_bar.progress((file_idx + 1) / total_files)

            if file.name.startswith("~$"):
                continue

            try:
                xls = pd.ExcelFile(file)
                sn, ed = get_metadata(xls)
                sub, pos = parse_substation_position(file.name)

                row_data = {
                    'pea-number': sn,
                    'substation':  sub,
                    'position':    pos,
                    'Date':        ed,
                }

                success = False
                if choice == menu[0]:
                    row_data['date'] = row_data.pop('Date', ed)
                    row_data, success = process_turn_ratio(xls, row_data)
                elif choice == menu[1]:
                    row_data['date'] = row_data.pop('Date', ed)
                    row_data, success = process_single_phase(xls, row_data, template_cols=normalize_cols(list(df_temp.columns)))
                elif choice == menu[2]:
                    row_data['date'] = row_data.pop('Date', ed)
                    row_data, success = process_3ph_short(xls, row_data)
                elif choice == menu[3]:
                    row_data, success = process_insulation_pf(xls, row_data)
                elif choice == menu[4]:
                    row_data['date'] = row_data.pop('Date', ed)
                    row_data, success = process_dc_resistance(xls, row_data)

                if success and len(row_data) > 4:
                    new_rows.append(row_data)
                    process_status.append({"File": file.name, "Status": "✅ Success", "SN": sn, "Substation": sub, "Date": ed, "Reason": "ดึงข้อมูลสำเร็จ"})
                else:
                    process_status.append({"File": file.name, "Status": "❌ Failed", "SN": sn, "Substation": sub, "Date": ed, "Reason": "ไม่พบหน้าทดสอบหรือดึงข้อมูลไม่สำเร็จ"})

            except Exception as e:
                process_status.append({"File": file.name, "Status": "❌ Failed", "SN": "", "Substation": "", "Date": "", "Reason": str(e)})

    progress_bar.empty()

    # ==========================================
    # 6. แสดงผลและ Export
    # ==========================================

    success_count = sum(1 for s in process_status if "✅" in s["Status"])
    fail_count = len(process_status) - success_count

    col1, col2, col3 = st.columns(3)
    col1.metric("📁 ไฟล์ทั้งหมด", len(raw_files))
    col2.metric("✅ สำเร็จ", success_count, delta=None)
    col3.metric("❌ ล้มเหลว", fail_count, delta=None)

    if new_rows:
        df_new = pd.DataFrame(new_rows)
        template_cols = normalize_cols(list(df_temp.columns))
        df_temp.columns = template_cols
        df_new.columns = normalize_cols(df_new.columns)
        df_new_aligned = df_new.reindex(columns=template_cols)
        df_final = pd.concat([df_temp, df_new_aligned], ignore_index=True)

        st.success(f"✅ ดึงข้อมูลเสร็จสิ้น {len(new_rows)} รายการ")

        with st.expander("🔍 ดูตัวอย่างข้อมูลที่ดึง", expanded=True):
            st.dataframe(df_new_aligned, use_container_width=True)

        out = io.BytesIO()
        sheet_name = str(s_target) if s_target != 0 else "Sheet1"
        with pd.ExcelWriter(out, engine='openpyxl') as wr:
            df_final.to_excel(wr, index=False, sheet_name=sheet_name)
        out.seek(0)
        module_name = choice.split('.', 1)[1].strip().replace(' ', '_')
        st.download_button(
            label=f"📥 ดาวน์โหลดไฟล์ Updated ({module_name})",
            data=out.getvalue(),
            file_name=f"Updated_{t_file}",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("⚠️ ไม่มีข้อมูลที่ดึงได้สำเร็จเลย กรุณาตรวจสอบไฟล์และโครงสร้างข้อมูล")

    st.write("---")
    st.subheader("📊 ตารางสรุปสถานะรายไฟล์")
    status_df = pd.DataFrame(process_status)

    def highlight_status(val):
        if "✅" in str(val): return "background-color: #d4edda; color: #155724;"
        elif "❌" in str(val): return "background-color: #f8d7da; color: #721c24;"
        return ""

    st.dataframe(status_df.style.applymap(highlight_status, subset=["Status"]), use_container_width=True)

elif not raw_files:
    st.info("👆 กรุณาอัพโหลดไฟล์ Excel (.xlsx) เพื่อเริ่มต้นการประมวลผล")
