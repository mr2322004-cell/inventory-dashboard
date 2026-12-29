import io
import re
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي",
    page_icon="📦",
    layout="wide",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
body, .stApp, .stMarkdown {font-family: 'Cairo', sans-serif;}
.stApp {background: #0b1120; color: #e5e7eb; direction: rtl;}
[data-testid="stMetric"] {
    background: #151f32;
    padding: 16px;
    border: 1px solid #29364b;
    border-radius: 14px;
}
</style>
""", unsafe_allow_html=True)

st.title("📦 متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي")
st.caption("تقارير الجرد السنوي المدمجة + معادلة الجرد اليومي المدمج + ملفات الفروقات + تقرير الفوارق الرئيسي + كميات الأسبوع")

main_mode = st.sidebar.radio(
    "📂 الأقسام الرئيسية:",
    [
        "📋 تقارير الجرد السنوي المدمجة",
        "🧮 معادلة الجرد اليومي المدمج",
        "📊 ملفات الفروقات (المخزن والمحل)",
        "⚖️ جرد ومقارنة الفوارق",
        "📦 كميات الأسبوع (حسب المجموعة)",
    ]
)

KNOWN_COL_TOKENS = (
    "code", "barcode", "detail", "systemqty", "actualqty", "difference", "date",
    "صنف", "دفتري", "مجرود", "فعلي", "فرق", "كود", "باركود", "ملاحظ", "وصف", "مجموعة"
)

def clean_code(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"\s+", "", s)
    if s.lower() in ["nan", "none", "null", ""]:
        return ""
    return s

def first_non_empty(series):
    for x in series:
        if pd.notna(x):
            s = str(x).strip()
            if s and s.lower() not in ["nan", "none", "null"]:
                return s
    return ""

def parse_number(val, tol=1e-4):
    if pd.isna(val):
        return 0.0
    s = str(val).strip().replace(",", "").replace("٬", "")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1].strip()
    if s == "" or s.lower() in ["nan", "none", "null", "-"]:
        return 0.0
    try:
        num = float(s)
        if pd.isna(num):
            return 0.0
        return 0.0 if abs(num) < tol else round(num, 3)
    except Exception:
        return 0.0

def smart_num_for_excel(val):
    num = parse_number(val)
    if float(num).is_integer():
        return int(round(num))
    return num

def fmt_num(val):
    v = parse_number(val)
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,.2f}"

def latest_book_value(group_df):
    """يرجع أحدث كمية دفترية بدون جمعها (حسب التاريخ ثم ترتيب السطور/الملفات)."""
    if group_df.empty:
        return 0.0
    work = group_df.copy()
    work["_row_order"] = range(len(work))
    if "التاريخ" in work.columns and work["التاريخ"].astype(str).str.strip().ne("").any():
        work["_dt"] = pd.to_datetime(work["التاريخ"], errors="coerce")
        work = work.sort_values(by=["_dt", "_row_order"], ascending=[True, True], na_position="first")
    else:
        work = work.sort_values(by="_row_order", ascending=True)

    vals = [parse_number(v) for v in work["الكمية الدفترية"].tolist()]
    for v in reversed(vals):
        if abs(v) > 1e-9:
            return v
    return vals[-1] if vals else 0.0

def latest_book_from_pair(shop_val, wh_val):
    """لا يجمع دفتري المحل والمخزن؛ يأخذ أحدث/أعلى قيمة غير صفرية متاحة."""
    s_num = parse_number(shop_val)
    w_num = parse_number(wh_val)
    if abs(w_num) > 1e-9 and abs(s_num) <= 1e-9:
        return w_num
    if abs(s_num) > 1e-9 and abs(w_num) <= 1e-9:
        return s_num
    return s_num if abs(s_num) > 1e-9 else w_num

def extract_prefix_code(detail):
    if pd.isna(detail):
        return ""
    s = str(detail).strip()
    if " - " in s:
        s = s.split(" - ", 1)[0].strip()
    elif "-" in s:
        s = s.split("-", 1)[0].strip()
    return clean_code(s)

@st.cache_data(show_spinner=False)
def read_sheet_bytes(file_name: str, file_bytes: bytes):
    bio = io.BytesIO(file_bytes)
    name = file_name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(bio, encoding="utf-8-sig", dtype=str).dropna(how="all").reset_index(drop=True)
        cols_lower = " ".join(str(c).strip().lower() for c in df.columns)
        if not df.empty and any(tok in cols_lower for tok in KNOWN_COL_TOKENS):
            df.columns = [str(c).strip() if str(c).strip() else f"عمود_{i+1}" for i, c in enumerate(df.columns)]
            return df
        bio.seek(0)
        raw = pd.read_csv(bio, encoding="utf-8-sig", header=None, dtype=str).dropna(how="all").reset_index(drop=True)
        if raw.empty:
            return pd.DataFrame()
        raw.columns = [str(x).strip() if pd.notna(x) and str(x).strip() else f"عمود_{i+1}" for i, x in enumerate(raw.iloc[0])]
        return raw.iloc[1:].dropna(how="all").reset_index(drop=True)

    xls = pd.ExcelFile(bio)
    bio.seek(0)
    raw = pd.read_excel(bio, sheet_name=xls.sheet_names[0], header=None, dtype=str).dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return pd.DataFrame()
    headers = [str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"عمود_{i+1}" for i, x in enumerate(raw.iloc[0])]
    df = raw.iloc[1:].copy()
    df.columns = headers
    return df.dropna(how="all").reset_index(drop=True)

def find_col(df, candidates):
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        c_low = cand.lower()
        if c_low in lower_map:
            return lower_map[c_low]
    for cand in candidates:
        c_low = cand.lower()
        match = next((orig for low, orig in lower_map.items() if c_low in low), None)
        if match:
            return match
    return None

def find_detail_column(df):
    col = find_col(df, ["detail", "اسم الصنف", "الصنف", "الوصف", "البيان", "اسم المنتج", "المنتج"])
    if col:
        return col
    best_col, best_score = df.columns[0], -1
    for c in df.columns:
        sample = df[c].dropna().astype(str).head(50)
        score = sum(1 for v in sample if re.search(r"[أ-يA-Za-z]", v))
        if score > best_score:
            best_score, best_col = score, c
    return best_col

@st.cache_data(show_spinner=False)
def load_groups_map_cached(file_name: str, file_bytes: bytes):
    df = read_sheet_bytes(file_name, file_bytes)
    if df.empty:
        return {}
    code_col = find_col(df, ["الكود", "كود صنف", "رمز الصنف", "code", "كود"]) or df.columns[0]
    grp_col = find_col(df, ["وصف المجموعة", "المجموعة", "group"]) or df.columns[-1]
    codes = df[code_col].apply(clean_code)
    groups = df[grp_col].fillna("غير مصنف").astype(str).str.strip()
    mapping = {}
    for c, g in zip(codes, groups):
        if c and c not in mapping:
            mapping[c] = g if g else "غير مصنف"
    return mapping

def load_counted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = find_detail_column(df)
        code_col = find_col(df, ["code", "كود صنف", "رمز الصنف", "الكود"])
        barcode_col = find_col(df, ["barcode", "الباركود", "كود"])
        book_col = find_col(df, ["systemqty", "إجمالي الدفتري", "دفتري", "الكمية الدفترية", "كمية الدفتريه", "النظام"])
        act_col = find_col(df, ["actualqty", "إجمالي الفعلي", "مجرود", "فعلي", "الكمية المجرودة", "الفعلي"])
        diff_col = find_col(df, ["difference", "الفرق (دفتري - فعلي)", "فرق", "فرق الجرد"])
        date_col = find_col(df, ["date", "التاريخ"])

        raw_detail = df[detail_col].fillna("").astype(str).str.strip()
        code_series = df[code_col].apply(clean_code) if code_col else pd.Series([""] * len(df), index=df.index)
        prefix_series = [c if c else extract_prefix_code(d) for c, d in zip(code_series, raw_detail)]
        barcode_series = df[barcode_col].apply(clean_code) if barcode_col else pd.Series([""] * len(df), index=df.index)

        book_series = df[book_col].apply(parse_number) if book_col else pd.Series([0.0] * len(df), index=df.index)
        if act_col:
            act_series = df[act_col].apply(parse_number)
        elif diff_col:
            act_series = (book_series - df[diff_col].apply(parse_number)).apply(parse_number)
        else:
            act_series = pd.Series([0.0] * len(df), index=df.index)

        diff_series = df[diff_col].apply(parse_number) if diff_col else (book_series - act_series).apply(parse_number)

        out = pd.DataFrame()
        out["الصنف"] = raw_detail
        out["كود صنف"] = prefix_series
        out["الباركود"] = barcode_series
        out["المفتاح"] = [p if p else (b if b else clean_code(d)) for p, b, d in zip(prefix_series, barcode_series, raw_detail)]
        out["الكمية الدفترية"] = book_series
        out["الكمية المجرودة"] = act_series
        out["الفرق (دفتري - فعلي)"] = diff_series
        out["التاريخ"] = df[date_col].fillna("").astype(str).str.strip() if date_col else ""
        out["الجهة"] = location_label
        out["الملف"] = f.name
        out = out[out["المفتاح"] != ""].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["المفتاح", "كود صنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "التاريخ", "الجهة", "الملف"])
    return pd.concat(frames, ignore_index=True)

def agg_counted(raw_df):
    cols = ["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة"]
    if raw_df.empty:
        return pd.DataFrame(columns=cols)

    records = []
    for key, grp in raw_df.groupby("المفتاح", sort=False):
        book_v = latest_book_value(grp)
        act_v = parse_number(grp["الكمية المجرودة"].sum())
        diff_v = parse_number(book_v - act_v)
        records.append({
            "كود صنف": first_non_empty(grp["كود صنف"]) or key,
            "الصنف": first_non_empty(grp["الصنف"]),
            "الكمية الدفترية": smart_num_for_excel(book_v),
            "الكمية المجرودة": smart_num_for_excel(act_v),
            "الفرق (دفتري - فعلي)": smart_num_for_excel(diff_v),
            "الحالة": "فقد" if diff_v > 0 else ("زيادة" if diff_v < 0 else "مظبوط"),
        })
    agg = pd.DataFrame(records)[cols]
    return agg.sort_values(by="الفرق (دفتري - فعلي)", ascending=False).reset_index(drop=True)

def load_uncounted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = find_detail_column(df)
        code_col = find_col(df, ["code", "كود صنف", "رمز الصنف"])
        book_col = find_col(df, ["systemqty", "دفتري", "الكمية الدفترية"]) or (df.columns[1] if len(df.columns) > 1 else None)
        act_col = find_col(df, ["actualqty", "مجرود", "فعلي"])
        note_col = find_col(df, ["ملاحظ", "date", "التاريخ"])

        out = pd.DataFrame()
        out["كود صنف"] = [
            clean_code(df.loc[i, code_col]) if code_col and clean_code(df.loc[i, code_col]) else extract_prefix_code(df.loc[i, detail_col])
            for i in df.index
        ]
        out["الصنف"] = df[detail_col].fillna("").astype(str).str.strip()
        out["الكمية الدفترية"] = df[book_col].apply(smart_num_for_excel) if book_col else 0
        out["الكمية المجرودة"] = df[act_col].apply(smart_num_for_excel) if act_col else 0
        out["الفرق (دفتري - فعلي)"] = [
            smart_num_for_excel(parse_number(b) - parse_number(a))
            for b, a in zip(out["الكمية الدفترية"], out["الكمية المجرودة"])
        ]
        out["الحالة"] = "لم يجرد"
        out["ملاحظات"] = df[note_col].fillna("").astype(str).str.strip() if note_col else ""
        out["الجهة"] = location_label
        out = out[(out["الصنف"] != "") & (out["كود صنف"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة", "ملاحظات", "الجهة"])
    return pd.concat(frames, ignore_index=True)

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    header_fill = PatternFill("solid", fgColor="1E293B")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    num_tokens = ("كمية", "دفتري", "مجرود", "فعلي", "فرق", "مجموع", "مرات", "عدد")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df_sheet in sheets_dict.items():
            sheet_name = str(name)[:31]
            df_sheet.to_excel(writer, index=False, sheet_name=sheet_name)
            ws = writer.sheets[sheet_name]
            ws.views.sheetView[0].rightToLeft = True
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(max(ws.max_column, 1))}{max(ws.max_row, 1)}"

            for c_idx in range(1, ws.max_column + 1):
                h_cell = ws.cell(row=1, column=c_idx)
                h_cell.fill = header_fill
                h_cell.font = header_font
                h_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                h_cell.border = border
                h_text = str(h_cell.value or "").lower()
                is_num_col = any(tok in h_text for tok in num_tokens)

                max_len = len(str(h_cell.value or ""))
                for r_idx in range(2, ws.max_row + 1):
                    cell = ws.cell(row=r_idx, column=c_idx)
                    cell.font = body_font
                    cell.border = border
                    if r_idx % 2 == 1:
                        cell.fill = zebra_fill
                    if is_num_col and isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0" if isinstance(cell.value, int) else "#,##0.###"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                    val_len = len(str(cell.value or ""))
                    if val_len > max_len:
                        max_len = val_len
                ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 14), 48)
            ws.row_dimensions[1].height = 26
    return output.getvalue()

def render_table(df):
    col_cfg = {}
    if "الصنف" in df.columns:
        col_cfg["الصنف"] = st.column_config.TextColumn("الصنف", width="large")
    st.dataframe(df, use_container_width=True, hide_index=True, column_config=col_cfg)

# ---------------------------------------------------------
# 1. تقارير الجرد السنوي المدمجة
# ---------------------------------------------------------
if main_mode == "📋 تقارير الجرد السنوي المدمجة":
    st.subheader("📋 تقارير الجرد السنوي المدمجة (المحل + المخزن + غير المجرودة)")
    tab_up1, tab_up2, tab_up3 = st.tabs(["🏪 شيتات المحل والمخزن", "🚫 مواد لم تُجرد (المحل)", "🚫 مواد لم تُجرد (المخزن)"])
    with tab_up1:
        c1, c2 = st.columns(2)
        shop_files = c1.file_uploader("🏪 ارفع شيتات جرد المحل (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_shop")
        wh_files = c2.file_uploader("🏭 ارفع شيتات جرد المخزن (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_wh")
    with tab_up2:
        un_shop_files = st.file_uploader("🚫 ارفع ملفات المواد التي لم تُجرد بالمحل:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_un_shop")
    with tab_up3:
        un_wh_files = st.file_uploader("🚫 ارفع ملفات المواد التي لم تُجرد بالمخزن:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_un_wh")

    if shop_files or wh_files or un_shop_files or un_wh_files:
        shop_agg = agg_counted(load_counted_files(shop_files, "المحل"))
        wh_agg = agg_counted(load_counted_files(wh_files, "المخزن"))
        merged = pd.merge(
            shop_agg[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة"]].rename(columns={"الكمية الدفترية": "دفتري المحل", "الكمية المجرودة": "فعلي المحل"}),
            wh_agg[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة"]].rename(columns={"الكمية الدفترية": "دفتري المخزن", "الكمية المجرودة": "فعلي المخزن"}),
            on="كود صنف", how="outer"
        )
        merged["الصنف"] = [first_non_empty([a, b]) for a, b in zip(merged["الصنف_x"], merged["الصنف_y"])]
        for col in ["دفتري المحل", "فعلي المحل", "دفتري المخزن", "فعلي المخزن"]:
            merged[col] = merged[col].fillna(0).apply(smart_num_for_excel)
        merged["الكمية الدفترية"] = [
            smart_num_for_excel(latest_book_from_pair(s, w))
            for s, w in zip(merged["دفتري المحل"], merged["دفتري المخزن"])
        ]
        merged["الكمية المجرودة"] = [smart_num_for_excel(a + b) for a, b in zip(merged["فعلي المحل"], merged["فعلي المخزن"])]
        merged["الفرق (دفتري - فعلي)"] = [smart_num_for_excel(a - b) for a, b in zip(merged["الكمية الدفترية"], merged["الكمية المجرودة"])]
        merged["الحالة"] = merged["الفرق (دفتري - فعلي)"].apply(lambda x: "فقد" if x > 0 else ("زيادة" if x < 0 else "مظبوط"))
        merged = merged.sort_values(by="الفرق (دفتري - فعلي)", ascending=False).reset_index(drop=True)

        un_shop = load_uncounted_files(un_shop_files, "المحل")
        un_wh = load_uncounted_files(un_wh_files, "المخزن")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("إجمالي الدفتري (مدمج)", fmt_num(merged["الكمية الدفترية"].sum()))
        m2.metric("إجمالي الفعلي (مدمج)", fmt_num(merged["الكمية المجرودة"].sum()))
        m3.metric("صافي الفرق (دفتري - فعلي)", fmt_num(merged["الفرق (دفتري - فعلي)"].sum()))
        m4.metric("عدد الأصناف المدمجة", f"{len(merged):,}")

        comb_view = merged[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة", "دفتري المحل", "فعلي المحل", "دفتري المخزن", "فعلي المخزن"]]
        comb_export = comb_view[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة"]]

        t_comb, t_shop, t_wh, t_un_s, t_un_w = st.tabs(["⚖️ المدمج", "🏪 المحل", "🏭 المخزن", "🚫 غير مجرودة - المحل", "🚫 غير مجرودة - المخزن"])
        with t_comb: render_table(comb_view)
        with t_shop: render_table(shop_agg)
        with t_wh: render_table(wh_agg)
        with t_un_s: render_table(un_shop)
        with t_un_w: render_table(un_wh)

        st.download_button(
            "📥 تحميل تقرير الجرد السنوي المدمج (Excel)",
            convert_multi_sheets_to_excel({
                "المدمج_المحل_والمخزن": comb_export,
                "المحل_مجمع": shop_agg,
                "المخزن_مجمع": wh_agg,
                "غير_مجرودة_المحل": un_shop[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة", "ملاحظات"]],
                "غير_مجرودة_المخزن": un_wh[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "الحالة", "ملاحظات"]],
            }),
            "تقرير_الجرد_السنوي_المدمج.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 اختر التبويب المناسب بالأعلى وارفع الشيتات لبدء الدمج.")

# ---------------------------------------------------------
# 2. معادلة الجرد اليومي المدمج (بدون كمية دفترية)
# ---------------------------------------------------------
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج")
    eq_files = st.file_uploader(
        "📁 ارفع ملفات الجرد اليومي (يقبل ملف أو أكثر):",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="eq_files",
    )
    if eq_files:
        raw_eq = load_counted_files(eq_files, "الجرد اليومي")
        rows_eq = []
        for key, grp in raw_eq.groupby("المفتاح", sort=False):
            act_v = parse_number(grp["الكمية المجرودة"].sum())
            has_diff = "الفرق (دفتري - فعلي)" in grp.columns and grp["الفرق (دفتري - فعلي)"].notna().any()
            diff_v = parse_number(grp["الفرق (دفتري - فعلي)"].sum()) if has_diff else parse_number(-act_v)
            rows_eq.append({
                "كود صنف": first_non_empty(grp["كود صنف"]) or key,
                "الصنف": first_non_empty(grp["الصنف"]),
                "الكمية المجرودة": smart_num_for_excel(act_v),
                "الفرق": smart_num_for_excel(diff_v),
                "الحالة": "فقد" if diff_v > 0 else ("زيادة" if diff_v < 0 else "مظبوط"),
            })
        agg_eq = pd.DataFrame(rows_eq, columns=["كود صنف", "الصنف", "الكمية المجرودة", "الفرق", "الحالة"])
        agg_eq = agg_eq.sort_values(by="الفرق", ascending=False).reset_index(drop=True)

        c1, c2, c3 = st.columns(3)
        c1.metric("عدد الأصناف", f"{len(agg_eq):,}")
        c2.metric("إجمالي المجرود", fmt_num(agg_eq["الكمية المجرودة"].sum()))
        c3.metric("إجمالي الفرق", fmt_num(agg_eq["الفرق"].sum()))

        loss_df = agg_eq[agg_eq["الفرق"] > 0]
        gain_df = agg_eq[agg_eq["الفرق"] < 0]
        zero_df = agg_eq[agg_eq["الفرق"] == 0]
        t_all, t_loss, t_gain, t_zero = st.tabs(["📋 الكل", "📉 الفقد", "➕ الزيادة", "✅ المظبوط"])
        with t_all: render_table(agg_eq)
        with t_loss: render_table(loss_df)
        with t_gain: render_table(gain_df)
        with t_zero: render_table(zero_df)

        st.download_button(
            "📥 تحميل تقرير الجرد اليومي المدمج (Excel)",
            convert_multi_sheets_to_excel({"الكل": agg_eq, "الفقد": loss_df, "الزيادة": gain_df, "المظبوط": zero_df}),
            "تقرير_الجرد_اليومي_المدمج.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 ارفع ملفات الجرد اليومي لعرض النتائج بالعربي.")

# ---------------------------------------------------------
# 3. ملفات الفروقات (المخزن والمحل)
# ---------------------------------------------------------
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (تقرير مستقل لكل جهة)")
    report_target = st.radio("اختر التقرير المطلوب فتحه:", ["🏭 تقرير فروقات المخزن", "🏪 تقرير فروقات المحل"], horizontal=True)
    files_key = "var_wh_only" if "المخزن" in report_target else "var_shop_only"
    loc_label = "المخزن" if "المخزن" in report_target else "المحل"
    up_files = st.file_uploader(f"📁 ارفع ملفات فروقات {loc_label}:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key=files_key)
    if up_files:
        df_loc = agg_counted(load_counted_files(up_files, loc_label))
        c1, c2, c3 = st.columns(3)
        c1.metric(f"أصناف {loc_label}", f"{len(df_loc):,}")
        c2.metric("إجمالي الدفتري", fmt_num(df_loc["الكمية الدفترية"].sum()))
        c3.metric("الفرق (دفتري - فعلي)", fmt_num(df_loc["الفرق (دفتري - فعلي)"].sum()))
        sub1, sub2, sub3 = st.tabs(["📋 الكل", "📉 الفقد", "➕ الزيادة"])
        with sub1: render_table(df_loc)
        with sub2: render_table(df_loc[df_loc["الفرق (دفتري - فعلي)"] > 0])
        with sub3: render_table(df_loc[df_loc["الفرق (دفتري - فعلي)"] < 0])
        st.download_button(
            f"📥 تحميل تقرير فروقات {loc_label} (Excel)",
            convert_multi_sheets_to_excel({
                f"{loc_label}_الكل": df_loc,
                f"{loc_label}_الفقد": df_loc[df_loc["الفرق (دفتري - فعلي)"] > 0],
                f"{loc_label}_الزيادة": df_loc[df_loc["الفرق (دفتري - فعلي)"] < 0],
            }),
            f"تقرير_فروقات_{loc_label}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info(f"👈 ارفع ملفات فروقات {loc_label} لعرض خاناته.")

# ---------------------------------------------------------
# 4. جرد ومقارنة الفوارق (تقرير الفوارق الرئيسي)
# ---------------------------------------------------------
elif main_mode == "⚖️ جرد ومقارنة الفوارق":
    st.subheader("⚖️ تقرير الفوارق الرئيسي (متابعة المشاكل وتقارير الأسبوع)")
    col_main, col_week = st.columns(2)
    with col_main:
        main_diff_file = st.file_uploader("📄 1. شيت الفوارق الرئيسي (المشاكل):", type=["xlsx", "xls", "csv"], accept_multiple_files=False, key="main_diff_sheet")
    with col_week:
        week_report_files = st.file_uploader("🗂️ 2. شيتات تقارير الأسبوع (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="week_diff_sheets")

    resolve_mode = st.radio(
        "اعتبار المشكلة «تم حلها» عند:",
        ["ظهور الصنف في تقارير الأسبوع مع فرق = 0 (أو تطابق)", "مجرد ظهور الصنف في تقارير الأسبوع بأي كمية"],
        horizontal=True,
        key="resolve_mode_radio"
    )

    if main_diff_file and week_report_files:
        df_main = agg_counted(load_counted_files([main_diff_file], "الفوارق الرئيسي"))
        df_week = agg_counted(load_counted_files(week_report_files, "تقارير الأسبوع"))
        merged_tracker = pd.merge(
            df_main,
            df_week[["كود صنف", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)"]].rename(
                columns={"الصنف": "صنف الأسبوع", "الكمية الدفترية": "دفتري الأسبوع", "الكمية المجرودة": "مجرود الأسبوع", "الفرق (دفتري - فعلي)": "فرق الأسبوع"}
            ),
            on="كود صنف", how="left"
        )
        merged_tracker["الصنف"] = [first_non_empty([a, b]) for a, b in zip(merged_tracker["الصنف"], merged_tracker["صنف الأسبوع"])]
        merged_tracker = merged_tracker.drop(columns=["صنف الأسبوع"])
        merged_tracker["مرات الظهور بالأسبوع"] = merged_tracker["فرق الأسبوع"].notna().astype(int)
        merged_tracker["فرق الأسبوع"] = merged_tracker["فرق الأسبوع"].apply(lambda x: smart_num_for_excel(x) if pd.notna(x) else None)

        if resolve_mode.startswith("ظهور الصنف"):
            is_resolved = (merged_tracker["مرات الظهور بالأسبوع"] > 0) & (merged_tracker["فرق الأسبوع"].fillna(999999).abs() < 1e-4)
        else:
            is_resolved = merged_tracker["مرات الظهور بالأسبوع"] > 0

        merged_tracker["حالة المتابعة"] = is_resolved.map(lambda ok: "تم الحل" if ok else "لسه مخلصش")
        df_pending = merged_tracker[merged_tracker["حالة المتابعة"] == "لسه مخلصش"].copy()
        df_resolved = merged_tracker[merged_tracker["حالة المتابعة"] == "تم الحل"].copy()

        m1, m2, m3 = st.columns(3)
        m1.metric("إجمالي مشاكل الشيت الرئيسي", f"{len(merged_tracker):,}")
        m2.metric("الناقص / لسه مخلصش", f"{len(df_pending):,}")
        m3.metric("تم حلها / تسويتها", f"{len(df_resolved):,}")

        tab_pending, tab_resolved, tab_all_track = st.tabs(["⏳ الناقص (لسه مخلصش)", "✅ تم حلها / تسويتها", "📋 التقرير الرئيسي الكامل"])
        with tab_pending: render_table(df_pending)
        with tab_resolved: render_table(df_resolved)
        with tab_all_track: render_table(merged_tracker)

        st.download_button(
            "📥 تحميل تقرير الفوارق الرئيسي (Excel)",
            convert_multi_sheets_to_excel({"الناقص_لسه_مخلصش": df_pending, "تم_حلها": df_resolved, "التقرير_الرئيسي_الكامل": merged_tracker}),
            "تقرير_الفوارق_الرئيسي.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 ارفع شيت الفوارق الرئيسي في الخانة الأولى، وشيتات تقارير الأسبوع في الخانة الثانية.")

# ---------------------------------------------------------
# 5. كميات الأسبوع (حسب المجموعة) — مبسّط: صنف + مجموعة + فرق + مجموع المجموعة
# ---------------------------------------------------------
else:
    st.subheader("📦 كميات الأسبوع (الصنف والمجموعة حسب شيت المجموعات)")
    st.caption("مطابقة الكود مع شيت المجموعات لاستخراج المجموعة، وعرض الصنف والفرق ومجموع الفرق للمجموعة.")

    c_grp, c_diff = st.columns(2)
    with c_grp:
        group_file = st.file_uploader("🗂️ شيت المجموعات (مجمو.xlsx):", type=["xlsx", "xls", "csv"], accept_multiple_files=False, key="wk_group_file")
    with c_diff:
        diff_files = st.file_uploader("📄 شيتات الفوارق / الأسبوع (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="wk_diff_files")

    if group_file and diff_files:
        code_to_group = load_groups_map_cached(group_file.name, group_file.getvalue())
        raw_df = load_counted_files(diff_files, "كميات الأسبوع")

        if raw_df.empty:
            st.warning("لم يتم العثور على بيانات صالحة في شيتات الفوارق.")
        else:
            raw_df["المجموعة"] = raw_df["كود صنف"].map(code_to_group).fillna("غير مصنف")

            items_rows = []
            for key, grp in raw_df.groupby("المفتاح", sort=False):
                if "الفرق (دفتري - فعلي)" in grp.columns and not grp["الفرق (دفتري - فعلي)"].isna().all():
                    diff_v = parse_number(grp["الفرق (دفتري - فعلي)"].sum())
                else:
                    book_v = latest_book_value(grp)
                    act_v = parse_number(grp["الكمية المجرودة"].sum())
                    diff_v = parse_number(book_v - act_v)

                items_rows.append({
                    "كود صنف": first_non_empty(grp["كود صنف"]) or key,
                    "الصنف": first_non_empty(grp["الصنف"]),
                    "المجموعة": first_non_empty(grp["المجموعة"]) or "غير مصنف",
                    "الفرق": smart_num_for_excel(diff_v),
                })

            items_df = pd.DataFrame(items_rows)

            group_summary = (
                items_df.groupby("المجموعة", as_index=False)
                .agg(
                    عدد_الأصناف=("كود صنف", "count"),
                    مجموع_الفرق=("الفرق", "sum"),
                )
                .sort_values(by="مجموع_الفرق", ascending=False)
                .reset_index(drop=True)
            )
            group_summary["مجموع_الفرق"] = group_summary["مجموع_الفرق"].apply(smart_num_for_excel)
            grp_total_map = dict(zip(group_summary["المجموعة"], group_summary["مجموع_الفرق"]))

            items_df["مجموع الفرق للمجموعة"] = items_df["المجموعة"].map(grp_total_map).apply(smart_num_for_excel)
            items_df = items_df[
                ["كود صنف", "الصنف", "المجموعة", "الفرق", "مجموع الفرق للمجموعة"]
            ].sort_values(by=["مجموع الفرق للمجموعة", "الفرق"], ascending=[False, False]).reset_index(drop=True)

            matched_count = int((items_df["المجموعة"] != "غير مصنف").sum())
            m1, m2, m3 = st.columns(3)
            m1.metric("عدد الأصناف", f"{len(items_df):,}")
            m2.metric("مطابق مع المجموعات", f"{matched_count:,}")
            m3.metric("إجمالي الفرق", fmt_num(items_df["الفرق"].sum()))

            selected_group = st.selectbox("فلترة حسب المجموعة:", ["الكل"] + group_summary["المجموعة"].tolist())
            view_df = items_df if selected_group == "الكل" else items_df[items_df["المجموعة"] == selected_group]

            t_items, t_groups = st.tabs(["📋 الصنف والمجموعة", "🗂️ ملخص المجموعات"])
            with t_items:
                render_table(view_df)
            with t_groups:
                render_table(group_summary)

            st.download_button(
                "📥 تحميل تقرير كميات الأسبوع (Excel)",
                convert_multi_sheets_to_excel({
                    "الصنف_والمجموعة": items_df,
                    "ملخص_المجموعات": group_summary,
                }),
                "تقرير_كميات_الأسبوع_حسب_المجموعة.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    else:
        st.info("👈 ارفع شيت المجموعات (`مجمو.xlsx`) وشيت الفوارق (`شيت فوارق.xlsx`) لبدء المطابقة.")
