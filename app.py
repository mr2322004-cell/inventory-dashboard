import io
import re
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي",
    page_icon="📦",
    layout="wide",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
html, body, [class*="css"] {font-family: 'Cairo', sans-serif; direction: rtl;}
.stApp {background: #0b1120; color: #e5e7eb;}
[data-testid="stMetric"] {
    background: #151f32;
    padding: 16px;
    border: 1px solid #29364b;
    border-radius: 14px;
}
</style>
""", unsafe_allow_html=True)

st.title("📦 متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي")
st.caption("تقارير الجرد السنوي المدمجة + معادلة الجرد اليومي المدمج + ملفات الفروقات + تقرير الفوارق الرئيسي")

main_mode = st.sidebar.radio(
    "📂 الأقسام الرئيسية:",
    [
        "📋 تقارير الجرد السنوي المدمجة",
        "🧮 معادلة الجرد اليومي المدمج",
        "📊 ملفات الفروقات (المخزن والمحل)",
        "⚖️ جرد ومقارنة الفوارق",
    ]
)

KNOWN_COL_TOKENS = (
    "code", "barcode", "detail", "systemqty", "actualqty", "difference", "date",
    "صنف", "دفتري", "مجرود", "فعلي", "فرق", "كود", "باركود", "ملاحظ"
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

def latest_book_value(group_df):
    """يرجع أحدث كمية دفترية بدون جمعها (حسب التاريخ إن وجد، وإلا آخر سطر)."""
    if group_df.empty:
        return 0.0
    work = group_df.copy()
    if "التاريخ" in work.columns and work["التاريخ"].astype(str).str.strip().ne("").any():
        parsed_dt = pd.to_datetime(work["التاريخ"], errors="coerce")
        work["_dt"] = parsed_dt
        work = work.sort_values(by=["_dt"], ascending=True, na_position="first")
    vals = work["الكمية الدفترية"].tolist()
    for v in reversed(vals):
        num = parse_number(v)
        if num != 0.0 or v == 0.0:
            return num
    return 0.0

def extract_prefix_code(detail):
    if pd.isna(detail):
        return ""
    s = str(detail).strip()
    if " - " in s:
        s = s.split(" - ", 1)[0].strip()
    elif "-" in s:
        s = s.split("-", 1)[0].strip()
    return clean_code(s)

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

def fmt_num(val):
    v = parse_number(val)
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,.2f}"

@st.cache_data(show_spinner=False)
def read_sheet_bytes(file_name: str, file_bytes: bytes):
    bio = io.BytesIO(file_bytes)
    name = file_name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(bio, encoding="utf-8-sig", dtype=str)
        df = df.dropna(how="all").reset_index(drop=True)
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
    col = find_col(df, ["detail", "اسم الصنف", "الصنف", "البيان", "الوصف", "اسم المنتج", "المنتج"])
    if col:
        return col
    best_col, best_score = df.columns[0], -1
    for c in df.columns:
        sample = df[c].dropna().astype(str).head(50)
        score = sum(1 for v in sample if re.search(r"[أ-يA-Za-z]", v))
        if score > best_score:
            best_score, best_col = score, c
    return best_col

def load_counted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = find_detail_column(df)
        code_col = find_col(df, ["code", "رمز الصنف"])
        barcode_col = find_col(df, ["barcode", "الباركود", "الكود", "كود"])
        book_col = find_col(df, ["systemqty", "دفتري", "الكمية الدفترية", "كمية الدفتريه", "النظام"])
        act_col = find_col(df, ["actualqty", "مجرود", "فعلي", "الكمية المجرودة", "الفعلي"])
        diff_col = find_col(df, ["difference", "فرق", "فرق الجرد"])
        date_col = find_col(df, ["date", "التاريخ"])

        raw_detail = df[detail_col].fillna("").astype(str).str.strip()
        code_series = df[code_col].apply(clean_code) if code_col else pd.Series([""] * len(df), index=df.index)
        prefix_series = [
            c if c else extract_prefix_code(d)
            for c, d in zip(code_series, raw_detail)
        ]
        barcode_series = df[barcode_col].apply(clean_code) if barcode_col else pd.Series([""] * len(df), index=df.index)

        if book_col:
            book_series = df[book_col].apply(parse_number)
        else:
            book_series = pd.Series([0.0] * len(df), index=df.index)

        if act_col:
            act_series = df[act_col].apply(parse_number)
        elif diff_col:
            diff_vals = df[diff_col].apply(parse_number)
            act_series = (book_series - diff_vals).apply(parse_number)
        else:
            act_series = pd.Series([0.0] * len(df), index=df.index)

        out = pd.DataFrame()
        out["الصنف"] = raw_detail
        out["رمز الصنف"] = prefix_series
        out["الباركود"] = barcode_series
        out["المفتاح"] = [
            p if p else (b if b else clean_code(d))
            for p, b, d in zip(prefix_series, barcode_series, raw_detail)
        ]
        out["الكمية الدفترية"] = book_series
        out["الكمية المجرودة"] = act_series
        out["التاريخ"] = df[date_col].fillna("").astype(str).str.strip() if date_col else ""
        out["الجهة"] = location_label
        out["الملف"] = f.name
        out = out[out["المفتاح"] != ""].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["المفتاح", "رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "التاريخ", "الجهة", "الملف"])
    return pd.concat(frames, ignore_index=True)

def agg_counted(raw_df):
    cols = ["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور", "الحالة"]
    if raw_df.empty:
        return pd.DataFrame(columns=cols)

    records = []
    for key, grp in raw_df.groupby("المفتاح", sort=False):
        records.append({
            "رمز الصنف": first_non_empty(grp["رمز الصنف"]) or key,
            "الباركود": first_non_empty(grp["الباركود"]),
            "الصنف": first_non_empty(grp["الصنف"]),
            "الكمية الدفترية": latest_book_value(grp),
            "الكمية المجرودة": parse_number(grp["الكمية المجرودة"].sum()),
            "عدد السطور": int(len(grp)),
        })
    agg = pd.DataFrame(records)
    agg["الفرق (دفتري - فعلي)"] = (agg["الكمية الدفترية"] - agg["الكمية المجرودة"]).apply(parse_number)
    agg["الحالة"] = agg["الفرق (دفتري - فعلي)"].apply(
        lambda x: "فقد (عجز)" if x > 0 else ("زيادة" if x < 0 else "مظبوط")
    )
    agg = agg[cols]
    return agg.sort_values(by="الفرق (دفتري - فعلي)", ascending=False).reset_index(drop=True)

def load_uncounted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = find_detail_column(df)
        code_col = find_col(df, ["code", "رمز الصنف"])
        barcode_col = find_col(df, ["barcode", "الباركود", "الكود", "كود"])
        book_col = find_col(df, ["systemqty", "دفتري", "الكمية الدفترية"]) or (df.columns[1] if len(df.columns) > 1 else None)
        act_col = find_col(df, ["actualqty", "مجرود", "فعلي"])
        note_col = find_col(df, ["ملاحظ", "date", "التاريخ"])

        out = pd.DataFrame()
        out["الجهة"] = location_label
        out["رمز الصنف"] = [
            clean_code(df.loc[i, code_col]) if code_col and clean_code(df.loc[i, code_col]) else extract_prefix_code(df.loc[i, detail_col])
            for i in df.index
        ]
        out["الباركود"] = df[barcode_col].apply(clean_code) if barcode_col else ""
        out["الصنف"] = df[detail_col].fillna("").astype(str).str.strip()
        out["الكمية المرجعية"] = df[book_col].apply(parse_number) if book_col else 0.0
        out["الكمية المجرودة"] = df[act_col].apply(parse_number) if act_col else 0.0
        out["ملاحظات"] = df[note_col].fillna("").astype(str).str.strip() if note_col else ""
        out["الملف"] = f.name
        out = out[(out["الصنف"] != "") & (out["رمز الصنف"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["الجهة", "رمز الصنف", "الباركود", "الصنف", "الكمية المرجعية", "الكمية المجرودة", "ملاحظات", "الملف"])
    return pd.concat(frames, ignore_index=True)

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df_sheet in sheets_dict.items():
            df_sheet.to_excel(writer, index=False, sheet_name=str(name)[:31])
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
    st.caption("المجرود يُجمع + الدفترية لا تُجمع (أحدث قيمة لكل جهة) | الفرق = الدفتري - الفعلي")

    tab_up1, tab_up2, tab_up3 = st.tabs([
        "🏪 شيتات المحل والمخزن",
        "🚫 مواد لم تُجرد (المحل)",
        "🚫 مواد لم تُجرد (المخزن)",
    ])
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
            shop_agg[["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة"]].rename(
                columns={"الكمية الدفترية": "دفتري المحل", "الكمية المجرودة": "فعلي المحل"}
            ),
            wh_agg[["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة"]].rename(
                columns={"الكمية الدفترية": "دفتري المخزن", "الكمية المجرودة": "فعلي المخزن"}
            ),
            on="رمز الصنف", how="outer"
        )
        merged["الباركود"] = [first_non_empty([a, b]) for a, b in zip(merged["الباركود_x"], merged["الباركود_y"])]
        merged["الصنف"] = [first_non_empty([a, b]) for a, b in zip(merged["الصنف_x"], merged["الصنف_y"])]
        for col in ["دفتري المحل", "فعلي المحل", "دفتري المخزن", "فعلي المخزن"]:
            merged[col] = merged[col].fillna(0.0).apply(parse_number)
        merged["إجمالي الدفتري"] = (merged["دفتري المحل"] + merged["دفتري المخزن"]).apply(parse_number)
        merged["إجمالي الفعلي"] = (merged["فعلي المحل"] + merged["فعلي المخزن"]).apply(parse_number)
        merged["الفرق (دفتري - فعلي)"] = (merged["إجمالي الدفتري"] - merged["إجمالي الفعلي"]).apply(parse_number)
        merged["الحالة"] = merged["الفرق (دفتري - فعلي)"].apply(lambda x: "فقد (عجز)" if x > 0 else ("زيادة" if x < 0 else "مظبوط"))
        merged = merged.sort_values(by="الفرق (دفتري - فعلي)", ascending=False).reset_index(drop=True)

        un_shop = load_uncounted_files(un_shop_files, "المحل")
        un_wh = load_uncounted_files(un_wh_files, "المخزن")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("إجمالي الدفتري (مدمج)", fmt_num(merged["إجمالي الدفتري"].sum()))
        m2.metric("إجمالي الفعلي (مدمج)", fmt_num(merged["إجمالي الفعلي"].sum()))
        m3.metric("صافي الفرق (دفتري - فعلي)", fmt_num(merged["الفرق (دفتري - فعلي)"].sum()))
        m4.metric("عدد الأصناف المدمجة", f"{len(merged):,}")

        t_comb, t_shop, t_wh, t_un_s, t_un_w = st.tabs([
            "⚖️ المدمج (المحل + المخزن)",
            "🏪 المحل مجمّع",
            "🏭 المخزن مجمّع",
            "🚫 غير مجرودة - المحل",
            "🚫 غير مجرودة - المخزن",
        ])

        comb_view = merged[[
            "رمز الصنف", "الصنف", "الباركود",
            "دفتري المحل", "فعلي المحل", "دفتري المخزن", "فعلي المخزن",
            "إجمالي الدفتري", "إجمالي الفعلي", "الفرق (دفتري - فعلي)", "الحالة"
        ]]
        with t_comb:
            render_table(comb_view)
        with t_shop:
            render_table(shop_agg)
        with t_wh:
            render_table(wh_agg)
        with t_un_s:
            render_table(un_shop)
        with t_un_w:
            render_table(un_wh)

        sheets = {
            "المدمج_المحل_والمخزن": comb_view,
            "المحل_مجمع": shop_agg,
            "المخزن_مجمع": wh_agg,
            "غير_مجرودة_المحل": un_shop,
            "غير_مجرودة_المخزن": un_wh,
        }
        st.download_button(
            "📥 تحميل تقرير الجرد السنوي المدمج (Excel)",
            convert_multi_sheets_to_excel(sheets),
            "تقرير_الجرد_السنوي_المدمج.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 اختر التبويب المناسب بالأعلى وارفع الشيتات لبدء الدمج.")

# ---------------------------------------------------------
# 2. معادلة الجرد اليومي المدمج
# ---------------------------------------------------------
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج")
    eq_files = st.file_uploader(
        "📁 ارفع ملفات الجرد اليومي (يقبل ملف أو أكثر):",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="eq_files"
    )
    if eq_files:
        raw_eq = load_counted_files(eq_files, "الجرد اليومي")
        agg_eq = agg_counted(raw_eq)

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("عدد الأصناف", f"{len(agg_eq):,}")
        c2.metric("إجمالي الدفتري", fmt_num(agg_eq["الكمية الدفترية"].sum()))
        c3.metric("إجمالي المجرود", fmt_num(agg_eq["الكمية المجرودة"].sum()))
        c4.metric("الفرق (دفتري - فعلي)", fmt_num(agg_eq["الفرق (دفتري - فعلي)"].sum()))

        t_all, t_loss, t_gain, t_zero = st.tabs([
            "📋 الكل",
            "📉 الفقد (عجز)",
            "➕ الزيادة",
            "✅ المظبوط",
        ])
        with t_all:
            render_table(agg_eq)
        with t_loss:
            render_table(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] > 0])
        with t_gain:
            render_table(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] < 0])
        with t_zero:
            render_table(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] == 0])

        st.download_button(
            "📥 تحميل تقرير الجرد اليومي المدمج (Excel)",
            convert_multi_sheets_to_excel({
                "الكل": agg_eq,
                "الفقد": agg_eq[agg_eq["الفرق (دفتري - فعلي)"] > 0],
                "الزيادة": agg_eq[agg_eq["الفرق (دفتري - فعلي)"] < 0],
                "المظبوط": agg_eq[agg_eq["الفرق (دفتري - فعلي)"] == 0],
            }),
            "تقرير_الجرد_اليومي_المدمج.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 ارفع ملفات الجرد اليومي لعرض النتائج بالعربي.")

# ---------------------------------------------------------
# 3. ملفات الفروقات (المخزن والمحل) — تقرير مستقل لكل جهة
# ---------------------------------------------------------
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (تقرير مستقل لكل جهة)")
    report_target = st.radio(
        "اختر التقرير المطلوب فتحه:",
        ["🏭 تقرير فروقات المخزن", "🏪 تقرير فروقات المحل"],
        horizontal=True,
    )

    if report_target == "🏭 تقرير فروقات المخزن":
        wh_files = st.file_uploader("🏭 ارفع ملفات فروقات المخزن:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="var_wh_only")
        if wh_files:
            df_wh = agg_counted(load_counted_files(wh_files, "المخزن"))
            c1, c2, c3 = st.columns(3)
            c1.metric("أصناف المخزن", f"{len(df_wh):,}")
            c2.metric("إجمالي الدفتري", fmt_num(df_wh["الكمية الدفترية"].sum()))
            c3.metric("الفرق (دفتري - فعلي)", fmt_num(df_wh["الفرق (دفتري - فعلي)"].sum()))

            sub1, sub2, sub3 = st.tabs(["📋 الكل", "📉 الفقد", "➕ الزيادة"])
            with sub1:
                render_table(df_wh)
            with sub2:
                render_table(df_wh[df_wh["الفرق (دفتري - فعلي)"] > 0])
            with sub3:
                render_table(df_wh[df_wh["الفرق (دفتري - فعلي)"] < 0])

            st.download_button(
                "📥 تحميل تقرير فروقات المخزن (Excel)",
                convert_multi_sheets_to_excel({
                    "المخزن_الكل": df_wh,
                    "المخزن_الفقد": df_wh[df_wh["الفرق (دفتري - فعلي)"] > 0],
                    "المخزن_الزيادة": df_wh[df_wh["الفرق (دفتري - فعلي)"] < 0],
                }),
                "تقرير_فروقات_المخزن.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.info("👈 ارفع ملفات فروقات المخزن لعرض خاناته.")
    else:
        shop_files = st.file_uploader("🏪 ارفع ملفات فروقات المحل:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="var_shop_only")
        if shop_files:
            df_shop = agg_counted(load_counted_files(shop_files, "المحل"))
            c1, c2, c3 = st.columns(3)
            c1.metric("أصناف المحل", f"{len(df_shop):,}")
            c2.metric("إجمالي الدفتري", fmt_num(df_shop["الكمية الدفترية"].sum()))
            c3.metric("الفرق (دفتري - فعلي)", fmt_num(df_shop["الفرق (دفتري - فعلي)"].sum()))

            sub1, sub2, sub3 = st.tabs(["📋 الكل", "📉 الفقد", "➕ الزيادة"])
            with sub1:
                render_table(df_shop)
            with sub2:
                render_table(df_shop[df_shop["الفرق (دفتري - فعلي)"] > 0])
            with sub3:
                render_table(df_shop[df_shop["الفرق (دفتري - فعلي)"] < 0])

            st.download_button(
                "📥 تحميل تقرير فروقات المحل (Excel)",
                convert_multi_sheets_to_excel({
                    "المحل_الكل": df_shop,
                    "المحل_الفقد": df_shop[df_shop["الفرق (دفتري - فعلي)"] > 0],
                    "المحل_الزيادة": df_shop[df_shop["الفرق (دفتري - فعلي)"] < 0],
                }),
                "تقرير_فروقات_المحل.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.info("👈 ارفع ملفات فروقات المحل لعرض خاناته.")

# ---------------------------------------------------------
# 4. جرد ومقارنة الفوارق (تقرير الفوارق الرئيسي)
# ---------------------------------------------------------
else:
    st.subheader("⚖️ تقرير الفوارق الرئيسي (متابعة المشاكل وتقارير الأسبوع)")
    st.caption("ارفع شيت الفوارق الرئيسي وشيتات تقارير الأسبوع لمعرفة المتبقي (اللي لسه مخلصش) واللي تم حله.")

    col_main, col_week = st.columns(2)
    with col_main:
        main_diff_file = st.file_uploader(
            "📄 1. شيت الفوارق الرئيسي (المشاكل):",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=False,
            key="main_diff_sheet"
        )
    with col_week:
        week_report_files = st.file_uploader(
            "🗂️ 2. شيتات تقارير الأسبوع (متعدد):",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="week_diff_sheets"
        )

    resolve_mode = st.radio(
        "اعتبار المشكلة «تم حلها» عند:",
        [
            "ظهور الصنف في تقارير الأسبوع مع فرق = 0 (أو تطابق)",
            "مجرد ظهور الصنف في تقارير الأسبوع بأي كمية",
        ],
        horizontal=True,
        key="resolve_mode_radio"
    )

    if main_diff_file and week_report_files:
        df_main = agg_counted(load_counted_files([main_diff_file], "الفوارق الرئيسي"))
        df_week = agg_counted(load_counted_files(week_report_files, "تقارير الأسبوع"))

        merged_tracker = pd.merge(
            df_main,
            df_week[["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور"]].rename(
                columns={
                    "الباركود": "باركود الأسبوع",
                    "الصنف": "صنف الأسبوع",
                    "الكمية الدفترية": "دفتري الأسبوع",
                    "الكمية المجرودة": "مجرود الأسبوع",
                    "الفرق (دفتري - فعلي)": "فرق الأسبوع",
                    "عدد السطور": "مرات الظهور بالأسبوع",
                }
            ),
            on="رمز الصنف",
            how="left"
        )

        merged_tracker["الصنف"] = [
            first_non_empty([a, b]) for a, b in zip(merged_tracker["الصنف"], merged_tracker["صنف الأسبوع"])
        ]
        merged_tracker["الباركود"] = [
            first_non_empty([a, b]) for a, b in zip(merged_tracker["الباركود"], merged_tracker["باركود الأسبوع"])
        ]
        merged_tracker = merged_tracker.drop(columns=["صنف الأسبوع", "باركود الأسبوع"])

        ordered_cols = [
            "رمز الصنف", "الصنف", "الباركود",
            "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور", "الحالة",
            "دفتري الأسبوع", "مجرود الأسبوع", "فرق الأسبوع", "مرات الظهور بالأسبوع",
        ]
        merged_tracker = merged_tracker[[c for c in ordered_cols if c in merged_tracker.columns]]

        merged_tracker["مرات الظهور بالأسبوع"] = merged_tracker["مرات الظهور بالأسبوع"].fillna(0).astype(int)
        merged_tracker["فرق الأسبوع"] = merged_tracker["فرق الأسبوع"].apply(
            lambda x: parse_number(x) if pd.notna(x) else None
        )

        if resolve_mode.startswith("ظهور الصنف"):
            is_resolved = (merged_tracker["مرات الظهور بالأسبوع"] > 0) & (
                merged_tracker["فرق الأسبوع"].fillna(999999).abs() < 1e-4
            )
        else:
            is_resolved = merged_tracker["مرات الظهور بالأسبوع"] > 0

        merged_tracker["حالة المتابعة"] = is_resolved.map(
            lambda ok: "تم الحل" if ok else "لسه مخلصش"
        )

        df_pending = merged_tracker[merged_tracker["حالة المتابعة"] == "لسه مخلصش"].copy()
        df_resolved = merged_tracker[merged_tracker["حالة المتابعة"] == "تم الحل"].copy()

        m1, m2, m3 = st.columns(3)
        m1.metric("إجمالي مشاكل الشيت الرئيسي", f"{len(merged_tracker):,}")
        m2.metric("الناقص / لسه مخلصش", f"{len(df_pending):,}")
        m3.metric("تم حلها / تسويتها", f"{len(df_resolved):,}")

        tab_pending, tab_resolved, tab_all_track = st.tabs([
            "⏳ الناقص (لسه مخلصش)",
            "✅ تم حلها / تسويتها",
            "📋 التقرير الرئيسي الكامل",
        ])
        with tab_pending:
            render_table(df_pending)
        with tab_resolved:
            render_table(df_resolved)
        with tab_all_track:
            render_table(merged_tracker)

        st.download_button(
            "📥 تحميل تقرير الفوارق الرئيسي (Excel)",
            convert_multi_sheets_to_excel({
                "الناقص_لسه_مخلصش": df_pending,
                "تم_حلها": df_resolved,
                "التقرير_الرئيسي_الكامل": merged_tracker,
            }),
            "تقرير_الفوارق_الرئيسي.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("👈 ارفع شيت الفوارق الرئيسي في الخانة الأولى، وشيتات تقارير الأسبوع في الخانة الثانية.")
