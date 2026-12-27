import io
import re
import datetime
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
html, body, [class*="css"] {font-family: 'Cairo', sans-serif;}
.stApp {background: #0b1120; color: #e5e7eb;}
[data-testid="stMetric"] {
    background: #151f32;
    padding: 16px;
    border: 1px solid #29364b;
    border-radius: 14px;
}
.product-card {
    background: #151f32;
    padding: 15px;
    border-radius: 12px;
    border: 1px solid #29364b;
    margin-bottom: 15px;
}
</style>
""", unsafe_allow_html=True)

st.title("📦 متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي")
st.caption("جرد الأصناف + مقارنة المحل والمخزن + معادلة الجرد اليومي + ملفات الفروقات + تقارير الجرد السنوي المدمجة + جرد الأسبوع")

main_mode = st.sidebar.radio(
    "📂 الأقسام الرئيسية:",
    [
        "📋 تقارير الجرد السنوي المدمجة",
        "🛒 جرد الأصناف والكميات",
        "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)",
        "🧮 معادلة الجرد اليومي المدمج",
        "📊 ملفات الفروقات (المخزن والمحل)",
        "✅ تقرير ومجموعات جرد الأسبوع"
    ]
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

def read_sheet_df(uploaded_file):
    uploaded_file.seek(0)
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        raw = pd.read_csv(uploaded_file, encoding="utf-8-sig", header=None, dtype=str)
    else:
        xls = pd.ExcelFile(uploaded_file)
        uploaded_file.seek(0)
        raw = pd.read_excel(uploaded_file, sheet_name=xls.sheet_names[0], header=None, dtype=str)
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return pd.DataFrame()
    headers = [str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"col_{i}" for i, x in enumerate(raw.iloc[0])]
    df = raw.iloc[1:].copy()
    df.columns = headers
    return df.dropna(how="all").reset_index(drop=True)

def load_annual_counted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_df(f)
        if df.empty:
            continue
        detail_col = next((c for c in df.columns if "صنف" in c), df.columns[0])
        book_col = next((c for c in df.columns if "دفتري" in c), None)
        act_col = next((c for c in df.columns if "مجرود" in c or "فعلي" in c), None)
        code_col = next((c for c in df.columns if c.lower() in ["كود", "الكود", "barcode"]), None)

        out = pd.DataFrame()
        out["Detail"] = df[detail_col].astype(str).str.strip()
        out["PrefixCode"] = out["Detail"].apply(extract_prefix_code)
        out["Barcode"] = df[code_col].apply(clean_code) if code_col else ""
        out["ItemKey"] = out.apply(lambda r: r["PrefixCode"] if r["PrefixCode"] else r["Barcode"], axis=1)
        out["BookQty"] = df[book_col].apply(parse_number) if book_col else 0.0
        out["ActualQty"] = df[act_col].apply(parse_number) if act_col else 0.0
        out["Location"] = location_label
        out["SourceFile"] = f.name
        out = out[(out["Detail"] != "") & (out["ItemKey"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["ItemKey", "Barcode", "Detail", "BookQty", "ActualQty", "Location", "SourceFile"])
    return pd.concat(frames, ignore_index=True)

def agg_annual_location(raw_df):
    if raw_df.empty:
        return pd.DataFrame(columns=["ItemKey", "Barcode", "Detail", "BookQty", "ActualQty", "Diff", "RowsCount", "Status"])
    agg = raw_df.groupby("ItemKey", as_index=False).agg(
        Barcode=("Barcode", lambda s: next((x for x in s if x), "")),
        Detail=("Detail", "first"),
        BookQty=("BookQty", "sum"),
        ActualQty=("ActualQty", "sum"),
        RowsCount=("SourceFile", "count"),
    )
    agg["Diff"] = (agg["BookQty"] - agg["ActualQty"]).apply(parse_number)
    agg["Status"] = agg["Diff"].apply(lambda x: "فقد (عجز)" if x > 0 else ("زيادة" if x < 0 else "مظبوط"))
    return agg.sort_values(by="Diff", ascending=False).reset_index(drop=True)

def load_annual_uncounted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_df(f)
        if df.empty:
            continue
        detail_col = next((c for c in df.columns if "صنف" in c), df.columns[0])
        book_col = df.columns[1] if len(df.columns) > 1 else None
        act_col = next((c for c in df.columns if "مجرود" in c), None)
        note_col = next((c for c in df.columns if "ملاحظ" in c), None)

        out = pd.DataFrame()
        out["Location"] = location_label
        out["ItemKey"] = df[detail_col].apply(extract_prefix_code)
        out["Detail"] = df[detail_col].astype(str).str.strip()
        out["BookQty"] = df[book_col].apply(parse_number) if book_col else 0.0
        out["ActualQty"] = df[act_col].apply(parse_number) if act_col else 0.0
        out["Notes"] = df[note_col].fillna("").astype(str).str.strip() if note_col else ""
        out["SourceFile"] = f.name
        out = out[(out["Detail"] != "") & (out["ItemKey"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["Location", "ItemKey", "Detail", "BookQty", "ActualQty", "Notes", "SourceFile"])
    return pd.concat(frames, ignore_index=True)

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df_sheet in sheets_dict.items():
            df_sheet.to_excel(writer, index=False, sheet_name=str(name)[:31])
    return output.getvalue()

# ---------------------------------------------------------
# 0. تقارير الجرد السنوي المدمجة (السيستم الواحد)
# ---------------------------------------------------------
if main_mode == "📋 تقارير الجرد السنوي المدمجة":
    st.subheader("📋 تقارير الجرد السنوي المدمجة (المحل + المخزن + غير المجرودة)")
    st.caption("المطابقة بالرمز الأول قبل أول شرطة في الصنف | جمع الدفتري والفعلي | الفرق = الدفتري - الفعلي (موجب = فقد، سالب = زيادة)")

    c1, c2 = st.columns(2)
    with c1:
        shop_files = st.file_uploader("🏪 شيتات جرد المحل (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_shop")
        un_shop_files = st.file_uploader("🚫 مواد لم تُجرد بالمحل:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_un_shop")
    with c2:
        wh_files = st.file_uploader("🏭 شيتات جرد المخزن (متعدد):", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_wh")
        un_wh_files = st.file_uploader("🚫 مواد لم تُجرد بالمخزن:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="ann_un_wh")

    if shop_files or wh_files or un_shop_files or un_wh_files:
        shop_raw = load_annual_counted_files(shop_files, "المحل")
        wh_raw = load_annual_counted_files(wh_files, "المخزن")
        shop_agg = agg_annual_location(shop_raw)
        wh_agg = agg_annual_location(wh_raw)

        merged = pd.merge(
            shop_agg[["ItemKey", "Barcode", "Detail", "BookQty", "ActualQty"]].rename(
                columns={"BookQty": "دفتري_المحل", "ActualQty": "فعلي_المحل"}
            ),
            wh_agg[["ItemKey", "Barcode", "Detail", "BookQty", "ActualQty"]].rename(
                columns={"BookQty": "دفتري_المخزن", "ActualQty": "فعلي_المخزن"}
            ),
            on="ItemKey", how="outer"
        )
        merged["الباركود"] = merged["Barcode_x"].fillna("").where(merged["Barcode_x"].fillna("") != "", merged["Barcode_y"].fillna(""))
        merged["اسم الصنف"] = merged["Detail_x"].fillna("").where(merged["Detail_x"].fillna("") != "", merged["Detail_y"].fillna(""))
        for col in ["دفتري_المحل", "فعلي_المحل", "دفتري_المخزن", "فعلي_المخزن"]:
            merged[col] = merged[col].fillna(0.0).apply(parse_number)
        merged["إجمالي_الدفتري"] = (merged["دفتري_المحل"] + merged["دفتري_المخزن"]).apply(parse_number)
        merged["إجمالي_الفعلي"] = (merged["فعلي_المحل"] + merged["فعلي_المخزن"]).apply(parse_number)
        merged["الفرق_(دفتري-فعلي)"] = (merged["إجمالي_الدفتري"] - merged["إجمالي_الفعلي"]).apply(parse_number)
        merged["الحالة"] = merged["الفرق_(دفتري-فعلي)"].apply(lambda x: "فقد (عجز)" if x > 0 else ("زيادة" if x < 0 else "مظبوط"))
        merged = merged.sort_values(by="الفرق_(دفتري-فعلي)", ascending=False).reset_index(drop=True)

        un_shop = load_annual_uncounted_files(un_shop_files, "المحل")
        un_wh = load_annual_uncounted_files(un_wh_files, "المخزن")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("إجمالي الدفتري (مدمج)", fmt_num(merged["إجمالي_الدفتري"].sum()))
        m2.metric("إجمالي الفعلي (مدمج)", fmt_num(merged["إجمالي_الفعلي"].sum()))
        m3.metric("صافي الفرق (دفتري - فعلي)", fmt_num(merged["الفرق_(دفتري-فعلي)"].sum()))
        m4.metric("عدد الأصناف المدمجة", f"{len(merged):,}")

        t_comb, t_shop, t_wh, t_un_s, t_un_w = st.tabs([
            "⚖️ المدمج (المحل + المخزن)",
            "🏪 المحل مجمّع",
            "🏭 المخزن مجمّع",
            "🚫 غير مجرودة - المحل",
            "🚫 غير مجرودة - المخزن",
        ])

        comb_view = merged[[
            "ItemKey", "الباركود", "اسم الصنف",
            "دفتري_المحل", "فعلي_المحل", "دفتري_المخزن", "فعلي_المخزن",
            "إجمالي_الدفتري", "إجمالي_الفعلي", "الفرق_(دفتري-فعلي)", "الحالة"
        ]]
        with t_comb:
            st.dataframe(comb_view, use_container_width=True, hide_index=True)
        with t_shop:
            st.dataframe(shop_agg, use_container_width=True, hide_index=True)
        with t_wh:
            st.dataframe(wh_agg, use_container_width=True, hide_index=True)
        with t_un_s:
            st.dataframe(un_shop, use_container_width=True, hide_index=True)
        with t_un_w:
            st.dataframe(un_wh, use_container_width=True, hide_index=True)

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
        st.info("👈 ارفع شيتات المحل والمخزن وملفات الأصناف غير المجرودة لبدء الدمج.")

# ---------------------------------------------------------
# 1. جرد الأصناف والكميات
# ---------------------------------------------------------
elif main_mode == "🛒 جرد الأصناف والكميات":
    st.subheader("🛒 جرد أصناف المخزن أو المحل")
    qty_files = st.file_uploader("📁 ارفع ملفات الجرد:", type=["csv", "xlsx", "xls"], accept_multiple_files=True)
    if qty_files:
        raw_q = load_annual_counted_files(qty_files, "جرد")
        agg_q = agg_annual_location(raw_q)
        rows = []
        for i, r in agg_q.iterrows():
            st.markdown(f'<div class="product-card"><h4 style="margin:0;color:#38bdf8;">📦 {r["ItemKey"]} | {r["Detail"]}</h4></div>', unsafe_allow_html=True)
            c_s, c_a = st.columns(2)
            c_s.metric("كمية النظام", fmt_num(r["BookQty"]))
            act = c_a.number_input("الكمية الفعلية", min_value=0.0, step=1.0, value=float(r["ActualQty"]), key=f"q_{r['ItemKey']}_{i}")
            rows.append({"الكود": r["ItemKey"], "الصنف": r["Detail"], "النظام": r["BookQty"], "الفعلي": act, "الفرق": parse_number(r["BookQty"] - act)})
        st.download_button("📥 تحميل Excel", convert_multi_sheets_to_excel({"الجرد": pd.DataFrame(rows)}), "جرد_الأصناف.xlsx")

# ---------------------------------------------------------
# 2. مقارنة المخزن والمحل
# ---------------------------------------------------------
elif main_mode == "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)":
    st.subheader("🔄 مقارنة المخزن والمحل")
    c1, c2 = st.columns(2)
    sf = c1.file_uploader("🏪 ملفات المحل:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="cmp_s")
    wf = c2.file_uploader("🏭 ملفات المخزن:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="cmp_w")
    if sf and wf:
        sa = agg_annual_location(load_annual_counted_files(sf, "المحل"))
        wa = agg_annual_location(load_annual_counted_files(wf, "المخزن"))
        m = pd.merge(sa, wa, on="ItemKey", how="outer", suffixes=("_المحل", "_المخزن")).fillna(0)
        st.dataframe(m, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 3. معادلة الجرد اليومي المدمج
# ---------------------------------------------------------
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج")
    eq_files = st.file_uploader("📁 ارفع ملفات الجرد اليومي:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="eq_f")
    if eq_files:
        agg_e = agg_annual_location(load_annual_counted_files(eq_files, "يومي"))
        st.dataframe(agg_e, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 4. ملفات الفروقات (المخزن والمحل)
# ---------------------------------------------------------
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (المخزن والمحل)")
    c1, c2 = st.columns(2)
    wf = c1.file_uploader("🏭 المخزن:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="var_w")
    sf = c2.file_uploader("🏪 المحل:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="var_s")
    if wf:
        st.dataframe(agg_annual_location(load_annual_counted_files(wf, "المخزن")), use_container_width=True, hide_index=True)
    if sf:
        st.dataframe(agg_annual_location(load_annual_counted_files(sf, "المحل")), use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 5. تقرير ومجموعات جرد الأسبوع
# ---------------------------------------------------------
else:
    st.subheader("✅ جدول ومجموعات جرد الأسبوع")
    week_num = datetime.date.today().isocalendar()[1]
    tasks = [
        "🧊 السبت: جرد الثلاجة",
        "🗓️ الأحد والأربعاء (الدفعة الأولى): مناديل وحفاضات وتنظيف",
        "🗓️ الإثنين: شيبس وسناكس وبسكويت وحلويات",
        "📦 الثلاثاء: جرد المخزن الشامل",
        "🗓️ الأربعاء والسبت (الدفعة الثانية): استخدام مرة واحدة وبطاريات",
        "🗓️ الخميس: المتبقيات والأقسام الإضافية",
    ]
    done = sum(st.checkbox(t, key=f"wk_{week_num}_{i}") for i, t in enumerate(tasks))
    st.progress(done / len(tasks))
    st.metric("نسبة الإنجاز", f"{done} / {len(tasks)}")
