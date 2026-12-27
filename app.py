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

@st.cache_data(show_spinner=False)
def read_sheet_bytes(file_name: str, file_bytes: bytes):
    bio = io.BytesIO(file_bytes)
    name = file_name.lower()
    if name.endswith(".csv"):
        raw = pd.read_csv(bio, encoding="utf-8-sig", header=None, dtype=str)
    else:
        xls = pd.ExcelFile(bio)
        bio.seek(0)
        raw = pd.read_excel(bio, sheet_name=xls.sheet_names[0], header=None, dtype=str)
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return pd.DataFrame()
    headers = [
        str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"عمود_{i+1}"
        for i, x in enumerate(raw.iloc[0])
    ]
    df = raw.iloc[1:].copy()
    df.columns = headers
    return df.dropna(how="all").reset_index(drop=True)

def load_counted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = next((c for c in df.columns if "صنف" in c), df.columns[0])
        book_col = next((c for c in df.columns if "دفتري" in c), None)
        act_col = next((c for c in df.columns if "مجرود" in c or "فعلي" in c), None)
        code_col = next((c for c in df.columns if c.lower() in ["كود", "الكود", "barcode"]), None)

        out = pd.DataFrame()
        out["الصنف"] = df[detail_col].astype(str).str.strip()
        out["رمز الصنف"] = out["الصنف"].apply(extract_prefix_code)
        out["الباركود"] = df[code_col].apply(clean_code) if code_col else ""
        out["المفتاح"] = out.apply(lambda r: r["رمز الصنف"] if r["رمز الصنف"] else r["الباركود"], axis=1)
        out["الكمية الدفترية"] = df[book_col].apply(parse_number) if book_col else 0.0
        out["الكمية المجرودة"] = df[act_col].apply(parse_number) if act_col else 0.0
        out["الجهة"] = location_label
        out["الملف"] = f.name
        out = out[(out["الصنف"] != "") & (out["المفتاح"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["المفتاح", "رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الجهة", "الملف"])
    return pd.concat(frames, ignore_index=True)

def agg_counted(raw_df):
    if raw_df.empty:
        return pd.DataFrame(columns=["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور", "الحالة"])
    agg = raw_df.groupby("المفتاح", as_index=False).agg({
        "رمز الصنف": "first",
        "الباركود": lambda s: next((x for x in s if x), ""),
        "الصنف": "first",
        "الكمية الدفترية": "sum",
        "الكمية المجرودة": "sum",
        "الملف": "count",
    })
    agg = agg.rename(columns={"الملف": "عدد السطور"})
    agg["الفرق (دفتري - فعلي)"] = (agg["الكمية الدفترية"] - agg["الكمية المجرودة"]).apply(parse_number)
    agg["الحالة"] = agg["الفرق (دفتري - فعلي)"].apply(
        lambda x: "فقد (عجز)" if x > 0 else ("زيادة" if x < 0 else "مظبوط")
    )
    agg = agg[["رمز الصنف", "الباركود", "الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور", "الحالة"]]
    return agg.sort_values(by="الفرق (دفتري - فعلي)", ascending=False).reset_index(drop=True)

def load_uncounted_files(files, location_label):
    frames = []
    for f in files or []:
        df = read_sheet_bytes(f.name, f.getvalue())
        if df.empty:
            continue
        detail_col = next((c for c in df.columns if "صنف" in c), df.columns[0])
        book_col = df.columns[1] if len(df.columns) > 1 else None
        act_col = next((c for c in df.columns if "مجرود" in c), None)
        note_col = next((c for c in df.columns if "ملاحظ" in c), None)

        out = pd.DataFrame()
        out["الجهة"] = location_label
        out["رمز الصنف"] = df[detail_col].apply(extract_prefix_code)
        out["الصنف"] = df[detail_col].astype(str).str.strip()
        out["الكمية المرجعية"] = df[book_col].apply(parse_number) if book_col else 0.0
        out["الكمية المجرودة"] = df[act_col].apply(parse_number) if act_col else 0.0
        out["ملاحظات"] = df[note_col].fillna("").astype(str).str.strip() if note_col else ""
        out["الملف"] = f.name
        out = out[(out["الصنف"] != "") & (out["رمز الصنف"] != "")].copy()
        frames.append(out)
    if not frames:
        return pd.DataFrame(columns=["الجهة", "رمز الصنف", "الصنف", "الكمية المرجعية", "الكمية المجرودة", "ملاحظات", "الملف"])
    return pd.concat(frames, ignore_index=True)

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df_sheet in sheets_dict.items():
            df_sheet.to_excel(writer, index=False, sheet_name=str(name)[:31])
    return output.getvalue()

# ---------------------------------------------------------
# 1. تقارير الجرد السنوي المدمجة
# ---------------------------------------------------------
if main_mode == "📋 تقارير الجرد السنوي المدمجة":
    st.subheader("📋 تقارير الجرد السنوي المدمجة (المحل + المخزن + غير المجرودة)")
    st.caption("المطابقة بالرمز الأول قبل أول شرطة | جمع الدفتري والفعلي | الفرق = الدفتري - الفعلي (موجب = فقد، سالب = زيادة)")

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
        merged["الباركود"] = merged["الباركود_x"].fillna("").where(merged["الباركود_x"].fillna("") != "", merged["الباركود_y"].fillna(""))
        merged["الصنف"] = merged["الصنف_x"].fillna("").where(merged["الصنف_x"].fillna("") != "", merged["الصنف_y"].fillna(""))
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
            "رمز الصنف", "الباركود", "الصنف",
            "دفتري المحل", "فعلي المحل", "دفتري المخزن", "فعلي المخزن",
            "إجمالي الدفتري", "إجمالي الفعلي", "الفرق (دفتري - فعلي)", "الحالة"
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
            st.dataframe(agg_eq, use_container_width=True, hide_index=True)
        with t_loss:
            st.dataframe(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] > 0], use_container_width=True, hide_index=True)
        with t_gain:
            st.dataframe(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] < 0], use_container_width=True, hide_index=True)
        with t_zero:
            st.dataframe(agg_eq[agg_eq["الفرق (دفتري - فعلي)"] == 0], use_container_width=True, hide_index=True)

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
                st.dataframe(df_wh, use_container_width=True, hide_index=True)
            with sub2:
                st.dataframe(df_wh[df_wh["الفرق (دفتري - فعلي)"] > 0], use_container_width=True, hide_index=True)
            with sub3:
                st.dataframe(df_wh[df_wh["الفرق (دفتري - فعلي)"] < 0], use_container_width=True, hide_index=True)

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
                st.dataframe(df_shop, use_container_width=True, hide_index=True)
            with sub2:
                st.dataframe(df_shop[df_shop["الفرق (دفتري - فعلي)"] > 0], use_container_width=True, hide_index=True)
            with sub3:
                st.dataframe(df_shop[df_shop["الفرق (دفتري - فعلي)"] < 0], use_container_width=True, hide_index=True)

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
            df_week[["رمز الصنف", "الكمية الدفترية", "الكمية المجرودة", "الفرق (دفتري - فعلي)", "عدد السطور"]].rename(
                columns={
                    "الكمية الدفترية": "دفتري الأسبوع",
                    "الكمية المجرودة": "مجرود الأسبوع",
                    "الفرق (دفتري - فعلي)": "فرق الأسبوع",
                    "عدد السطور": "مرات الظهور بالأسبوع",
                }
            ),
            on="رمز الصنف",
            how="left"
        )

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
            st.dataframe(df_pending, use_container_width=True, hide_index=True)
        with tab_resolved:
            st.dataframe(df_resolved, use_container_width=True, hide_index=True)
        with tab_all_track:
            st.dataframe(merged_tracker, use_container_width=True, hide_index=True)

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
