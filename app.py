import io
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
</style>
""", unsafe_allow_html=True)

st.title("📦 متابعة محمد قطان - نظام إدارة المخازن والجرد الذكي")
st.caption("جرد الأصناف مباشرة + مقارنة المحل والمخزن + معادلة الجرد اليومي + ملفات الفروقات + تقرير الأسبوع")

main_mode = st.sidebar.radio(
    "📂 الأقسام الرئيسية:",
    [
        "🛒 جرد الأصناف والكميات",
        "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)",
        "🧮 معادلة الجرد اليومي المدمج",
        "📊 ملفات الفروقات (المخزن والمحل)",
        "✅ تقرير ومجموعات جرد الأسبوع"
    ]
)

def format_code_as_text(val):
    if pd.isna(val):
        return ""
    val_str = str(val).strip()
    if val_str.endswith(".0"):
        val_str = val_str[:-2]
    try:
        if "e" in val_str.lower():
            val_str = f"{float(val_str):.0f}"
    except Exception:
        pass
    return val_str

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

def clean_tiny_float(val, tol=1e-4):
    return parse_number(val, tol=tol)

def fmt_num(val):
    v = clean_tiny_float(val)
    if float(v).is_integer():
        return f"{int(v)}"
    return f"{v}"

def read_excel_smart_header(uploaded_file):
    uploaded_file.seek(0)
    xls = pd.ExcelFile(uploaded_file)
    sheet_name = xls.sheet_names[0]
    uploaded_file.seek(0)
    raw = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None, dtype=str)
    raw = raw.dropna(how="all").reset_index(drop=True)
    if raw.empty:
        return pd.DataFrame(), sheet_name

    keywords = ["صنف", "اسم", "مادة", "كود", "رمز", "باركود", "دفتر", "نظام", "افتراض", "فعلي", "مجرود", "فرق"]
    best_row, best_score = 0, -1
    for idx in range(min(len(raw), 15)):
        row_vals = [str(x).strip().lower() for x in raw.iloc[idx].tolist() if pd.notna(x)]
        score = sum(1 for v in row_vals if any(k in v for k in keywords))
        if score > best_score:
            best_score, best_row = score, idx

    headers = [str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"col_{i}" for i, x in enumerate(raw.iloc[best_row].tolist())]
    df = raw.iloc[best_row + 1:].copy()
    df.columns = headers
    return df.dropna(how="all").reset_index(drop=True), sheet_name

def load_inventory_csv_or_excel(uploaded_file):
    uploaded_file.seek(0)
    name_lower = uploaded_file.name.lower()
    if name_lower.endswith(".csv"):
        df = pd.read_csv(uploaded_file, encoding="utf-8-sig", dtype=str)
    else:
        df, _ = read_excel_smart_header(uploaded_file)

    if df.empty:
        return pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "DateParsed", "SourceFile"])

    df.columns = [str(c).strip() for c in df.columns]

    def find_col(phrases, exclude=None):
        exclude = exclude or []
        for c in df.columns:
            cl = c.lower().strip()
            if any(ex in cl for ex in exclude):
                continue
            if any(k in cl for k in phrases):
                return c
        return None

    code_col = find_col(["code", "كود", "رمز المادة", "رمز"], exclude=["باركود"])
    barcode_col = find_col(["barcode", "باركود"])
    detail_col = find_col(["detail", "اسم الصنف", "الصنف", "اسم المادة", "مادة", "اسم"])
    sys_col = find_col(["systemqty", "كمية الوحدة الافتراضية", "دفترية", "افتراضية", "كمية نظام", "نظام"], exclude=["فعلي", "مجرود", "فرق"])
    act_col = find_col(["actualqty", "الكمية المجرودة", "الكمية الفعلية", "مجرودة", "فعلي"], exclude=["دفتر", "نظام", "فرق"])

    if detail_col is None:
        detail_col = df.columns[2] if len(df.columns) > 2 else df.columns[0]

    out = pd.DataFrame()
    out["Code"] = df[code_col].apply(format_code_as_text) if code_col else ""
    out["Barcode"] = df[barcode_col].apply(format_code_as_text) if barcode_col else ""
    out["Detail"] = df[detail_col].astype(str).str.strip()

    mask_empty = out["Code"] == ""
    out.loc[mask_empty, "Code"] = out.loc[mask_empty, "Detail"].apply(
        lambda x: format_code_as_text(x.split(" - ", 1)[0].strip()) if " - " in x else ""
    )

    out["SystemQty"] = df[sys_col].apply(parse_number) if sys_col else 0.0
    out["ActualQty"] = df[act_col].apply(parse_number) if act_col else 0.0
    out["DateParsed"] = pd.NaT
    out["SourceFile"] = uploaded_file.name

    out = out[
        (out["Detail"] != "")
        & (~out["Detail"].str.lower().isin(["nan", "none", "الإجمالي", "الاجمالي", "total"]))
    ].copy()
    return out

def consolidate_inventory_df(df, sys_mode="last"):
    if df.empty:
        return pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty"])
    work = df.copy()
    work["MatchKey"] = work.apply(
        lambda r: r["Code"] if r["Code"] else (r["Barcode"] if r["Barcode"] else r["Detail"]),
        axis=1
    )
    sys_agg = "last" if sys_mode == "last" else "first"
    agg = work.groupby("MatchKey", as_index=False).agg({
        "Code": "first",
        "Barcode": "first",
        "Detail": "first",
        "SystemQty": sys_agg,
        "ActualQty": "sum",
    })
    agg["SystemQty"] = agg["SystemQty"].apply(clean_tiny_float)
    agg["ActualQty"] = agg["ActualQty"].apply(clean_tiny_float)
    return agg

def load_multiple_inventory_files(uploaded_files, consolidate=True, sys_mode="last"):
    dfs = []
    for f in uploaded_files:
        part = load_inventory_csv_or_excel(f)
        if not part.empty:
            dfs.append(part)
    if not dfs:
        return pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "SourceFile"])
    combined = pd.concat(dfs, ignore_index=True)
    return consolidate_inventory_df(combined, sys_mode=sys_mode) if consolidate else combined

def build_variance_from_files(files, location_label, consolidate=False, sys_mode="last"):
    frames = []
    for f in files or []:
        part = load_inventory_csv_or_excel(f)
        if not part.empty:
            frames.append(part)
    if not frames:
        return pd.DataFrame(columns=[
            "الموقع", "الكود", "اسم الصنف", "الكمية الدفترية", "الكمية الفعلية",
            "الفرق", "كمية الزيادة", "كمية الفقد (العجز)", "الحالة"
        ])

    df = pd.concat(frames, ignore_index=True)
    if consolidate:
        df = consolidate_inventory_df(df, sys_mode=sys_mode)

    out = pd.DataFrame()
    out["الموقع"] = location_label
    out["الكود"] = df.apply(lambda r: r["Code"] if r["Code"] else r["Barcode"], axis=1)
    out["اسم الصنف"] = df["Detail"]
    out["الكمية الدفترية"] = df["SystemQty"].apply(clean_tiny_float)
    out["الكمية الفعلية"] = df["ActualQty"].apply(clean_tiny_float)
    out["الفرق"] = (out["الكمية الفعلية"] - out["الكمية الدفترية"]).apply(clean_tiny_float)
    out["كمية الزيادة"] = out["الفرق"].apply(lambda x: x if x > 0 else 0.0)
    out["كمية الفقد (العجز)"] = out["الفرق"].apply(lambda x: -x if x < 0 else 0.0)
    out["الحالة"] = out["الفرق"].apply(lambda x: "زيادة" if x > 0 else ("فقد (عجز)" if x < 0 else "مصفى / مظبوط"))
    return out.sort_values(by="الفرق", ascending=True).reset_index(drop=True)

def convert_df_to_excel(df_to_export):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_to_export.to_excel(writer, index=False, sheet_name="Sheet1")
    return output.getvalue()

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df_sheet in sheets_dict.items():
            df_sheet.to_excel(writer, index=False, sheet_name=str(name)[:31])
    return output.getvalue()

def describe_diff(diff_val):
    d = clean_tiny_float(diff_val)
    if d > 0:
        return f"زيادة {fmt_num(d)}"
    if d < 0:
        return f"نقص {fmt_num(abs(d))}"
    return "مظبوط (0)"

def short_loss_gain_label(diff_val):
    d = clean_tiny_float(diff_val)
    if d < 0:
        return f"فقد {fmt_num(abs(d))}"
    if d > 0:
        return f"زيادة {fmt_num(d)}"
    return "مظبوط 0"

def render_location_reports(df_loc, prefix, filename):
    if df_loc.empty:
        st.info(f"لم يتم رفع ملفات لـ {prefix} بعد.")
        return

    df_loss = df_loc[df_loc["كمية الفقد (العجز)"] > 0].copy()
    df_gain = df_loc[df_loc["كمية الزيادة"] > 0].copy()
    df_zero = df_loc[df_loc["الفرق"] == 0].copy()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric(f"أصناف {prefix} (الكل)", len(df_loc))
    c2.metric("إجمالي الفقد (العجز)", fmt_num(df_loc["كمية الفقد (العجز)"].sum()))
    c3.metric("إجمالي الزيادة", fmt_num(df_loc["كمية الزيادة"].sum()))
    c4.metric("أصناف اتصفت / مظبوطة", len(df_zero))

    sub_all, sub_loss, sub_gain, sub_zero = st.tabs([
        f"📋 {prefix} - الكل (فقد وزيادة)",
        f"📉 {prefix} - الفقد (العجز)",
        f"➕ {prefix} - الزيادة",
        f"🧹 {prefix} - الأصناف المصفاة (0)",
    ])

    with sub_all:
        st.dataframe(df_loc, use_container_width=True, hide_index=True)
    with sub_loss:
        st.dataframe(df_loss, use_container_width=True, hide_index=True)
    with sub_gain:
        st.dataframe(df_gain, use_container_width=True, hide_index=True)
    with sub_zero:
        st.dataframe(df_zero, use_container_width=True, hide_index=True)

    st.download_button(
        f"📥 تحميل تقارير {prefix} كاملة (Excel)",
        convert_multi_sheets_to_excel({
            f"{prefix}_الكل": df_loc,
            f"{prefix}_الفقد": df_loss,
            f"{prefix}_الزيادة": df_gain,
            f"{prefix}_المصفاة": df_zero,
        }),
        filename,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_{prefix}"
    )

# 1. جرد الأصناف والكميات
if main_mode == "🛒 جرد الأصناف والكميات":
    st.subheader("🛒 جرد أصناف المخزن أو المحل")
    qty_files = st.file_uploader("📁 ارفع ملفات الجرد:", type=["csv", "xlsx", "xls"], accept_multiple_files=True)
    if qty_files:
        df_qty = load_multiple_inventory_files(qty_files, consolidate=True, sys_mode="last")
        rows_out = []
        for i, row in df_qty.iterrows():
            code = row["Code"] if row["Code"] else (row["Barcode"] if row["Barcode"] else f"PRD-{i+1}")
            st.markdown(f"**{code} | {row['Detail']}**")
            col1, col2 = st.columns(2)
            col1.metric("كمية النظام", fmt_num(row["SystemQty"]))
            act = col2.number_input("الكمية الفعلية", min_value=0.0, step=1.0, value=float(row["ActualQty"]), key=f"act_{i}")
            rows_out.append({"م": i + 1, "كود الصنف": code, "اسم الصنف": row["Detail"], "كمية النظام": row["SystemQty"], "الكمية الفعلية": act})
        st.download_button("📥 تحميل تقرير الجرد (Excel)", convert_df_to_excel(pd.DataFrame(rows_out)), "تقرير_الجرد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("👈 ارفع ملف الجرد لعرض الأصناف.")

# 2. مقارنة المخزن والمحل
elif main_mode == "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)":
    st.subheader("🔄 مقارنة جرد المخزن والمحل")
    sys_mode_comp = st.radio("طريقة أخذ رصيد النظام عند التكرار:", ["last", "first"], format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)", horizontal=True, key="sys_mode_comp")
    c1, c2 = st.columns(2)
    shop_files = c1.file_uploader("🏪 ملفات جرد المحل:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="shop_comp")
    wh_files = c2.file_uploader("🏭 ملفات جرد المخزن:", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="wh_comp")
    if shop_files and wh_files:
        df_shop = load_multiple_inventory_files(shop_files, consolidate=True, sys_mode=sys_mode_comp)
        df_wh = load_multiple_inventory_files(wh_files, consolidate=True, sys_mode=sys_mode_comp)
        merged = pd.merge(
            df_shop.rename(columns={"SystemQty": "s_top", "ActualQty": "a_top"}),
            df_wh.rename(columns={"SystemQty": "s_bot", "ActualQty": "a_bot"}),
            on="MatchKey", how="outer", suffixes=("_shop", "_wh")
        )
        export_rows = []
        for _, r in merged.iterrows():
            name = r.get("Detail_shop") or r.get("Detail_wh") or ""
            s_t, a_t = clean_tiny_float(r.get("s_top", 0.0)), clean_tiny_float(r.get("a_top", 0.0))
            s_b, a_b = clean_tiny_float(r.get("s_bot", 0.0)), clean_tiny_float(r.get("a_bot", 0.0))
            tot_s, tot_a = clean_tiny_float(s_t + s_b), clean_tiny_float(a_t + a_b)
            tot_d = clean_tiny_float(tot_a - tot_s)
            export_rows.append({"اسم الصنف": name, "الخلاصة": short_loss_gain_label(tot_d), "إجمالي السيستم": tot_s, "إجمالي الفعلي": tot_a, "إجمالي الفرق": tot_d})
        st.download_button("📥 تحميل ملخص الأصناف (Excel)", convert_df_to_excel(pd.DataFrame(export_rows)), "ملخص_المقارنة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("👈 ارفع ملفات المحل والمخزن معاً.")

# 3. معادلة الجرد اليومي المدمج
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج")
    master_file = st.file_uploader("📁 1. الملف الأساسي (رمز المادة):", type=["xlsx", "xls", "csv"])
    eq_files = st.file_uploader("📁 2. ملفات الجرد اليومي:", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
    sys_mode_eq = st.radio("طريقة أخذ رصيد النظام عند التكرار:", ["last", "first"], format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)", horizontal=True, key="sys_mode_eq")
    if master_file and eq_files:
        master_file.seek(0)
        df_m = pd.read_csv(master_file, encoding="utf-8-sig") if master_file.name.lower().endswith(".csv") else pd.read_excel(master_file)
        code_map = {}
        for val in df_m.iloc[:, 0].dropna():
            s = str(val).strip()
            if "-" in s:
                k, v = s.split("-", 1)
                code_map[v.strip().lower()] = format_code_as_text(k)
        filtered = [ef for ef in eq_files if ef.name.strip().lower() != master_file.name.strip().lower() and "رمز" not in ef.name.strip().lower()]
        if filtered:
            raw_eq = load_multiple_inventory_files(filtered, consolidate=False)
            raw_eq["رمز المادة الرسمي"] = raw_eq.apply(
                lambda r: next((c for n, c in code_map.items() if n in str(r["Detail"]).lower() or str(r["Detail"]).lower() in n), format_code_as_text(r["Code"]) or format_code_as_text(r["Barcode"])),
                axis=1
            )
            agg = raw_eq.groupby("رمز المادة الرسمي", as_index=False).agg({"Detail": "first", "SystemQty": "last" if sys_mode_eq == "last" else "first", "ActualQty": "sum"})
            agg["الفرق"] = (agg["ActualQty"] - agg["SystemQty"]).apply(clean_tiny_float)
            agg["كمية الزيادة"] = agg["الفرق"].apply(lambda x: x if x > 0 else 0.0)
            agg["كمية الفقد (العجز)"] = agg["الفرق"].apply(lambda x: -x if x < 0 else 0.0)
            t1, t2, t3 = st.tabs(["📋 الكل", "➕ الزيادة", "📉 الفقد"])
            with t1: st.dataframe(agg, use_container_width=True, hide_index=True)
            with t2: st.dataframe(agg[agg["كمية الزيادة"] > 0], use_container_width=True, hide_index=True)
            with t3: st.dataframe(agg[agg["كمية الفقد (العجز)"] > 0], use_container_width=True, hide_index=True)
    else:
        st.info("👈 ارفع الملف الأساسي وملفات الجرد اليومي.")

# 4. ملفات الفروقات (المخزن والمحل)
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (المخزن والمحل)")
    consolidate_mode = st.checkbox("دمج الأصناف المكررة داخل نفس الجهة", value=False)
    sys_mode_var = st.radio("طريقة أخذ رصيد النظام عند الدمج:", ["last", "first"], format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)", horizontal=True)
    col_wh, col_sh = st.columns(2)
    wh_files = col_wh.file_uploader("🏭 ملفات إكسيل المخزن والفروقات:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="wh_var")
    shop_files = col_sh.file_uploader("🏪 ملفات إكسيل المحل والفروقات:", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="shop_var")

    df_wh = build_variance_from_files(wh_files, "المخزن", consolidate=consolidate_mode, sys_mode=sys_mode_var)
    df_shop = build_variance_from_files(shop_files, "المحل", consolidate=consolidate_mode, sys_mode=sys_mode_var)

    if not df_wh.empty or not df_shop.empty:
        tab_wh, tab_shop, tab_both = st.tabs(["🏭 تقارير المخزن", "🏪 تقارير المحل", "⚖️ ملف مدمج"])
        with tab_wh:
            render_location_reports(df_wh, "المخزن", "تقارير_المخزن_والفروقات.xlsx")
        with tab_shop:
            render_location_reports(df_shop, "المحل", "تقارير_المحل_والفروقات.xlsx")
        with tab_both:
            frames = [f for f in [df_wh, df_shop] if not f.empty]
            df_both = pd.concat(frames, ignore_index=True)
            st.dataframe(df_both, use_container_width=True, hide_index=True)
            sheets = {"الكل": df_both}
            for prefix, d in [("المخزن", df_wh), ("المحل", df_shop)]:
                if not d.empty:
                    sheets[f"{prefix}_الكل"] = d
                    sheets[f"{prefix}_الفقد"] = d[d["كمية الفقد (العجز)"] > 0]
                    sheets[f"{prefix}_الزيادة"] = d[d["كمية الزيادة"] > 0]
                    sheets[f"{prefix}_المصفاة"] = d[d["الفرق"] == 0]
            st.download_button("📥 تحميل تقرير الفروقات المدمج (Excel)", convert_multi_sheets_to_excel(sheets), "تقرير_الفروقات_المخزن_والمحل.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_both")
    else:
        st.info("👈 ارفع ملفات الإكسيل الخاصة بالمخزن و/أو المحل.")

# 5. تقرير ومجموعات جرد الأسبوع
else:
    st.subheader("✅ جدول ومجموعات جرد الأسبوع (متابعة محمد قطان)")
    today = datetime.date.today()
    week_num = today.isocalendar()[1]
    tasks_schedule = {
        "🧊 السبت: جرد الثلاجة (الجبن، اللانشون، الألبان، الخضار، الصوصات، زبدة، سمنة)": False,
        "🗓️ الأحد والأربعاء (الدفعة الأولى): مناديل، حفاضات، مواد التنظيف، غسيل الملابس والصحون، عناية شخصية": False,
        "🗓️ الإثنين: شيبس و سناكس، بسكويت وعلويات، نودلز، بقوليات سابية، إيس كريم، تمور، كاندي": False,
        "📦 الثلاثاء: جرد المخزن الشامل (بهارات، زيت وزيتون، دقيق وسكر، كورن فليكس، بن، حبوب)": False,
        "🗓️ الأربعاء والسبت (الدفعة الثانية): أخري استخدام مرة واحدة، بطاريات، منعمات الأقمشة، معطر جو، مبيدات حشرية": False,
        "🗓️ الخميس: المتبقيات والأقسام الإضافية (مشروم، ورق عنب، مخلل، صلصة، ضيافة العيد)": False,
    }
    if st.session_state.get("todo_week_num_v3") != week_num:
        st.session_state["todo_week_num_v3"] = week_num
        st.session_state["tasks_state_v3"] = tasks_schedule
    done = sum(1 for v in st.session_state["tasks_state_v3"].values() if v)
    for task_name in list(st.session_state["tasks_state_v3"].keys()):
        st.session_state["tasks_state_v3"][task_name] = st.checkbox(task_name, value=st.session_state["tasks_state_v3"][task_name], key=f"task_v3_{task_name}")
    pct = (done / len(tasks_schedule)) * 100
    st.progress(pct / 100)
    st.write(f"نسبة الإنجاز: **{pct:.1f}%**")
