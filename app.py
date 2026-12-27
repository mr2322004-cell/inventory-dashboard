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
    # دعم الأرقام السالبة المكتوبة بين قوسين مثل (12)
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

    keywords = [
        "صنف", "اسم", "مادة", "كود", "رمز", "باركود",
        "دفتر", "نظام", "افتراض", "فعلي", "مجرود", "فرق", "عجز", "زيادة", "رصيد"
    ]
    best_row = 0
    best_score = -1
    scan_limit = min(len(raw), 15)
    for idx in range(scan_limit):
        row_vals = [str(x).strip().lower() for x in raw.iloc[idx].tolist() if pd.notna(x)]
        score = sum(1 for v in row_vals if any(k in v for k in keywords))
        if score > best_score:
            best_score = score
            best_row = idx

    headers = [str(x).strip() if pd.notna(x) and str(x).strip() != "" else f"col_{i}" for i, x in enumerate(raw.iloc[best_row].tolist())]
    df = raw.iloc[best_row + 1:].copy()
    df.columns = headers
    df = df.dropna(how="all").reset_index(drop=True)
    return df, sheet_name

def load_inventory_csv_or_excel(uploaded_file, return_debug=False):
    uploaded_file.seek(0)
    name_lower = uploaded_file.name.lower()

    if name_lower.endswith(".csv"):
        df = pd.read_csv(uploaded_file, encoding="utf-8-sig", dtype=str)
        sheet_name = "CSV"
    else:
        df, sheet_name = read_excel_smart_header(uploaded_file)

    if df.empty:
        empty_df = pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "DateParsed", "SourceFile"])
        return (empty_df, {"file": uploaded_file.name, "sheet": sheet_name, "rows": 0}) if return_debug else empty_df

    df.columns = [str(c).strip() for c in df.columns]

    def find_col(exact_or_phrases, exclude_phrases=None):
        exclude_phrases = exclude_phrases or []
        for c in df.columns:
            cl = c.lower().strip()
            if any(ex in cl for ex in exclude_phrases):
                continue
            if any(k in cl for k in exact_or_phrases):
                return c
        return None

    code_col = find_col(["code", "كود", "رمز المادة", "رمز"], exclude_phrases=["باركود"])
    barcode_col = find_col(["barcode", "باركود"])
    detail_col = find_col(["detail", "اسم الصنف", "الصنف", "اسم المادة", "مادة", "البيان", "اسم"])
    sys_col = find_col(
        ["systemqty", "الكمية الدفترية", "دفترية", "كمية الوحدة الافتراضية", "افتراضية", "كمية نظام", "الكمية الحالية", "رصيد النظام", "نظام"],
        exclude_phrases=["فعلي", "مجرود", "فرق", "زيادة", "عجز", "فقد"]
    )
    act_col = find_col(
        ["actualqty", "الكمية الفعلية", "الكمية المجرودة", "مجرودة", "فعلي", "الجرد الفعلي"],
        exclude_phrases=["دفتر", "نظام", "فرق", "زيادة", "عجز", "فقد"]
    )
    diff_col = find_col(["فرق الجرد", "الفرق", "فرق", "diff", "variance"])

    if detail_col is None:
        detail_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]

    out = pd.DataFrame()
    out["Code"] = df[code_col].apply(format_code_as_text) if code_col else ""
    out["Barcode"] = df[barcode_col].apply(format_code_as_text) if barcode_col else ""
    out["Detail"] = df[detail_col].astype(str).str.strip()

    mask_empty_code = out["Code"] == ""
    split_codes = out.loc[mask_empty_code, "Detail"].apply(
        lambda x: x.split(" - ", 1)[0].strip() if " - " in x else ""
    )
    out.loc[mask_empty_code, "Code"] = split_codes.apply(format_code_as_text)

    sys_series = df[sys_col].apply(parse_number) if sys_col else pd.Series([0.0] * len(df), index=df.index)
    act_series = df[act_col].apply(parse_number) if act_col else pd.Series([0.0] * len(df), index=df.index)
    diff_series = df[diff_col].apply(parse_number) if diff_col else None

    # لو الدفتري غير موجود والفرق موجود مع الفعلي، نحسب الدفتري = الفعلي - الفرق
    if sys_col is None and act_col is not None and diff_series is not None:
        sys_series = (act_series - diff_series).apply(clean_tiny_float)
    # لو الفعلي غير موجود والفرق موجود مع الدفتري، نحسب الفعلي = الدفتري + الفرق
    elif act_col is None and sys_col is not None and diff_series is not None:
        act_series = (sys_series + diff_series).apply(clean_tiny_float)

    out["SystemQty"] = sys_series.apply(clean_tiny_float)
    out["ActualQty"] = act_series.apply(clean_tiny_float)
    out["DateParsed"] = pd.NaT
    out["SourceFile"] = uploaded_file.name

    out = out[
        (out["Detail"] != "")
        & (~out["Detail"].str.lower().isin(["nan", "none", "الإجمالي", "الاجمالي", "total", "المجموع"]))
    ].copy()

    debug_info = {
        "file": uploaded_file.name,
        "sheet": sheet_name,
        "rows": len(out),
        "sys_col": sys_col,
        "act_col": act_col,
        "diff_col": diff_col,
    }
    return (out, debug_info) if return_debug else out

def consolidate_inventory_df(df, sys_mode="last"):
    if df.empty:
        return pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "Count", "Sources"])
    work = df.copy()
    work["MatchKey"] = work.apply(
        lambda r: r["Code"] if r["Code"] else (r["Barcode"] if r["Barcode"] else r["Detail"]),
        axis=1
    )
    work = work.sort_values(by=["DateParsed", "SourceFile"], na_position="first")
    sys_agg = "last" if sys_mode == "last" else "first"
    agg = work.groupby("MatchKey", as_index=False).agg({
        "Code": "first",
        "Barcode": "first",
        "Detail": "first",
        "SystemQty": sys_agg,
        "ActualQty": "sum",
        "SourceFile": ["count", lambda s: " | ".join(sorted(set(s)))]
    })
    agg.columns = ["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "Count", "Sources"]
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
        return pd.DataFrame(columns=["MatchKey", "Code", "Barcode", "Detail", "SystemQty", "ActualQty", "Count", "Sources", "SourceFile"])
    combined = pd.concat(dfs, ignore_index=True)
    return consolidate_inventory_df(combined, sys_mode=sys_mode) if consolidate else combined

def build_variance_table(df_consolidated, location_label):
    if df_consolidated.empty:
        return pd.DataFrame(columns=[
            "الموقع", "الكود", "اسم الصنف", "الكمية الدفترية", "الكمية الفعلية",
            "الفرق", "كمية الزيادة", "كمية الفقد (العجز)", "الحالة"
        ])
    out = pd.DataFrame()
    out["الموقع"] = location_label
    out["الكود"] = df_consolidated.apply(
        lambda r: r["Code"] if r["Code"] else (r["Barcode"] if r["Barcode"] else r["MatchKey"]),
        axis=1
    )
    out["اسم الصنف"] = df_consolidated["Detail"]
    out["الكمية الدفترية"] = df_consolidated["SystemQty"].apply(clean_tiny_float)
    out["الكمية الفعلية"] = df_consolidated["ActualQty"].apply(clean_tiny_float)
    out["الفرق"] = (out["الكمية الفعلية"] - out["الكمية الدفترية"]).apply(clean_tiny_float)
    out["كمية الزيادة"] = out["الفرق"].apply(lambda x: x if x > 0 else 0.0)
    out["كمية الفقد (العجز)"] = out["الفرق"].apply(lambda x: -x if x < 0 else 0.0)
    out["الحالة"] = out["الفرق"].apply(
        lambda x: "زيادة" if x > 0 else ("فقد (عجز)" if x < 0 else "مصفى / مظبوط")
    )
    return out.sort_values(by="الفرق", ascending=True).reset_index(drop=True)

def convert_df_to_excel(df_to_export):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_to_export.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

def convert_multi_sheets_to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet_name, df_sheet in sheets_dict.items():
            safe_name = str(sheet_name)[:31]
            df_sheet.to_excel(writer, index=False, sheet_name=safe_name)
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

# ---------------------------------------------------------
# 1. قسم جرد الأصناف والكميات
# ---------------------------------------------------------
if main_mode == "🛒 جرد الأصناف والكميات":
    st.subheader("🛒 جرد أصناف المخزن أو المحل (عرض كميات النظام وإدخال الكمية الفعلية)")
    qty_files = st.file_uploader(
        "📁 ارفع ملفات الجرد (CSV أو Excel - يقبل ملف أو أكثر):",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True
    )

    if qty_files:
        try:
            df_qty = load_multiple_inventory_files(qty_files, consolidate=True, sys_mode="last")
            st.success(f"تم قراءة {len(qty_files)} ملف بنجاح! عدد الأصناف بعد التجميع: {len(df_qty)}")
            st.markdown("---")
            inventory_data = []

            for i, row in df_qty.iterrows():
                item_name = row["Detail"]
                item_code = row["Code"] if row["Code"] else (row["Barcode"] if row["Barcode"] else f"PRD-{i+1}")
                system_qty = row["SystemQty"]

                with st.container():
                    st.markdown(f"""
                    <div style="background: #151f32; padding: 12px; border-radius: 10px; border: 1px solid #29364b; margin-bottom: 10px;">
                        <h4 style="margin: 0; color: #38bdf8;">📦 الكود: {item_code} | {item_name}</h4>
                    </div>
                    """, unsafe_allow_html=True)

                    col_sys, col_act = st.columns([1, 1])
                    with col_sys:
                        st.metric("كمية النظام", f"{fmt_num(system_qty)}")
                    with col_act:
                        actual_qty = st.number_input("الكمية الفعلية", min_value=0.0, step=1.0, value=float(row["ActualQty"]), key=f"act_{i}")

                inventory_data.append({
                    "م": len(inventory_data) + 1,
                    "كود الصنف": item_code,
                    "اسم الصنف": item_name,
                    "كمية النظام": system_qty,
                    "الكمية الفعلية": actual_qty,
                })
                st.markdown("---")

            df_result = pd.DataFrame(inventory_data)
            excel_bytes = convert_df_to_excel(df_result)
            st.download_button(
                "📥 تحميل تقرير الجرد (Excel)",
                excel_bytes,
                "تقرير_الجرد.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.error(f"خطأ في قراءة الملف: {e}")
    else:
        st.info("👈 يرجى رفع ملف الجرد أعلاه لعرض الأصناف مباشرة.")

# ---------------------------------------------------------
# 2. مقارنة المخزن والمحل
# ---------------------------------------------------------
elif main_mode == "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)":
    st.subheader("🔄 مقارنة جرد المخزن والمحل")
    st.caption("يقبل رفع ملف واحد أو عدة ملفات معاً لكل من المحل (فوق) والمخزن (تحت) مع حساب الفرق بعد التجميع.")

    sys_mode_comp = st.radio(
        "طريقة أخذ رصيد النظام عند التكرار:",
        options=["last", "first"],
        format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)",
        horizontal=True,
        key="sys_mode_comp"
    )

    col_up1, col_up2 = st.columns(2)
    with col_up1:
        shop_files = st.file_uploader(
            "🏪 ارفع ملفات جرد المحل (فوق - يقبل ملفات كتير):",
            type=["csv", "xlsx", "xls"],
            accept_multiple_files=True,
            key="shop_comp"
        )
    with col_up2:
        wh_files = st.file_uploader(
            "🏭 ارفع ملفات جرد المخزن (تحت - يقبل ملفات كتير):",
            type=["csv", "xlsx", "xls"],
            accept_multiple_files=True,
            key="wh_comp"
        )

    if shop_files and wh_files:
        try:
            df_shop = load_multiple_inventory_files(shop_files, consolidate=True, sys_mode=sys_mode_comp)
            df_wh = load_multiple_inventory_files(wh_files, consolidate=True, sys_mode=sys_mode_comp)

            st.info(f"تم دمج {len(shop_files)} ملف للمحل (فوق) و {len(wh_files)} ملف للمخزن (تحت).")

            shop_sys = clean_tiny_float(df_shop["SystemQty"].sum())
            shop_act = clean_tiny_float(df_shop["ActualQty"].sum())
            shop_diff = clean_tiny_float(shop_act - shop_sys)

            wh_sys = clean_tiny_float(df_wh["SystemQty"].sum())
            wh_act = clean_tiny_float(df_wh["ActualQty"].sum())
            wh_diff = clean_tiny_float(wh_act - wh_sys)

            both_sys = clean_tiny_float(shop_sys + wh_sys)
            both_act = clean_tiny_float(shop_act + wh_act)
            both_diff = clean_tiny_float(both_act - both_sys)

            st.markdown("### 📌 ملخص الفروقات")
            m1, m2, m3 = st.columns(3)
            with m1:
                st.metric("تحت (المخزن) - سيستم / فعلي", f"{fmt_num(wh_sys)} / {fmt_num(wh_act)}", delta=describe_diff(wh_diff))
            with m2:
                st.metric("فوق (المحل) - سيستم / فعلي", f"{fmt_num(shop_sys)} / {fmt_num(shop_act)}", delta=describe_diff(shop_diff))
            with m3:
                st.metric("الاثنين مع بعض - سيستم / فعلي", f"{fmt_num(both_sys)} / {fmt_num(both_act)}", delta=describe_diff(both_diff))

            shop_grp = df_shop.rename(columns={"SystemQty": "s_top", "ActualQty": "a_top"})
            wh_grp = df_wh.rename(columns={"SystemQty": "s_bot", "ActualQty": "a_bot"})

            merged = pd.merge(shop_grp, wh_grp, on="MatchKey", how="outer", suffixes=("_shop", "_wh"))
            merged["اسم الصنف"] = merged["Detail_shop"].fillna(merged["Detail_wh"]).fillna("")
            merged["s_top"] = merged["s_top"].fillna(0.0).apply(clean_tiny_float)
            merged["a_top"] = merged["a_top"].fillna(0.0).apply(clean_tiny_float)
            merged["s_bot"] = merged["s_bot"].fillna(0.0).apply(clean_tiny_float)
            merged["a_bot"] = merged["a_bot"].fillna(0.0).apply(clean_tiny_float)

            st.markdown("### 📝 ملخص الأصناف (فقد / زيادة)")
            quick_lines = []
            export_rows = []
            item_cards_html = []

            for _, r in merged.iterrows():
                name = r["اسم الصنف"]
                s_t, a_t = r["s_top"], r["a_top"]
                s_b, a_b = r["s_bot"], r["a_bot"]

                d_t = clean_tiny_float(a_t - s_t)
                d_b = clean_tiny_float(a_b - s_b)
                tot_s = clean_tiny_float(s_t + s_b)
                tot_a = clean_tiny_float(a_t + a_b)
                tot_d = clean_tiny_float(tot_a - tot_s)

                quick_label = short_loss_gain_label(tot_d)
                quick_lines.append(f"<p style='margin: 5px 0;'><b>{name}:</b> {quick_label}</p>")

                item_cards_html.append(f"""
                <div style="background: #151f32; padding: 12px; border-radius: 10px; border: 1px solid #29364b; margin-bottom: 10px;">
                    <h4 style="margin: 0 0 6px 0; color: #38bdf8;">{name}</h4>
                    <p style="margin: 2px 0;"><b>إجمالي الصنف (فوق + تحت):</b> سيستم <b>{fmt_num(tot_s)}</b> مقابل فعلي <b>{fmt_num(tot_a)}</b> ← <b>{describe_diff(tot_d)}</b></p>
                    <p style="margin: 2px 0; color: #cbd5e1; font-size: 14px;">فوق (المحل): {fmt_num(s_t)} ← {fmt_num(a_t)} ({describe_diff(d_t)}) | تحت (المخزن): {fmt_num(s_b)} ← {fmt_num(a_b)} ({describe_diff(d_b)})</p>
                </div>
                """)

                export_rows.append({
                    "اسم الصنف": name,
                    "الخلاصة": quick_label,
                    "إجمالي السيستم": tot_s,
                    "إجمالي الفعلي": tot_a,
                    "إجمالي الفرق": tot_d,
                    "فوق سيستم": s_t,
                    "فوق فعلي": a_t,
                    "فرق فوق": d_t,
                    "تحت سيستم": s_b,
                    "تحت فعلي": a_b,
                    "فرق تحت": d_b,
                })

            st.markdown(f"""
            <div style="background: #151f32; padding: 14px; border-radius: 12px; border: 1px solid #29364b; margin-bottom: 16px;">
                {''.join(quick_lines)}
            </div>
            """, unsafe_allow_html=True)

            st.markdown("### 📋 وضع كل صنف لوحده")
            for card_html in item_cards_html:
                st.markdown(card_html, unsafe_allow_html=True)

            if export_rows:
                excel_bytes = convert_df_to_excel(pd.DataFrame(export_rows))
                st.download_button(
                    "📥 تحميل ملخص الأصناف (Excel)",
                    excel_bytes,
                    "ملخص_المقارنة_والأصناف.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        except Exception as e:
            st.error(f"حدث خطأ أثناء المقارنة: {e}")
    else:
        st.info("👈 ارفع ملفات جرد المحل وملفات جرد المخزن معاً لعرض الفروقات ووضع كل صنف.")

# ---------------------------------------------------------
# 3. معادلة الجرد اليومي المدمج
# ---------------------------------------------------------
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج (رمز الصنف، اسم الصنف، والكمية)")
    master_file = st.file_uploader("📁 1. ارفع الملف الأساسي (رمز المادة.xlsx):", type=["xlsx", "xls", "csv"])
    eq_files = st.file_uploader(
        "📁 2. ارفع ملفات الجرد اليومي دفعة واحدة (بدون ملف رمز المادة):",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True
    )

    sys_mode_eq = st.radio(
        "طريقة أخذ رصيد النظام عند التكرار:",
        options=["last", "first"],
        format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)",
        horizontal=True,
        key="sys_mode_eq"
    )

    master_name_to_code = {}
    master_filename = ""
    if master_file is not None:
        master_filename = master_file.name.strip().lower()
        try:
            master_file.seek(0)
            df_m = pd.read_csv(master_file, encoding="utf-8-sig") if master_file.name.lower().endswith(".csv") else pd.read_excel(master_file)
            for val in df_m.iloc[:, 0].dropna():
                val_str = str(val).strip()
                if '-' in val_str:
                    p = val_str.split('-', 1)
                    code_val = format_code_as_text(p[0])
                    name_val = p[1].strip().lower()
                    master_name_to_code[name_val] = code_val
            st.success("تم قراءة الملف الأساسي لرموز المواد بنجاح!")
        except Exception as e:
            st.error(f"خطأ في قراءة الملف الأساسي: {e}")

    if eq_files and master_file:
        try:
            filtered_eq_files = [
                ef for ef in eq_files
                if ef.name.strip().lower() != master_filename and "رمز" not in ef.name.strip().lower()
            ]
            skipped_count = len(eq_files) - len(filtered_eq_files)
            if skipped_count > 0:
                st.warning(f"تم استبعاد {skipped_count} ملف يبدو أنه ملف رموز المواد حتى لا يفسد حساب الكميات.")

            if not filtered_eq_files:
                st.error("لم يتبقَّ أي ملفات جرد يومي بعد استبعاد ملف الرموز. ارفع ملفات الجرد اليومي فقط.")
                st.stop()

            all_names = [ef.name for ef in filtered_eq_files]
            selected_names = st.multiselect(
                "🎛️ اختر الملفات الداخلة في الحساب (يمكنك إزالة أي ملف قديم أو متكرر من هنا):",
                options=all_names,
                default=all_names
            )
            active_files = [ef for ef in filtered_eq_files if ef.name in selected_names]
            if not active_files:
                st.warning("اختر ملفاً واحداً على الأقل لعرض الحساب.")
                st.stop()

            combined_eq = load_multiple_inventory_files(active_files, consolidate=False)
            combined_eq = combined_eq.sort_values(by=["DateParsed", "SourceFile"], na_position="first")

            def get_official_code(row):
                item_name = str(row["Detail"]).strip().lower()
                for m_name, m_code in master_name_to_code.items():
                    if m_name in item_name or item_name in m_name:
                        return m_code
                return format_code_as_text(row["Code"]) if row["Code"] else format_code_as_text(row["Barcode"])

            combined_eq["رمز المادة الرسمي"] = combined_eq.apply(get_official_code, axis=1)
            combined_eq["اسم الصنف"] = combined_eq["Detail"].astype(str).str.strip()
            combined_eq["الكمية الدفترية"] = combined_eq["SystemQty"].apply(parse_number)
            combined_eq["الكمية الفعلية"] = combined_eq["ActualQty"].apply(parse_number)

            sys_agg = "last" if sys_mode_eq == "last" else "first"
            eq_agg = combined_eq.groupby("رمز المادة الرسمي", as_index=False).agg({
                "اسم الصنف": "first",
                "الكمية الدفترية": sys_agg,
                "الكمية الفعلية": "sum",
            })
            eq_agg["الكمية الدفترية"] = eq_agg["الكمية الدفترية"].apply(clean_tiny_float)
            eq_agg["الكمية الفعلية"] = eq_agg["الكمية الفعلية"].apply(clean_tiny_float)
            eq_agg["الفرق"] = (eq_agg["الكمية الفعلية"] - eq_agg["الكمية الدفترية"]).apply(clean_tiny_float)
            eq_agg["كمية الزيادة"] = eq_agg["الفرق"].apply(lambda x: x if x > 0 else 0.0)
            eq_agg["كمية الفقد (العجز)"] = eq_agg["الفرق"].apply(lambda x: -x if x < 0 else 0.0)
            eq_agg["الحالة"] = eq_agg["الفرق"].apply(
                lambda x: "زيادة" if x > 0 else ("فقد (عجز)" if x < 0 else "مصفى / مظبوط")
            )

            st.success(f"تم دمج وتحليل عدد {len(active_files)} ملفات بنجاح واستخراج رموز المواد الرسمية!")

            eq_tab_all, eq_tab1, eq_tab2, eq_tab3, eq_tab4 = st.tabs([
                "📋 الجرد كله (فقد وزيادة ومظبوط)",
                "➕ أصناف الزيادة",
                "📉 أصناف الفقد (العجز)",
                "📌 رمز الصنف + اسم الصنف + كمية الزيادة",
                "📌 رمز الصنف + اسم الصنف + كمية الفقد",
            ])

            with eq_tab_all:
                df_all_view = eq_agg[[
                    "رمز المادة الرسمي", "اسم الصنف", "الكمية الدفترية", "الكمية الفعلية",
                    "الفرق", "كمية الزيادة", "كمية الفقد (العجز)", "الحالة"
                ]].copy()
                st.dataframe(df_all_view, use_container_width=True, hide_index=True)

                multi_sheets = {
                    "الجرد_كله": df_all_view,
                    "الزيادة": eq_agg[eq_agg["كمية الزيادة"] > 0].copy(),
                    "الفقد": eq_agg[eq_agg["كمية الفقد (العجز)"] > 0].copy(),
                    "المصفى_المظبوط": eq_agg[eq_agg["الفرق"] == 0].copy(),
                }
                st.download_button(
                    "📥 تحميل الجرد كله (Excel متعدد الشيتات)",
                    convert_multi_sheets_to_excel(multi_sheets),
                    "الجرد_كله_متعدد_الشيتات.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with eq_tab1:
                df_surplus = eq_agg[eq_agg["كمية الزيادة"] > 0].copy()
                st.dataframe(df_surplus, use_container_width=True, hide_index=True)
                if not df_surplus.empty:
                    st.download_button("📥 تحميل تقرير الزيادة (Excel)", convert_df_to_excel(df_surplus), "اصناف_الزيادة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab2:
                df_short = eq_agg[eq_agg["كمية الفقد (العجز)"] > 0].copy()
                st.dataframe(df_short, use_container_width=True, hide_index=True)
                if not df_short.empty:
                    st.download_button("📥 تحميل تقرير الفقد (Excel)", convert_df_to_excel(df_short), "اصناف_الفقد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab3:
                df_code_surplus = eq_agg[eq_agg["كمية الزيادة"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الزيادة"]].copy()
                st.dataframe(df_code_surplus, use_container_width=True, hide_index=True)
                if not df_code_surplus.empty:
                    st.download_button("📥 تحميل تقرير الزيادة (رمز واسم وكمية)", convert_df_to_excel(df_code_surplus), "رمز_واسم_وكمية_الزيادة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab4:
                df_code_short = eq_agg[eq_agg["كمية الفقد (العجز)"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الفقد (العجز)"]].copy()
                st.dataframe(df_code_short, use_container_width=True, hide_index=True)
                if not df_code_short.empty:
                    st.download_button("📥 تحميل تقرير الفقد (رمز واسم وكمية)", convert_df_to_excel(df_code_short), "رمز_واسم_وكمية_الفقد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        except Exception as e:
            st.error(f"حدث خطأ أثناء معالجة معادلة الجرد: {e}")
    else:
        st.info("👈 يرجى رفع الملف الأساسي (رمز المادة) أولاً، ثم رفع ملفات الجرد اليومي لتظهر النتائج فوراً.")

# ---------------------------------------------------------
# 4. ملفات الفروقات (المخزن والمحل)
# ---------------------------------------------------------
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (المخزن والمحل)")
    st.caption("تقارير منفصلة وواضحة لكل من المخزن والمحل: الكل (فقد + زيادة) + الفقد + الزيادة + الأصناف المصفاة/المظبوطة.")

    sys_mode_var = st.radio(
        "طريقة أخذ رصيد النظام عند التكرار:",
        options=["last", "first"],
        format_func=lambda x: "أحدث قراءة (last)" if x == "last" else "أول قراءة (first)",
        horizontal=True,
        key="sys_mode_var"
    )

    col_var_wh, col_var_sh = st.columns(2)
    with col_var_wh:
        wh_var_files = st.file_uploader(
            "🏭 ملفات إكسيل المخزن والفروقات (يقبل أكثر من ملف):",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="var_wh_files"
        )
    with col_var_sh:
        shop_var_files = st.file_uploader(
            "🏪 ملفات إكسيل المحل والفروقات (يقبل أكثر من ملف):",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="var_shop_files"
        )

    def process_files_safe(files, loc_label):
        loaded = []
        debugs = []
        errors = []
        for f in files or []:
            try:
                part, dbg = load_inventory_csv_or_excel(f, return_debug=True)
                debugs.append(dbg)
                if part.empty:
                    errors.append(f"{f.name}: لا توجد صفوف صالحة بعد التنظيف")
                else:
                    loaded.append(part)
            except Exception as e:
                errors.append(f"{f.name}: {e}")
        if not loaded:
            return pd.DataFrame(), errors, debugs
        combined = pd.concat(loaded, ignore_index=True)
        cons = consolidate_inventory_df(combined, sys_mode=sys_mode_var)
        return build_variance_table(cons, loc_label), errors, debugs

    wh_dbg, shop_dbg = [], []
    if wh_var_files or shop_var_files:
        df_wh_var, wh_errs, wh_dbg = process_files_safe(wh_var_files, "المخزن")
        df_shop_var, shop_errs, shop_dbg = process_files_safe(shop_var_files, "المحل")

        if not df_wh_var.empty:
            st.session_state["cached_wh_var"] = df_wh_var
        if not df_shop_var.empty:
            st.session_state["cached_shop_var"] = df_shop_var

        for err in wh_errs + shop_errs:
            st.warning(f"⚠️ {err}")
    else:
        df_wh_var = st.session_state.get("cached_wh_var", pd.DataFrame())
        df_shop_var = st.session_state.get("cached_shop_var", pd.DataFrame())

    if wh_dbg or shop_dbg:
        with st.expander("🔎 فحص الأعمدة المكتشفة من ملفات الإكسيل"):
            st.write("المخزن:", wh_dbg)
            st.write("المحل:", shop_dbg)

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

    if not df_wh_var.empty or not df_shop_var.empty:
        tab_shop, tab_wh, tab_both = st.tabs([
            "🏪 تقارير المحل",
            "🏭 تقارير المخزن",
            "⚖️ ملف مدمج (المحل + المخزن)"
        ])

        with tab_shop:
            render_location_reports(df_shop_var, "المحل", "تقارير_المحل_والفروقات.xlsx")

        with tab_wh:
            render_location_reports(df_wh_var, "المخزن", "تقارير_المخزن_والفروقات.xlsx")

        with tab_both:
            frames = [f for f in [df_shop_var, df_wh_var] if not f.empty]
            if frames:
                df_combined_var = pd.concat(frames, ignore_index=True)
                st.dataframe(df_combined_var, use_container_width=True, hide_index=True)

                sheets_all = {"الكل_المحل_والمخزن": df_combined_var}
                if not df_shop_var.empty:
                    sheets_all["المحل_الكل"] = df_shop_var
                    sheets_all["المحل_الفقد"] = df_shop_var[df_shop_var["كمية الفقد (العجز)"] > 0]
                    sheets_all["المحل_الزيادة"] = df_shop_var[df_shop_var["كمية الزيادة"] > 0]
                    sheets_all["المحل_المصفاة"] = df_shop_var[df_shop_var["الفرق"] == 0]
                if not df_wh_var.empty:
                    sheets_all["المخزن_الكل"] = df_wh_var
                    sheets_all["المخزن_الفقد"] = df_wh_var[df_wh_var["كمية الفقد (العجز)"] > 0]
                    sheets_all["المخزن_الزيادة"] = df_wh_var[df_wh_var["كمية الزيادة"] > 0]
                    sheets_all["المخزن_المصفاة"] = df_wh_var[df_wh_var["الفرق"] == 0]

                st.download_button(
                    "📥 تحميل تقرير الفروقات المدمج (Excel متعدد الشيتات)",
                    convert_multi_sheets_to_excel(sheets_all),
                    "تقرير_الفروقات_المحل_والمخزن.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_both_var"
                )
    else:
        st.info("👈 ارفع ملفات الإكسيل الخاصة بالمخزن و/أو المحل لبدء تحليل الفروقات.")

# ---------------------------------------------------------
# 5. تقرير ومجموعات جرد الأسبوع
# ---------------------------------------------------------
else:
    st.subheader("✅ جدول ومجموعات جرد الأسبوع (متابعة محمد قطان)")
    today = datetime.date.today()
    current_week_number = today.isocalendar()[1]
    tasks_schedule = {
        "🧊 السبت: جرد الثلاجة (الجبن، اللانشون، الألبان، الخضار، الصوصات، زبدة، سمنة)": False,
        "🗓️ الأحد والأربعاء (الدفعة الأولى): مناديل، حفاضات، مواد التنظيف، غسيل الملابس والصحون، عناية شخصية": False,
        "🗓️ الإثنين: شيبس و سناكس، بسكويت وعلويات، نودلز، بقوليات سابية، إيس كريم، تمور، كاندي": False,
        "📦 الثلاثاء: جرد المخزن الشامل (بهارات، زيت وزيتون، دقيق وسكر، كورن فليكس، بن، حبوب)": False,
        "🗓️ الأربعاء والسبت (الدفعة الثانية): أخري استخدام مرة واحدة، بطاريات، منعمات الأقمشة، معطر جو، مبيدات حشرية": False,
        "🗓️ الخميس: المتبقيات والأقسام الإضافية (مشروم، ورق عنب، مخلل، صلصة، ضيافة العيد)": False,
    }
    if 'todo_week_num_v3' not in st.session_state or st.session_state['todo_week_num_v3'] != current_week_number:
        st.session_state['todo_week_num_v3'] = current_week_number
        st.session_state['tasks_state_v3'] = tasks_schedule

    completed_count = sum(1 for v in st.session_state['tasks_state_v3'].values() if v)
    total_tasks = len(st.session_state['tasks_state_v3'])
    for task_name in list(st.session_state['tasks_state_v3'].keys()):
        is_checked = st.checkbox(task_name, value=st.session_state['tasks_state_v3'][task_name], key=f"task_v3_{task_name}")
        st.session_state['tasks_state_v3'][task_name] = is_checked

    progress_pct = (completed_count / total_tasks) * 100 if total_tasks > 0 else 0
    st.progress(progress_pct / 100)
    st.write(f"نسبة الإنجاز: **{progress_pct:.1f}%**")
