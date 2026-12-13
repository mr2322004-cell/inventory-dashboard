import io
import pandas as pd
import streamlit as st
import datetime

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
st.caption("جرد الأصناف مباشرة + مقارنة المحل والمخزن والمناقلة + معادلة الجرد اليومي + تقرير الأسبوع")

main_mode = st.sidebar.radio(
    "📂 الأقسام الرئيسية:",
    [
        "🛒 جرد الأصناف والكميات",
        "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)",
        "🧮 معادلة الجرد اليومي المدمج",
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

def clean_tiny_float(val, tol=1e-4):
    try:
        num = float(val)
        if pd.isna(num):
            return 0.0
        return 0.0 if abs(num) < tol else round(num, 3)
    except Exception:
        return 0.0

def load_inventory_csv_or_excel(uploaded_file):
    if uploaded_file.name.lower().endswith(".csv"):
        df = pd.read_csv(uploaded_file, encoding="utf-8-sig", dtype=str)
    else:
        df = pd.read_excel(uploaded_file, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

    code_col = next((c for c in df.columns if c.lower() in ["code", "كود", "رمز"]), None)
    barcode_col = next((c for c in df.columns if c.lower() in ["barcode", "باركود"]), None)
    detail_col = next((c for c in df.columns if c.lower() in ["detail", "صنف", "اسم الصنف", "اسم", "مادة"]), None)
    sys_col = next((c for c in df.columns if c.lower() in ["systemqty", "كمية نظام", "الكمية الحالية", "دفترية"]), None)
    act_col = next((c for c in df.columns if c.lower() in ["actualqty", "الكمية الفعلية", "فعلي"]), None)

    if detail_col is None:
        detail_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]
    if sys_col is None:
        sys_col = df.columns[-3] if len(df.columns) >= 3 else df.columns[-1]
    if act_col is None:
        act_col = df.columns[-2] if len(df.columns) >= 2 else df.columns[-1]

    out = pd.DataFrame()
    out["Code"] = df[code_col].apply(format_code_as_text) if code_col else ""
    out["Barcode"] = df[barcode_col].apply(format_code_as_text) if barcode_col else ""
    out["Detail"] = df[detail_col].astype(str).str.strip()
    out["SystemQty"] = df[sys_col].apply(clean_tiny_float)
    out["ActualQty"] = df[act_col].apply(clean_tiny_float)
    out = out[out["Detail"] != ""].copy()
    return out

def convert_df_to_excel(df_to_export):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_to_export.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

# ---------------------------------------------------------
# 1. قسم جرد الأصناف والكميات
# ---------------------------------------------------------
if main_mode == "🛒 جرد الأصناف والكميات":
    st.subheader("🛒 جرد أصناف المخزن أو المحل (عرض كميات النظام وإدخال الكمية الفعلية)")
    qty_file = st.file_uploader("📁 ارفع ملف الجرد (CSV أو Excel):", type=["csv", "xlsx", "xls"])

    if qty_file is not None:
        try:
            df_qty = load_inventory_csv_or_excel(qty_file)
            st.success(f"تم قراءة الملف بنجاح! عدد الأصناف: {len(df_qty)}")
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
                        st.metric("كمية النظام", f"{system_qty}")
                    with col_act:
                        actual_qty = st.number_input("الكمية الفعلية", min_value=0.0, step=1.0, value=float(row["ActualQty"]), key=f"act_{i}")

                inventory_data.append({
                    "م": len(inventory_data) + 1,
                    "كود الصنف": item_code,
                    "اسم الصنف": item_name,
                    "كمية النظام": system_qty,
                    "الكمية الفعلية": actual_qty
                })
                st.markdown("---")

            if st.button("💾 حفظ وتصدير تقرير الجرد (Excel)"):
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
# 2. مقارنة المخزن والمحل (مناقلة وتسوية + مقارنة الإجماليات)
# ---------------------------------------------------------
elif main_mode == "🔄 مقارنة المخزن والمحل (مناقلة وتسوية)":
    st.subheader("🔄 مقارنة جرد المخزن وجرد المحل (إجمالي كل جهة، الإجمالي معاً، سيستم وفعلي، ومناقلة)")
    st.caption("جرد المحل يُعالج كـ **تسوية**، وجرد المخزن يُعالج كـ **مناقلة**.")

    col_up1, col_up2 = st.columns(2)
    with col_up1:
        shop_file = st.file_uploader("🏪 ارفع ملف جرد المحل (فوق - تسوية):", type=["csv", "xlsx", "xls"], key="shop_comp")
    with col_up2:
        wh_file = st.file_uploader("🏭 ارفع ملف جرد المخزن (تحت - مناقلة):", type=["csv", "xlsx", "xls"], key="wh_comp")

    if shop_file is not None and wh_file is not None:
        try:
            df_shop = load_inventory_csv_or_excel(shop_file)
            df_wh = load_inventory_csv_or_excel(wh_file)

            # إجماليات المحل لوحده
            shop_sys_total = clean_tiny_float(df_shop["SystemQty"].sum())
            shop_act_total = clean_tiny_float(df_shop["ActualQty"].sum())
            shop_diff_total = clean_tiny_float(shop_act_total - shop_sys_total)

            # إجماليات المخزن لوحده
            wh_sys_total = clean_tiny_float(df_wh["SystemQty"].sum())
            wh_act_total = clean_tiny_float(df_wh["ActualQty"].sum())
            wh_diff_total = clean_tiny_float(wh_act_total - wh_sys_total)

            # إجماليات الاثنين مع بعض
            both_sys_total = clean_tiny_float(shop_sys_total + wh_sys_total)
            both_act_total = clean_tiny_float(shop_act_total + wh_act_total)
            both_diff_total = clean_tiny_float(both_act_total - both_sys_total)

            st.markdown("### 📌 مقارنة إجمالي السيستم والفعلي (المحل لوحده / المخزن لوحده / الاثنين معاً)")
            c1, c2, c3 = st.columns(3)
            with c1:
                st.metric("المحل لوحده (سيستم / فعلي)", f"{shop_sys_total} / {shop_act_total}", delta=f"فرق: {shop_diff_total}")
            with c2:
                st.metric("المخزن لوحده (سيستم / فعلي)", f"{wh_sys_total} / {wh_act_total}", delta=f"فرق: {wh_diff_total}")
            with c3:
                st.metric("المحل + المخزن معاً (سيستم / فعلي)", f"{both_sys_total} / {both_act_total}", delta=f"فرق: {both_diff_total}")

            summary_comparison_df = pd.DataFrame([
                {
                    "الجهة": "المحل لوحده (فوق - تسوية)",
                    "عدد الأصناف": len(df_shop),
                    "إجمالي السيستم": shop_sys_total,
                    "إجمالي الفعلي": shop_act_total,
                    "الفرق (فعلي - سيستم)": shop_diff_total
                },
                {
                    "الجهة": "المخزن لوحده (تحت - مناقلة)",
                    "عدد الأصناف": len(df_wh),
                    "إجمالي السيستم": wh_sys_total,
                    "إجمالي الفعلي": wh_act_total,
                    "الفرق (فعلي - سيستم)": wh_diff_total
                },
                {
                    "الجهة": "الإجمالي معاً (المحل + المخزن)",
                    "عدد الأصناف": len(df_shop) + len(df_wh),
                    "إجمالي السيستم": both_sys_total,
                    "إجمالي الفعلي": both_act_total,
                    "الفرق (فعلي - سيستم)": both_diff_total
                }
            ])

            st.markdown("### 📊 جدول مقارنة الإجماليات")
            st.dataframe(summary_comparison_df, use_container_width=True, hide_index=True)

            # مقارنة السيستم والفعلي بين المخزن والمحل
            sys_gap_wh_vs_shop = clean_tiny_float(wh_sys_total - shop_sys_total)
            act_gap_wh_vs_shop = clean_tiny_float(wh_act_total - shop_act_total)

            if shop_diff_total == 0 and wh_diff_total == 0:
                st.success(f"السيستم والفعلي متطابقان في المحل والمخزن! (إجمالي السيستم معاً = {both_sys_total} | إجمالي الفعلي معاً = {both_act_total})")
            else:
                st.warning(
                    f"مقارنة السيستم والفعلي: إجمالي السيستم معاً = **{both_sys_total}** مقابل إجمالي الفعلي معاً = **{both_act_total}** "
                    f"(إجمالي الفروق = **{both_diff_total}** | فرق السيستم بين المخزن والمحل = **{sys_gap_wh_vs_shop}** | فرق الفعلي بين المخزن والمحل = **{act_gap_wh_vs_shop}**)"
                )

            # دمج الأصناف لحساب المناقلة والتسوية
            df_shop["MatchKey"] = df_shop.apply(lambda r: r["Barcode"] if r["Barcode"] else r["Detail"], axis=1)
            df_wh["MatchKey"] = df_wh.apply(lambda r: r["Barcode"] if r["Barcode"] else r["Detail"], axis=1)

            shop_grp = df_shop.groupby("MatchKey", as_index=False).agg({
                "Code": "first",
                "Barcode": "first",
                "Detail": "first",
                "SystemQty": "sum",
                "ActualQty": "sum"
            }).rename(columns={"SystemQty": "نظام_المحل_فوق", "ActualQty": "فعلي_المحل_فوق"})

            wh_grp = df_wh.groupby("MatchKey", as_index=False).agg({
                "Code": "first",
                "Barcode": "first",
                "Detail": "first",
                "SystemQty": "sum",
                "ActualQty": "sum"
            }).rename(columns={"SystemQty": "نظام_المخزن_تحت", "ActualQty": "فعلي_المخزن_تحت"})

            merged = pd.merge(shop_grp, wh_grp, on="MatchKey", how="outer", suffixes=("_shop", "_wh"))
            merged["الباركود"] = merged["Barcode_shop"].fillna(merged["Barcode_wh"]).fillna("")
            merged["اسم الصنف"] = merged["Detail_shop"].fillna(merged["Detail_wh"]).fillna("")
            merged["نظام_المحل_فوق"] = merged["نظام_المحل_فوق"].fillna(0.0).apply(clean_tiny_float)
            merged["فعلي_المحل_فوق"] = merged["فعلي_المحل_فوق"].fillna(0.0).apply(clean_tiny_float)
            merged["نظام_المخزن_تحت"] = merged["نظام_المخزن_تحت"].fillna(0.0).apply(clean_tiny_float)
            merged["فعلي_المخزن_تحت"] = merged["فعلي_المخزن_تحت"].fillna(0.0).apply(clean_tiny_float)

            merged["تسوية_المحل"] = (merged["فعلي_المحل_فوق"] - merged["نظام_المحل_فوق"]).apply(clean_tiny_float)
            merged["فرق_المخزن"] = (merged["فعلي_المخزن_تحت"] - merged["نظام_المخزن_تحت"]).apply(clean_tiny_float)

            def calc_transfer(row):
                needed_for_shop = max(0.0, -row["تسوية_المحل"])
                available_in_wh = max(0.0, row["فعلي_المخزن_تحت"])
                if needed_for_shop > 0 and available_in_wh > 0:
                    qty = min(needed_for_shop, available_in_wh)
                    return f"مناقلة للمحل: {clean_tiny_float(qty)}"
                if row["تسوية_المحل"] != 0:
                    return "تسوية محل فقط"
                if row["فرق_المخزن"] != 0:
                    return "مراجعة جرد المخزن"
                return "مظبوط"

            merged["إجراء المناقلة / التسوية"] = merged.apply(calc_transfer, axis=1)

            comp_table = merged[[
                "الباركود",
                "اسم الصنف",
                "نظام_المحل_فوق",
                "فعلي_المحل_فوق",
                "نظام_المخزن_تحت",
                "فعلي_المخزن_تحت",
                "تسوية_المحل",
                "إجراء المناقلة / التسوية"
            ]]

            st.markdown("### 📋 تفاصيل الأصناف والمناقلة")
            st.dataframe(comp_table, use_container_width=True, hide_index=True)

            # تصدير ملف إكسل يحتوي على مقارنة الإجماليات وتفاصيل الأصناف
            excel_out = io.BytesIO()
            with pd.ExcelWriter(excel_out, engine='openpyxl') as writer:
                summary_comparison_df.to_excel(writer, index=False, sheet_name='مقارنة_الإجماليات')
                comp_table.to_excel(writer, index=False, sheet_name='تفاصيل_المناقلة_والتسوية')

            st.download_button(
                "📥 تحميل تقرير المقارنة والمناقلة (Excel)",
                excel_out.getvalue(),
                "مقارنة_المخزن_والمحل_والمناقلة.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            st.error(f"حدث خطأ أثناء المقارنة: {e}")
    else:
        st.info("👈 ارفع ملف جرد المحل وملف جرد المخزن معاً لعرض الإجماليات والمقارنة وحساب المناقلة.")

# ---------------------------------------------------------
# 3. معادلة الجرد اليومي المدمج
# ---------------------------------------------------------
elif main_mode == "🧮 معادلة الجرد اليومي المدمج":
    st.subheader("🧮 معادلة الجرد اليومي المدمج (رمز الصنف، اسم الصنف، والكمية)")
    master_file = st.file_uploader("📁 1. ارفع الملف الأساسي (رمز المادة.xlsx):", type=["xlsx", "xls", "csv"])
    eq_files = st.file_uploader(
        "📁 2. ارفع ملفات الجرد اليومي دفعة واحدة:",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True
    )

    master_name_to_code = {}
    if master_file is not None:
        try:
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
            eq_dfs = []
            for ef in eq_files:
                if ef.name.lower().endswith(".csv"):
                    df_t = pd.read_csv(ef, encoding="utf-8-sig", dtype=str)
                else:
                    df_t = pd.read_excel(ef, dtype=str)
                eq_dfs.append(df_t)

            combined_eq = pd.concat(eq_dfs, ignore_index=True)

            c_code = "Code" if "Code" in combined_eq.columns else combined_eq.columns[0]
            c_name = "Detail" if "Detail" in combined_eq.columns else combined_eq.columns[2]
            c_sys = "SystemQty" if "SystemQty" in combined_eq.columns else combined_eq.columns[3]
            c_act = "ActualQty" if "ActualQty" in combined_eq.columns else combined_eq.columns[4]

            for col in combined_eq.columns:
                cs = str(col).lower()
                if any(k in cs for k in ["code", "كود"]):
                    c_code = col
                if any(k in cs for k in ["detail", "name", "صنف", "مادة"]):
                    c_name = col
                if any(k in cs for k in ["systemqty", "دفترية", "نظام"]):
                    c_sys = col
                if any(k in cs for k in ["actualqty", "فعلي"]):
                    c_act = col

            def get_official_code(row):
                item_name = str(row[c_name]).strip().lower()
                for m_name, m_code in master_name_to_code.items():
                    if m_name in item_name or item_name in m_name:
                        return m_code
                return format_code_as_text(row[c_code])

            combined_eq["رمز المادة الرسمي"] = combined_eq.apply(get_official_code, axis=1)
            combined_eq["اسم الصنف"] = combined_eq[c_name].astype(str).str.strip()
            combined_eq["الكمية الدفترية"] = pd.to_numeric(combined_eq[c_sys], errors="coerce").fillna(0)
            combined_eq["الكمية الفعلية"] = pd.to_numeric(combined_eq[c_act], errors="coerce").fillna(0)

            eq_agg = combined_eq.groupby(["رمز المادة الرسمي", "اسم الصنف"], as_index=False).agg({
                "الكمية الدفترية": "first",
                "الكمية الفعلية": "sum"
            })

            eq_agg["الفرق"] = eq_agg["الكمية الفعلية"] - eq_agg["الكمية الدفترية"]
            eq_agg["كمية الزيادة"] = eq_agg["الفرق"].apply(lambda x: x if x > 0 else 0)
            eq_agg["كمية الفقد (العجز)"] = eq_agg["الفرق"].apply(lambda x: -x if x < 0 else 0)

            st.success(f"تم دمج وتحليل عدد {len(eq_files)} ملفات بنجاح واستخراج رموز المواد الرسمية!")

            eq_tab1, eq_tab2, eq_tab3, eq_tab4 = st.tabs([
                "➕ أصناف الزيادة",
                "📉 أصناف الفقد (العجز)",
                "📌 رمز الصنف + اسم الصنف + كمية الزيادة",
                "📌 رمز الصنف + اسم الصنف + كمية الفقد"
            ])

            with eq_tab1:
                st.subheader("➕ الأصناف التي بها زيادة")
                df_surplus = eq_agg[eq_agg["كمية الزيادة"] > 0].copy()
                st.dataframe(df_surplus, use_container_width=True, hide_index=True)
                if not df_surplus.empty:
                    excel_data = convert_df_to_excel(df_surplus)
                    st.download_button("📥 تحميل تقرير الزيادة (Excel)", excel_data, "اصناف_الزيادة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab2:
                st.subheader("📉 الأصناف التي بها فقد أو عجز")
                df_short = eq_agg[eq_agg["كمية الفقد (العجز)"] > 0].copy()
                st.dataframe(df_short, use_container_width=True, hide_index=True)
                if not df_short.empty:
                    excel_data = convert_df_to_excel(df_short)
                    st.download_button("📥 تحميل تقرير الفقد (Excel)", excel_data, "اصناف_الفقد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab3:
                st.subheader("📌 رمز الصنف + اسم الصنف + كمية الزيادة")
                df_code_surplus = eq_agg[eq_agg["كمية الزيادة"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الزيادة"]].copy()
                st.dataframe(df_code_surplus, use_container_width=True, hide_index=True)
                if not df_code_surplus.empty:
                    excel_data = convert_df_to_excel(df_code_surplus)
                    st.download_button("📥 تحميل تقرير الزيادة (رمز واسم وكمية)", excel_data, "رمز_واسم_وكمية_الزيادة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab4:
                st.subheader("📌 رمز الصنف + اسم الصنف + كمية الفقد (العجز)")
                df_code_short = eq_agg[eq_agg["كمية الفقد (العجز)"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الفقد (العجز)"]].copy()
                st.dataframe(df_code_short, use_container_width=True, hide_index=True)
                if not df_code_short.empty:
                    excel_data = convert_df_to_excel(df_code_short)
                    st.download_button("📥 تحميل تقرير الفقد (رمز واسم وكمية)", excel_data, "رمز_واسم_وكمية_الفقد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        except Exception as e:
            st.error(f"حدث خطأ أثناء معالجة معادلة الجرد: {e}")
    else:
        st.info("👈 يرجى رفع الملف الأساسي (رمز المادة) أولاً، ثم رفع ملفات الجرد اليومي لتظهر النتائج فوراً.")

# ---------------------------------------------------------
# 4. تقرير ومجموعات جرد الأسبوع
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
