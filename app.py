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
    s = str(val).strip().replace(",", "")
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

def load_inventory_csv_or_excel(uploaded_file):
    uploaded_file.seek(0)
    name_lower = uploaded_file.name.lower()

    if name_lower.endswith(".csv"):
        df = pd.read_csv(uploaded_file, encoding="utf-8-sig", dtype=str)
    else:
        uploaded_file.seek(0)
        xls = pd.ExcelFile(uploaded_file)
        sheet_name = xls.sheet_names[0]
        uploaded_file.seek(0)
        df = pd.read_excel(uploaded_file, sheet_name=sheet_name, dtype=str)

    df = df.dropna(how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]

    def find_col(candidates, fallback_idx=None):
        for c in df.columns:
            cl = c.lower().strip()
            if any(k in cl for k in candidates):
                return c
        if fallback_idx is not None and 0 <= fallback_idx < len(df.columns):
            return df.columns[fallback_idx]
        return None

    code_col = find_col(["code", "كود", "رمز", "الرقم"])
    barcode_col = find_col(["barcode", "باركود", "ملاحظات"])
    detail_col = find_col(["detail", "اسم الصنف", "الصنف", "اسم", "مادة"], fallback_idx=2 if len(df.columns) > 2 else 0)
    sys_col = find_col(["systemqty", "كمية الوحدة الافتراضية", "كمية نظام", "الكمية الحالية", "دفترية", "افتراضية", "نظام"])
    act_col = find_col(["actualqty", "الكمية المجرودة", "الكمية الفعلية", "مجرودة", "فعلي"])
    diff_col = find_col(["فرق الجرد", "فرق", "diff"])
    date_col = find_col(["date", "التاريخ", "تاريخ"])

    out = pd.DataFrame()
    out["Code"] = df[code_col].apply(format_code_as_text) if code_col else ""
    out["Barcode"] = df[barcode_col].apply(format_code_as_text) if barcode_col else ""
    out["Detail"] = df[detail_col].astype(str).str.strip() if detail_col else ""

    mask_empty_code = out["Code"] == ""
    split_codes = out.loc[mask_empty_code, "Detail"].apply(
        lambda x: x.split(" - ", 1)[0].strip() if " - " in x else ""
    )
    out.loc[mask_empty_code, "Code"] = split_codes.apply(format_code_as_text)

    out["SystemQty"] = df[sys_col].apply(parse_number) if sys_col else 0.0
    if act_col:
        out["ActualQty"] = df[act_col].apply(parse_number)
    elif diff_col and sys_col:
        out["ActualQty"] = (out["SystemQty"] + df[diff_col].apply(parse_number)).apply(clean_tiny_float)
    else:
        out["ActualQty"] = 0.0

    out["DateParsed"] = pd.to_datetime(df[date_col], errors="coerce") if date_col else pd.NaT
    out["SourceFile"] = uploaded_file.name

    out = out[
        (out["Detail"] != "")
        & (~out["Detail"].str.lower().isin(["nan", "none", "الإجمالي", "الاجمالي", "total"]))
    ].copy()
    return out

def consolidate_inventory_df(df, sys_mode="last"):
    """دمج الأصناف المكررة: السيستم first/last بعد الترتيب الزمني، والفعلي مجموع القراءات (sum)."""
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
            "الفرق", "كمية الزيادة", "كمية الفقد (العجز)", "الحالة", "عدد مرات الظهور", "الملفات"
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
        lambda x: "زيادة" if x > 0 else ("فقد (عجز)" if x < 0 else "مظبوط")
    )
    out["عدد مرات الظهور"] = df_consolidated["Count"].astype(int)
    out["الملفات"] = df_consolidated["Sources"]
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

                cnt = int(row.get("Count", 1))
                inventory_data.append({
                    "م": len(inventory_data) + 1,
                    "كود الصنف": item_code,
                    "اسم الصنف": item_name,
                    "كمية النظام": system_qty,
                    "الكمية الفعلية": actual_qty,
                    "عدد مرات الظهور": cnt,
                    "ملاحظة": "تكرار نفس اليوم / أكثر من قراءة" if cnt > 1 else "",
                    "الملفات": row.get("Sources", "")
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

            shop_grp = df_shop.rename(columns={"SystemQty": "s_top", "ActualQty": "a_top", "Count": "c_top", "Sources": "src_top"})
            wh_grp = df_wh.rename(columns={"SystemQty": "s_bot", "ActualQty": "a_bot", "Count": "c_bot", "Sources": "src_bot"})

            merged = pd.merge(shop_grp, wh_grp, on="MatchKey", how="outer", suffixes=("_shop", "_wh"))
            merged["اسم الصنف"] = merged["Detail_shop"].fillna(merged["Detail_wh"]).fillna("")
            merged["s_top"] = merged["s_top"].fillna(0.0).apply(clean_tiny_float)
            merged["a_top"] = merged["a_top"].fillna(0.0).apply(clean_tiny_float)
            merged["s_bot"] = merged["s_bot"].fillna(0.0).apply(clean_tiny_float)
            merged["a_bot"] = merged["a_bot"].fillna(0.0).apply(clean_tiny_float)
            merged["c_top"] = merged["c_top"].fillna(0).astype(int)
            merged["c_bot"] = merged["c_bot"].fillna(0).astype(int)

            st.markdown("### 📝 ملخص الأصناف (فقد / زيادة)")
            quick_lines = []
            export_rows = []
            item_cards_html = []

            for _, r in merged.iterrows():
                name = r["اسم الصنف"]
                s_t, a_t = r["s_top"], r["a_top"]
                s_b, a_b = r["s_bot"], r["a_bot"]
                c_t, c_b = int(r["c_top"]), int(r["c_bot"])

                d_t = clean_tiny_float(a_t - s_t)
                d_b = clean_tiny_float(a_b - s_b)
                tot_s = clean_tiny_float(s_t + s_b)
                tot_a = clean_tiny_float(a_t + a_b)
                tot_d = clean_tiny_float(tot_a - tot_s)

                quick_label = short_loss_gain_label(tot_d)
                note = "تكرار نفس اليوم / أكثر من قراءة" if (c_t > 1 or c_b > 1) else ""
                note_html = f" <span style='color:#f59e0b;font-size:12px;'>({note})</span>" if note else ""
                quick_lines.append(f"<p style='margin: 5px 0;'><b>{name}:</b> {quick_label}{note_html}</p>")

                item_cards_html.append(f"""
                <div style="background: #151f32; padding: 12px; border-radius: 10px; border: 1px solid #29364b; margin-bottom: 10px;">
                    <h4 style="margin: 0 0 6px 0; color: #38bdf8;">{name}</h4>
                    <p style="margin: 2px 0;"><b>إجمالي الصنف (فوق + تحت):</b> سيستم <b>{fmt_num(tot_s)}</b> مقابل فعلي <b>{fmt_num(tot_a)}</b> ← <b>{describe_diff(tot_d)}</b></p>
                    <p style="margin: 2px 0; color: #cbd5e1; font-size: 14px;">فوق (المحل): {fmt_num(s_t)} ← {fmt_num(a_t)} ({describe_diff(d_t)}) [ظهور {c_t}] | تحت (المخزن): {fmt_num(s_b)} ← {fmt_num(a_b)} ({describe_diff(d_b)}) [ظهور {c_b}]</p>
                </div>
                """)

                export_rows.append({
                    "اسم الصنف": name,
                    "الخلاصة": quick_label,
                    "ملاحظة": note,
                    "إجمالي السيستم": tot_s,
                    "إجمالي الفعلي": tot_a,
                    "إجمالي الفرق": tot_d,
                    "فوق سيستم": s_t,
                    "فوق فعلي": a_t,
                    "فرق فوق": d_t,
                    "ظهور فوق": c_t,
                    "تحت سيستم": s_b,
                    "تحت فعلي": a_b,
                    "فرق تحت": d_b,
                    "ظهور تحت": c_b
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
                "SourceFile": ["count", lambda s: " | ".join(sorted(set(s)))]
            })
            eq_agg.columns = [
                "رمز المادة الرسمي",
                "اسم الصنف",
                "الكمية الدفترية",
                "الكمية الفعلية",
                "عدد مرات الظهور",
                "الملفات"
            ]

            eq_agg["الكمية الدفترية"] = eq_agg["الكمية الدفترية"].apply(clean_tiny_float)
            eq_agg["الكمية الفعلية"] = eq_agg["الكمية الفعلية"].apply(clean_tiny_float)
            eq_agg["الفرق"] = (eq_agg["الكمية الفعلية"] - eq_agg["الكمية الدفترية"]).apply(clean_tiny_float)
            eq_agg["كمية الزيادة"] = eq_agg["الفرق"].apply(lambda x: x if x > 0 else 0.0)
            eq_agg["كمية الفقد (العجز)"] = eq_agg["الفرق"].apply(lambda x: -x if x < 0 else 0.0)
            eq_agg["الحالة"] = eq_agg["الفرق"].apply(
                lambda x: "زيادة" if x > 0 else ("فقد (عجز)" if x < 0 else "مظبوط")
            )
            eq_agg["ملاحظة"] = eq_agg["عدد مرات الظهور"].apply(
                lambda c: "تكرار نفس اليوم / أكثر من قراءة" if int(c) > 1 else ""
            )

            st.success(f"تم دمج وتحليل عدد {len(active_files)} ملفات بنجاح واستخراج رموز المواد الرسمية!")

            eq_tab_all, eq_tab1, eq_tab2, eq_tab3, eq_tab4, eq_tab_audit = st.tabs([
                "📋 الجرد كله (فقد وزيادة ومظبوط)",
                "➕ أصناف الزيادة",
                "📉 أصناف الفقد (العجز)",
                "📌 رمز الصنف + اسم الصنف + كمية الزيادة",
                "📌 رمز الصنف + اسم الصنف + كمية الفقد",
                "🔍 كشف التكرار والملفات"
            ])

            with eq_tab_all:
                st.subheader("📋 الجرد كله (فقد وزيادة ومظبوط)")
                df_all_view = eq_agg[[
                    "رمز المادة الرسمي",
                    "اسم الصنف",
                    "الكمية الدفترية",
                    "الكمية الفعلية",
                    "الفرق",
                    "كمية الزيادة",
                    "كمية الفقد (العجز)",
                    "الحالة",
                    "عدد مرات الظهور",
                    "ملاحظة",
                    "الملفات"
                ]].copy()
                st.dataframe(df_all_view, use_container_width=True, hide_index=True)

                multi_sheets = {
                    "الجرد_كله": df_all_view,
                    "الزيادة": eq_agg[eq_agg["كمية الزيادة"] > 0].copy(),
                    "الفقد": eq_agg[eq_agg["كمية الفقد (العجز)"] > 0].copy(),
                    "المظبوط": eq_agg[eq_agg["الفرق"] == 0].copy(),
                    "التفاصيل_الخام": combined_eq[["رمز المادة الرسمي", "اسم الصنف", "الكمية الدفترية", "الكمية الفعلية", "DateParsed", "SourceFile"]].copy(),
                }
                excel_multi = convert_multi_sheets_to_excel(multi_sheets)
                st.download_button(
                    "📥 تحميل الجرد كله (Excel متعدد الشيتات)",
                    excel_multi,
                    "الجرد_كله_متعدد_الشيتات.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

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
                df_code_surplus = eq_agg[eq_agg["كمية الزيادة"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الزيادة", "عدد مرات الظهور", "ملاحظة"]].copy()
                st.dataframe(df_code_surplus, use_container_width=True, hide_index=True)
                if not df_code_surplus.empty:
                    excel_data = convert_df_to_excel(df_code_surplus)
                    st.download_button("📥 تحميل تقرير الزيادة (رمز واسم وكمية)", excel_data, "رمز_واسم_وكمية_الزيادة.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab4:
                st.subheader("📌 رمز الصنف + اسم الصنف + كمية الفقد (العجز)")
                df_code_short = eq_agg[eq_agg["كمية الفقد (العجز)"] > 0][["رمز المادة الرسمي", "اسم الصنف", "كمية الفقد (العجز)", "عدد مرات الظهور", "ملاحظة"]].copy()
                st.dataframe(df_code_short, use_container_width=True, hide_index=True)
                if not df_code_short.empty:
                    excel_data = convert_df_to_excel(df_code_short)
                    st.download_button("📥 تحميل تقرير الفقد (رمز واسم وكمية)", excel_data, "رمز_واسم_وكمية_الفقد.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with eq_tab_audit:
                st.subheader("🔍 كشف التكرار والملفات (قبل وبعد التجميع)")
                dup_codes = eq_agg[eq_agg["عدد مرات الظهور"] > 1][
                    ["رمز المادة الرسمي", "اسم الصنف", "عدد مرات الظهور", "الكمية الدفترية", "الكمية الفعلية", "الفرق", "ملاحظة", "الملفات"]
                ].sort_values(by="عدد مرات الظهور", ascending=False)
                st.markdown("**الأصناف المكررة في أكتر من ملف/سطر:**")
                st.dataframe(dup_codes, use_container_width=True, hide_index=True)

                st.markdown("**تفاصيل كل قراءة خام (لمراجعة الفعلي في كل ملف على حدة):**")
                raw_view = combined_eq[["رمز المادة الرسمي", "اسم الصنف", "الكمية الدفترية", "الكمية الفعلية", "DateParsed", "SourceFile"]]
                st.dataframe(raw_view, use_container_width=True, hide_index=True)

        except Exception as e:
            st.error(f"حدث خطأ أثناء معالجة معادلة الجرد: {e}")
    else:
        st.info("👈 يرجى رفع الملف الأساسي (رمز المادة) أولاً، ثم رفع ملفات الجرد اليومي لتظهر النتائج فوراً.")

# ---------------------------------------------------------
# 4. ملفات الفروقات (المخزن والمحل)
# ---------------------------------------------------------
elif main_mode == "📊 ملفات الفروقات (المخزن والمحل)":
    st.subheader("📊 ملفات الفروقات (المخزن والفروقات + المحل والفروقات)")
    st.caption("ارفع ملف أو أكثر من ملفات الإكسيل الخاصة بالمخزن، وملف أو أكثر الخاصة بالمحل لاستخراج الفروقات والعجز والزيادة وتحميلها.")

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
        errors = []
        for f in files or []:
            try:
                part = load_inventory_csv_or_excel(f)
                if part.empty:
                    errors.append(f"{f.name}: لا توجد صفوف صالحة بعد التنظيف")
                else:
                    loaded.append(part)
            except Exception as e:
                errors.append(f"{f.name}: {e}")
        if not loaded:
            return pd.DataFrame(), errors
        combined = pd.concat(loaded, ignore_index=True)
        cons = consolidate_inventory_df(combined, sys_mode=sys_mode_var)
        return build_variance_table(cons, loc_label), errors

    if wh_var_files or shop_var_files:
        df_wh_var, wh_errs = process_files_safe(wh_var_files, "المخزن")
        df_shop_var, shop_errs = process_files_safe(shop_var_files, "المحل")

        if not df_wh_var.empty:
            st.session_state["cached_wh_var"] = df_wh_var
        if not df_shop_var.empty:
            st.session_state["cached_shop_var"] = df_shop_var

        for err in wh_errs + shop_errs:
            st.warning(f"⚠️ {err}")
    else:
        df_wh_var = st.session_state.get("cached_wh_var", pd.DataFrame())
        df_shop_var = st.session_state.get("cached_shop_var", pd.DataFrame())

    if not df_wh_var.empty or not df_shop_var.empty:
        tab_wh, tab_shop, tab_both = st.tabs([
            "🏭 المخزن والفروقات",
            "🏪 المحل والفروقات",
            "⚖️ مقارنة مجمعة وتحميل Excel"
        ])

        with tab_wh:
            if not df_wh_var.empty:
                c1, c2, c3 = st.columns(3)
                c1.metric("إجمالي أصناف المخزن", len(df_wh_var))
                c2.metric("إجمالي الزيادة", fmt_num(df_wh_var["كمية الزيادة"].sum()))
                c3.metric("إجمالي الفقد (العجز)", fmt_num(df_wh_var["كمية الفقد (العجز)"].sum()))

                st.dataframe(df_wh_var, use_container_width=True, hide_index=True)
                st.download_button(
                    "📥 تحميل ملف المخزن والفروقات (Excel)",
                    convert_multi_sheets_to_excel({
                        "المخزن_الكل": df_wh_var,
                        "المخزن_عجز": df_wh_var[df_wh_var["كمية الفقد (العجز)"] > 0],
                        "المخزن_زيادة": df_wh_var[df_wh_var["كمية الزيادة"] > 0],
                    }),
                    "المخزن_والفروقات.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_wh_var"
                )
            else:
                st.info("لم يتم رفع ملفات للمخزن بعد.")

        with tab_shop:
            if not df_shop_var.empty:
                c1, c2, c3 = st.columns(3)
                c1.metric("إجمالي أصناف المحل", len(df_shop_var))
                c2.metric("إجمالي الزيادة", fmt_num(df_shop_var["كمية الزيادة"].sum()))
                c3.metric("إجمالي الفقد (العجز)", fmt_num(df_shop_var["كمية الفقد (العجز)"].sum()))

                st.dataframe(df_shop_var, use_container_width=True, hide_index=True)
                st.download_button(
                    "📥 تحميل ملف المحل والفروقات (Excel)",
                    convert_multi_sheets_to_excel({
                        "المحل_الكل": df_shop_var,
                        "المحل_عجز": df_shop_var[df_shop_var["كمية الفقد (العجز)"] > 0],
                        "المحل_زيادة": df_shop_var[df_shop_var["كمية الزيادة"] > 0],
                    }),
                    "المحل_والفروقات.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_shop_var"
                )
            else:
                st.info("لم يتم رفع ملفات للمحل بعد.")

        with tab_both:
            frames = [f for f in [df_wh_var, df_shop_var] if not f.empty]
            if frames:
                df_combined_var = pd.concat(frames, ignore_index=True)
                st.dataframe(df_combined_var, use_container_width=True, hide_index=True)

                sheets_all = {"الكل_المخزن_والمحل": df_combined_var}
                if not df_wh_var.empty:
                    sheets_all["المخزن_الكل"] = df_wh_var
                    sheets_all["المخزن_عجز"] = df_wh_var[df_wh_var["كمية الفقد (العجز)"] > 0]
                    sheets_all["المخزن_زيادة"] = df_wh_var[df_wh_var["كمية الزيادة"] > 0]
                if not df_shop_var.empty:
                    sheets_all["المحل_الكل"] = df_shop_var
                    sheets_all["المحل_عجز"] = df_shop_var[df_shop_var["كمية الفقد (العجز)"] > 0]
                    sheets_all["المحل_زيادة"] = df_shop_var[df_shop_var["كمية الزيادة"] > 0]

                st.download_button(
                    "📥 تحميل تقرير الفروقات المدمج (Excel متعدد الشيتات)",
                    convert_multi_sheets_to_excel(sheets_all),
                    "تقرير_الفروقات_المخزن_والمحل.xlsx",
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
