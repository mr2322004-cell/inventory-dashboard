import io
import datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="نظام إدارة المخازن والجرد الذكي",
    page_icon="📦",
    layout="wide",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
html, body, [class*="css"] {
    font-family: 'Cairo', sans-serif;
    direction: rtl;
}
.stApp {
    background: #0b1120;
    color: #e5e7eb;
}
[data-testid="stMetric"] {
    background: #111827;
    border: 1px solid #1f2937;
    padding: 14px;
    border-radius: 10px;
}
</style>
""", unsafe_allow_html=True)


def format_code_as_text(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def clean_tiny_float(val):
    if pd.isna(val):
        return 0.0
    try:
        num = float(val)
        return 0.0 if abs(num) < 1e-9 else round(num, 4)
    except (ValueError, TypeError):
        return 0.0


def load_inventory_csv_or_excel(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file, dtype=str)
    else:
        df = pd.read_excel(uploaded_file, dtype=str)

    df.columns = [str(c).strip() for c in df.columns]
    for col in ["system_qty", "actual_qty", "transfer_in", "transfer_out", "waste_qty"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0).apply(clean_tiny_float)
    return df


def calc_transfer(df):
    out = df.copy()
    t_in = out["transfer_in"] if "transfer_in" in out.columns else 0.0
    t_out = out["transfer_out"] if "transfer_out" in out.columns else 0.0
    waste = out["waste_qty"] if "waste_qty" in out.columns else 0.0
    sys_q = out["system_qty"] if "system_qty" in out.columns else 0.0
    act_q = out["actual_qty"] if "actual_qty" in out.columns else 0.0

    out["net_transfer"] = (t_in - t_out).apply(clean_tiny_float)
    out["expected_qty"] = (sys_q + out["net_transfer"] - waste).apply(clean_tiny_float)
    out["variance"] = (act_q - out["expected_qty"]).apply(clean_tiny_float)
    out["status"] = out["variance"].apply(
        lambda x: "مطابق" if x == 0 else ("زيادة" if x > 0 else "عجز / هدر")
    )
    return out


def get_official_code(row, code_col="item_code"):
    raw = format_code_as_text(row.get(code_col, ""))
    return raw if raw else "UNASSIGNED"


def convert_df_to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Inventory_Report")
    output.seek(0)
    return output.getvalue()


st.title("📦 نظام إدارة المخازن والجرد")
st.caption(f"تاريخ التشغيل: {datetime.date.today()}")

uploaded = st.file_uploader("ارفع ملف الجرد (CSV أو Excel)", type=["csv", "xlsx", "xls"])

if uploaded is not None:
    raw_df = load_inventory_csv_or_excel(uploaded)
    if "item_code" in raw_df.columns:
        raw_df["official_code"] = raw_df.apply(lambda r: get_official_code(r, "item_code"), axis=1)

    result_df = calc_transfer(raw_df)

    c1, c2, c3 = st.columns(3)
    c1.metric("إجمالي الأصناف", len(result_df))
    c2.metric("أصناف مطابقة", int((result_df["status"] == "مطابق").sum()))
    c3.metric("أصناف بها فروق", int((result_df["status"] != "مطابق").sum()))

    st.dataframe(result_df, use_container_width=True)

    excel_bytes = convert_df_to_excel(result_df)
    st.download_button(
        label="⬇️ تحميل تقرير الجرد Excel",
        data=excel_bytes,
        file_name=f"inventory_report_{datetime.date.today()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("ارفع ملف يحتوي على أعمدة مثل: item_code, item_name, system_qty, actual_qty, transfer_in, transfer_out, waste_qty")
