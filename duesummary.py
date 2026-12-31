import io
import re
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from sklearn.ensemble import IsolationForest

st.set_page_config(
    page_title="SDI Khulsi - MoM Dashboard (Cols 1-14)",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .main-title { font-size: 26px; font-weight: bold; color: #1E3A8A; margin-bottom: 4px; }
    .sub-title { font-size: 14px; color: #4B5563; margin-bottom: 16px; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="main-title">📊 SDI Khulsi - Month-over-Month Dashboard (কলাম ১–১৪)</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">মাস ১ বনাম মাস ২ প্রোডাক্টভিত্তিক তুলনা, Grand Total অডিট, AI ঝুঁকি ফ্ল্যাগ ও মাল্টি-শিট Excel এক্সপোর্ট।</div>',
    unsafe_allow_html=True,
)

COLS_1_TO_14 = [
    "1. Component",
    "2. Standard Loan",
    "3. Watchful Loan Outstanding",
    "4. Overdue (1-30 Days)",
    "5. Loan Outstanding (1-30 Days)",
    "6. Substandard Overdue (31-180 Days)",
    "7. Doubtful Overdue (181-365 Days)",
    "8. Bad Loan (365+)",
    "9. Total Outstanding",
    "10. Total Overdue",
    "11. Overdue Loan Outstanding",
    "12. Outstanding (>2 Due Installments)",
    "13. Column-13 Metric",
    "14. Saving Balance of Overdue Loanee",
]
NUM_COLS = COLS_1_TO_14[1:]

RISK_BAD_IF_HIGH = {
    "3. Watchful Loan Outstanding",
    "4. Overdue (1-30 Days)",
    "5. Loan Outstanding (1-30 Days)",
    "6. Substandard Overdue (31-180 Days)",
    "7. Doubtful Overdue (181-365 Days)",
    "8. Bad Loan (365+)",
    "10. Total Overdue",
    "11. Overdue Loan Outstanding",
    "12. Outstanding (>2 Due Installments)",
    "13. Column-13 Metric",
}


def tokenize_numbers(cell_text):
    if not cell_text:
        return []
    cleaned = str(cell_text).replace(",", "").strip()
    if cleaned.lower() in ("", "-", "none", "nan"):
        return []
    return [float(x) for x in re.findall(r"-?\d+(?:\.\d+)?", cleaned)]


def is_summary_label(text):
    t = re.sub(r"\s+", " ", str(text or "").strip().lower())
    return t in {"total", "sub total", "subtotal", "grand total", "pksf", "bank"} or "grand total" in t or "sub total" in t


def parse_pdf_cols_1_to_14(uploaded_file):
    rows, summary_rows = [], []
    report_month = "Unknown Month"
    pdf_grand_total = None

    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            if ("02. statement on staff" in text.lower() or "03. statement on working area" in text.lower()) and not rows:
                break

            for tbl in page.extract_tables() or []:
                for raw_row in tbl:
                    if not raw_row:
                        continue
                    cells = [re.sub(r"\s+", " ", str(c or "").replace("\n", " ")).strip() for c in raw_row]
                    joined = " ".join(cells).lower()

                    if "02. statement on staff" in joined or "03. statement on working area" in joined:
                        return (None if not rows else pd.DataFrame(rows)), report_month, pdf_grand_total, pd.DataFrame(summary_rows)
                    if joined.strip() in ("pksf", "bank"):
                        continue
                    if any(k in joined for k in ["standard loan", "watchful", "substandard", "doubtful", "bad loan", "signature", "2+4+6+8+9"]):
                        continue

                    non_empty = [c for c in cells if c != ""]
                    if not non_empty or non_empty[0] in {str(i) for i in range(1, 16)}:
                        continue

                    comp_name = non_empty[0]
                    vals = []
                    for c in non_empty[1:]:
                        vals.extend(tokenize_numbers(c))
                    if len(vals) < 6:
                        continue

                    vals_2_to_14 = vals[:13] if len(vals) >= 13 else vals + [0.0] * (13 - len(vals))
                    rec = {"1. Component": comp_name, "Parsed_Count": len(vals)}
                    for col, val in zip(NUM_COLS, vals_2_to_14):
                        rec[col] = val

                    if comp_name.lower() == "grand total":
                        pdf_grand_total = rec
                        summary_rows.append(rec)
                    elif is_summary_label(comp_name):
                        summary_rows.append(rec)
                    else:
                        rows.append(rec)

    df = pd.DataFrame(rows)
    return (None if df.empty else df), report_month, pdf_grand_total, pd.DataFrame(summary_rows)


def load_any_file(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        df, r_month, g_tot, sum_df = parse_pdf_cols_1_to_14(uploaded_file)
        return df, r_month, f"{uploaded_file.name} ({r_month})", g_tot, sum_df
    if name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file), "Excel", uploaded_file.name, None, pd.DataFrame()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file), "CSV", uploaded_file.name, None, pd.DataFrame()
    return None, "Unsupported", "Unsupported", None, pd.DataFrame()


def add_ratios_and_ai(df):
    out = df.copy()
    if {"10. Total Overdue", "9. Total Outstanding"}.issubset(out.columns):
        out["Overdue (%)"] = np.where(
            out["9. Total Outstanding"] > 0,
            (out["10. Total Overdue"] / out["9. Total Outstanding"].replace(0, np.nan)) * 100.0,
            0.0,
        ).round(2)
    if {"8. Bad Loan (365+)", "9. Total Outstanding"}.issubset(out.columns):
        out["Bad Loan (%)"] = np.where(
            out["9. Total Outstanding"] > 0,
            (out["8. Bad Loan (365+)"] / out["9. Total Outstanding"].replace(0, np.nan)) * 100.0,
            0.0,
        ).round(2)

    feats = [
        c for c in [
            "4. Overdue (1-30 Days)",
            "6. Substandard Overdue (31-180 Days)",
            "7. Doubtful Overdue (181-365 Days)",
            "8. Bad Loan (365+)",
            "10. Total Overdue",
            "12. Outstanding (>2 Due Installments)",
            "13. Column-13 Metric",
        ]
        if c in out.columns
    ]
    if len(out) >= 4 and len(feats) >= 2:
        preds = IsolationForest(contamination=0.2, random_state=42).fit_predict(out[feats].fillna(0))
        out["AI_Risk_Flag"] = ["⚠️ উচ্চ ঝুঁকি" if p == -1 else "✅ স্বাভাবিক" for p in preds]
    else:
        out["AI_Status"] = "ℹ️ পর্যাপ্ত ডেটা নেই"
        out["AI_Risk_Flag"] = "ℹ️ পর্যাপ্ত ডেটা নেই"
    return out


def style_pos(val):
    if isinstance(val, (int, float)):
        if val > 0:
            return "color: #065F46; background-color: #D1FAE5; font-weight: bold;"
        if val < 0:
            return "color: #991B1B; background-color: #FEE2E2; font-weight: bold;"
    return ""


def style_risk(val):
    if isinstance(val, (int, float)):
        if val < 0:
            return "color: #065F46; background-color: #D1FAE5; font-weight: bold;"
        if val > 0:
            return "color: #991B1B; background-color: #FEE2E2; font-weight: bold;"
    return ""


def build_excel(m1_tbl, m2_tbl, mom_tbl):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        if m1_tbl is not None:
            m1_tbl.to_excel(writer, sheet_name="Month1_Cols_1_14", index=False)
        if m2_tbl is not None:
            m2_tbl.to_excel(writer, sheet_name="Month2_Cols_1_14", index=False)
        if mom_tbl is not None:
            mom_tbl.to_excel(writer, sheet_name="MoM_Comparison", index=False)

        h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        h_font = Font(color="FFFFFF", bold=True)
        for ws in writer.book.worksheets:
            for cell in ws[1]:
                cell.fill = h_fill
                cell.font = h_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col_cells in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col_cells[:25])
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 3, 14), 36)
            ws.freeze_panes = "B2"
    out.seek(0)
    return out.getvalue()


st.sidebar.header("📂 ২ মাসের ফাইল আপলোড (MoM)")
f1 = st.sidebar.file_uploader("মাস ১ (পূর্ববর্তী মাস)", type=["pdf", "xlsx", "csv"], key="m1")
f2 = st.sidebar.file_uploader("মাস ২ (বর্তমান মাস)", type=["pdf", "xlsx", "csv"], key="m2")

st.sidebar.markdown("---")
st.sidebar.header("🎛️ ফিল্টার")
comp_search = st.sidebar.text_input("প্রোডাক্ট খুঁজুন:", placeholder="JAGORON, AGROSOR, MWL")
only_active = st.sidebar.checkbox("শুধু সক্রিয় পোর্টফোলিও (Outstanding > 0)", value=False)
only_bad_loan = st.sidebar.checkbox("শুধু Bad Loan (365+) > 0", value=False)
min_ovd_pct = st.sidebar.slider("সর্বনিম্ন Overdue (%):", 0.0, 100.0, 0.0, 1.0)
mom_filter = st.sidebar.selectbox(
    "MoM তুলনা ফিল্টার:",
    ["সব প্রোডাক্ট", "শুধু Overdue বেড়েছে", "শুধু Overdue কমেছে", "শুধু Bad Loan (365+) বেড়েছে"],
)


def apply_filters(df_ai):
    out = df_ai.copy()
    if comp_search.strip() and "1. Component" in out.columns:
        out = out[out["1. Component"].astype(str).str.contains(comp_search.strip(), case=False, na=False)]
    if only_active and "9. Total Outstanding" in out.columns:
        out = out[out["9. Total Outstanding"] > 0]
    if only_bad_loan and "8. Bad Loan (365+)" in out.columns:
        out = out[out["8. Bad Loan (365+)"] > 0]
    if min_ovd_pct > 0 and "Overdue (%)" in out.columns:
        out = out[out["Overdue (%)"] >= min_ovd_pct]
    return out.reset_index(drop=True)


def render_month_section(df_raw, label, title, pdf_grand_total, sum_df):
    comp_only = df_raw[~df_raw["1. Component"].apply(is_summary_label)].drop_duplicates(subset=["1. Component"], keep="first").copy()
    view_ai = apply_filters(add_ratios_and_ai(comp_only))

    st.subheader(f"📌 {title} (কলাম ১–১৪) — {label}")
    tot_out = comp_only["9. Total Outstanding"].sum()
    tot_ovd = comp_only["10. Total Overdue"].sum()
    ovd_pct = (tot_ovd / tot_out * 100.0) if tot_out > 0 else 0.0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total Outstanding (9)", f"৳ {tot_out:,.0f}")
    k2.metric("Total Overdue (10)", f"৳ {tot_ovd:,.0f}", f"{ovd_pct:.2f}% of Out.")
    k3.metric("Bad Loan 365+ (8)", f"৳ {comp_only['8. Bad Loan (365+)'].sum():,.0f}")
    k4.metric("Col-13 Metric", f"৳ {comp_only['13. Column-13 Metric'].sum():,.0f}")
    k5.metric("Overdue Savings (14)", f"৳ {comp_only['14. Saving Balance of Overdue Loanee'].sum():,.0f}")

    if pdf_grand_total:
        pdf_out = pdf_grand_total.get("9. Total Outstanding", 0.0)
        if abs(tot_out - pdf_out) <= 5:
            st.success(f"✅ Grand Total যাচাই সফল: ৳ {tot_out:,.0f}")
        else:
            st.warning(f"⚠️ Grand Total অমিল: হিসাবকৃত ৳ {tot_out:,.0f} বনাম PDF ৳ {pdf_out:,.0f}")

    total_row = {"1. Component": f"📌 {title} Total"}
    for c in NUM_COLS:
        if c in view_ai.columns:
            total_row[c] = view_ai[c].sum()
    if total_row.get("9. Total Outstanding", 0) > 0:
        total_row["Overdue (%)"] = round((total_row["10. Total Overdue"] / total_row["9. Total Outstanding"]) * 100.0, 2)
        total_row["Bad Loan (%)"] = round((total_row["8. Bad Loan (365+)"] / total_row["9. Total Outstanding"]) * 100.0, 2)

    tbl = pd.concat([view_ai, pd.DataFrame([total_row])], ignore_index=True)
    st.dataframe(tbl, use_container_width=True, hide_index=True)

    if isinstance(sum_df, pd.DataFrame) and not sum_df.empty:
        with st.expander(f"🧾 {title} — Total / Grand Total রেফারেন্স"):
            st.dataframe(sum_df, use_container_width=True, hide_index=True)

    return view_ai, tbl


m1_ai = m2_ai = m1_tbl = m2_tbl = mom_tbl = None
m1_month = m2_month = lbl1 = lbl2 = ""

if f1 is not None:
    d1, m1_month, lbl1, g1, s1 = load_any_file(f1)
    if d1 is not None and not d1.empty:
        m1_ai, m1_tbl = render_month_section(d1, lbl1, "মাস ১", g1, s1)

if f2 is not None:
    st.markdown("---")
    d2, m2_month, lbl2, g2, s2 = load_any_file(f2)
    if d2 is not None and not d2.empty:
        m2_ai, m2_tbl = render_month_section(d2, lbl2, "মাস ২", g2, s2)

if m1_ai is not None and m2_ai is not None:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month প্রোডাক্টভিত্তিক তুলনা (কলাম ১–১৪): {lbl1} বনাম {lbl2}")
    if m1_month != "Unknown Month" and m1_month == m2_month and m1_month not in ("Excel", "CSV"):
        st.warning(f"⚠️ সতর্কবার্তা: মাস ১ ও মাস ২ উভয়ের রিপোর্টিং মাস একই (**{m1_month}**)।")

    avail_num = [c for c in NUM_COLS if c in m1_ai.columns and c in m2_ai.columns]
    merged = pd.merge(
        m1_ai[["1. Component"] + avail_num],
        m2_ai[["1. Component"] + avail_num],
        on="1. Component",
        suffixes=("_M1", "_M2"),
        how="outer",
    ).fillna(0.0)

    mom_df = pd.DataFrame({"1. Component": merged["1. Component"]})
    pos_cols, risk_cols = [], []
    for c in avail_num:
        dcol = f"{c} (Diff)"
        mom_df[dcol] = merged[f"{c}_M2"] - merged[f"{c}_M1"]
        (risk_cols if c in RISK_BAD_IF_HIGH else pos_cols).append(dcol)

    if mom_filter == "শুধু Overdue বেড়েছে" and "10. Total Overdue (Diff)" in mom_df.columns:
        mom_df = mom_df[mom_df["10. Total Overdue (Diff)"] > 0]
    elif mom_filter == "শুধু Overdue কমেছে" and "10. Total Overdue (Diff)" in mom_df.columns:
        mom_df = mom_df[mom_df["10. Total Overdue (Diff)"] < 0]
    elif mom_filter == "শুধু Bad Loan (365+) বেড়েছে" and "8. Bad Loan (365+) (Diff)" in mom_df.columns:
        mom_df = mom_df[mom_df["8. Bad Loan (365+) (Diff)"] > 0]

    tot_mom = {"1. Component": "📌 MoM Net Total"}
    for c in avail_num:
        tot_mom[f"{c} (Diff)"] = mom_df[f"{c} (Diff)"].sum()
    mom_tbl = pd.concat([mom_df, pd.DataFrame([tot_mom])], ignore_index=True)

    styled = mom_tbl.style.format(precision=2)
    if pos_cols:
        styled = styled.map(style_pos, subset=pos_cols)
    if risk_cols:
        styled = styled.map(style_risk, subset=risk_cols)
    st.dataframe(styled, use_container_width=True, hide_index=True)

if m1_tbl is not None or m2_tbl is not None:
    st.markdown("---")
    st.download_button(
        label="📥 সম্পূর্ণ MoM (Cols 1–14) Excel ডাউনলোড (.xlsx)",
        data=build_excel(m1_tbl, m2_tbl, mom_tbl),
        file_name="POMIS_MoM_Cols_1_to_14.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
elif f1 is None and f2 is None:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং মাস ২-এর ফাইল আপলোড করুন।")
