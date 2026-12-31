import io
import re
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from sklearn.ensemble import IsolationForest

st.set_page_config(
    page_title="SDI Khulsi - POMIS-3 MoM Dashboard (Cols 1-14)",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .main-title { font-size: 26px; font-weight: bold; color: #1E3A8A; margin-bottom: 4px; }
    .sub-title { font-size: 14px; color: #4B5563; margin-bottom: 16px; }
    .ai-box {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #1E3A8A;
        padding: 15px;
        border-radius: 8px;
        margin-bottom: 14px;
        line-height: 1.65;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="main-title">📊 SDI Khulsi - POMIS-3 Overdue Classification (Cols 1–14)</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">01. Loan Overdue Classification (কলাম ১–১৪) — ২ মাসের তুলনা, Grand Total যাচাই, AI ঝুঁকি বিশ্লেষণ ও মাল্টি-শিট Excel এক্সপোর্ট।</div>',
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


def parse_pomis3_cols_1_to_14(uploaded_file):
    """POMIS-3 PDF থেকে শুধু 01. Loan Overdue Classification (কলাম ১–১৪) এক্সট্রাক্ট করে"""
    rows = []
    report_month = "Unknown Month"
    current_group = "PKSF"
    pdf_grand_total = None

    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            if "02. statement on staff" in text.lower() or "03. statement on working area" in text.lower():
                if not rows:
                    break

            for tbl in page.extract_tables() or []:
                for raw_row in tbl:
                    if not raw_row:
                        continue
                    cells = [
                        re.sub(r"\s+", " ", str(c or "").replace("\n", " ")).strip()
                        for c in raw_row
                    ]
                    joined = " ".join(cells).lower()

                    if "02. statement on staff" in joined or "03. statement on working area" in joined:
                        return (None if not rows else pd.DataFrame(rows)), report_month, pdf_grand_total

                    if joined.strip() == "pksf":
                        current_group = "PKSF"
                        continue
                    if joined.strip() == "bank":
                        current_group = "Bank"
                        continue

                    if any(
                        k in joined
                        for k in [
                            "standard loan",
                            "watchful",
                            "substandard",
                            "doubtful",
                            "bad loan",
                            "signature",
                            "2+4+6+8+9",
                        ]
                    ):
                        continue

                    non_empty = [c for c in cells if c != ""]
                    if not non_empty:
                        continue

                    comp_name = non_empty[0]
                    if comp_name in {str(i) for i in range(1, 16)}:
                        continue

                    vals = []
                    for c in non_empty[1:]:
                        vals.extend(tokenize_numbers(c))

                    if len(vals) < 6:
                        continue

                    # কলাম ২ থেকে ১৪ পর্যন্ত ১৩টি মান স্বাভাবিকীকরণ
                    if len(vals) >= 13:
                        vals_2_to_14 = vals[:13]
                    else:
                        vals_2_to_14 = vals + [0.0] * (13 - len(vals))

                    rec = {"Group": current_group, "1. Component": comp_name, "Parsed_Count": len(vals)}
                    for col, val in zip(NUM_COLS, vals_2_to_14):
                        rec[col] = val

                    if comp_name.lower() == "grand total":
                        pdf_grand_total = rec
                    else:
                        rows.append(rec)

    df = pd.DataFrame(rows)
    return (None if df.empty else df), report_month, pdf_grand_total


def load_any_file(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        df, r_month, g_tot = parse_pomis3_cols_1_to_14(uploaded_file)
        return df, r_month, f"{uploaded_file.name} ({r_month})", g_tot
    if name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file), "Excel", uploaded_file.name, None
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file), "CSV", uploaded_file.name, None
    return None, "Unsupported", "Unsupported", None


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
        c
        for c in [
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
        model = IsolationForest(contamination=0.2, random_state=42)
        preds = model.fit_predict(out[feats].fillna(0))
        out["AI_Risk_Flag"] = ["⚠️ উচ্চ ঝুঁকি" if p == -1 else "✅ স্বাভাবিক" for p in preds]
    else:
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


def build_excel(m1_tbl, m2_tbl, mom_tbl, notes_list):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        if m1_tbl is not None:
            m1_tbl.to_excel(writer, sheet_name="Month1_Cols_1_14", index=False)
        if m2_tbl is not None:
            m2_tbl.to_excel(writer, sheet_name="Month2_Cols_1_14", index=False)
        if mom_tbl is not None:
            mom_tbl.to_excel(writer, sheet_name="MoM_Comparison", index=False)
        pd.DataFrame({"AI_Insights_and_Audit": notes_list or ["No notes."]}).to_excel(
            writer, sheet_name="AI_Summary", index=False
        )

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


def make_whatsapp_summary(comp_df, label):
    tot_out = comp_df["9. Total Outstanding"].sum()
    tot_ovd = comp_df["10. Total Overdue"].sum()
    bad_loan = comp_df["8. Bad Loan (365+)"].sum()
    col13 = comp_df["13. Column-13 Metric"].sum()
    sav_ovd = comp_df["14. Saving Balance of Overdue Loanee"].sum()
    ovd_pct = (tot_ovd / tot_out * 100.0) if tot_out > 0 else 0.0
    return (
        f"*SDI Khulsi - POMIS-3 Summary (Cols 1-14)*\n"
        f"📅 রিপোর্ট: {label}\n"
        f"━━━━━━━━━━━━━━━\n"
        f"• Total Outstanding (9): ৳ {tot_out:,.0f}\n"
        f"• Total Overdue (10): ৳ {tot_ovd:,.0f} ({ovd_pct:.2f}%)\n"
        f"• Bad Loan 365+ (8): ৳ {bad_loan:,.0f}\n"
        f"• Col-13 Metric: ৳ {col13:,.0f}\n"
        f"• Overdue Savings (14): ৳ {sav_ovd:,.0f}\n"
        f"━━━━━━━━━━━━━━━"
    )


def render_month_section(df_raw, label, title, group_filter, pdf_grand_total=None):
    comp_only = df_raw[
        ~df_raw["1. Component"].str.lower().str.contains("total|grand total", na=False)
    ].copy()

    if group_filter == "PKSF":
        view_df = comp_only[comp_only["Group"] == "PKSF"].copy()
    elif group_filter == "Bank":
        view_df = comp_only[comp_only["Group"] == "Bank"].copy()
    else:
        view_df = comp_only.copy()

    view_ai = add_ratios_and_ai(view_df)
    st.subheader(f"📌 {title}-এর সারসংক্ষেপ — {label}")

    tot_out = comp_only["9. Total Outstanding"].sum()
    tot_ovd = comp_only["10. Total Overdue"].sum()
    ovd_pct = (tot_ovd / tot_out * 100.0) if tot_out > 0 else 0.0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total Outstanding (9)", f"৳ {tot_out:,.0f}")
    k2.metric("Total Overdue (10)", f"৳ {tot_ovd:,.0f}", f"{ovd_pct:.2f}% of Out.")
    k3.metric("Bad Loan 365+ (8)", f"৳ {comp_only['8. Bad Loan (365+)'].sum():,.0f}")
    k4.metric("Col-13 Metric", f"৳ {comp_only['13. Column-13 Metric'].sum():,.0f}")
    k5.metric("Overdue Savings (14)", f"৳ {comp_only['14. Saving Balance of Overdue Loanee'].sum():,.0f}")

    # Grand Total রিকনসিলিয়েশন চেক
    if pdf_grand_total:
        pdf_out = pdf_grand_total.get("9. Total Outstanding", 0.0)
        if abs(tot_out - pdf_out) <= 5:
            st.success(f"✅ Grand Total যাচাই সফল: হিসাবকৃত ৳ {tot_out:,.0f} = PDF Grand Total ৳ {pdf_out:,.0f}")
        else:
            st.warning(f"⚠️ Grand Total অমিল: হিসাবকৃত ৳ {tot_out:,.0f} বনাম PDF Grand Total ৳ {pdf_out:,.0f}")

    # PKSF বনাম Bank সাব-সামারি
    if "Group" in comp_only.columns:
        grp_sum = comp_only.groupby("Group", as_index=False)[
            [
                "2. Standard Loan",
                "8. Bad Loan (365+)",
                "9. Total Outstanding",
                "10. Total Overdue",
                "13. Column-13 Metric",
                "14. Saving Balance of Overdue Loanee",
            ]
        ].sum()
        if not grp_sum.empty:
            st.caption(f"PKSF বনাম Bank সাব-সামারি ({title})")
            st.dataframe(grp_sum, use_container_width=True, hide_index=True)

    # Grand Total রো যোগ করা
    total_row = {"1. Component": f"📌 {title} Total"}
    for c in NUM_COLS:
        if c in view_ai.columns:
            total_row[c] = view_ai[c].sum()
    if total_row.get("9. Total Outstanding", 0) > 0:
        total_row["Overdue (%)"] = round((total_row["10. Total Overdue"] / total_row["9. Total Outstanding"]) * 100.0, 2)
        total_row["Bad Loan (%)"] = round((total_row["8. Bad Loan (365+)"] / total_row["9. Total Outstanding"]) * 100.0, 2)

    tbl = pd.concat([view_ai, pd.DataFrame([total_row])], ignore_index=True)
    st.dataframe(tbl, use_container_width=True, hide_index=True)

    with st.expander(f"🔍 {title} — কলাম সংখ্যা (Parsed_Count) অডিট"):
        audit_cols = [c for c in ["Group", "1. Component", "Parsed_Count", "13. Column-13 Metric", "14. Saving Balance of Overdue Loanee"] if c in view_ai.columns]
        st.dataframe(view_ai[audit_cols], use_container_width=True, hide_index=True)

    notes = []
    if not comp_only.empty:
        top_bad = comp_only.loc[comp_only["8. Bad Loan (365+)"].idxmax()]
        notes.append(f"**[{title}] সর্বোচ্চ Bad Loan (365+):** **{top_bad['1. Component']}** — ৳ {top_bad['8. Bad Loan (365+)']:,.0f}")
        top_sav = comp_only.loc[comp_only["14. Saving Balance of Overdue Loanee"].idxmax()]
        notes.append(f"**[{title}] সর্বোচ্চ Overdue Loanee Savings (14):** **{top_sav['1. Component']}** — ৳ {top_sav['14. Saving Balance of Overdue Loanee']:,.0f}")

    c1, c2 = st.columns([1.3, 1])
    with c1:
        st.markdown(f'<div class="ai-box"><b>🤖 AI অবজারভেশন — {title}</b><br>{"<br>".join(f"• {n}" for n in notes)}</div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f"#### 💬 WhatsApp সামারি — {title}")
        st.code(make_whatsapp_summary(comp_only, label), language=None)

    return view_ai, tbl, notes


# ------------------------------------------------------------------
# সাইডবার ও ২ মাসের (MoM) তুলনামূলক ফ্লো
# ------------------------------------------------------------------
st.sidebar.header("📂 ২ মাসের ফাইল আপলোড (MoM)")
f1 = st.sidebar.file_uploader("মাস ১ (পূর্ববর্তী মাস - PDF / XLSX / CSV)", type=["pdf", "xlsx", "csv"], key="m1")
f2 = st.sidebar.file_uploader("মাস ২ (বর্তমান মাস - PDF / XLSX / CSV)", type=["pdf", "xlsx", "csv"], key="m2")
group_filter = st.sidebar.radio("গ্রুপ ফিল্টার:", ["সব কম্পোনেন্ট", "PKSF", "Bank"])

m1_ai = m2_ai = m1_tbl = m2_tbl = mom_tbl = None
m1_month = m2_month = ""
lbl1 = lbl2 = ""
all_notes = []

if f1 is not None:
    d1, m1_month, lbl1, g1 = load_any_file(f1)
    if d1 is not None and not d1.empty:
        m1_ai, m1_tbl, n1 = render_month_section(d1, lbl1, "মাস ১", group_filter, g1)
        all_notes.extend(n1)
    else:
        st.error("মাস ১-এর ফাইল থেকে 01. Loan Overdue Classification ডেটা পড়া যায়নি।")

if f2 is not None:
    st.markdown("---")
    d2, m2_month, lbl2, g2 = load_any_file(f2)
    if d2 is not None and not d2.empty:
        m2_ai, m2_tbl, n2 = render_month_section(d2, lbl2, "মাস ২", group_filter, g2)
        all_notes.extend(n2)
    else:
        st.error("মাস ২-এর ফাইল থেকে 01. Loan Overdue Classification ডেটা পড়া যায়নি।")

if m1_ai is not None and m2_ai is not None:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month তুলনামূলক চিত্র (কলাম ১–১৪): {lbl1} বনাম {lbl2}")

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
        if c in RISK_BAD_IF_HIGH:
            risk_cols.append(dcol)
        else:
            pos_cols.append(dcol)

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
    excel_bytes = build_excel(m1_tbl, m2_tbl, mom_tbl, all_notes)
    st.download_button(
        label="📥 সম্পূর্ণ POMIS-3 MoM (Cols 1–14) Excel ডাউনলোড (.xlsx)",
        data=excel_bytes,
        file_name="POMIS3_MoM_Cols_1_to_14.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
elif f1 is None and f2 is None:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং মাস ২-এর `POMIS-3 Report.pdf` (অথবা Excel/CSV) ফাইল আপলোড করুন।")
