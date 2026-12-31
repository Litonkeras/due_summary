import io
import re
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from sklearn.ensemble import IsolationForest

st.set_page_config(
    page_title="SDI Khulsi - POMIS-3 Dashboard (Cols 1-13)",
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
    '<div class="main-title">📊 SDI Khulsi - POMIS-3 Overdue Classification Dashboard</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">01. Loan Overdue Classification (কলাম ১–১৩) বিশ্লেষণ, AI ঝুঁকি শনাক্তকরণ, WhatsApp সামারি ও মাল্টি-শিট Excel এক্সপোর্ট।</div>',
    unsafe_allow_html=True,
)

COLS_1_TO_13 = [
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
    "13. Saving Balance of Overdue Loanee",
]
NUM_COLS = COLS_1_TO_13[1:]


def clean_num(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return 0.0
    s = str(val).replace(",", "").strip()
    if s.lower() in ("", "-", "none", "nan"):
        return 0.0
    m = re.findall(r"-?\d+(?:\.\d+)?", s)
    return float(m[0]) if m else 0.0


def parse_pomis3_part1(uploaded_file):
    """POMIS-3 PDF-এর শুধু 01. Loan Overdue Classification (কলাম ১–১৩) এক্সট্রাক্ট করে"""
    rows = []
    report_month = "Unknown Month"
    current_group = "PKSF"

    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            # পার্ট ২ / ৩ এলে থেমে যাওয়া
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
                        return (None if not rows else pd.DataFrame(rows)), report_month

                    if joined.strip() == "pksf":
                        current_group = "PKSF"
                        continue
                    if joined.strip() == "bank":
                        current_group = "Bank"
                        continue

                    # হেডার ও ক্রমিক নম্বর রো বাদ দেওয়া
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
                    if comp_name in ("1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14"):
                        continue

                    # কম্পোনেন্টের পরের সংখ্যাগুলো (কলাম ২–১৩ = ১২টি মান)
                    num_candidates = [clean_num(c) for c in non_empty[1:]]
                    if len(num_candidates) < 6:
                        continue

                    # PDF-এ 14 নম্বর কলাম থাকলে শেষেরটি বাদ দিয়ে 1–13 রাখা
                    if len(num_candidates) >= 13:
                        vals_2_to_13 = num_candidates[:12]
                    else:
                        vals_2_to_13 = num_candidates + [0.0] * (12 - len(num_candidates))

                    rec = {"Group": current_group, "1. Component": comp_name}
                    for col, val in zip(NUM_COLS, vals_2_to_13):
                        rec[col] = val
                    rows.append(rec)

    df = pd.DataFrame(rows)
    return (None if df.empty else df), report_month


def load_any_file(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        df, r_month = parse_pomis3_part1(uploaded_file)
        return df, f"{uploaded_file.name} ({r_month})"
    if name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file), uploaded_file.name
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file), uploaded_file.name
    return None, "Unsupported"


def run_ai_risk_scoring(df):
    out = df.copy()
    feats = [
        c
        for c in [
            "4. Overdue (1-30 Days)",
            "6. Substandard Overdue (31-180 Days)",
            "7. Doubtful Overdue (181-365 Days)",
            "8. Bad Loan (365+)",
            "10. Total Overdue",
            "12. Outstanding (>2 Due Installments)",
        ]
        if c in out.columns
    ]
    if len(out) >= 4 and len(feats) >= 2:
        model = IsolationForest(contamination=0.2, random_state=42)
        preds = model.fit_predict(out[feats].fillna(0))
        out["AI_Risk_Flag"] = ["⚠️ উচ্চ ঝুঁকি/অস্বাভাবিক" if p == -1 else "✅ স্বাভাবিক" for p in preds]
    else:
        out["AI_Risk_Flag"] = "ℹ️ পর্যাপ্ত ডেটা নেই"

    if {"8. Bad Loan (365+)", "9. Total Outstanding"}.issubset(out.columns):
        out["PAR_365_Ratio (%)"] = np.where(
            out["9. Total Outstanding"] > 0,
            (out["8. Bad Loan (365+)"] / out["9. Total Outstanding"].replace(0, np.nan)) * 100.0,
            0.0,
        ).round(2)
    return out


def build_excel(df_table, df_raw):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_table.to_excel(writer, sheet_name="Summary_1_to_13", index=False)
        df_raw.to_excel(writer, sheet_name="Raw_Components", index=False)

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
    gt_2 = comp_df["12. Outstanding (>2 Due Installments)"].sum()
    sav_ovd = comp_df["13. Saving Balance of Overdue Loanee"].sum()
    ovd_pct = (tot_ovd / tot_out * 100.0) if tot_out > 0 else 0.0
    return (
        f"*SDI Khulsi - POMIS-3 Summary (Cols 1-13)*\n"
        f"📅 রিপোর্ট: {label}\n"
        f"━━━━━━━━━━━━━━━\n"
        f"• Total Outstanding (9): ৳ {tot_out:,.0f}\n"
        f"• Total Overdue (10): ৳ {tot_ovd:,.0f} ({ovd_pct:.2f}%)\n"
        f"• Bad Loan 365+ (8): ৳ {bad_loan:,.0f}\n"
        f"• >2 Due Inst. (12): ৳ {gt_2:,.0f}\n"
        f"• Overdue Loanee Savings (13): ৳ {sav_ovd:,.0f}\n"
        f"━━━━━━━━━━━━━━━"
    )


# ------------------------------------------------------------------
# সাইডবার ও মূল ড্যাশবোর্ড
# ------------------------------------------------------------------
st.sidebar.header("📂 ফাইল আপলোড")
uploaded = st.sidebar.file_uploader("POMIS-3 / যেকোনো ফাইল (PDF, XLSX, CSV)", type=["pdf", "xlsx", "csv"])
group_filter = st.sidebar.radio("গ্রুপ ফিল্টার:", ["সব কম্পোনেন্ট (Total বাদে)", "PKSF", "Bank", "সব রো (Raw)"])

if uploaded is not None:
    df_raw, label = load_any_file(uploaded)
    if df_raw is None or df_raw.empty:
        st.error("ফাইল থেকে 01. Loan Overdue Classification ডেটা পড়া যায়নি।")
    else:
        st.subheader(f"📌 সারসংক্ষেপ — {label}")

        comp_only = df_raw[
            ~df_raw["1. Component"].str.lower().str.contains("total|grand total", na=False)
        ].copy()

        if group_filter == "PKSF":
            view_df = comp_only[comp_only["Group"] == "PKSF"].copy()
        elif group_filter == "Bank":
            view_df = comp_only[comp_only["Group"] == "Bank"].copy()
        elif group_filter == "সব রো (Raw)":
            view_df = df_raw.copy()
        else:
            view_df = comp_only.copy()

        view_ai = run_ai_risk_scoring(view_df)

        # KPI কার্ডসমূহ
        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Total Outstanding (9)", f"৳ {comp_only['9. Total Outstanding'].sum():,.0f}")
        k2.metric("Total Overdue (10)", f"৳ {comp_only['10. Total Overdue'].sum():,.0f}")
        k3.metric("Bad Loan 365+ (8)", f"৳ {comp_only['8. Bad Loan (365+)'].sum():,.0f}")
        k4.metric(">2 Due Inst. (12)", f"৳ {comp_only['12. Outstanding (>2 Due Installments)'].sum():,.0f}")
        k5.metric("Overdue Savings (13)", f"৳ {comp_only['13. Saving Balance of Overdue Loanee'].sum():,.0f}")

        # Total রো যুক্ত টেবিল
        total_row = {"1. Component": "📌 Grand Total"}
        for c in NUM_COLS:
            if c in view_ai.columns:
                total_row[c] = view_ai[c].sum()
        table_with_total = pd.concat([view_ai, pd.DataFrame([total_row])], ignore_index=True)
        st.dataframe(table_with_total, use_container_width=True, hide_index=True)

        # AI অবজারভেশন
        st.markdown("### 🤖 AI ঝুঁকি বিশ্লেষণ ও অবজারভেশন")
        notes = []
        if not comp_only.empty:
            top_bad = comp_only.loc[comp_only["8. Bad Loan (365+)"].idxmax()]
            notes.append(f"**সর্বোচ্চ Bad Loan (365+):** **{top_bad['1. Component']}** — ৳ {top_bad['8. Bad Loan (365+)']:,.0f}।")
            top_ovd = comp_only.loc[comp_only["10. Total Overdue"].idxmax()]
            notes.append(f"**সর্বোচ্চ Total Overdue:** **{top_ovd['1. Component']}** — ৳ {top_ovd['10. Total Overdue']:,.0f}।")
            cov_ratio = (
                comp_only["13. Saving Balance of Overdue Loanee"].sum()
                / comp_only["10. Total Overdue"].sum()
                * 100.0
                if comp_only["10. Total Overdue"].sum() > 0
                else 0.0
            )
            notes.append(f"**বকেয়া বনাম সঞ্চয় কভারেজ:** বকেয়া ঋণগ্রহীতার সঞ্চয় মোট Overdue-এর **{cov_ratio:.2f}%**।")

        flagged = view_ai[view_ai["AI_Risk_Flag"].astype(str).str.contains("উচ্চ ঝুঁকি", na=False)]
        if not flagged.empty:
            notes.append(f"**AI Anomaly (Isolation Forest):** {', '.join(flagged['1. Component'].astype(str))}।")

        st.markdown(f'<div class="ai-box">{"<br>".join(f"• {n}" for n in notes)}</div>', unsafe_allow_html=True)

        c1, c2 = st.columns([1.3, 1])
        with c1:
            st.markdown("#### 💬 WhatsApp সামারি")
            st.code(make_whatsapp_summary(comp_only, label), language=None)
        with c2:
            st.markdown("#### 📥 Excel এক্সপোর্ট")
            excel_bytes = build_excel(table_with_total, df_raw)
            st.download_button(
                label="📊 POMIS-3 (Cols 1-13) Excel ডাউনলোড (.xlsx)",
                data=excel_bytes,
                file_name="POMIS3_Cols_1_to_13.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
else:
    st.info("শুরু করতে বাম পাশের সাইডবার থেকে `POMIS-3 Report.pdf` (অথবা Excel/CSV) ফাইলটি আপলোড করুন।")
