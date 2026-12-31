import io
import re
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

st.set_page_config(
    page_title="SDI Khulsi - POMIS-3 Segmented Overdue Dashboard",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .main-title { font-size: 26px; font-weight: bold; color: #1E3A8A; margin-bottom: 4px; }
    .sub-title { font-size: 14px; color: #4B5563; margin-bottom: 16px; }
    .sec-card {
        background: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #1E3A8A;
        padding: 10px 14px;
        border-radius: 6px;
        margin: 12px 0 8px 0;
        font-weight: 600;
        color: #0F172A;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="main-title">📊 SDI Khulsi - POMIS-3 Segmented Overdue Dashboard</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">৪টি বকেয়া খাত (Overdue & Outstanding), ৩টি মূল স্থিতি খাত, Saving Balance Of Overdue Loanee ও মাস ১ বনাম মাস ২ তুলনা।</div>',
    unsafe_allow_html=True,
)

COL_HEADERS_1_TO_14 = [
    "1. Component",
    "2. Standard Loan",
    "3. Watchful Overdue",
    "4. (1-30 Days) Loan Outstanding",
    "5. Substandard (31-180 Days) Loan Outstanding",
    "6. Overdue",
    "7. Doubtful Overdue (181-365)",
    "8. Loan Outstanding",
    "9. Bad Loan (365+)",
    "10. Overdue/Loan Outstanding",
    "11. Total Outstanding",
    "12. Total Overdue",
    "13. Overdue Loan Outstanding",
    "14. Saving Balance Of Overdue Loanee",
]
NUM_COLS_2_TO_14 = COL_HEADERS_1_TO_14[1:]
NUM_TOKEN_RE = re.compile(r"^-?\d[\d,]*(?:\.\d+)?$")


def parse_num_token(tok: str) -> float:
    cleaned = tok.replace(",", "").strip()
    if cleaned in ("", "-", "o", "O"):
        return 0.0
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _valid_anchors(centers):
    return len(centers) == 13 and all(centers[i + 1] - centers[i] >= 12.0 for i in range(12))


def is_summary_name(name: str) -> bool:
    low = re.sub(r"\s+", " ", (name or "").strip().lower())
    return low in {"total", "sub total", "subtotal", "grand total", "pksf", "bank"} or "total" in low


def extract_pomis3_data(uploaded_file):
    report_month = "Unknown Month"
    comp_rows = []
    grand_total_row = None
    anchors = None

    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", page_text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            if ("02. statement on staff" in page_text.lower() or "03. statement on working area" in page_text.lower()) and comp_rows:
                break

            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            if not words:
                continue

            lines = []
            for w in sorted(words, key=lambda x: (round(x["top"], 1), x["x0"])):
                if not lines or abs(w["top"] - lines[-1][-1]["top"]) > 3.5:
                    lines.append([w])
                else:
                    lines[-1].append(w)

            for line in lines:
                line_sorted = sorted(line, key=lambda x: x["x0"])
                txt_low = " ".join(w["text"] for w in line_sorted).lower()
                if "grand total" in txt_low:
                    num_words = [w for w in line_sorted if NUM_TOKEN_RE.match(w["text"].strip())]
                    centers = [(w["x0"] + w["x1"]) / 2.0 for w in num_words]
                    if _valid_anchors(centers):
                        anchors = centers
                        break

            for line in lines:
                line_sorted = sorted(line, key=lambda x: x["x0"])
                line_txt = " ".join(w["text"] for w in line_sorted).strip()
                low = line_txt.lower()

                if any(
                    k in low
                    for k in [
                        "society for development",
                        "pomis-3",
                        "branch name",
                        "reporting month",
                        "print date",
                        "loan overdue classification",
                        "standard loan",
                        "watchful",
                        "substandard",
                        "doubtful",
                        "bad loan",
                        "signature",
                        "02. statement",
                        "03. statement",
                        "2+4+6+8+9",
                        "3+5+7+9",
                        "4+6+8+9",
                    ]
                ):
                    continue

                num_words = [w for w in line_sorted if NUM_TOKEN_RE.match(w["text"].strip())]
                if len(num_words) < 8:
                    continue

                first_num_x0 = num_words[0]["x0"]
                comp_name = re.sub(
                    r"\s+", " ", " ".join(w["text"] for w in line_sorted if w["x1"] <= first_num_x0 + 2.0)
                ).strip()
                if not comp_name or comp_name.lower() in {"pksf", "bank"} or re.fullmatch(r"[\d\s]+", comp_name):
                    continue

                rec = {"1. Component": comp_name}
                for col in NUM_COLS_2_TO_14:
                    rec[col] = 0.0

                if anchors and len(num_words) <= 15:
                    for w in num_words:
                        cx = (w["x0"] + w["x1"]) / 2.0
                        idx = max(0, min(int(np.argmin([abs(cx - a) for a in anchors])), len(NUM_COLS_2_TO_14) - 1))
                        val = parse_num_token(w["text"])
                        if val != 0.0 or rec[NUM_COLS_2_TO_14[idx]] == 0.0:
                            rec[NUM_COLS_2_TO_14[idx]] = val
                else:
                    for i, col in enumerate(NUM_COLS_2_TO_14[: len(num_words)]):
                        rec[col] = parse_num_token(num_words[i]["text"])

                if comp_name.lower() == "grand total":
                    grand_total_row = rec
                elif not is_summary_name(comp_name):
                    comp_rows.append(rec)

    comp_df = pd.DataFrame(comp_rows)
    if not comp_df.empty:
        comp_df = comp_df.drop_duplicates(subset=["1. Component"], keep="first").reset_index(drop=True)

    if grand_total_row is None and not comp_df.empty:
        grand_total_row = {"1. Component": "Grand Total"}
        for col in NUM_COLS_2_TO_14:
            grand_total_row[col] = comp_df[col].sum() if col in comp_df.columns else 0.0

    return grand_total_row, comp_df, report_month


def load_month_data(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        gt, comp_df, r_month = extract_pomis3_data(uploaded_file)
        return gt, comp_df, f"{uploaded_file.name} ({r_month})"

    df = pd.read_excel(uploaded_file) if name.endswith((".xlsx", ".xls")) else pd.read_csv(uploaded_file)
    gt_mask = df.apply(lambda r: r.astype(str).str.contains("grand total", case=False, na=False).any(), axis=1)
    gt_row = df[gt_mask].iloc[-1] if gt_mask.any() else df.iloc[-1]
    gt = {"1. Component": "Grand Total"}
    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        matched = next((c for c in df.columns if str(c).strip().startswith(f"{i}")), None)
        gt[col] = parse_num_token(str(gt_row[matched])) if matched is not None else 0.0

    comp_df = df[~gt_mask].copy() if gt_mask.any() else df.copy()
    first_col = comp_df.columns[0]
    if first_col != "1. Component":
        comp_df = comp_df.rename(columns={first_col: "1. Component"})
    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        matched = next((c for c in comp_df.columns if str(c).strip().startswith(f"{i}")), None)
        if matched is not None and matched != col:
            comp_df[col] = comp_df[matched].apply(lambda x: parse_num_token(str(x)))
        elif col not in comp_df.columns:
            comp_df[col] = 0.0
    return gt, comp_df, uploaded_file.name


def build_four_buckets_df(comp_df):
    return pd.DataFrame(
        {
            "1. Component": comp_df["1. Component"],
            "Standard Loan (2)": comp_df["2. Standard Loan"],
            "Watchful Overdue (3)": comp_df["3. Watchful Overdue"],
            "Watchful Out. (4)": comp_df["4. (1-30 Days) Loan Outstanding"],
            "Substandard Out. (5)": comp_df["5. Substandard (31-180 Days) Loan Outstanding"],
            "Substandard Overdue (6)": comp_df["6. Overdue"],
            "Doubtful Overdue (7)": comp_df["7. Doubtful Overdue (181-365)"],
            "Doubtful Out. (8)": comp_df["8. Loan Outstanding"],
            "Bad Loan 365+ (9)": comp_df["9. Bad Loan (365+)"],
            "Bad Loan Out./Ref. (10)": comp_df["10. Overdue/Loan Outstanding"],
        }
    )


def build_three_totals_df(comp_df):
    out = pd.DataFrame(
        {
            "1. Component": comp_df["1. Component"],
            "Total Outstanding (11)": comp_df["11. Total Outstanding"],
            "Total Overdue (12)": comp_df["12. Total Overdue"],
            "Overdue Loan Outstanding (13)": comp_df["13. Overdue Loan Outstanding"],
        }
    )
    out["Overdue % (12/11)"] = np.where(
        out["Total Outstanding (11)"] > 0,
        (out["Total Overdue (12)"] / out["Total Outstanding (11)"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    return out


def build_savings_df(comp_df):
    out = pd.DataFrame(
        {
            "1. Component": comp_df["1. Component"],
            "Total Overdue (12)": comp_df["12. Total Overdue"],
            "Bad Loan 365+ (9)": comp_df["9. Bad Loan (365+)"],
            "Saving Balance Of Overdue Loanee (14)": comp_df["14. Saving Balance Of Overdue Loanee"],
        }
    )
    out["Savings Coverage % (14/12)"] = np.where(
        out["Total Overdue (12)"] > 0,
        (out["Saving Balance Of Overdue Loanee (14)"] / out["Total Overdue (12)"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    return out


def style_risk_diff(val):
    if isinstance(val, (int, float)):
        if val < 0:
            return "color: #065F46; background-color: #D1FAE5; font-weight: bold;"
        if val > 0:
            return "color: #991B1B; background-color: #FEE2E2; font-weight: bold;"
    return ""


def style_pos_diff(val):
    if isinstance(val, (int, float)):
        if val > 0:
            return "color: #065F46; background-color: #D1FAE5; font-weight: bold;"
        if val < 0:
            return "color: #991B1B; background-color: #FEE2E2; font-weight: bold;"
    return ""


def build_excel(sheets: dict):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for s_name, df in sheets.items():
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=s_name[:31], index=False)

        h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        h_font = Font(color="FFFFFF", bold=True)
        for ws in writer.book.worksheets:
            for cell in ws[1]:
                cell.fill = h_fill
                cell.font = h_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col_cells in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col_cells[:25])
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 3, 14), 42)
            ws.freeze_panes = "B2"
    out.seek(0)
    return out.getvalue()


st.sidebar.header("📂 ২ মাসের ফাইল আপলোড (MoM)")
f1 = st.sidebar.file_uploader("মাস ১ (পূর্ববর্তী মাস)", type=["pdf", "xlsx", "csv"], key="m1")
f2 = st.sidebar.file_uploader("মাস ২ (বর্তমান মাস)", type=["pdf", "xlsx", "csv"], key="m2")
prod_search = st.sidebar.text_input("প্রোডাক্ট খুঁজুন:", placeholder="JAGORON, AGROSOR, AG-SL")

excel_sheets = {}
data_store = {}

for tag, title, up in [("M1", "মাস ১", f1), ("M2", "মাস ২", f2)]:
    if up is not None:
        gt, comp_df, lbl = load_month_data(up)
        if prod_search.strip() and not comp_df.empty:
            comp_df = comp_df[comp_df["1. Component"].astype(str).str.contains(prod_search.strip(), case=False, na=False)].reset_index(drop=True)

        buckets_df = build_four_buckets_df(comp_df)
        totals_df = build_three_totals_df(comp_df)
        savings_df = build_savings_df(comp_df)
        data_store[tag] = {"gt": gt, "comp": comp_df, "lbl": lbl, "buckets": buckets_df, "totals": totals_df, "savings": savings_df}

        if tag == "M2":
            st.markdown("---")
        st.subheader(f"📌 {title} — {lbl}")

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Outstanding (11)", f"৳ {gt.get('11. Total Outstanding', 0):,.0f}")
        k2.metric("Total Overdue (12)", f"৳ {gt.get('12. Total Overdue', 0):,.0f}")
        k3.metric("Overdue Loan Out. (13)", f"৳ {gt.get('13. Overdue Loan Outstanding', 0):,.0f}")
        k4.metric("Saving Balance Overdue (14)", f"৳ {gt.get('14. Saving Balance Of Overdue Loanee', 0):,.0f}")

        st.markdown('<div class="sec-card">১. ৪টি বকেয়া খাত (Watchful, Substandard, Doubtful, Bad Loan 365+ — Overdue ও Loan Outstanding)</div>', unsafe_allow_html=True)
        st.dataframe(buckets_df.style.format(precision=2), use_container_width=True, hide_index=True)

        c_left, c_right = st.columns([1.35, 1])
        with c_left:
            st.markdown('<div class="sec-card">২. প্রোডাক্টভিত্তিক Total Outstanding, Total Overdue ও Overdue Loan Outstanding</div>', unsafe_allow_html=True)
            st.dataframe(totals_df.style.format(precision=2), use_container_width=True, hide_index=True)
        with c_right:
            st.markdown('<div class="sec-card">৩. Saving Balance Of Overdue Loanee (আলাদা সেকশন)</div>', unsafe_allow_html=True)
            st.dataframe(savings_df.style.format(precision=2), use_container_width=True, hide_index=True)

        with st.expander(f"🧾 {title} — Grand Total (কলাম ১–১৪)"):
            st.dataframe(pd.DataFrame([gt]).style.format(precision=2), use_container_width=True, hide_index=True)

        excel_sheets[f"{tag}_Grand_Total"] = pd.DataFrame([gt])
        excel_sheets[f"{tag}_4_Buckets"] = buckets_df
        excel_sheets[f"{tag}_3_Totals"] = totals_df
        excel_sheets[f"{tag}_Savings_14"] = savings_df

if "M1" in data_store and "M2" in data_store:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month তুলনা: {data_store['M1']['lbl']} বনাম {data_store['M2']['lbl']}")

    m1_t, m2_t = data_store["M1"]["totals"], data_store["M2"]["totals"]
    merged_t = pd.merge(m1_t, m2_t, on="1. Component", suffixes=("_M1", "_M2"), how="outer").fillna(0.0)
    mom_3 = pd.DataFrame(
        {
            "1. Component": merged_t["1. Component"],
            "Total Out. Diff (11)": merged_t["Total Outstanding (11)_M2"] - merged_t["Total Outstanding (11)_M1"],
            "Total Overdue Diff (12)": merged_t["Total Overdue (12)_M2"] - merged_t["Total Overdue (12)_M1"],
            "Overdue Loan Out. Diff (13)": merged_t["Overdue Loan Outstanding (13)_M2"] - merged_t["Overdue Loan Outstanding (13)_M1"],
        }
    )
    st.markdown('<div class="sec-card">MoM ৩টি মূল স্থিতি খাতের পরিবর্তন</div>', unsafe_allow_html=True)
    st.dataframe(
        mom_3.style.format(precision=2)
        .map(style_pos_diff, subset=["Total Out. Diff (11)"])
        .map(style_risk_diff, subset=["Total Overdue Diff (12)", "Overdue Loan Out. Diff (13)"]),
        use_container_width=True,
        hide_index=True,
    )

    m1_s, m2_s = data_store["M1"]["savings"], data_store["M2"]["savings"]
    merged_s = pd.merge(m1_s, m2_s, on="1. Component", suffixes=("_M1", "_M2"), how="outer").fillna(0.0)
    mom_s = pd.DataFrame(
        {
            "1. Component": merged_s["1. Component"],
            "Savings M1 (14)": merged_s["Saving Balance Of Overdue Loanee (14)_M1"],
            "Savings M2 (14)": merged_s["Saving Balance Of Overdue Loanee (14)_M2"],
            "Savings Diff (14)": merged_s["Saving Balance Of Overdue Loanee (14)_M2"] - merged_s["Saving Balance Of Overdue Loanee (14)_M1"],
        }
    )
    st.markdown('<div class="sec-card">MoM Saving Balance Of Overdue Loanee পরিবর্তন</div>', unsafe_allow_html=True)
    st.dataframe(mom_s.style.format(precision=2).map(style_pos_diff, subset=["Savings Diff"]), use_container_width=True, hide_index=True)

    excel_sheets["MoM_3_Totals"] = mom_3
    excel_sheets["MoM_Savings_14"] = mom_s

if excel_sheets:
    st.markdown("---")
    st.download_button(
        label="📥 Segmented POMIS-3 MoM Excel ডাউনলোড (.xlsx)",
        data=build_excel(excel_sheets),
        file_name="POMIS3_Segmented_Overdue_MoM.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং/অথবা মাস ২-এর POMIS-3 ফাইল আপলোড করুন।")
