import io
import re
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

st.set_page_config(
    page_title="SDI Khulsi - POMIS-3 Grand Total & Product Overdue",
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
    '<div class="main-title">📊 SDI Khulsi - POMIS-3 Grand Total & প্রোডাক্টভিত্তিক বকেয়া ড্যাশবোর্ড</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">কলাম ১–১৪ Grand Total যাচাই, প্রতিটি প্রোডাক্টের বকেয়া বিশ্লেষণ, মাস ১ বনাম মাস ২ তুলনা ও Excel এক্সপোর্ট।</div>',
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

OVERDUE_RISK_COLS = {
    "3. Watchful Overdue",
    "4. (1-30 Days) Loan Outstanding",
    "5. Substandard (31-180 Days) Loan Outstanding",
    "6. Overdue",
    "7. Doubtful Overdue (181-365)",
    "8. Loan Outstanding",
    "9. Bad Loan (365+)",
    "10. Overdue/Loan Outstanding",
    "12. Total Overdue",
    "13. Overdue Loan Outstanding",
}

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
                comp_name = re.sub(r"\s+", " ", " ".join(w["text"] for w in line_sorted if w["x1"] <= first_num_x0 + 2.0)).strip()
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


def build_overdue_table(comp_df):
    if comp_df is None or comp_df.empty:
        return pd.DataFrame()
    out = comp_df[["1. Component"] + NUM_COLS_2_TO_14].copy()
    out["Overdue % (12/11)"] = np.where(
        out["11. Total Outstanding"] > 0,
        (out["12. Total Overdue"] / out["11. Total Outstanding"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    out["Bad Loan % (9/11)"] = np.where(
        out["11. Total Outstanding"] > 0,
        (out["9. Bad Loan (365+)"] / out["11. Total Outstanding"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    out["Savings Coverage % (14/12)"] = np.where(
        out["12. Total Overdue"] > 0,
        (out["14. Saving Balance Of Overdue Loanee"] / out["12. Total Overdue"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)

    def risk_tag(r):
        if r["Bad Loan % (9/11)"] >= 15 or r["Overdue % (12/11)"] >= 35:
            return "🔴 অতি উচ্চ বকেয়া"
        if r["Overdue % (12/11)"] >= 15:
            return "🟠 মাঝারি ঝুঁকি"
        return "🟢 নিয়ন্ত্রণে"

    out["বকেয়া অবস্থা"] = out.apply(risk_tag, axis=1)
    return out


def build_column_audit_df(gt_row, comp_df):
    rows = []
    for col in NUM_COLS_2_TO_14:
        gt_val = float(gt_row.get(col, 0.0))
        sum_val = float(comp_df[col].sum()) if (isinstance(comp_df, pd.DataFrame) and not comp_df.empty and col in comp_df.columns) else gt_val
        diff_val = sum_val - gt_val
        rows.append(
            {
                "Column": col,
                "Grand Total": gt_val,
                "Component Sum": sum_val,
                "Diff (Sum - GT)": diff_val,
                "Status": "✅ মিলেছে" if abs(diff_val) <= 5 else "⚠️ অমিল",
            }
        )
    return pd.DataFrame(rows)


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


def build_excel(gt1, gt2, mom_gt, ovd1, ovd2, mom_ovd, audit1, audit2):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        if gt1 is not None:
            pd.DataFrame([gt1]).to_excel(writer, sheet_name="M1_Grand_Total", index=False)
        if gt2 is not None:
            pd.DataFrame([gt2]).to_excel(writer, sheet_name="M2_Grand_Total", index=False)
        if mom_gt is not None:
            mom_gt.to_excel(writer, sheet_name="MoM_Grand_Total", index=False)
        if ovd1 is not None and not ovd1.empty:
            ovd1.to_excel(writer, sheet_name="M1_Product_Overdue", index=False)
        if ovd2 is not None and not ovd2.empty:
            ovd2.to_excel(writer, sheet_name="M2_Product_Overdue", index=False)
        if mom_ovd is not None and not mom_ovd.empty:
            mom_ovd.to_excel(writer, sheet_name="MoM_Product_Overdue", index=False)
        if audit1 is not None:
            audit1.to_excel(writer, sheet_name="M1_Col_Audit", index=False)
        if audit2 is not None:
            audit2.to_excel(writer, sheet_name="M2_Col_Audit", index=False)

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


st.sidebar.header("📂 ২ মাসের ফাইল আপলোড")
f1 = st.sidebar.file_uploader("মাস ১ (পূর্ববর্তী মাস)", type=["pdf", "xlsx", "csv"], key="m1")
f2 = st.sidebar.file_uploader("মাস ২ (বর্তমান মাস)", type=["pdf", "xlsx", "csv"], key="m2")

st.sidebar.markdown("---")
st.sidebar.header("🎛️ প্রোডাক্ট বকেয়া ফিল্টার")
prod_search = st.sidebar.text_input("প্রোডাক্ট খুঁজুন:", placeholder="JAGORON, AGROSOR, AG-SL")
only_overdue = st.sidebar.checkbox("শুধু বকেয়াযুক্ত প্রোডাক্ট (Overdue > 0)", value=False)
only_bad = st.sidebar.checkbox("শুধু Bad Loan (365+) > 0", value=False)

gt1 = gt2 = audit1 = audit2 = mom_gt = ovd1 = ovd2 = mom_ovd = None
lbl1 = lbl2 = ""


def filter_overdue_df(df):
    if df is None or df.empty:
        return df
    out = df.copy()
    if prod_search.strip():
        out = out[out["1. Component"].astype(str).str.contains(prod_search.strip(), case=False, na=False)]
    if only_overdue and "12. Total Overdue" in out.columns:
        out = out[out["12. Total Overdue"] > 0]
    if only_bad and "9. Bad Loan (365+)" in out.columns:
        out = out[out["9. Bad Loan (365+)"] > 0]
    return out.reset_index(drop=True)


def render_month(title, gt, comp_df, lbl):
    st.subheader(f"📌 {title} — Grand Total (কলাম ১–১৪) | {lbl}")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Grand Total Out. (11)", f"৳ {gt.get('11. Total Outstanding', 0):,.0f}")
    k2.metric("Grand Total Overdue (12)", f"৳ {gt.get('12. Total Overdue', 0):,.0f}")
    k3.metric("Bad Loan 365+ (9)", f"৳ {gt.get('9. Bad Loan (365+)', 0):,.0f}")
    k4.metric("Overdue Savings (14)", f"৳ {gt.get('14. Saving Balance Of Overdue Loanee', 0):,.0f}")

    st.dataframe(pd.DataFrame([gt]).style.format(precision=2), use_container_width=True, hide_index=True)

    ovd_df = filter_overdue_df(build_overdue_table(comp_df))
    st.markdown(f"#### 🧾 {title} — প্রোডাক্টভিত্তিক বকেয়ার অবস্থা")
    if ovd_df is not None and not ovd_df.empty:
        st.dataframe(ovd_df.style.format(precision=2), use_container_width=True, hide_index=True)
    else:
        st.info("এই ফিল্টারে কোনো প্রোডাক্ট পাওয়া যায়নি।")

    audit_df = build_column_audit_df(gt, comp_df)
    with st.expander(f"🔍 {title} — কলাম ১–১৪ Grand Total বনাম Component Sum অডিট"):
        st.dataframe(audit_df.style.format(precision=2), use_container_width=True, hide_index=True)
    return ovd_df, audit_df


if f1 is not None:
    gt1, comp1, lbl1 = load_month_data(f1)
    ovd1, audit1 = render_month("মাস ১", gt1, comp1, lbl1)

if f2 is not None:
    st.markdown("---")
    gt2, comp2, lbl2 = load_month_data(f2)
    ovd2, audit2 = render_month("মাস ২", gt2, comp2, lbl2)

if gt1 is not None and gt2 is not None:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month Grand Total তুলনা (কলাম ১–১৪): {lbl1} বনাম {lbl2}")
    gt_rows = []
    for col in NUM_COLS_2_TO_14:
        v1, v2 = float(gt1.get(col, 0.0)), float(gt2.get(col, 0.0))
        diff = v2 - v1
        pct = (diff / v1 * 100.0) if v1 != 0 else 0.0
        gt_rows.append({"Column": col, "Month 1": v1, "Month 2": v2, "Diff (M2-M1)": diff, "Change (%)": round(pct, 2)})
    mom_gt = pd.DataFrame(gt_rows)
    st.dataframe(mom_gt.style.format(precision=2).map(style_pos_diff, subset=["Diff (M2-M1)", "Change (%)"]), use_container_width=True, hide_index=True)

    if ovd1 is not None and ovd2 is not None and not ovd1.empty and not ovd2.empty:
        st.subheader("📉 প্রোডাক্টভিত্তিক বকেয়ার MoM পরিবর্তন")
        merged = pd.merge(
            ovd1[["1. Component", "12. Total Overdue", "9. Bad Loan (365+)", "14. Saving Balance Of Overdue Loanee"]],
            ovd2[["1. Component", "12. Total Overdue", "9. Bad Loan (365+)", "14. Saving Balance Of Overdue Loanee"]],
            on="1. Component",
            suffixes=("_M1", "_M2"),
            how="outer",
        ).fillna(0.0)
        mom_ovd = pd.DataFrame({
            "1. Component": merged["1. Component"],
            "Overdue M1": merged["12. Total Overdue_M1"],
            "Overdue M2": merged["12. Total Overdue_M2"],
            "Overdue Diff": merged["12. Total Overdue_M2"] - merged["12. Total Overdue_M1"],
            "Bad Loan 365+ Diff": merged["9. Bad Loan (365+)_M2"] - merged["9. Bad Loan (365+)_M1"],
            "Savings Diff": merged["14. Saving Balance Of Overdue Loanee_M2"] - merged["14. Saving Balance Of Overdue Loanee_M1"],
        })
        st.dataframe(
            mom_ovd.style.format(precision=2)
            .map(style_risk_diff, subset=["Overdue Diff", "Bad Loan 365+ Diff"])
            .map(style_pos_diff, subset=["Savings Diff"]),
            use_container_width=True,
            hide_index=True,
        )

if gt1 is not None or gt2 is not None:
    st.markdown("---")
    st.download_button(
        label="📥 Grand Total + Product Overdue MoM Excel ডাউনলোড (.xlsx)",
        data=build_excel(gt1, gt2, mom_gt, ovd1, ovd2, mom_ovd, audit1, audit2),
        file_name="POMIS3_Grand_Total_Product_Overdue_MoM.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং/অথবা মাস ২-এর POMIS-3 ফাইল আপলোড করুন।")
