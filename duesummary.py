import io
import json
import os
import re
import cv2
import numpy as np
import pandas as pd
import pdfplumber
import pypdfium2 as pdfium
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from google import genai
    from google.genai import types
except Exception:
    genai = None
    types = None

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
    .due-box {
        background: #FFFBEB;
        border: 1px solid #FDE68A;
        border-left: 5px solid #D97706;
        padding: 12px 16px;
        border-radius: 8px;
        margin: 8px 0 14px 0;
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
    '<div class="sub-title">pdfplumber + OpenCV Grid + Gemini Vision হাইব্রিড সেল রিডার, ০-সংরক্ষণ ও নিচে Grand Total।</div>',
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
NUM_TOKEN_RE = re.compile(r"^\(?-?\d[\d,]*(?:\.\d+)?\)?$")

EXCEL_COL_KEYWORDS = {
    2: ("standard", "loan"),
    3: ("watchful", "overdue"),
    4: ("1-30", "outstanding"),
    5: ("substandard", "outstanding"),
    6: ("substandard", "overdue"),
    7: ("doubtful", "overdue"),
    8: ("doubtful", "outstanding"),
    9: ("bad", "loan"),
    10: ("overdue/loan", "outstanding"),
    11: ("total", "outstanding"),
    12: ("total", "overdue"),
    13: ("overdue", "loan", "outstanding"),
    14: ("saving", "overdue"),
}


def get_gemini_api_key() -> str:
    try:
        if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"]:
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


def parse_num_token(tok) -> float:
    if tok is None or (isinstance(tok, float) and np.isnan(tok)):
        return 0.0
    if isinstance(tok, (int, float, np.number)):
        return float(tok)
    cleaned = str(tok).replace(",", "").strip()
    is_paren_neg = cleaned.startswith("(") and cleaned.endswith(")")
    if is_paren_neg:
        cleaned = cleaned[1:-1].strip()
    if cleaned in ("", "-", "–", "—", "o", "O", "nan", "NaN", "None", "null"):
        return 0.0
    try:
        val = float(cleaned)
        return -val if is_paren_neg else val
    except ValueError:
        return 0.0


def normalize_numeric_df(df: pd.DataFrame, exclude_cols=("Group", "1. Component")) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    out = df.copy()
    for col in out.columns:
        if col in exclude_cols:
            continue
        out[col] = out[col].apply(parse_num_token).astype(float)
    return out


def is_summary_name(name: str) -> bool:
    low = re.sub(r"\s+", " ", (name or "").strip().lower())
    if low in {"total", "sub total", "subtotal", "grand total", "pksf", "bank"}:
        return True
    return low.startswith(("total ", "sub total", "grand total")) or low.endswith((" total", " subtotal"))


def filter_by_group(df: pd.DataFrame, group_choice: str) -> pd.DataFrame:
    if df is None or df.empty or "Group" not in df.columns:
        return pd.DataFrame() if df is None else df.copy()
    if group_choice in ("সবগুলো (All)", "All", ""):
        return df.reset_index(drop=True)
    target = group_choice.strip().upper()
    return df[df["Group"].astype(str).str.strip().str.upper() == target].reset_index(drop=True)


def filter_by_product_query(df: pd.DataFrame, query: str) -> pd.DataFrame:
    if df is None or df.empty or "1. Component" not in df.columns:
        return pd.DataFrame() if df is None else df.iloc[0:0].copy()

    q = (query or "").strip()
    if not q or q in {"(সব প্রোডাক্ট)", "ALL", "সব", "সবগুলো"}:
        return df.reset_index(drop=True)

    terms = [re.sub(r"[^a-z0-9]+", "", t.lower()) for t in q.split(",") if t.strip()]
    terms = [t for t in terms if t]
    if not terms:
        return df.reset_index(drop=True)

    comp_raw = df["1. Component"].astype(str).str.lower()
    comp_alnum = comp_raw.str.replace(r"[^a-z0-9]+", "", regex=True)

    mask = pd.Series(False, index=df.index)
    for t in terms:
        mask = (
            mask
            | comp_raw.str.contains(re.escape(t), na=False)
            | comp_alnum.str.contains(re.escape(t), na=False)
        )
    return df[mask].reset_index(drop=True)


def _merge_coords(coords, tol=6.0):
    if not coords:
        return []
    coords = sorted(coords)
    merged = [coords[0]]
    for c in coords[1:]:
        if abs(c - merged[-1]) <= tol:
            merged[-1] = (merged[-1] + c) / 2.0
        else:
            merged.append(c)
    return merged


def detect_opencv_grid_cells(pdf_bytes: bytes, page_index: int = 0, scale: float = 2.0):
    """OpenCV দিয়ে টেবিলের অনুভূমিক ও উল্লম্ব লাইন ধরে সেলের bbox ও preview ইমেজ ফেরত দেয়।"""
    doc = pdfium.PdfDocument(pdf_bytes)
    if page_index >= len(doc):
        return [], None
    page = doc[page_index]
    bitmap = page.render(scale=scale)
    pil_img = bitmap.to_pil()
    img = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    thresh = cv2.adaptiveThreshold(
        ~gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 15, -2
    )
    h, w = thresh.shape
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(w // 25, 20), 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(h // 25, 20)))

    h_lines = cv2.dilate(cv2.erode(thresh, h_kernel, iterations=1), h_kernel, iterations=1)
    v_lines = cv2.dilate(cv2.erode(thresh, v_kernel, iterations=1), v_kernel, iterations=1)

    h_proj = np.where(h_lines.sum(axis=1) > w * 0.25 * 255)[0]
    v_proj = np.where(v_lines.sum(axis=0) > h * 0.20 * 255)[0]

    row_ys = _merge_coords(h_proj.tolist(), tol=8.0)
    col_xs = _merge_coords(v_proj.tolist(), tol=8.0)

    preview = img.copy()
    for x in col_xs:
        cv2.line(preview, (int(x), 0), (int(x), h), (255, 0, 0), 1)
    for y in row_ys:
        cv2.line(preview, (0, int(y)), (w, int(y)), (0, 180, 0), 1)

    cells = []
    for r in range(len(row_ys) - 1):
        y0, y1 = row_ys[r], row_ys[r + 1]
        if y1 - y0 < 10:
            continue
        row_boxes = []
        for c in range(len(col_xs) - 1):
            x0, x1 = col_xs[c], col_xs[c + 1]
            if x1 - x0 < 12:
                continue
            row_boxes.append((x0 / scale, y0 / scale, x1 / scale, y1 / scale))
        if len(row_boxes) >= 6:
            cells.append(row_boxes)

    _, buf = cv2.imencode(".png", preview)
    return cells, buf.tobytes()


def extract_with_gemini_vision(pdf_bytes: bytes, api_key: str, model_name: str = "gemini-2.5-flash"):
    """Gemini Vision দিয়ে POMIS-3 পেজ থেকে প্রতিটি প্রোডাক্ট ও Grand Total-এর ১৪ কলাম JSON আকারে তোলে।"""
    if not api_key or genai is None or types is None:
        return None, None, "Unknown Month"

    client = genai.Client(api_key=api_key)
    prompt = """
You are reading a Bangladesh MFI POMIS-3 Loan Overdue Classification report PDF.
Extract EVERY product/component row under PKSF and Bank sections, plus Grand Total.
Return STRICT JSON only (no markdown fences) with this schema:
{
  "reporting_month": "string",
  "grand_total": {
    "2": 0.0, "3": 0.0, "4": 0.0, "5": 0.0, "6": 0.0, "7": 0.0,
    "8": 0.0, "9": 0.0, "10": 0.0, "11": 0.0, "12": 0.0, "13": 0.0, "14": 0.0
  },
  "rows": [
    {
      "group": "PKSF or Bank",
      "component": "name",
      "2": 0.0, "3": 0.0, "4": 0.0, "5": 0.0, "6": 0.0, "7": 0.0,
      "8": 0.0, "9": 0.0, "10": 0.0, "11": 0.0, "12": 0.0, "13": 0.0, "14": 0.0
    }
  ]
}
Rules:
- Keep exact 0.0 for empty/zero/dash cells. Do NOT shift Watchful Overdue (3) and Watchful/1-30 Days Outstanding (4).
- Exclude subtotal/summary rows except grand_total.
"""
    resp = client.models.generate_content(
        model=model_name,
        contents=[
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
            prompt,
        ],
    )
    raw = (resp.text or "").strip()
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.MULTILINE).strip()
    data = json.loads(raw)

    r_month = str(data.get("reporting_month") or "Unknown Month").strip()
    gt_raw = data.get("grand_total") or {}
    gt = {"1. Component": "Grand Total"}
    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        gt[col] = parse_num_token(gt_raw.get(str(i), gt_raw.get(i, 0.0)))

    rows = []
    for item in data.get("rows") or []:
        comp = str(item.get("component") or "").strip()
        if not comp or is_summary_name(comp):
            continue
        grp = str(item.get("group") or "PKSF").strip().upper()
        grp = "Bank" if grp == "BANK" else "PKSF"
        rec = {"Group": grp, "1. Component": comp}
        for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
            rec[col] = parse_num_token(item.get(str(i), item.get(i, 0.0)))
        rows.append(rec)

    comp_df = normalize_numeric_df(pd.DataFrame(rows)) if rows else pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
    return gt, comp_df, r_month


def extract_pdf_with_plumber_and_grid(pdf_bytes: bytes):
    report_month = "Unknown Month"
    comp_rows = []
    grand_total_row = None
    current_group = "PKSF"
    grid_rows_detected = 0
    grid_preview_png = None

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for p_idx, page in enumerate(pdf.pages):
            page_text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", page_text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            if (
                "02. statement on staff" in page_text.lower()
                or "03. statement on working area" in page_text.lower()
            ) and comp_rows:
                break

            # ১. pdfplumber-এর আসল টেবিল গ্রিড চেষ্টা
            tables = page.extract_tables(
                table_settings={
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "intersection_tolerance": 5,
                }
            )
            used_grid = False
            for tbl in tables or []:
                for row in tbl:
                    cells = [str(c or "").strip() for c in row]
                    non_empty = [c for c in cells if c]
                    if len(non_empty) < 4:
                        continue
                    comp_name = re.sub(r"\s+", " ", cells[0]).strip()
                    low = comp_name.lower()
                    if low == "pksf":
                        current_group = "PKSF"
                        continue
                    if low == "bank":
                        current_group = "Bank"
                        continue
                    if not comp_name or any(k in low for k in ["component", "standard loan", "watchful", "pomis-3"]):
                        continue
                    nums = [parse_num_token(x) for x in cells[1:14]]
                    if not any(NUM_TOKEN_RE.match(x.strip()) or x in ("", "-", "0", "0.00") for x in cells[1:4]):
                        continue
                    rec = {"Group": current_group, "1. Component": comp_name}
                    for i, col in enumerate(NUM_COLS_2_TO_14):
                        rec[col] = nums[i] if i < len(nums) else 0.0
                    if low == "grand total":
                        grand_total_row = rec
                    elif not is_summary_name(comp_name):
                        comp_rows.append(rec)
                        used_grid = True
                        grid_rows_detected += 1

            if used_grid:
                continue

            # ২. OpenCV গ্রিড চেক (preview + সেল-বক্স রিডিং)
            cv_rows, png_bytes = detect_opencv_grid_cells(pdf_bytes, page_index=p_idx, scale=2.0)
            if png_bytes and grid_preview_png is None:
                grid_preview_png = png_bytes

            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            if not words:
                continue

            if cv_rows:
                for boxes in cv_rows:
                    row_texts = []
                    for (x0, y0, x1, y1) in boxes:
                        cropped = page.crop((x0, y0, x1, y1))
                        txt = (cropped.extract_text() or "").strip()
                        row_texts.append(re.sub(r"\s+", " ", txt))
                    if not row_texts:
                        continue
                    comp_name = row_texts[0]
                    low = comp_name.lower()
                    if low == "pksf":
                        current_group = "PKSF"
                        continue
                    if low == "bank":
                        current_group = "Bank"
                        continue
                    if not comp_name or any(k in low for k in ["component", "standard loan", "watchful", "pomis-3"]):
                        continue
                    num_vals = [parse_num_token(t) for t in row_texts[1:14]]
                    if len(num_vals) >= 4:
                        rec = {"Group": current_group, "1. Component": comp_name}
                        for i, col in enumerate(NUM_COLS_2_TO_14):
                            rec[col] = num_vals[i] if i < len(num_vals) else 0.0
                        if low == "grand total":
                            grand_total_row = rec
                        elif not is_summary_name(comp_name):
                            comp_rows.append(rec)
                            grid_rows_detected += 1
                continue

            # ৩. Word-coordinate লাইন ফলব্যাক
            lines = []
            for w in sorted(words, key=lambda x: (round(x["top"], 1), x["x0"])):
                if not lines or abs(w["top"] - lines[-1][-1]["top"]) > 3.5:
                    lines.append([w])
                else:
                    lines[-1].append(w)

            for line in lines:
                line_sorted = sorted(line, key=lambda x: x["x0"])
                line_txt = " ".join(w["text"] for w in line_sorted).strip()
                low = line_txt.lower()
                if low == "pksf" or low.startswith("pksf "):
                    current_group = "PKSF"
                    continue
                if low == "bank" or low.startswith("bank "):
                    current_group = "Bank"
                    continue
                if any(k in low for k in ["pomis-3", "reporting month", "branch name", "signature", "02. statement"]):
                    continue
                num_words = [w for w in line_sorted if NUM_TOKEN_RE.match(w["text"].strip())]
                if len(num_words) < 4:
                    continue
                first_num_x0 = num_words[0]["x0"]
                comp_name = re.sub(
                    r"\s+", " ", " ".join(w["text"] for w in line_sorted if w["x1"] <= first_num_x0 + 6.0)
                ).strip()
                if not comp_name or is_summary_name(comp_name):
                    continue
                rec = {"Group": current_group, "1. Component": comp_name}
                for i, col in enumerate(NUM_COLS_2_TO_14):
                    rec[col] = parse_num_token(num_words[i]["text"]) if i < len(num_words) else 0.0
                comp_rows.append(rec)

    comp_df = pd.DataFrame(comp_rows)
    if not comp_df.empty:
        comp_df = comp_df.drop_duplicates(subset=["Group", "1. Component"], keep="first").reset_index(drop=True)
        comp_df = normalize_numeric_df(comp_df)

    if grand_total_row is None:
        grand_total_row = {"Group": "ALL", "1. Component": "Grand Total"}
        for col in NUM_COLS_2_TO_14:
            grand_total_row[col] = float(comp_df[col].sum()) if (not comp_df.empty and col in comp_df.columns) else 0.0
    else:
        for col in NUM_COLS_2_TO_14:
            grand_total_row[col] = parse_num_token(grand_total_row.get(col, 0.0))

    diag = {
        "engine": "pdfplumber+OpenCV Grid",
        "grid_rows_detected": grid_rows_detected,
        "preview_png": grid_preview_png,
    }
    return grand_total_row, comp_df, report_month, diag


def match_excel_col(columns, col_num: int, col_name: str):
    if col_name in columns:
        return col_name
    for c in columns:
        s = str(c).strip().lower()
        if s.startswith(f"{col_num}.") or s.startswith(f"{col_num} "):
            return c
    kws = EXCEL_COL_KEYWORDS.get(col_num)
    if kws:
        for c in columns:
            s = str(c).strip().lower()
            if all(k in s for k in kws):
                return c
    fallback = {
        3: ("watchful",),
        4: ("1-30", "watchful"),
        5: ("substandard",),
        6: ("overdue",),
        7: ("doubtful",),
        8: ("loan",),
        9: ("bad",),
    }
    for k in fallback.get(col_num, ()):
        for c in columns:
            if k in str(c).strip().lower():
                return c
    return None


def load_month_data(uploaded_file, reader_mode: str, gemini_model: str):
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        pdf_bytes = uploaded_file.getvalue()
        api_key = get_gemini_api_key()
        gt, comp_df, r_month, diag = extract_pdf_with_plumber_and_grid(pdf_bytes)

        use_ai = (reader_mode == "AI Vision (Gemini)") or (
            reader_mode == "Auto (Grid + AI)" and api_key and (comp_df.empty or diag["grid_rows_detected"] == 0)
        )
        if use_ai and api_key:
            try:
                ai_gt, ai_df, ai_month = extract_with_gemini_vision(pdf_bytes, api_key, gemini_model)
                if ai_df is not None and not ai_df.empty:
                    gt, comp_df, r_month = ai_gt, ai_df, ai_month
                    diag["engine"] = f"Gemini Vision ({gemini_model})"
            except Exception as e:
                diag["ai_error"] = str(e)

        return gt, comp_df, f"{uploaded_file.name} ({r_month})", diag

    df = pd.read_excel(uploaded_file) if name.endswith((".xlsx", ".xls")) else pd.read_csv(uploaded_file)
    gt_mask = df.apply(lambda r: r.astype(str).str.contains("grand total", case=False, na=False).any(), axis=1)
    gt_row = df[gt_mask].iloc[-1] if gt_mask.any() else None
    gt = {"1. Component": "Grand Total"}

    comp_df = df[~gt_mask].copy() if gt_mask.any() else df.copy()
    first_col = comp_df.columns[0]
    if first_col != "1. Component":
        comp_df = comp_df.rename(columns={first_col: "1. Component"})

    if "Group" not in comp_df.columns:
        grp_col = next(
            (c for c in comp_df.columns if str(c).strip().lower() in ("group", "fund", "source", "component_group")),
            None,
        )
        comp_df["Group"] = (
            comp_df[grp_col].astype(str).str.strip().str.upper().replace({"PKSF": "PKSF", "BANK": "Bank"})
            if grp_col
            else "PKSF"
        )

    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        matched = match_excel_col(comp_df.columns, i, col)
        if matched is not None and matched != col:
            comp_df[col] = comp_df[matched].apply(parse_num_token)
        elif col not in comp_df.columns:
            comp_df[col] = 0.0
        else:
            comp_df[col] = comp_df[col].apply(parse_num_token)

        if gt_row is not None and matched is not None and matched in gt_row.index:
            gt[col] = parse_num_token(gt_row[matched])
        else:
            gt[col] = float(comp_df[col].sum()) if not comp_df.empty else 0.0

    comp_df = normalize_numeric_df(comp_df)
    return gt, comp_df, uploaded_file.name, {"engine": "Excel/CSV", "grid_rows_detected": len(comp_df)}


def _ensure_comp_cols(comp_df: pd.DataFrame) -> pd.DataFrame:
    if comp_df is None or comp_df.empty:
        return pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
    out = comp_df.copy()
    if "Group" not in out.columns:
        out["Group"] = "PKSF"
    if "1. Component" not in out.columns:
        out["1. Component"] = ""
    for col in NUM_COLS_2_TO_14:
        out[col] = out[col].apply(parse_num_token).astype(float) if col in out.columns else 0.0
    return out


def append_grand_total_row(df: pd.DataFrame, label: str = "📌 Grand Total") -> pd.DataFrame:
    if df is None or df.empty:
        return df
    out = normalize_numeric_df(df.copy())
    tot = {col: "" for col in out.columns}
    if "Group" in out.columns:
        tot["Group"] = "ALL"
    if "1. Component" in out.columns:
        tot["1. Component"] = label
    for col in out.columns:
        if pd.api.types.is_numeric_dtype(out[col]):
            tot[col] = float(out[col].fillna(0.0).sum())
    if "Overdue % (12/11)" in out.columns and {"Total Outstanding (11)", "Total Overdue (12)"}.issubset(out.columns):
        tot["Overdue % (12/11)"] = round(
            (tot["Total Overdue (12)"] / tot["Total Outstanding (11)"] * 100.0)
            if tot["Total Outstanding (11)"] > 0
            else 0.0,
            2,
        )
    if "Savings Coverage % (14/12)" in out.columns and {
        "Total Overdue (12)",
        "Saving Balance Of Overdue Loanee (14)",
    }.issubset(out.columns):
        tot["Savings Coverage % (14/12)"] = round(
            (tot["Saving Balance Of Overdue Loanee (14)"] / tot["Total Overdue (12)"] * 100.0)
            if tot["Total Overdue (12)"] > 0
            else 0.0,
            2,
        )
    return normalize_numeric_df(pd.concat([out, pd.DataFrame([tot])], ignore_index=True))


def style_total_row(df: pd.DataFrame):
    styler = df.style.format(precision=2)
    if df.empty or "1. Component" not in df.columns:
        return styler

    def _highlight(row):
        if str(row.get("1. Component", "")).startswith("📌"):
            return [
                "background-color: #EFF6FF; color: #1E3A8A; font-weight: 700; border-top: 2px solid #1E3A8A;"
            ] * len(row)
        return [""] * len(row)

    return styler.apply(_highlight, axis=1)


def build_four_buckets_df(comp_df):
    c = _ensure_comp_cols(comp_df)
    if c.empty:
        return pd.DataFrame()
    return normalize_numeric_df(
        pd.DataFrame(
            {
                "Group": c["Group"],
                "1. Component": c["1. Component"],
                "Standard Loan (2)": c["2. Standard Loan"],
                "Watchful Overdue (3)": c["3. Watchful Overdue"],
                "Watchful Out. (4)": c["4. (1-30 Days) Loan Outstanding"],
                "Substandard Out. (5)": c["5. Substandard (31-180 Days) Loan Outstanding"],
                "Substandard Overdue (6)": c["6. Overdue"],
                "Doubtful Overdue (7)": c["7. Doubtful Overdue (181-365)"],
                "Doubtful Out. (8)": c["8. Loan Outstanding"],
                "Bad Loan 365+ (9)": c["9. Bad Loan (365+)"],
                "Bad Loan Out./Ref. (10)": c["10. Overdue/Loan Outstanding"],
            }
        )
    )


def build_three_totals_df(comp_df):
    c = _ensure_comp_cols(comp_df)
    if c.empty:
        return pd.DataFrame()
    out = pd.DataFrame(
        {
            "Group": c["Group"],
            "1. Component": c["1. Component"],
            "Total Outstanding (11)": c["11. Total Outstanding"],
            "Total Overdue (12)": c["12. Total Overdue"],
            "Overdue Loan Outstanding (13)": c["13. Overdue Loan Outstanding"],
        }
    )
    out["Overdue % (12/11)"] = np.where(
        out["Total Outstanding (11)"] > 0,
        (out["Total Overdue (12)"] / out["Total Outstanding (11)"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    return normalize_numeric_df(out)


def build_savings_df(comp_df):
    c = _ensure_comp_cols(comp_df)
    if c.empty:
        return pd.DataFrame()
    out = pd.DataFrame(
        {
            "Group": c["Group"],
            "1. Component": c["1. Component"],
            "Total Overdue (12)": c["12. Total Overdue"],
            "Bad Loan 365+ (9)": c["9. Bad Loan (365+)"],
            "Saving Balance Of Overdue Loanee (14)": c["14. Saving Balance Of Overdue Loanee"],
        }
    )
    out["Savings Coverage % (14/12)"] = np.where(
        out["Total Overdue (12)"] > 0,
        (out["Saving Balance Of Overdue Loanee (14)"] / out["Total Overdue (12)"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    return normalize_numeric_df(out)


def build_pksf_vs_bank_tables(comp_df):
    c = _ensure_comp_cols(comp_df)
    if c.empty:
        return pd.DataFrame(), pd.DataFrame()
    cols = [
        "11. Total Outstanding",
        "12. Total Overdue",
        "13. Overdue Loan Outstanding",
        "9. Bad Loan (365+)",
        "14. Saving Balance Of Overdue Loanee",
    ]
    grp_sum = c.groupby("Group", as_index=False)[cols].sum()
    grp_sum["Overdue % (12/11)"] = np.where(
        grp_sum["11. Total Outstanding"] > 0,
        (grp_sum["12. Total Overdue"] / grp_sum["11. Total Outstanding"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)
    grp_sum["Bad Loan % (9/11)"] = np.where(
        grp_sum["11. Total Outstanding"] > 0,
        (grp_sum["9. Bad Loan (365+)"] / grp_sum["11. Total Outstanding"].replace(0, np.nan)) * 100.0,
        0.0,
    ).round(2)

    pksf_df = c[c["Group"].astype(str).str.upper() == "PKSF"].groupby("1. Component", as_index=False)[cols].sum()
    bank_df = c[c["Group"].astype(str).str.upper() == "BANK"].groupby("1. Component", as_index=False)[cols].sum()
    prod_cmp = pd.merge(pksf_df, bank_df, on="1. Component", how="outer", suffixes=("_PKSF", "_Bank")).fillna(0.0)
    prod_cmp["Overdue Diff (Bank - PKSF)"] = prod_cmp["12. Total Overdue_Bank"] - prod_cmp["12. Total Overdue_PKSF"]
    prod_cmp["Bad Loan Diff (Bank - PKSF)"] = prod_cmp["9. Bad Loan (365+)_Bank"] - prod_cmp["9. Bad Loan (365+)_PKSF"]
    prod_cmp["Outstanding Diff (Bank - PKSF)"] = (
        prod_cmp["11. Total Outstanding_Bank"] - prod_cmp["11. Total Outstanding_PKSF"]
    )
    prod_view = prod_cmp[
        [
            "1. Component",
            "12. Total Overdue_PKSF",
            "12. Total Overdue_Bank",
            "Overdue Diff (Bank - PKSF)",
            "9. Bad Loan (365+)_PKSF",
            "9. Bad Loan (365+)_Bank",
            "Bad Loan Diff (Bank - PKSF)",
            "11. Total Outstanding_PKSF",
            "11. Total Outstanding_Bank",
            "Outstanding Diff (Bank - PKSF)",
            "14. Saving Balance Of Overdue Loanee_PKSF",
            "14. Saving Balance Of Overdue Loanee_Bank",
        ]
    ].sort_values(by=["12. Total Overdue_PKSF", "12. Total Overdue_Bank"], ascending=False).reset_index(drop=True)
    return normalize_numeric_df(grp_sum), normalize_numeric_df(prod_view)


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

st.sidebar.markdown("---")
st.sidebar.header("🤖 রিডার ইঞ্জিন (OpenCV + AI)")
reader_mode = st.sidebar.radio(
    "PDF রিডিং মোড:",
    ["Auto (Grid + AI)", "AI Vision (Gemini)"],
    index=0,
    key="reader_mode",
)
gemini_model = st.sidebar.selectbox(
    "Gemini মডেল:",
    ["gemini-2.5-flash", "gemini-2.5-pro"],
    index=0,
    key="gemini_model",
)

st.sidebar.markdown("---")
st.sidebar.header("🎛️ ফিল্টার ও সার্চ")
group_filter = st.sidebar.radio(
    "গ্রুপ ফিল্টার (PKSF / Bank):",
    ["সবগুলো (All)", "PKSF", "Bank"],
    horizontal=True,
    key="group_filter",
)
prod_search = st.sidebar.text_input(
    "প্রোডাক্ট খুঁজুন:",
    placeholder="যেমন: JAGORON, AGROSOR, AG-SL",
    key="prod_search",
)

raw_store = {}
for tag, title, up in [("M1", "মাস ১", f1), ("M2", "মাস ২", f2)]:
    if up is not None:
        gt, comp_raw, lbl, diag = load_month_data(up, reader_mode, gemini_model)
        raw_store[tag] = {"title": title, "gt": gt, "comp_raw": comp_raw, "lbl": lbl, "diag": diag}

all_products = set()
for b in raw_store.values():
    df_g = filter_by_group(b.get("comp_raw"), group_filter)
    if isinstance(df_g, pd.DataFrame) and not df_g.empty and "1. Component" in df_g.columns:
        all_products.update(df_g["1. Component"].dropna().astype(str).unique().tolist())
available_products = sorted(all_products)

effective_query = prod_search.strip()
if available_products:
    picked_product = st.sidebar.selectbox(
        "অথবা তালিকা থেকে প্রোডাক্ট বেছে নিন:",
        ["(সব প্রোডাক্ট)"] + available_products,
        index=0,
        key="picked_product",
    )
    if not effective_query and picked_product != "(সব প্রোডাক্ট)":
        effective_query = picked_product

excel_sheets = {}
data_store = {}

for tag in ("M1", "M2"):
    if tag not in raw_store:
        continue
    title = raw_store[tag]["title"]
    gt = raw_store[tag]["gt"]
    comp_raw = raw_store[tag]["comp_raw"]
    lbl = raw_store[tag]["lbl"]
    diag = raw_store[tag]["diag"]

    comp_group = filter_by_group(comp_raw, group_filter)
    comp_filtered = filter_by_product_query(comp_group, effective_query)
    grp_sum, prod_cmp = build_pksf_vs_bank_tables(filter_by_product_query(comp_raw, effective_query))

    buckets_view = append_grand_total_row(build_four_buckets_df(comp_filtered), "📌 Grand Total (৪টি বকেয়া খাত)")
    totals_view = append_grand_total_row(build_three_totals_df(comp_filtered), "📌 Grand Total (৩টি মূল স্থিতি)")
    savings_view = append_grand_total_row(build_savings_df(comp_filtered), "📌 Grand Total (Savings 14)")

    data_store[tag] = {
        "gt": gt,
        "comp_raw": comp_raw,
        "comp": comp_filtered,
        "lbl": lbl,
        "buckets": buckets_view,
        "totals": totals_view,
        "savings": savings_view,
        "grp_sum": grp_sum,
        "prod_cmp": prod_cmp,
    }

    if tag == "M2":
        st.markdown("---")
    grp_badge = "" if group_filter == "সবগুলো (All)" else f" | গ্রুপ: {group_filter}"
    st.subheader(f"📌 {title} — {lbl}{grp_badge}  `[{diag.get('engine', '')}]`")
    if diag.get("ai_error"):
        st.warning(f"AI Vision ফলব্যাক নোট: {diag['ai_error']}")

    if group_filter == "সবগুলো (All)":
        k_out = parse_num_token(gt.get("11. Total Outstanding", 0))
        k_ovd = parse_num_token(gt.get("12. Total Overdue", 0))
        k_olo = parse_num_token(gt.get("13. Overdue Loan Outstanding", 0))
        k_sav = parse_num_token(gt.get("14. Saving Balance Of Overdue Loanee", 0))
    else:
        k_out = float(comp_filtered["11. Total Outstanding"].sum()) if not comp_filtered.empty else 0.0
        k_ovd = float(comp_filtered["12. Total Overdue"].sum()) if not comp_filtered.empty else 0.0
        k_olo = float(comp_filtered["13. Overdue Loan Outstanding"].sum()) if not comp_filtered.empty else 0.0
        k_sav = float(comp_filtered["14. Saving Balance Of Overdue Loanee"].sum()) if not comp_filtered.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Outstanding (11)", f"৳ {k_out:,.0f}")
    k2.metric("Total Overdue (12)", f"৳ {k_ovd:,.0f}")
    k3.metric("Overdue Loan Out. (13)", f"৳ {k_olo:,.0f}")
    k4.metric("Saving Balance Overdue (14)", f"৳ {k_sav:,.0f}")

    st.markdown(
        '<div class="sec-card">১. ৪টি বকেয়া খাত (Watchful, Substandard, Doubtful, Bad Loan 365+ — নিচে Grand Total সহ)</div>',
        unsafe_allow_html=True,
    )
    if buckets_view is not None and not buckets_view.empty:
        st.dataframe(style_total_row(buckets_view), use_container_width=True, hide_index=True)
    else:
        st.info("এই ফিল্টারে কোনো বকেয়া খাতের ডেটা পাওয়া যায়নি।")

    c_left, c_right = st.columns([1.35, 1])
    with c_left:
        st.markdown(
            '<div class="sec-card">২. Total Outstanding, Total Overdue ও Overdue Loan Outstanding (নিচে Grand Total সহ)</div>',
            unsafe_allow_html=True,
        )
        if totals_view is not None and not totals_view.empty:
            st.dataframe(style_total_row(totals_view), use_container_width=True, hide_index=True)
    with c_right:
        st.markdown(
            '<div class="sec-card">৩. Saving Balance Of Overdue Loanee (নিচে Grand Total সহ)</div>',
            unsafe_allow_html=True,
        )
        if savings_view is not None and not savings_view.empty:
            st.dataframe(style_total_row(savings_view), use_container_width=True, hide_index=True)

    with st.expander(f"🔬 {title} — OpenCV গ্রিড প্রিভিউ ও Grand Total"):
        if diag.get("preview_png"):
            st.image(diag["preview_png"], caption="OpenCV শনাক্তকৃত কলাম/রো গ্রিড", use_container_width=True)
        st.dataframe(pd.DataFrame([gt]).style.format(precision=2), use_container_width=True, hide_index=True)

    excel_sheets[f"{tag}_Grand_Total"] = pd.DataFrame([gt])
    excel_sheets[f"{tag}_4_Buckets"] = buckets_view
    excel_sheets[f"{tag}_3_Totals"] = totals_view
    excel_sheets[f"{tag}_Savings_14"] = savings_view

if "M1" in data_store and "M2" in data_store:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month তুলনা: {data_store['M1']['lbl']} বনাম {data_store['M2']['lbl']}")
    m1_t, m2_t = data_store["M1"]["totals"], data_store["M2"]["totals"]
    if m1_t is not None and m2_t is not None and not m1_t.empty and not m2_t.empty:
        m1_c = m1_t[~m1_t["1. Component"].astype(str).str.startswith("📌")].groupby("1. Component", as_index=False)[
            ["Total Outstanding (11)", "Total Overdue (12)", "Overdue Loan Outstanding (13)"]
        ].sum()
        m2_c = m2_t[~m2_t["1. Component"].astype(str).str.startswith("📌")].groupby("1. Component", as_index=False)[
            ["Total Outstanding (11)", "Total Overdue (12)", "Overdue Loan Outstanding (13)"]
        ].sum()
        merged_t = pd.merge(m1_c, m2_c, on="1. Component", suffixes=("_M1", "_M2"), how="outer").fillna(0.0)
        mom_3 = append_grand_total_row(
            pd.DataFrame(
                {
                    "1. Component": merged_t["1. Component"],
                    "Total Out. Diff (11)": merged_t["Total Outstanding (11)_M2"] - merged_t["Total Outstanding (11)_M1"],
                    "Total Overdue Diff (12)": merged_t["Total Overdue (12)_M2"] - merged_t["Total Overdue (12)_M1"],
                    "Overdue Loan Out. Diff (13)": merged_t["Overdue Loan Outstanding (13)_M2"]
                    - merged_t["Overdue Loan Outstanding (13)_M1"],
                }
            ),
            "📌 Grand Total (MoM 3-Totals)",
        )
        st.dataframe(
            mom_3.style.format(precision=2)
            .map(style_pos_diff, subset=["Total Out. Diff (11)"])
            .map(style_risk_diff, subset=["Total Overdue Diff (12)", "Overdue Loan Out. Diff (13)"]),
            use_container_width=True,
            hide_index=True,
        )
        excel_sheets["MoM_3_Totals"] = mom_3

if data_store:
    active_bundle = data_store["M2"] if "M2" in data_store else data_store["M1"]
    st.markdown("---")
    st.subheader(f"🏦 PKSF বনাম Bank প্রোডাক্টভিত্তিক বকেয়ার তুলনা ({active_bundle['lbl']})")
    if active_bundle["grp_sum"] is not None and not active_bundle["grp_sum"].empty:
        grp_view = append_grand_total_row(active_bundle["grp_sum"], "📌 Grand Total (PKSF + Bank)")
        st.dataframe(style_total_row(grp_view), use_container_width=True, hide_index=True)
        excel_sheets["PKSF_vs_Bank_Summary"] = grp_view
    if active_bundle["prod_cmp"] is not None and not active_bundle["prod_cmp"].empty:
        prod_view = append_grand_total_row(active_bundle["prod_cmp"], "📌 Grand Total (All Products)")
        st.dataframe(
            style_total_row(prod_view)
            .map(style_risk_diff, subset=["Overdue Diff (Bank - PKSF)", "Bad Loan Diff (Bank - PKSF)"])
            .map(style_pos_diff, subset=["Outstanding Diff (Bank - PKSF)"]),
            use_container_width=True,
            hide_index=True,
        )
        excel_sheets["PKSF_vs_Bank_Product"] = prod_view

if excel_sheets:
    st.markdown("---")
    st.download_button(
        label="📥 Hybrid POMIS-3 Excel ডাউনলোড (.xlsx)",
        data=build_excel(excel_sheets),
        file_name="POMIS3_Hybrid_OpenCV_AI.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং/অথবা মাস ২-এর POMIS-3 ফাইল আপলোড করুন।")
