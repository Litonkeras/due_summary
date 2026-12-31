import io
import json
import os
import re
from html.parser import HTMLParser
import numpy as np
import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from bs4 import BeautifulSoup
except Exception:
    BeautifulSoup = None

try:
    from google import genai
    from google.genai import types
except Exception:
    genai = None
    types = None

st.set_page_config(
    page_title="SDI Khulsi - POMIS-3 Universal Overdue Dashboard",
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
    .ai-box {
        background: #F0F9FF;
        border: 1px solid #BAE6FD;
        border-left: 5px solid #0284C7;
        padding: 10px 14px;
        border-radius: 8px;
        margin: 6px 0 12px 0;
        color: #0C4A6E;
        font-size: 14px;
        line-height: 1.55;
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
    '<div class="main-title">📊 SDI Khulsi - POMIS-3 Universal Overdue Dashboard</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="sub-title">PDF, Excel (XLSX/XLS/ODS + HTML-as-Excel), CSV/TSV, JSON ও Image সাপোর্ট — স্মার্ট হেডার ডিটেকশন ও প্রতিটি বিষয়ের AI Summary।</div>',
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

BANNER_SKIP_TOKENS = (
    "pomis-3 report",
    "without service charge",
    "with service charge",
    "reporting month",
    "branch name",
    "statement on",
    "print date",
    "society for development",
)

ALL_UPLOAD_TYPES = [
    "pdf",
    "xlsx",
    "xls",
    "ods",
    "csv",
    "tsv",
    "json",
    "png",
    "jpg",
    "jpeg",
    "webp",
]


class _SimpleTableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables = []
        self._cur_table = None
        self._cur_row = None
        self._cur_cell = None
        self._in_cell = False

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "table":
            self._cur_table = []
        elif t == "tr" and self._cur_table is not None:
            self._cur_row = []
        elif t in ("td", "th") and self._cur_row is not None:
            self._cur_cell = []
            self._in_cell = True

    def handle_data(self, data):
        if self._in_cell and self._cur_cell is not None:
            self._cur_cell.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._in_cell:
            txt = re.sub(r"\s+", " ", "".join(self._cur_cell or [])).strip()
            self._cur_row.append(txt)
            self._cur_cell = None
            self._in_cell = False
        elif t == "tr" and self._cur_row is not None and self._cur_table is not None:
            if any(c != "" for c in self._cur_row):
                self._cur_table.append(self._cur_row)
            self._cur_row = None
        elif t == "table" and self._cur_table is not None:
            if len(self._cur_table) >= 2:
                self.tables.append(self._cur_table)
            self._cur_table = None


def _rows_to_df(rows):
    if not rows or len(rows) < 2:
        return None
    max_len = max(len(r) for r in rows)
    padded = [r + [""] * (max_len - len(r)) for r in rows]
    seen = {}
    uniq_headers = []
    for i, h in enumerate(padded[0]):
        base = h if h else f"Col_{i+1}"
        cnt = seen.get(base, 0) + 1
        seen[base] = cnt
        uniq_headers.append(base if cnt == 1 else f"{base}_{cnt}")
    return pd.DataFrame(padded[1:], columns=uniq_headers)


def _extract_html_tables(html_text: str):
    try:
        dfs = pd.read_html(io.StringIO(html_text))
        valid = {
            f"Table_{i+1}": df
            for i, df in enumerate(dfs)
            if df is not None and not df.empty and df.shape[1] >= 2
        }
        if valid:
            return valid
    except Exception:
        pass

    if BeautifulSoup is not None:
        try:
            soup = BeautifulSoup(html_text, "html.parser")
            out = {}
            for idx, tbl in enumerate(soup.find_all("table"), start=1):
                rows = []
                for tr in tbl.find_all("tr"):
                    cells = [
                        re.sub(r"\s+", " ", c.get_text(" ", strip=True)).strip()
                        for c in tr.find_all(["th", "td"])
                    ]
                    if any(cells):
                        rows.append(cells)
                df = _rows_to_df(rows)
                if df is not None and not df.empty and df.shape[1] >= 2:
                    out[f"Table_{idx}"] = df
            if out:
                return out
        except Exception:
            pass

    try:
        parser = _SimpleTableParser()
        parser.feed(html_text)
        out = {}
        for idx, rows in enumerate(parser.tables, start=1):
            df = _rows_to_df(rows)
            if df is not None and not df.empty and df.shape[1] >= 2:
                out[f"Table_{idx}"] = df
        if out:
            return out
    except Exception:
        pass

    return None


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
    cleaned = str(tok).replace(",", "").replace("৳", "").strip()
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
    if low in {"total", "sub total", "subtotal", "grand total", "pksf", "bank", "component", "1. component"}:
        return True
    if any(tok in low for tok in BANNER_SKIP_TOKENS):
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

    raw_terms = [t.strip().lower() for t in q.split(",") if t.strip()]
    alnum_terms = [re.sub(r"[^a-z0-9]+", "", t) for t in raw_terms]
    comp_raw = df["1. Component"].astype(str).str.lower()
    comp_alnum = comp_raw.str.replace(r"[^a-z0-9]+", "", regex=True)

    mask = pd.Series(False, index=df.index)
    for rt, at in zip(raw_terms, alnum_terms):
        if rt:
            mask = mask | comp_raw.str.contains(re.escape(rt), na=False)
        if at:
            mask = mask | comp_alnum.str.contains(re.escape(at), na=False)
    return df[mask].reset_index(drop=True)


def _valid_anchors(centers):
    if not centers or not (5 <= len(centers) <= 16):
        return False
    s = sorted(centers)
    return all(s[i + 1] - s[i] >= 6.0 for i in range(len(s) - 1))


def assign_by_anchors(rec: dict, num_words: list, col_names: list, anchors: list):
    anchors_sorted = sorted(anchors)
    assigned = set()
    if len(anchors_sorted) == len(col_names):
        bounds = [(anchors_sorted[i] + anchors_sorted[i + 1]) / 2.0 for i in range(len(anchors_sorted) - 1)]
        for w in num_words:
            cx = (w["x0"] + w["x1"]) / 2.0
            idx = 0
            for b in bounds:
                if cx >= b:
                    idx += 1
                else:
                    break
            idx = max(0, min(idx, len(col_names) - 1))
            col = col_names[idx]
            val = parse_num_token(w["text"])
            if col not in assigned or val != 0.0:
                rec[col] = val
                assigned.add(col)
    else:
        for w in num_words:
            cx = (w["x0"] + w["x1"]) / 2.0
            nearest_idx = int(np.argmin([abs(cx - a) for a in anchors_sorted]))
            col = col_names[min(nearest_idx, len(col_names) - 1)]
            val = parse_num_token(w["text"])
            if col not in assigned or val != 0.0:
                rec[col] = val
                assigned.add(col)


def extract_pomis3_pdf(pdf_bytes: bytes):
    report_month = "Unknown Month"
    comp_rows = []
    grand_total_row = None
    anchors = None
    current_group = "PKSF"

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        pages_data = []
        best_centers = None

        for page in pdf.pages:
            page_text = page.extract_text() or ""
            mm = re.search(r"Reporting Month\s*:\s*([A-Za-z0-9,\s]+)", page_text)
            if mm:
                report_month = mm.group(1).split("\n")[0].strip()

            if (
                "02. statement on staff" in page_text.lower()
                or "03. statement on working area" in page_text.lower()
            ) and pages_data:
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
                    if _valid_anchors(centers) and (best_centers is None or len(centers) > len(best_centers)):
                        best_centers = centers

            pages_data.append(lines)

        anchors = best_centers

        for lines in pages_data:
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
                if len(num_words) < 4:
                    continue

                first_num_x0 = num_words[0]["x0"]
                comp_name = re.sub(
                    r"\s+", " ", " ".join(w["text"] for w in line_sorted if w["x1"] <= first_num_x0 + 6.0)
                ).strip()
                if not comp_name or comp_name.lower() in {"pksf", "bank"} or re.fullmatch(r"[\d\s]+", comp_name):
                    continue

                rec = {"Group": current_group, "1. Component": comp_name}
                for col in NUM_COLS_2_TO_14:
                    rec[col] = 0.0

                if anchors and len(num_words) <= 16:
                    assign_by_anchors(rec, num_words, NUM_COLS_2_TO_14, anchors)
                else:
                    for i, col in enumerate(NUM_COLS_2_TO_14[: len(num_words)]):
                        rec[col] = parse_num_token(num_words[i]["text"])

                if comp_name.lower() == "grand total":
                    grand_total_row = rec
                elif not is_summary_name(comp_name):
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

    diag = {"engine": "pdfplumber Anchor", "rows_detected": len(comp_df), "mapped_ok": True}
    return grand_total_row, comp_df, report_month, diag


def extract_with_gemini_media(file_bytes: bytes, mime_type: str, api_key: str, model_name: str):
    if not api_key or genai is None or types is None:
        return None, None, "Unknown Month"
    client = genai.Client(api_key=api_key)
    prompt = """
Extract EVERY product/component row under PKSF and Bank sections from this POMIS-3 report, plus Grand Total.
Return STRICT JSON only:
{
  "reporting_month": "string",
  "grand_total": {"2":0,"3":0,"4":0,"5":0,"6":0,"7":0,"8":0,"9":0,"10":0,"11":0,"12":0,"13":0,"14":0},
  "rows": [
    {"group":"PKSF","component":"name","2":0,"3":0,"4":0,"5":0,"6":0,"7":0,"8":0,"9":0,"10":0,"11":0,"12":0,"13":0,"14":0}
  ]
}
Keep 0.0 for empty/dash cells. Do not shift columns.
"""
    resp = client.models.generate_content(
        model=model_name,
        contents=[types.Part.from_bytes(data=file_bytes, mime_type=mime_type), prompt],
    )
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", (resp.text or "").strip(), flags=re.MULTILINE).strip()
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
        grp = "Bank" if str(item.get("group") or "PKSF").strip().upper() == "BANK" else "PKSF"
        rec = {"Group": grp, "1. Component": comp}
        for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
            rec[col] = parse_num_token(item.get(str(i), item.get(i, 0.0)))
        rows.append(rec)
    comp_df = (
        normalize_numeric_df(pd.DataFrame(rows))
        if rows
        else pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
    )
    return gt, comp_df, r_month


def _score_header_row(values):
    score = 0
    joined = " ".join(str(v).lower() for v in values if v is not None)
    keywords = [
        "component", "standard", "watchful", "substandard", "doubtful",
        "bad loan", "overdue", "outstanding", "saving", "total", "1-30", "365",
    ]
    for kw in keywords:
        if kw in joined:
            score += 2
    for v in values:
        s = str(v).strip()
        if re.match(r"^(?:[1-9]|1[0-4])[.)\s]", s):
            score += 2
    return score


def _promote_header_if_needed(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    cur_score = _score_header_row(list(df.columns))
    best_row_idx = None
    best_score = cur_score

    scan_limit = min(len(df), 20)
    for idx in range(scan_limit):
        row_vals = list(df.iloc[idx].values)
        sc = _score_header_row(row_vals)
        if sc > best_score and sc >= 4:
            best_score = sc
            best_row_idx = idx

    if best_row_idx is None:
        return df

    # ২-সারি হেডার থাকলে (যেমন Watchful + Overdue/Outstanding) একত্র করা
    top_vals = [re.sub(r"\s+", " ", str(v)).strip() for v in df.iloc[best_row_idx].values]
    next_vals = (
        [re.sub(r"\s+", " ", str(v)).strip() for v in df.iloc[best_row_idx + 1].values]
        if best_row_idx + 1 < len(df)
        else []
    )
    next_is_subhdr = bool(next_vals) and all(
        not NUM_TOKEN_RE.match(v.replace(",", "")) for v in next_vals if v and v.lower() != "nan"
    ) and _score_header_row(next_vals) >= 2

    new_cols = []
    for i, tv in enumerate(top_vals):
        sv = next_vals[i] if (next_is_subhdr and i < len(next_vals)) else ""
        if tv and sv and tv.lower() != sv.lower() and sv.lower() != "nan":
            combined = f"{tv} {sv}".strip()
        else:
            combined = tv or sv or f"Col_{i+1}"
        new_cols.append(combined)

    seen = {}
    uniq_cols = []
    for c in new_cols:
        cnt = seen.get(c, 0) + 1
        seen[c] = cnt
        uniq_cols.append(c if cnt == 1 else f"{c}_{cnt}")

    start_body = best_row_idx + (2 if next_is_subhdr else 1)
    body = df.iloc[start_body:].copy()
    body.columns = uniq_cols
    return body.reset_index(drop=True)


def match_excel_col(columns, col_num: int, col_name: str):
    if col_name in columns:
        return col_name
    for c in columns:
        s = str(c).strip().lower()
        if re.match(rf"^{col_num}(?:[.):\s-]|$)", s):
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
        11: ("outstanding",),
        12: ("overdue",),
        14: ("saving",),
    }
    for k in fallback.get(col_num, ()):
        for c in columns:
            if k in str(c).strip().lower():
                return c
    return None


def _smart_tabular_to_pomis3(df: pd.DataFrame):
    empty_df = pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
    if df is None or df.empty:
        return {"1. Component": "Grand Total"}, empty_df, False

    work = _promote_header_if_needed(df.dropna(how="all").copy())
    if work.empty:
        return {"1. Component": "Grand Total"}, empty_df, False

    grp_col = next(
        (c for c in work.columns if str(c).strip().lower() in ("group", "fund", "source", "component_group")),
        None,
    )
    name_col = next(
        (
            c
            for c in work.columns
            if any(k in str(c).strip().lower() for k in ("1. component", "component", "product", "particulars", "name"))
        ),
        work.columns[0],
    )

    current_group = "PKSF"
    parsed_rows = []
    gt_row = None

    col_map = {}
    matched_count = 0
    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        m = match_excel_col(work.columns, i, col)
        if m is not None and m != name_col and m != grp_col:
            col_map[i] = m
            matched_count += 1

    if matched_count < 3:
        numeric_candidates = []
        for c in work.columns:
            if c in (name_col, grp_col):
                continue
            vals = work[c].apply(parse_num_token)
            if (vals != 0.0).sum() >= max(1, min(3, len(work) // 3)):
                numeric_candidates.append(c)
        for idx_offset, c in enumerate(numeric_candidates[: len(NUM_COLS_2_TO_14)], start=2):
            col_map.setdefault(idx_offset, c)

    for _, r in work.iterrows():
        comp_raw = str(r.get(name_col, "") or "").strip()
        low = re.sub(r"\s+", " ", comp_raw.lower())
        if not comp_raw or low in ("nan", "none"):
            continue
        if any(tok in low for tok in BANNER_SKIP_TOKENS):
            continue
        if low == "pksf" or low.startswith("pksf "):
            current_group = "PKSF"
            continue
        if low == "bank" or low.startswith("bank "):
            current_group = "Bank"
            continue
        if "grand total" in low:
            gt_row = r
            continue
        if is_summary_name(comp_raw):
            continue

        row_grp = current_group
        if grp_col is not None:
            g_val = str(r.get(grp_col, "") or "").strip().upper()
            if "BANK" in g_val:
                row_grp = "Bank"
            elif "PKSF" in g_val:
                row_grp = "PKSF"

        rec = {"Group": row_grp, "1. Component": comp_raw}
        for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
            src_c = col_map.get(i)
            rec[col] = parse_num_token(r[src_c]) if (src_c is not None and src_c in r.index) else 0.0
        parsed_rows.append(rec)

    gt = {"1. Component": "Grand Total"}
    comp_df = normalize_numeric_df(pd.DataFrame(parsed_rows)) if parsed_rows else empty_df.copy()

    for i, col in enumerate(NUM_COLS_2_TO_14, start=2):
        src_c = col_map.get(i)
        if gt_row is not None and src_c is not None and src_c in gt_row.index:
            gt[col] = parse_num_token(gt_row[src_c])
        else:
            gt[col] = float(comp_df[col].sum()) if (not comp_df.empty and col in comp_df.columns) else 0.0

    mapped_ok = (not comp_df.empty) and (matched_count >= 2 or len(col_map) >= 2)
    return gt, comp_df, mapped_ok


def _decode_text_fallback(raw_bytes: bytes):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1", "utf-16"):
        try:
            return raw_bytes.decode(enc)
        except Exception:
            continue
    return None


def _read_csv_smart(raw_bytes: bytes, default_sep=None):
    decoded = _decode_text_fallback(raw_bytes) or ""
    seps = [default_sep, ",", "\t", ";", "|"] if default_sep is None else [default_sep, ",", "\t", ";"]
    for sep in seps:
        try:
            df = pd.read_csv(io.StringIO(decoded), sep=sep, engine="python")
            if df is not None and not df.empty and df.shape[1] >= 2:
                return df
        except Exception:
            continue
    return pd.DataFrame()


def load_universal_file(uploaded_file, tag: str, reader_mode: str, gemini_model: str):
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()
    api_key = get_gemini_api_key()
    diag = {
        "engine": name.split(".")[-1].upper(),
        "rows_detected": 0,
        "preview_df": None,
        "image_bytes": None,
        "mapped_ok": True,
    }

    if name.endswith(".pdf"):
        gt, comp_df, r_month, p_diag = extract_pomis3_pdf(raw_bytes)
        diag.update(p_diag)
        if reader_mode == "AI Vision (Gemini)" and api_key:
            try:
                ai_gt, ai_df, ai_month = extract_with_gemini_media(raw_bytes, "application/pdf", api_key, gemini_model)
                if ai_df is not None and not ai_df.empty:
                    gt, comp_df, r_month = ai_gt, ai_df, ai_month
                    diag["engine"] = f"Gemini Vision ({gemini_model})"
                    diag["rows_detected"] = len(comp_df)
            except Exception as e:
                diag["ai_error"] = str(e)
        return gt, comp_df, f"{uploaded_file.name} ({r_month})", diag

    if name.endswith((".xlsx", ".xls", ".ods")):
        is_zip = raw_bytes[:4] == b"PK\x03\x04"
        is_ole = raw_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

        if name.endswith(".ods"):
            engine_candidates = ["odf"]
        elif is_zip:
            engine_candidates = ["openpyxl", "calamine"]
        elif is_ole:
            engine_candidates = ["xlrd", "calamine"]
        else:
            engine_candidates = []

        sheets = None
        last_err = None
        for eng in engine_candidates:
            try:
                sheets = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None, engine=eng)
                break
            except Exception as e:
                last_err = e

        is_html_like = False
        if sheets is None:
            decoded = _decode_text_fallback(raw_bytes)
            if decoded:
                low_head = decoded[:2048].lstrip().lower()
                is_html_like = any(
                    tok in low_head
                    for tok in ("<table", "<html", "<!doctype", "<div", "<tbody", "<tr", "<thead")
                )
                if is_html_like:
                    sheets = _extract_html_tables(decoded)
                if sheets is None:
                    df_csv = _read_csv_smart(raw_bytes)
                    if not df_csv.empty:
                        sheets = {"Sheet1": df_csv}

        if sheets is None:
            diag["ai_error"] = f"ফাইলটি পড়া যায়নি (header={raw_bytes[:20]!r}, last_err={last_err})"
            empty_df = pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
            return {"1. Component": "Grand Total"}, empty_df, uploaded_file.name, diag

        sheet_names = list(sheets.keys())
        chosen_sheet = st.sidebar.selectbox(
            f"শিট/টেবিল বেছে নিন ({uploaded_file.name}):",
            sheet_names,
            key=f"sheet_{tag}_{uploaded_file.name}",
        )
        df = sheets[chosen_sheet]
        diag["preview_df"] = df
        gt, comp_df, mapped_ok = _smart_tabular_to_pomis3(df)
        prefix = "HTML-as-Excel" if is_html_like else name.split(".")[-1].upper()
        diag["engine"] = f"{prefix} ({chosen_sheet})"
        diag["rows_detected"] = len(comp_df)
        diag["mapped_ok"] = mapped_ok
        return gt, comp_df, f"{uploaded_file.name} [{chosen_sheet}]", diag

    if name.endswith((".csv", ".tsv")):
        default_sep = "\t" if name.endswith(".tsv") else None
        df = _read_csv_smart(raw_bytes, default_sep=default_sep)
        diag["preview_df"] = df
        gt, comp_df, mapped_ok = _smart_tabular_to_pomis3(df)
        diag["engine"] = "TSV" if name.endswith(".tsv") else "CSV"
        diag["rows_detected"] = len(comp_df)
        diag["mapped_ok"] = mapped_ok
        return gt, comp_df, uploaded_file.name, diag

    if name.endswith(".json"):
        payload = json.loads(raw_bytes.decode("utf-8", errors="ignore"))
        if isinstance(payload, dict) and "rows" in payload:
            df = pd.DataFrame(payload["rows"])
        elif isinstance(payload, list):
            df = pd.DataFrame(payload)
        else:
            df = pd.json_normalize(payload)
        diag["preview_df"] = df
        gt, comp_df, mapped_ok = _smart_tabular_to_pomis3(df)
        diag["engine"] = "JSON"
        diag["rows_detected"] = len(comp_df)
        diag["mapped_ok"] = mapped_ok
        return gt, comp_df, uploaded_file.name, diag

    mime_map = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "webp": "image/webp"}
    ext = name.split(".")[-1]
    diag["image_bytes"] = raw_bytes
    diag["engine"] = f"Image ({ext.upper()})"
    gt = {"1. Component": "Grand Total"}
    comp_df = pd.DataFrame(columns=["Group", "1. Component"] + NUM_COLS_2_TO_14)
    r_month = uploaded_file.name
    if api_key:
        try:
            ai_gt, ai_df, ai_month = extract_with_gemini_media(raw_bytes, mime_map.get(ext, "image/png"), api_key, gemini_model)
            if ai_df is not None and not ai_df.empty:
                gt, comp_df, r_month = ai_gt, ai_df, ai_month
                diag["engine"] = f"Gemini Vision Image ({gemini_model})"
                diag["rows_detected"] = len(comp_df)
        except Exception as e:
            diag["ai_error"] = str(e)
    return gt, comp_df, r_month, diag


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
        pd.DataFrame({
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
        })
    )


def build_three_totals_df(comp_df):
    c = _ensure_comp_cols(comp_df)
    if c.empty:
        return pd.DataFrame()
    out = pd.DataFrame({
        "Group": c["Group"],
        "1. Component": c["1. Component"],
        "Total Outstanding (11)": c["11. Total Outstanding"],
        "Total Overdue (12)": c["12. Total Overdue"],
        "Overdue Loan Outstanding (13)": c["13. Overdue Loan Outstanding"],
    })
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
    out = pd.DataFrame({
        "Group": c["Group"],
        "1. Component": c["1. Component"],
        "Total Overdue (12)": c["12. Total Overdue"],
        "Bad Loan 365+ (9)": c["9. Bad Loan (365+)"],
        "Saving Balance Of Overdue Loanee (14)": c["14. Saving Balance Of Overdue Loanee"],
    })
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


def _rule_based_summary(topic: str, df: pd.DataFrame, mapped_ok: bool = True) -> str:
    if df is None or df.empty:
        return "এই বিষয়ের জন্য কোনো ডেটা পাওয়া যায়নি।"
    body = df[~df["1. Component"].astype(str).str.startswith("📌")] if "1. Component" in df.columns else df
    if body.empty:
        body = df

    num_cols = [c for c in body.columns if pd.api.types.is_numeric_dtype(body[c])]
    total_mag = float(body[num_cols].abs().sum().sum()) if num_cols else 0.0
    if not mapped_ok or total_mag == 0.0:
        return "কলাম পুরোপুরি ম্যাপ হয়নি বা সংখ্যাগত মান পাওয়া যায়নি; অনুগ্রহ করে Raw File Preview-এ শিট/কলাম যাচাই করুন।"

    if "৪টি বকেয়া" in topic:
        top_bad = body.sort_values("Bad Loan 365+ (9)", ascending=False).iloc[0] if "Bad Loan 365+ (9)" in body.columns else None
        tot_bad = float(body["Bad Loan 365+ (9)"].sum()) if "Bad Loan 365+ (9)" in body.columns else 0.0
        tot_watch = float(body["Watchful Overdue (3)"].sum()) if "Watchful Overdue (3)" in body.columns else 0.0
        top_txt = f"সবচেয়ে বেশি Bad Loan 365+ রয়েছে **{top_bad['1. Component']}** (৳ {float(top_bad['Bad Loan 365+ (9)']):,.0f})-এ।" if top_bad is not None else ""
        return f"মোট Watchful Overdue ৳ {tot_watch:,.0f} এবং Bad Loan 365+ ৳ {tot_bad:,.0f}। {top_txt}"

    if "মূল স্থিতি" in topic:
        out_v = float(body["Total Outstanding (11)"].sum()) if "Total Outstanding (11)" in body.columns else 0.0
        ovd_v = float(body["Total Overdue (12)"].sum()) if "Total Overdue (12)" in body.columns else 0.0
        pct = (ovd_v / out_v * 100.0) if out_v > 0 else 0.0
        top_ovd = body.sort_values("Total Overdue (12)", ascending=False).iloc[0] if "Total Overdue (12)" in body.columns else None
        top_txt = f"শীর্ষ বকেয়া প্রোডাক্ট **{top_ovd['1. Component']}** (৳ {float(top_ovd['Total Overdue (12)']):,.0f})।" if top_ovd is not None else ""
        return f"মোট বকেয়ার হার **{pct:.2f}%** (Overdue ৳ {ovd_v:,.0f} / Outstanding ৳ {out_v:,.0f})। {top_txt}"

    if "Savings" in topic:
        ovd_v = float(body["Total Overdue (12)"].sum()) if "Total Overdue (12)" in body.columns else 0.0
        sav_v = float(body["Saving Balance Of Overdue Loanee (14)"].sum()) if "Saving Balance Of Overdue Loanee (14)" in body.columns else 0.0
        cov = (sav_v / ovd_v * 100.0) if ovd_v > 0 else 0.0
        return f"বকেয়া ঋণগ্রহীতার সঞ্চয় কভারেজ **{cov:.2f}%** (সঞ্চয় ৳ {sav_v:,.0f} বনাম Overdue ৳ {ovd_v:,.0f})।"

    if "MoM" in topic:
        d_ovd = float(body["Total Overdue Diff (12)"].sum()) if "Total Overdue Diff (12)" in body.columns else 0.0
        d_out = float(body["Total Out. Diff (11)"].sum()) if "Total Out. Diff (11)" in body.columns else 0.0
        trend = "বেড়েছে" if d_ovd > 0 else ("কমেছে" if d_ovd < 0 else "অপরিবর্তিত")
        return f"মাসিক পরিবর্তনে Total Outstanding ৳ {d_out:,.0f} এবং Total Overdue **{trend}** (৳ {d_ovd:,.0f})।"

    if "PKSF বনাম Bank" in topic:
        if "12. Total Overdue" in body.columns and "Group" in body.columns:
            p = float(body[body["Group"].astype(str).str.upper() == "PKSF"]["12. Total Overdue"].sum())
            b = float(body[body["Group"].astype(str).str.upper() == "BANK"]["12. Total Overdue"].sum())
            return f"PKSF-এর Overdue ৳ {p:,.0f} এবং Bank-এর Overdue ৳ {b:,.0f}।"
        if "Overdue Diff (Bank - PKSF)" in body.columns:
            diff = float(body["Overdue Diff (Bank - PKSF)"].sum())
            return f"প্রোডাক্টভিত্তিক পার্থক্যে Bank বনাম PKSF Overdue Diff ৳ {diff:,.0f}।"
    return "ডেটা সফলভাবে লোড হয়েছে।"


@st.cache_data(show_spinner=False)
def _call_gemini_summary(topic: str, payload_json: str, model_name: str, api_key: str) -> str:
    client = genai.Client(api_key=api_key)
    prompt = (
        f"তুমি একজন মাইক্রোক্রেডিট রিজিওনাল অ্যানালিস্ট। নিচের '{topic}' টেবিলের সংক্ষিপ্ত, "
        f"বাস্তবসম্মত বাংলা AI Summary দাও (সর্বোচ্চ ৩টি বুলেট বা ২ বাক্য, সংখ্যাসহ, কোনো অযথা ভূমিকা নয়):\n{payload_json}"
    )
    resp = client.models.generate_content(model=model_name, contents=prompt)
    return (resp.text or "").strip()


def render_topic_ai_summary(topic: str, df: pd.DataFrame, enable_ai: bool, model_name: str, mapped_ok: bool = True):
    if df is None or df.empty:
        return
    fallback_txt = _rule_based_summary(topic, df, mapped_ok=mapped_ok)
    api_key = get_gemini_api_key()
    summary_txt = fallback_txt

    if enable_ai and mapped_ok and api_key and genai is not None:
        try:
            compact = df.head(12).to_dict(orient="records")
            summary_txt = _call_gemini_summary(topic, json.dumps(compact, ensure_ascii=False), model_name, api_key) or fallback_txt
        except Exception:
            summary_txt = fallback_txt

    st.markdown(f'<div class="ai-box">🤖 <b>AI Summary ({topic}):</b> {summary_txt}</div>', unsafe_allow_html=True)


def render_searched_product_due_card(title: str, comp_df: pd.DataFrame, query: str):
    if not (query or "").strip() or comp_df is None or comp_df.empty:
        return
    st.markdown(
        f'<div class="due-box">🔍 <b>{title} — সার্চ ফলাফলের বকেয়া সারসংক্ষেপ:</b> <code>{query.strip()}</code></div>',
        unsafe_allow_html=True,
    )
    agg = comp_df.groupby("1. Component", as_index=False)[
        [
            "11. Total Outstanding",
            "12. Total Overdue",
            "13. Overdue Loan Outstanding",
            "9. Bad Loan (365+)",
            "14. Saving Balance Of Overdue Loanee",
        ]
    ].sum()
    for _, r in agg.iterrows():
        out_v = float(r["11. Total Outstanding"])
        ovd_v = float(r["12. Total Overdue"])
        ovd_pct = (ovd_v / out_v * 100.0) if out_v > 0 else 0.0
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric(f"{r['1. Component']} — Overdue (12)", f"৳ {ovd_v:,.0f}", f"{ovd_pct:.2f}%")
        c2.metric("Outstanding (11)", f"৳ {out_v:,.0f}")
        c3.metric("Overdue Loan Out. (13)", f"৳ {r['13. Overdue Loan Outstanding']:,.0f}")
        c4.metric("Bad Loan 365+ (9)", f"৳ {r['9. Bad Loan (365+)']:,.0f}")
        c5.metric("Savings (14)", f"৳ {r['14. Saving Balance Of Overdue Loanee']:,.0f}")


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


st.sidebar.header("📂 ২ মাসের ফাইল আপলোড (সব ফরম্যাট)")
f1 = st.sidebar.file_uploader("মাস ১ (পূর্ববর্তী মাস)", type=ALL_UPLOAD_TYPES, key="m1")
f2 = st.sidebar.file_uploader("মাস ২ (বর্তমান মাস)", type=ALL_UPLOAD_TYPES, key="m2")

st.sidebar.markdown("---")
st.sidebar.header("🎛️ ফিল্টার, রিডার ও AI")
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
reader_mode = st.sidebar.radio(
    "PDF/Image রিডার:",
    ["Fast Anchor (pdfplumber)", "AI Vision (Gemini)"],
    index=0,
    key="reader_mode",
)
enable_ai_summary = st.sidebar.checkbox("প্রতিটি বিষয়ের AI Summary চালু রাখুন", value=True, key="enable_ai_summary")
gemini_model = st.sidebar.selectbox(
    "Gemini মডেল:",
    ["gemini-2.5-flash", "gemini-2.5-pro"],
    index=0,
    key="gemini_model",
)

raw_store = {}
for tag, title, up in [("M1", "মাস ১", f1), ("M2", "মাস ২", f2)]:
    if up is not None:
        gt, comp_raw, lbl, diag = load_universal_file(up, tag, reader_mode, gemini_model)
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
    mapped_ok = diag.get("mapped_ok", True)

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
        "mapped_ok": mapped_ok,
    }

    if tag == "M2":
        st.markdown("---")
    grp_badge = "" if group_filter == "সবগুলো (All)" else f" | গ্রুপ: {group_filter}"
    st.subheader(f"📌 {title} — {lbl}{grp_badge}  `[{diag.get('engine', '')}: {diag.get('rows_detected', 0)} সারি]`")
    if diag.get("ai_error"):
        st.warning(f"নোট: {diag['ai_error']}")
    if not mapped_ok and diag.get("preview_df") is not None:
        st.info("POMIS-3 কলাম পুরোপুরি মেলেনি; নিচের Raw File Preview-এ মূল শিট/CSV দেখা যাচ্ছে।")
    if diag.get("image_bytes"):
        st.image(diag["image_bytes"], caption=f"{title} আপলোডকৃত ছবি", use_container_width=True)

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

    render_searched_product_due_card(title, comp_filtered, effective_query)

    st.markdown(
        '<div class="sec-card">১. ৪টি বকেয়া খাত (Watchful, Substandard, Doubtful, Bad Loan 365+ — নিচে Grand Total সহ)</div>',
        unsafe_allow_html=True,
    )
    if buckets_view is not None and not buckets_view.empty:
        st.dataframe(style_total_row(buckets_view), use_container_width=True, hide_index=True)
        render_topic_ai_summary(f"{title} — ৪টি বকেয়া খাত", buckets_view, enable_ai_summary, gemini_model, mapped_ok=mapped_ok)
    else:
        st.info("এই ফিল্টারে কোনো প্রোডাক্ট ডেটা পাওয়া যায়নি।")

    c_left, c_right = st.columns([1.35, 1])
    with c_left:
        st.markdown(
            '<div class="sec-card">২. Total Outstanding, Total Overdue ও Overdue Loan Outstanding (নিচে Grand Total সহ)</div>',
            unsafe_allow_html=True,
        )
        if totals_view is not None and not totals_view.empty:
            st.dataframe(style_total_row(totals_view), use_container_width=True, hide_index=True)
            render_topic_ai_summary(f"{title} — ৩টি মূল স্থিতি", totals_view, enable_ai_summary, gemini_model, mapped_ok=mapped_ok)
    with c_right:
        st.markdown(
            '<div class="sec-card">৩. Saving Balance Of Overdue Loanee (নিচে Grand Total সহ)</div>',
            unsafe_allow_html=True,
        )
        if savings_view is not None and not savings_view.empty:
            st.dataframe(style_total_row(savings_view), use_container_width=True, hide_index=True)
            render_topic_ai_summary(f"{title} — Savings 14", savings_view, enable_ai_summary, gemini_model, mapped_ok=mapped_ok)

    with st.expander(f"🧾 {title} — Raw File Preview / Grand Total"):
        if diag.get("preview_df") is not None and not diag["preview_df"].empty:
            st.dataframe(diag["preview_df"].head(40), use_container_width=True, hide_index=True)
        st.dataframe(pd.DataFrame([gt]).style.format(precision=2), use_container_width=True, hide_index=True)

    excel_sheets[f"{tag}_Grand_Total"] = pd.DataFrame([gt])
    excel_sheets[f"{tag}_4_Buckets"] = buckets_view
    excel_sheets[f"{tag}_3_Totals"] = totals_view
    excel_sheets[f"{tag}_Savings_14"] = savings_view

if "M1" in data_store and "M2" in data_store:
    st.markdown("---")
    st.subheader(f"⚖️ Month-over-Month তুলনা: {data_store['M1']['lbl']} বনাম {data_store['M2']['lbl']}")
    m1_t, m2_t = data_store["M1"]["totals"], data_store["M2"]["totals"]
    mom_ok = data_store["M1"].get("mapped_ok", True) and data_store["M2"].get("mapped_ok", True)
    if m1_t is not None and m2_t is not None and not m1_t.empty and not m2_t.empty:
        m1_c = m1_t[~m1_t["1. Component"].astype(str).str.startswith("📌")].groupby("1. Component", as_index=False)[
            ["Total Outstanding (11)", "Total Overdue (12)", "Overdue Loan Outstanding (13)"]
        ].sum()
        m2_c = m2_t[~m2_t["1. Component"].astype(str).str.startswith("📌")].groupby("1. Component", as_index=False)[
            ["Total Outstanding (11)", "Total Overdue (12)", "Overdue Loan Outstanding (13)"]
        ].sum()
        merged_t = pd.merge(m1_c, m2_c, on="1. Component", suffixes=("_M1", "_M2"), how="outer").fillna(0.0)
        mom_3 = append_grand_total_row(
            pd.DataFrame({
                "1. Component": merged_t["1. Component"],
                "Total Out. Diff (11)": merged_t["Total Outstanding (11)_M2"] - merged_t["Total Outstanding (11)_M1"],
                "Total Overdue Diff (12)": merged_t["Total Overdue (12)_M2"] - merged_t["Total Overdue (12)_M1"],
                "Overdue Loan Out. Diff (13)": merged_t["Overdue Loan Outstanding (13)_M2"]
                - merged_t["Overdue Loan Outstanding (13)_M1"],
            }),
            "📌 Grand Total (MoM 3-Totals)",
        )
        st.dataframe(
            mom_3.style.format(precision=2)
            .map(style_pos_diff, subset=["Total Out. Diff (11)"])
            .map(style_risk_diff, subset=["Total Overdue Diff (12)", "Overdue Loan Out. Diff (13)"]),
            use_container_width=True,
            hide_index=True,
        )
        render_topic_ai_summary("MoM তুলনা", mom_3, enable_ai_summary, gemini_model, mapped_ok=mom_ok)
        excel_sheets["MoM_3_Totals"] = mom_3

if data_store:
    active_bundle = data_store["M2"] if "M2" in data_store else data_store["M1"]
    active_ok = active_bundle.get("mapped_ok", True)
    st.markdown("---")
    st.subheader(f"🏦 PKSF বনাম Bank প্রোডাক্টভিত্তিক বকেয়ার তুলনা ({active_bundle['lbl']})")
    if active_bundle["grp_sum"] is not None and not active_bundle["grp_sum"].empty:
        grp_view = append_grand_total_row(active_bundle["grp_sum"], "📌 Grand Total (PKSF + Bank)")
        st.dataframe(style_total_row(grp_view), use_container_width=True, hide_index=True)
        render_topic_ai_summary("PKSF বনাম Bank সারসংক্ষেপ", grp_view, enable_ai_summary, gemini_model, mapped_ok=active_ok)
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
        render_topic_ai_summary("PKSF বনাম Bank প্রোডাক্ট তুলনা", prod_view, enable_ai_summary, gemini_model, mapped_ok=active_ok)
        excel_sheets["PKSF_vs_Bank_Product"] = prod_view

if excel_sheets:
    st.markdown("---")
    st.download_button(
        label="📥 Universal POMIS-3 Excel ডাউনলোড (.xlsx)",
        data=build_excel(excel_sheets),
        file_name="POMIS3_Universal_Dashboard.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("বাম পাশের সাইডবার থেকে মাস ১ এবং/অথবা মাস ২-এর যেকোনো ফাইল আপলোড করুন।")
