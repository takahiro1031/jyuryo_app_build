#!/usr/bin/env python3
import argparse
from pathlib import Path
import re
import pandas as pd
import difflib
import os
import sys
from openpyxl import load_workbook
from datetime import date, timedelta

# Outlook integration
try:
    import win32com.client
except Exception:
    win32com = None

# Helper for PyInstaller onefile resource path
def resource_path(rel: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    return base / rel

ALLOWED_CHARS = {"〇", "○", "O", "o", "0"}

COMPANY_PATTERNS = [
    "株式会社",
    "（株）",
    "㈱",
    "(株)",
    "有限会社",
    "（有）",
    "(有)"
]
import re as _re
COMPANY_RE = _re.compile("|".join(_re.escape(p) for p in COMPANY_PATTERNS))

LOCATION_ORDER = [
    "本社",
    "技術",
    "元町",
    "高岡",
    "堤",
    "上郷",
    "明知",
    "三好",
    "下山",
    "衣浦",
    "田原",
    "貞宝",
    "その他"
]

def normalize_text(s):
    if pd.isna(s):
        return ""
    return str(s).strip().replace("　", "").lower()

def map_location(b_val):
    normalized = normalize_text(b_val)
    if not normalized:
        return LOCATION_ORDER.index("その他")
    norm_order = [normalize_text(x) for x in LOCATION_ORDER]
    for idx, v in enumerate(norm_order):
        if normalized == v:
            return idx
    for idx, v in enumerate(norm_order):
        if v and v in normalized:
            return idx
    for idx, v in enumerate(norm_order):
        if normalized and normalized in v:
            return idx
    candidates = difflib.get_close_matches(normalized, norm_order, n=1, cutoff=0.6)
    if candidates:
        return norm_order.index(candidates[0])
    return LOCATION_ORDER.index("その他")

def is_circle_cell(val):
    if pd.isna(val):
        return False
    s = str(val).strip()
    if not s:
        return False
    return any(ch in s for ch in ALLOWED_CHARS)

def has_text_cell(val):
    if pd.isna(val):
        return False
    s = str(val).strip()
    return bool(s)

def clean_cell_company(val):
    if pd.isna(val):
        return val
    s = str(val)
    s = COMPANY_RE.sub("", s)
    s = s.strip().strip("　")
    return s if s != "" else pd.NA

def clean_cell_factory_in_b(val):
    if pd.isna(val):
        return val
    s = str(val)
    s = s.replace("工場", "")
    s = s.strip().strip("　")
    return s if s != "" else pd.NA

def next_weekend_dates(today=None):
    if today is None:
        today = date.today()
    weekday = today.weekday()  # Monday=0 ... Sunday=6
    days_until_sat = (5 - weekday) % 7
    sat = today + timedelta(days=days_until_sat)
    sun = sat + timedelta(days=1)
    sat_str = f"{sat.month:02d}{sat.day:02d}"
    sun_str = f"{sun.month:02d}{sun.day:02d}"
    # display like 3/21-3/22
    display = f"{sat.month}/{sat.day}-{sun.month}/{sun.day}"
    return sat_str, sun_str, display

def process_file(path):
    try:
        df = pd.read_excel(path, header=None, engine="openpyxl")
    except Exception as e:
        print(f"Failed to read {path.name}: {e}")
        return None
    body = df.iloc[11:].reset_index(drop=True)
    if body.empty:
        return pd.DataFrame(), pd.Series(dtype=bool), pd.Series(dtype=bool), pd.Series(dtype=bool), pd.Series(dtype=bool)
    col_j_idx = 9
    col_m_idx = 12
    col_o_idx = 14
    col_q_idx = 16
    needed_cols = 19  # ensure columns up to index 18 (S)
    if body.shape[1] < needed_cols:
        for c in range(body.shape[1], needed_cols):
            body[c] = pd.NA
    mask_j = body.iloc[:, col_j_idx].apply(is_circle_cell)
    mask_j.index = body.index
    mask_m = body.iloc[:, col_m_idx].apply(is_circle_cell)
    mask_m.index = body.index
    if body.shape[1] > col_o_idx:
        mask_o = body.iloc[:, col_o_idx].apply(has_text_cell)
        mask_o.index = body.index
    else:
        mask_o = pd.Series(False, index=body.index)
    if body.shape[1] > col_q_idx:
        mask_q = body.iloc[:, col_q_idx].apply(has_text_cell)
        mask_q.index = body.index
    else:
        mask_q = pd.Series(False, index=body.index)
    return body, mask_j, mask_m, mask_o, mask_q

def clean_selected_df(selected):
    if 4 in selected.columns:
        selected[4] = selected[4].apply(clean_cell_company)
    if 5 in selected.columns:
        selected[5] = selected[5].apply(clean_cell_company)
    if 1 in selected.columns:
        selected[1] = selected[1].apply(clean_cell_factory_in_b)
    return selected

def paste_result_to_template_save_copy(template_path: Path, source_excel_path: Path, start_row=4, start_col=2):
    if not template_path.exists():
        print(f"Template file not found: {template_path}")
        return None
    try:
        df_src = pd.read_excel(source_excel_path, header=None, engine="openpyxl", skiprows=3)
    except Exception as e:
        print(f"Failed to read source result file {source_excel_path}: {e}")
        return None
    if df_src.shape[1] >= 2:
        paste_df = df_src.iloc[:, 1:].copy()
    else:
        paste_df = pd.DataFrame()
    paste_df = paste_df.dropna(how="all").reset_index(drop=True)
    try:
        wb = load_workbook(filename=str(template_path), keep_vba=True)
    except Exception as e:
        print(f"Failed to open template workbook {template_path}: {e}")
        return None
    ws = wb.active
    nrows = len(paste_df.index)
    ncols = paste_df.shape[1] if nrows > 0 else 0
    max_existing_row = ws.max_row or 0
    clear_end_col = start_col + max(1, ncols) - 1
    if max_existing_row >= start_row:
        for r in range(start_row, max_existing_row + 1):
            for c in range(1, clear_end_col + 1):
                ws.cell(row=r, column=c).value = None
    if nrows > 0 and ncols > 0:
        for i in range(nrows):
            excel_row = start_row + i
            ws.cell(row=excel_row, column=1, value=(i + 1))
            for j in range(ncols):
                val = paste_df.iat[i, j]
                ws.cell(row=excel_row, column=start_col + j, value=val)
    else:
        print("No rows to paste into template (source is empty). Template area cleared.")
    sat_str, sun_str, display = next_weekend_dates()
    tag = f"☆{sat_str}-{sun_str}☆"
    save_name = tag + template_path.name
    save_path = template_path.parent / save_name
    try:
        if save_path.exists():
            try:
                save_path.unlink()
            except Exception:
                pass
        wb.save(str(save_path))
    except Exception as e:
        print(f"Failed to save template copy to {save_path}: {e}")
        return None
    return save_path, display

def create_outlook_draft(attachment_path: Path, subject_dates_text: str, body_text: str, to_list: list, cc_list: list):
    if win32com is None:
        print("pywin32 is not available (win32com). Cannot create Outlook draft.")
        return False
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem
        mail.To = ";".join(to_list)
        mail.CC = ";".join(cc_list)
        mail.Subject = f"重量物工事&営業立会情報（{subject_dates_text}）"
        mail.Body = body_text
        # Attach file
        try:
            mail.Attachments.Add(str(attachment_path))
        except Exception as e:
            print(f"Failed to attach file {attachment_path}: {e}")
            # still attempt to save draft
        mail.Save()  # Saves to Drafts
        print("Outlook draft saved.")
        return True
    except Exception as e:
        print(f"Failed to create Outlook draft: {e}")
        return False

def main():
    parser = argparse.ArgumentParser(description="Extract rows, create result.xlsx, paste into template copy with weekend tag, and create Outlook draft with attachment")
    parser.add_argument("--input-dir", "-i", default=".", help="Directory with Excel files (.xlsx/.xlsm)")
    parser.add_argument("--output", "-o", default=r"C:\Users\lt916\Desktop\project_rootinput\output\result.xlsx", help="Output .xlsx file (will be created/overwritten)")
    parser.add_argument("--mode", "-m", choices=("and", "or"), default="or", help="and = both J and M; or = either J or M OR O/Q text")
    parser.add_argument("--subject-dates", help="Optional subject dates text like '3/21-3/22'. If omitted, uses computed weekend.")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    out_path = Path(args.output)
    if not input_dir.exists() or not input_dir.is_dir():
        print(f"Input directory does not exist or is not a directory: {input_dir}")
        sys.exit(1)

    files = sorted([p for ext in ("*.xlsx", "*.xlsm") for p in input_dir.glob(ext) if not p.name.startswith("~$")])
    if not files:
        print(f"No Excel files (.xlsx/.xlsm) in {input_dir}")
        return

    frames = []
    for p in files:
        print(f"Processing {p.name} ...")
        res = process_file(p)
        if res is None:
            print(f"  skipped {p.name} (read error)")
            continue
        body, mask_j, mask_m, mask_o, mask_q = res
        try:
            j_count = int(mask_j.sum())
            m_count = int(mask_m.sum())
        except Exception:
            j_count = 0
            m_count = 0
        both_mask = mask_j & mask_m
        print(f"  J_count={j_count}, M_count={m_count}, both={both_mask.sum()}, J_only={(mask_j & ~mask_m).sum()}, M_only={(mask_m & ~mask_j).sum()}")
        if args.mode == "and":
            mask = mask_j & mask_m
        else:
            mask = mask_j | mask_m | mask_o | mask_q
        mask = mask.reindex(body.index, fill_value=False)
        selected = body.loc[mask, body.columns[1:19]].copy()  # B:S
        if selected.empty:
            print(f"  no matching rows in {p.name}")
            continue
        selected = clean_selected_df(selected)
        selected["source_file"] = p.name
        frames.append(selected)

    if frames:
        result = pd.concat(frames, ignore_index=True)
        result["_b_for_map"] = result.get(1, pd.Series([""] * len(result), index=result.index)).fillna("").astype(str)
        result["_sort_key"] = result["_b_for_map"].apply(map_location)
        result["_b_for_sort"] = result["_b_for_map"].fillna("").astype(str)
        result = result.sort_values(by=["_sort_key", "_b_for_sort"], ascending=[True, True], kind="stable")
        result = result.drop(columns=[c for c in ("_b_for_map", "_sort_key", "_b_for_sort") if c in result.columns])
    else:
        result = pd.DataFrame()

    out_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            if not result.empty:
                result.to_excel(writer, index=False, header=False, startrow=3, startcol=1)
                print(f"Wrote {len(result)} rows to {out_path} starting at B4")
            else:
                pd.DataFrame().to_excel(writer, index=False)
                print(f"No rows matched; created empty workbook at {out_path}")
    except Exception as e:
        print(f"Failed to write output file {out_path}: {e}")
        sys.exit(1)

    template_path = resource_path("休日工事安全立会計画.xlsm")
    saved = paste_result_to_template_save_copy(template_path, out_path, start_row=4, start_col=2)
    if saved is None:
        print("Failed to create tagged copy; aborting email draft creation.")
        return
    saved_path, display_dates = saved
    print(f"Saved copy: {saved_path}")

    # Build subject dates text
    subject_dates_text = args.subject_dates if args.subject_dates else display_dates

    # Prepare email recipients and body
    to_list = [
        "masumi_ito@toyota-giken.jp",
        "akihiko_horita@toyota-giken.jp",
        "hiroyuki_shimada@toyota-giken.jp",
        "adachi@wavetech.jp",
        "sakurai@wavetech.jp"
    ]
    cc_list = [
        "hiroyuki_aritaki@toyota-tsusho.com",
        "yasushi_ichikawa@toyota-tsusho.com",
        "yasushi_anzai@toyota-tsusho.com",
        "takayuki_kashihara@toyota-tsusho.com",
        "fumie_suzukake@toyota-tsusho.com"
    ]
    body_text = (
        "安全専任者各位\n\n"
        "田端です。\n\n"
        "営業から提供された工事情報を取りまとめましたのでご確認ください。\n"
        "これ以降の営業からの更新情報については、明日の午前１０時までにご連絡をいたします。\n\n"
        "以上、何卒よろしくお願いいたします。\n\n"
        "田端\n"
    )

    # Create Outlook draft with attachment
    drafted = create_outlook_draft(saved_path, subject_dates_text, body_text, to_list, cc_list)
    if drafted:
        print("Draft created in Outlook Drafts.")
    else:
        print("Failed to create Outlook draft. See messages above.")

if __name__ == "__main__":
    main()
