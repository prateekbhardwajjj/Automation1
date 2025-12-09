# gcp.py - Streamlit removed, output -> output_files, manual URL list area
import os
import re
import time
import shutil
import pyautogui
import pyperclip
import webbrowser
import pythoncom
import pandas as pd
import win32com
import win32com.client as win32
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime
from urllib.parse import urlparse
import argparse
from typing import List, Optional

# ------------------- FIX COM CACHE (defensive) -------------------
try:
    gen_py = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Temp", "gen_py")
    if os.path.exists(gen_py):
        shutil.rmtree(gen_py)
except Exception:
    pass

try:
    win32com.client.gencache.is_readonly = False
    win32com.client.gencache.Rebuild()
except Exception:
    # If rebuild fails it's not fatal; we'll attempt COM operations normally
    pass

# ------------------- CONFIG -------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CREDENTIALS_PATH = os.path.join(BASE_DIR, "credentials.json")
OUTPUT_DIR = os.path.join(BASE_DIR, "downloaded_docx")   # <- changed to output_files
LOG_PATH = os.path.join(BASE_DIR, "log.xlsx")
LOG_TXT_PATH = os.path.join(BASE_DIR, "log.txt")

# Google sheet config (kept for backward compatibility if you use sheet mode)
GOOGLE_SHEET_ID = "1ANo8uEXi--fIjI6Che8D5QGIfH70lPggOcYey_NrLK0"
SHEET_NAME = "Sheet1"

BOOK_NUM_COL = "book_num"
URL_COL = "url"
PAGES_COL = "pages"
URL_SUFFIX = "pg{book_num}-images.html"
TITLE_COL = "title"

# ------------------- MANUAL URL LIST (paste up to 10 links here) -------------------
# Replace the placeholders with your own links. The script will use this list when
# you don't supply --urls on the command line.
URL_LIST = [
    "https://gutenberg.org/cache/epub/10076/pg10076-images.html",
    # ...
]

# ------------------- LOGGING -------------------
def write_log(message: str):
    """Append message to LOG_TXT_PATH with timestamp and print it."""
    try:
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        line = f"[{timestamp}] {message}"
        os.makedirs(os.path.dirname(LOG_TXT_PATH) or BASE_DIR, exist_ok=True)
        with open(LOG_TXT_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
        print(line)
    except Exception as e:
        print(f"[LOG ERROR] {e}")

# ------------------- GOOGLE SHEET ACCESS -------------------
def get_google_sheet_dataframe():
    """Return (df, sheet) for configured sheet. Raises helpful errors."""
    if not os.path.exists(CREDENTIALS_PATH):
        raise FileNotFoundError(f"Google credentials file not found: {CREDENTIALS_PATH}")
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    credentials = Credentials.from_service_account_file(CREDENTIALS_PATH, scopes=scopes)
    client = gspread.authorize(credentials)
    sheet = client.open_by_key(GOOGLE_SHEET_ID).worksheet(SHEET_NAME)
    data = sheet.get_all_records()
    df = pd.DataFrame(data)
    return df, sheet

def update_google_sheet_dataframe(df: pd.DataFrame, sheet):
    """Replace sheet content with df (overwrites)."""
    sheet.clear()
    sheet.update([df.columns.values.tolist()] + df.values.tolist())

# ------------------- BROWSER AUTOMATION -------------------
def open_url(url: str, wait_seconds: float = 4.0):
    """Open URL in default browser and wait for it to load (approx)."""
    webbrowser.open(url)
    time.sleep(wait_seconds)

def copy_browser_content():
    """Select all + copy from active browser tab."""
    # ensure window is focused by clicking roughly center of screen
    try:
        pyautogui.click()
    except Exception:
        pass
    time.sleep(0.4)
    pyautogui.hotkey("ctrl", "a")
    time.sleep(0.4)
    pyautogui.hotkey("ctrl", "c")
    time.sleep(0.9)

# ------------------- WORD (COM) FUNCTIONS -------------------
def save_clipboard_to_word(file_path: str, retries: int = 2):
    """Paste clipboard content into Word with source formatting and save to file_path."""
    for attempt in range(1, retries + 1):
        try:
            pythoncom.CoInitialize()
            word = win32.gencache.EnsureDispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Add()
            # wdFormatOriginalFormatting = 16 -- paste with source formatting
            wdFormatOriginalFormatting = 16
            word.Selection.PasteAndFormat(wdFormatOriginalFormatting)
            doc.SaveAs(os.path.abspath(file_path))
            doc.Close(False)
            word.Quit()
            pythoncom.CoUninitialize()
            return True
        except Exception as e:
            write_log(f"save_clipboard_to_word attempt {attempt} failed: {e}")
            try:
                word.Quit()
            except Exception:
                pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            time.sleep(1)
    return False

def get_page_count(docx_path: str) -> int:
    """Return page count computed by Word (repaginate first)."""
    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
        try:
            doc.Repaginate()
        except Exception:
            pass
        page_count = doc.ComputeStatistics(2)  # 2 = pages
        doc.Close(False)
        return page_count
    finally:
        try:
            word.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

# ------------------- UTILITIES -------------------
def sanitize_filename(name: str) -> str:
    """Remove characters invalid in Windows filenames and collapse whitespace."""
    if not isinstance(name, str):
        return ""
    cleaned = re.sub(r'[\\/:"*?<>|]+', "", name).strip()
    if not cleaned:
        return ""
    return cleaned

def process_url_to_doc(url: str, output_path: str, wait_seconds: float = 4.0):
    """
    Open the url in browser, copy page and save to Word file_path.
    This uses GUI automation; ensure the script runs on an interactive desktop.
    """
    open_url(url, wait_seconds)
    copy_browser_content()
    # close the browser tab (may fail silently if focus is not on browser)
    try:
        pyautogui.hotkey("ctrl", "w")
    except Exception:
        pass
    time.sleep(0.8)
    success = save_clipboard_to_word(output_path)
    if not success:
        raise RuntimeError("Failed to save clipboard to Word after retries.")

# ------------------- MAIN PROCESSING FUNCTION -------------------
def robot_copy_paste_loop_from_google_sheet(username: str = "user", urls: Optional[List[str]] = None):
    """
    - If urls is provided (list of URLs) -> process them directly (manual mode).
    - If urls is None -> read the configured Google Sheet and process each row (original behavior).
    Returns results list of dicts (each entry contains metadata and status).
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    results = []

    # ---------- MODE A: manual list of URLs ----------
    if urls:
        write_log(f"Manual URLs mode: {len(urls)} URLs (user={username})")
        # ---- changed: no date folder, save directly into OUTPUT_DIR
        daily_output_dir = OUTPUT_DIR
        os.makedirs(daily_output_dir, exist_ok=True)

        for idx, full_url in enumerate(urls, start=1):
            safe_title = None
            try:
                parsed = urlparse(full_url)
                last_seg = os.path.basename(parsed.path.rstrip("/")) or parsed.netloc

                # Remove suffixes like "-images.html" or ".html"
                last_seg = re.sub(r'(-images\.html|\.html)$', '', last_seg, flags=re.IGNORECASE)

                safe_title = sanitize_filename(last_seg)

                result = {
                    BOOK_NUM_COL: idx,
                    "title": safe_title,
                    "final_url": full_url,
                    "saved_path": "",
                    "status": "",
                    PAGES_COL: None,
                }

                # skip if already exists (resume behavior)
                existing_files = [f for f in os.listdir(daily_output_dir) if f.startswith(safe_title)]
                if existing_files:
                    existing_path = os.path.join(daily_output_dir, existing_files[0])
                    pages = get_page_count(existing_path)
                    result["status"] = "skipped (already exists)"
                    result["saved_path"] = existing_path
                    result[PAGES_COL] = pages
                    write_log(f"[manual {idx}] Skipped {existing_path} | Pages: {pages}")
                else:
                    write_log(f"[manual {idx}] Processing: {full_url}")
                    timestamp = datetime.now().strftime("%H%M%S")
                    temp_output_path = os.path.join(daily_output_dir, f"{safe_title}_{timestamp}.docx")
                    process_url_to_doc(full_url, temp_output_path)
                    pages = get_page_count(temp_output_path)
                    final_output_path = os.path.join(daily_output_dir, f"{safe_title}_{pages}_{username}.docx")
                    os.rename(temp_output_path, final_output_path)

                    result["status"] = "success"
                    result["saved_path"] = final_output_path
                    result[PAGES_COL] = pages
                    write_log(f"[manual {idx}] Saved to: {final_output_path} | Pages: {pages}")

                results.append(result)

            except Exception as e:
                write_log(f"[manual {idx}] Error processing {full_url}: {e}")
                results.append({
                    BOOK_NUM_COL: idx,
                    "title": safe_title or f"url_{idx}",
                    "final_url": full_url,
                    "saved_path": "",
                    "status": f"error: {e}",
                    PAGES_COL: None,
                })

        # save manual results log
        try:
            pd.DataFrame(results).to_excel(LOG_PATH, index=False)
            write_log(f"Manual-URLs log saved to: {LOG_PATH}")
        except PermissionError:
            write_log(f"Cannot save log. Please close '{LOG_PATH}' and rerun.")
        return results

    # ---------- MODE B: Google Sheet flow (original behavior) ----------
    try:
        df, sheet = get_google_sheet_dataframe()
    except Exception as e:
        write_log(f"Failed to read Google Sheet: {e}")
        return []

    if PAGES_COL not in df.columns:
        df[PAGES_COL] = None

    # ---- changed: no date folder, save directly into OUTPUT_DIR
    daily_output_dir = OUTPUT_DIR
    os.makedirs(daily_output_dir, exist_ok=True)

    for i, row in df.iterrows():
        try:
            book_num = str(row.get(BOOK_NUM_COL, "")).strip()
            base_url = str(row.get(URL_COL, "")).strip()
            if not base_url:
                write_log(f"[{i+1}] Empty base URL for row {i+1}, skipping.")
                results.append({
                    BOOK_NUM_COL: book_num or f"row_{i+1}",
                    "title": row.get(TITLE_COL, ""),
                    "final_url": "",
                    "saved_path": "",
                    "status": "skipped (no url)",
                    PAGES_COL: None,
                })
                continue

            full_url = f"{base_url}{URL_SUFFIX.format(book_num=book_num)}"
            title_raw = str(row.get(TITLE_COL, "")).strip()
            safe_title = sanitize_filename(title_raw) if title_raw else book_num or f"row_{i+1}"

            result = {
                BOOK_NUM_COL: book_num,
                "title": safe_title,
                "final_url": full_url,
                "saved_path": "",
                "status": "",
                PAGES_COL: None,
            }

            existing_files = [f for f in os.listdir(daily_output_dir) if f.startswith(safe_title)]
            if existing_files:
                existing_path = os.path.join(daily_output_dir, existing_files[0])
                pages = get_page_count(existing_path)
                result["status"] = "skipped (already exists)"
                result["saved_path"] = existing_path
                result[PAGES_COL] = pages
                df.at[i, PAGES_COL] = pages
                write_log(f"[{i+1}] Skipped {existing_path} | Pages: {pages}")
            else:
                write_log(f"[{i+1}] Processing: {full_url}")
                timestamp = datetime.now().strftime("%H%M%S")
                temp_output_path = os.path.join(daily_output_dir, f"{safe_title}_{timestamp}.docx")
                process_url_to_doc(full_url, temp_output_path)

                pages = get_page_count(temp_output_path)
                df.at[i, PAGES_COL] = pages
                final_output_path = os.path.join(daily_output_dir, f"{safe_title}_{pages}_{username}.docx")
                os.rename(temp_output_path, final_output_path)

                result["status"] = "success"
                result["saved_path"] = final_output_path
                result[PAGES_COL] = pages
                write_log(f"Saved to: {final_output_path}")
                write_log(f"Page count: {pages}")

            results.append(result)

        except Exception as e:
            results.append({
                BOOK_NUM_COL: row.get(BOOK_NUM_COL, f"row_{i+1}"),
                "title": row.get(TITLE_COL, ""),
                "final_url": row.get(URL_COL, ""),
                "saved_path": "",
                "status": f"error: {e}",
                PAGES_COL: None,
            })
            write_log(f"[{i+1}] Failed: {e}")

    # update sheet & save results
    try:
        update_google_sheet_dataframe(df, sheet)
        write_log("Updated Google Sheet with page counts.")
    except Exception as e:
        write_log(f"Failed to update Google Sheet: {e}")

    try:
        pd.DataFrame(results).to_excel(LOG_PATH, index=False)
        write_log(f"Log saved to: {LOG_PATH}")
    except PermissionError:
        write_log(f"Cannot save log. Please close '{LOG_PATH}' and rerun.")

    return results

# ------------------- CLI ENTRY -------------------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Process Project Gutenberg pages into Word docs.")
    parser.add_argument("--username", "-u", type=str, default="Ankur", help="Username tag to append to files.")
    parser.add_argument(
        "--urls", "-l", type=str, default=None,
        help="Comma-separated list of URLs to process directly (manual mode). If omitted, the URL_LIST in the script is used."
    )
    args = parser.parse_args()

    # If --urls provided, split. Otherwise use the hardcoded URL_LIST
    if args.urls:
        urls_list = [u.strip() for u in args.urls.split(",") if u.strip()]
    else:
        # filter out placeholders
        urls_list = [u for u in URL_LIST if u and "PASTE_LINK" not in u]

    robot_copy_paste_loop_from_google_sheet(username=args.username, urls=urls_list)
