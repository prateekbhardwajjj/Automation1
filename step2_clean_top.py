import os
import re
import time
import win32com.client as win32
import pythoncom
from pathlib import Path
    
OUTPUT_FOLDER = Path("step2_output")
OUTPUT_FOLDER.mkdir(exist_ok=True)


def remove_between_page_break_and_marker(docx_path, output_path=None, retries=3, safety_threshold_frac=0.8):
    """
    Remove content AFTER the first page break (^m) UNTIL (and including) the START marker.
    The first page break is preserved; the START marker and following text are removed.
    """
    start_pattern = re.compile(
    r'\*\*\*\s*START OF(?: THE)?(?: PROJECT GUTENBERG)?\s*EBOOK.*?\*\*\*\s*[\s\r\n\*]*',
    re.IGNORECASE | re.DOTALL
)

    for attempt in range(1, retries + 1):
        try:
            pythoncom.CoInitialize()
            word = win32.gencache.EnsureDispatch('Word.Application')
            word.Visible = False

            doc = word.Documents.Open(os.path.abspath(docx_path))
            try:
                doc.Repaginate()
            except:
                pass
            pages_before = doc.ComputeStatistics(2)
            
            # --- STEP 1: Find the first Page Break (^m) using Word's Find ---
            
            word.Selection.Find.ClearFormatting()
            found_pb = word.Selection.Find.Execute(
                FindText="^m", 
                Forward=True, 
                Wrap=win32.constants.wdFindStop,
                Replace=win32.constants.wdReplaceNone
            )

            if not found_pb:
                print(f"⚠️ No Page Break (^m) found. Skipping deletion.")
                doc.Close(False)
                word.Quit()
                return

            # The range should start AFTER the page break, so we advance the selection by 1 character
            # (or use the End position of the selection)
            page_break_end_char = word.Selection.End # Position *after* the page break
            
            # --- STEP 2: Find the START marker using Python Regex on the text ---
            
            full_text = doc.Content.Text or ""
            full_text = full_text.replace('\r', '')

            start_match = start_pattern.search(full_text)
            
            if not start_match:
                print(f"⚠️ No START marker found. Skipping deletion.")
                doc.Close(False)
                word.Quit()
                return
            
            # The deletion should end AFTER the START marker.
            match_end = start_match.end()
            
            # --- STEP 3: Define and Execute Deletion ---

            # Check if the page break is before the start marker
            if page_break_end_char >= match_end:
                 print("⚠️ Page break found after or at the START marker. Deletion range is invalid. Skipping.")
                 doc.Close(False)
                 word.Quit()
                 return
            
            # The Range starts after the page break and ends after the marker.
            # We add a small buffer (50 chars) to the end position for good measure.
            extra_chars = 55
            delete_end = min(len(full_text), match_end + extra_chars)
            
            # Create the Range: Starts at the end of the page break, ends after the marker
            delete_range = doc.Range(page_break_end_char, delete_end)
            
            # Preview the text that will be deleted
            preview_text = delete_range.Text.replace('\n', ' ')
            print("=== DELETION PREVIEW (Text between Page Break and Marker) ===")
            print(preview_text[:300] + "...")
            print("=============================================================")
            
            delete_range.Delete()

            # --- Safety Check and Save ---

            try:
                doc.Repaginate()
            except:
                pass
            pages_after = doc.ComputeStatistics(2)
            pages_removed = pages_before - pages_after
            print(f"Pages before: {pages_before}, after: {pages_after}, removed: {pages_removed}")

            if pages_before > 0 and pages_removed > max(1, int(pages_before * safety_threshold_frac)):
                print(f"❌ Removed too many pages ({pages_removed}). Skipping save.")
                doc.Close(False)
                word.Quit()
                return

            if not output_path:
                output_path = docx_path.replace(".docx", "_cleaned.docx")

            doc.SaveAs(os.path.abspath(output_path))
            doc.Close(False)
            word.Quit()
            print(f"✅ Saved cleaned file: {output_path}")
            return

        except Exception as e:
            print(f"⚠️ Attempt {attempt}/{retries} failed for {docx_path}: {e}")
            time.sleep(2)
        finally:
            try:
                word.Quit()
            except:
                pass
            try:
                pythoncom.CoUninitialize()
            except:
                pass

    print(f"❌ Failed to clean {docx_path} after {retries} attempts.")


# ==== MAIN LOGIC (Updated to use the new function) ====
if __name__ == "__main__":
    print("\n[SCAN] Scanning files directly in output_files...\n")

    docx_files = [f for f in OUTPUT_FOLDER.glob("*.docx")]

    if not docx_files:
        print("📂 No DOCX files found in output_files/. Exiting.")
        exit(0)

    for docx_path in docx_files:
        print(f"\n🧹 Cleaning file: {docx_path.name}")
        output_path = OUTPUT_FOLDER / (docx_path.stem + "_cleaned.docx") 
        remove_between_page_break_and_marker(str(docx_path), str(output_path))

    print("\n✅ Step 2 complete! Cleaned files saved in step2_output/.\n")