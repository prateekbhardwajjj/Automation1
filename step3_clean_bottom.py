import os
import re
import time
import win32com.client as win32
import pythoncom
from pathlib import Path

# ==== INPUT AND OUTPUT FOLDERS ====
OUTPUT_FOLDER = Path("step2_output")
if not OUTPUT_FOLDER.exists() or not OUTPUT_FOLDER.is_dir():
    print(f"❌ The folder '{OUTPUT_FOLDER}' does not exist or is not a directory. Exiting.")
    exit(1)

FINAL_OUTPUT_FOLDER = OUTPUT_FOLDER.parent / "final_output1"
FINAL_OUTPUT_FOLDER.mkdir(exist_ok=True)

print(f"✅ Using output folder: {OUTPUT_FOLDER}")
print(f"✅ Final cleaned files will be saved in: {FINAL_OUTPUT_FOLDER}\n")


def remove_after_exact_end_marker_wordfind(docx_path, output_path=None, safety_threshold_frac=0.9):
    """
    Find a line that starts with 'END OF THE PROJECT GUTENBERG'
    and delete from that paragraph to EOF.
    """
    base_marker = "END OF THE PROJECT GUTENBERG"

    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False

    try:
        doc = word.Documents.Open(os.path.abspath(docx_path))
        try:
            doc.Repaginate()
        except:
            pass
        pages_before = doc.ComputeStatistics(2)

        whole_range = doc.Content
        find = whole_range.Find
        find.ClearFormatting()
        find.Text = base_marker
        find.MatchCase = False
        find.MatchWholeWord = False
        find.MatchWildcards = False
        found = find.Execute()

        # Try alternate markers
        if not found:
            alt_phrases = [
                "END OF THE PROJECT GUTENBERG EBOOK",
                "END OF THIS PROJECT GUTENBERG EBOOK",
                "END OF PROJECT GUTENBERG"
            ]
            for alt in alt_phrases:
                find.Text = alt
                if find.Execute():
                    print(f"✅ Matched alternate phrase: '{alt}'")
                    found = True
                    break

        if not found:
            print(f"⚠️ No END marker found in: {docx_path}")
            doc.Close(False)
            word.Quit()
            return

        found_range = whole_range.Duplicate
        start_pos = found_range.Start
        end_pos = found_range.End
        doc_len = doc.Content.End

        # Move start back to paragraph start
        while start_pos > 0:
            if doc.Range(start_pos - 1, start_pos).Text == "\r":
                break
            start_pos -= 1

        # Move end forward to paragraph end
        while end_pos < doc_len:
            if doc.Range(end_pos, end_pos + 1).Text == "\r":
                break
            end_pos += 1

        preview_before = doc.Range(max(0, start_pos - 200), start_pos).Text.replace("\r", " ")
        preview_match = doc.Range(start_pos, min(doc_len, start_pos + 400)).Text.replace("\r", " ")
        print("=== Deletion preview ===")
        print("...{} <<MATCH>> {}...".format(preview_before[-200:], preview_match[:400]))
        print("========================")

        delete_range = doc.Range(start_pos, doc_len)
        delete_range.Delete()

        try:
            doc.Repaginate()
        except:
            pass

        pages_after = doc.ComputeStatistics(2)
        pages_removed = pages_before - pages_after
        print(f"Pages before: {pages_before}, after: {pages_after}, removed: {pages_removed}")

        if pages_before > 0 and pages_removed > max(1, int(pages_before * safety_threshold_frac)):
            print("⚠️ Too many pages removed; skipping save.")
            doc.Close(False)
            word.Quit()
            return

        if not output_path:
            # fallback naming if caller didn't pass an output_path
            output_path = FINAL_OUTPUT_FOLDER / (Path(docx_path).stem.replace("_cleaned", "_final") + ".docx")

        doc.SaveAs(os.path.abspath(output_path))
        doc.Close(False)
        word.Quit()
        print(f"✅ Saved final cleaned file: {output_path}")

    except Exception as e:
        print(f"❌ Error while processing {docx_path}: {e}")
        try:
            word.Quit()
        except:
            pass
    finally:
        pythoncom.CoUninitialize()


def make_short_final_name(cleaned_path: Path) -> Path:
    """
    Produce short safe filename like: pg6941_354_Ankur.docx
    cleaned_path is a Path to file matching '*_cleaned.docx'.
    """
    stem = cleaned_path.stem  # e.g. 'pg6941-images.html_354_Ankur_cleaned'
    # remove trailing _cleaned if present
    if stem.endswith("_cleaned"):
        base = stem[: -len("_cleaned")]
    else:
        base = stem

    # Split by underscores and try to get pages and username from last two tokens
    parts = base.split("_")
    pages = None
    username = None

    if len(parts) >= 2:
        pages = parts[-2]
        username = parts[-1]
    # find book number (digits after 'pg' if present)
    match = re.search(r'pg(\d+)', base, re.IGNORECASE)
    if match:
        booknum = match.group(1)
    else:
        # fallback: try first numeric substring in the base
        m2 = re.search(r'(\d{2,})', base)
        booknum = m2.group(1) if m2 else base.replace(" ", "")[:10]

    # Validate pages (must be digits) else fallback to '0'
    if not pages or not re.fullmatch(r'\d+', str(pages)):
        pages = "0"

    if not username or username == "":
        username = "user"

    short_filename = f"pg{booknum}_{pages}_{username}.docx"
    return FINAL_OUTPUT_FOLDER / short_filename


# === MAIN ===
if __name__ == "__main__":
    print(f"\n[SCAN] Looking for *_cleaned.docx files in {OUTPUT_FOLDER}...\n")

    cleaned_files = list(OUTPUT_FOLDER.glob("*_cleaned.docx"))
    if not cleaned_files:
        print(f"❌ No *_cleaned.docx files found in {OUTPUT_FOLDER}. Exiting.")
        exit(0)

    for docx_path in cleaned_files:
        # Build final output name (same name, just remove _cleaned)
        original_name = docx_path.name
        final_name = original_name.replace("_cleaned", "")
        output_path = FINAL_OUTPUT_FOLDER / final_name

        # ==========================
        # ✅ SKIP IF ALREADY PROCESSED
        # ==========================
        if output_path.exists():
            print(f"⏭️ Skipping {output_path.name} (already processed).")
            continue

        print(f"\nProcessing END marker in: {original_name}")
        remove_after_exact_end_marker_wordfind(str(docx_path), str(output_path))


    print("\n✅ Step 3 complete! Final files saved in 'final_output1' folder.\n")
