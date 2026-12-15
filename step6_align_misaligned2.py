import os
import re
import shutil
import tempfile
import win32com.client as win32
import pythoncom
from pathlib import Path

# ---------- CONFIG ----------
INPUT_FOLDER = Path("output_step5")
STEP5_OUTPUT = Path("output_step6")

LEFT_INDENT_CM = 1.27
RIGHT_INDENT_CM = 1.0
MISALIGNED_THRESHOLD_CM = 1.4

def cm_to_points(cm):
    return cm * 28.35

# ---------- Updated Regexes for Footnote Detection ----------

# 1. Matches "[FN#1]", "[footnote]", etc. (Now allows leading spaces/tabs)
BRACKETED_FN_RE = re.compile(
    r'^\s*\(?\[\s*(?:fn|fn#|fn\.|footnote|footnote#)\s*#?\s*\d*[A-Za-z]*\s*\]',
    re.IGNORECASE
)

# 2. Matches [Footnote A: ...], [Footnote: ...] (Now allows leading spaces/tabs)
BRACKETED_FOOTNOTE_COLON_RE = re.compile(
    r'^\s*\[\s*(footnote|fn|foot note)\s*[A-Z0-9]*\s*:\s*.*?', 
    re.IGNORECASE | re.DOTALL
)

# 3. Matches generic numeric/alpha markers: "[1]", "[A]" (Now allows leading spaces/tabs)
BRACKETED_NUM_RE = re.compile(r'^\s*\(?\[\s*\d+[A-Za-z]*\s*\]', re.IGNORECASE)

# 4. Exclude 4-digit year markers like "[1874]"
BRACKETED_YEAR_RE = re.compile(r'^\s*\(?\[\s*\d{4}\s*\]')

# 5. Common word-start cues: "Note:", "Reference:" (Now allows leading spaces/tabs)
WORD_FOOTNOTE_RE = re.compile(r'^\s*(note|footnote|ref|reference)\b[:.\s]?', re.IGNORECASE)

# 6. Asterisk / symbol-based footnotes: "*", "†" (Now allows leading spaces/tabs)
SYMBOL_FN_RE = re.compile(r'^\s*[\*\u2020\u2713]\s+')

# ---------- STEP 6 ----------
def align_misaligned_paragraphs(input_folder: Path, output_folder: Path):

    if not input_folder.exists():
        print(f"❌ Input folder '{input_folder}' does not exist.")
        return

    output_folder.mkdir(exist_ok=True)

    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False

    print(f"\n🟩 Step 6: Aligning misaligned paragraphs + footnotes from '{input_folder}' → '{output_folder}'")

    try:
        for filename in os.listdir(input_folder):
            if not filename.lower().endswith((".docx", ".doc")):
                continue

            in_path = input_folder / filename
            out_path = output_folder / filename

            if out_path.exists():
                print(f"⏭️ Skipping {filename} (already processed).")
                continue

            print(f"📄 Processing: {filename}")
            abs_in = str(in_path.resolve())

            doc = None
            opened_from_temp = False
            temp_file_path = None

            try:
                try:
                    doc = word.Documents.Open(abs_in)
                except Exception:
                    tmp_dir = Path(tempfile.gettempdir())
                    temp_file_path = tmp_dir / filename
                    shutil.copy2(abs_in, temp_file_path)
                    doc = word.Documents.Open(str(temp_file_path))
                    opened_from_temp = True

                # ---------- MAIN PARAGRAPH LOOP ----------
                for para in doc.Paragraphs:
                    # Using Range.Text to preserve the original string including whitespace for regex
                    text_content = para.Range.Text or ""
                    
                    # Skip empty paragraphs
                    if not text_content.strip():
                        continue

                    # CONDITION 1: Misaligned block paragraphs (detected by indent)
                    left_indent_cm = para.Format.LeftIndent / 28.35
                    is_misaligned = left_indent_cm > MISALIGNED_THRESHOLD_CM

                    # CONDITION 2: Footnotes / NOTES detection (detected by content)
                    is_footnote = False
                    
                    # Check regexes against the original text (allowing for leading tabs/spaces)
                    if BRACKETED_YEAR_RE.match(text_content):
                        is_footnote = False
                    elif (BRACKETED_FOOTNOTE_COLON_RE.match(text_content) or 
                          BRACKETED_FN_RE.match(text_content) or 
                          BRACKETED_NUM_RE.match(text_content) or 
                          WORD_FOOTNOTE_RE.match(text_content) or 
                          SYMBOL_FN_RE.match(text_content)):
                        is_footnote = True
                    elif re.match(r'^\s*\d+\.\s+', text_content):
                        # Catch "1. " style footnotes if they are short
                        if len(text_content.strip()) < 200:
                            is_footnote = True

                    # APPLY ALIGNMENT FIX ONLY TO IDENTIFIED HEADINGS/FOOTNOTES
                    if is_misaligned or is_footnote:
                        try:
                            para.Format.LeftIndent = cm_to_points(LEFT_INDENT_CM)
                            para.Format.RightIndent = cm_to_points(RIGHT_INDENT_CM)
                            # Optional: ensure text is justified or left-aligned
                            para.Format.Alignment = 0 # 0 = wdAlignParagraphLeft
                        except Exception as e:
                            print(f"   ⚠️ Could not adjust indents: {e}")

                # ---------- SAVE ----------
                doc.SaveAs(str(out_path.resolve()))
                doc.Close(False)
                print(f"✅ Saved: {out_path}")

            except Exception as e:
                print(f"⚠️ Error processing {filename}: {e}")
                if doc: doc.Close(False)

            finally:
                if opened_from_temp and temp_file_path and temp_file_path.exists():
                    try: temp_file_path.unlink()
                    except: pass

    finally:
        try: word.Quit()
        except: pass
        pythoncom.CoUninitialize()

    print("\n🎉 Step 6 completed successfully!")


if __name__ == "__main__":
    # Ensure we are in the script directory
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    align_misaligned_paragraphs(INPUT_FOLDER, STEP5_OUTPUT)