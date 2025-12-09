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

# ---------- Regexes for footnote detection ----------
# Matches "[FN#1]", "[FN 1]", "[FN.1]", "[Footnote 1]" (paragraph-start only)
BRACKETED_FN_RE = re.compile(
    r'^\(?\[\s*(?:fn|fn#|fn\.|footnote|footnote#)\s*#?\s*\d+[A-Za-z]*\s*\]',
    re.IGNORECASE
)

# Detect: [Footnote 1: ...], [Footnote: ...], [FN 1: ...], etc.
BRACKETED_FOOTNOTE_COLON_RE = re.compile(
    r'^\[\s*(footnote|fn|foot note)\s*\d*\s*:\s*.*?\]',
    re.IGNORECASE | re.DOTALL
)

# Matches generic numeric/alpha bracketed markers at start: "[1]", "[29b]", "[A]"
BRACKETED_NUM_RE = re.compile(r'^\(?\[\s*\d+[A-Za-z]*\s*\]', re.IGNORECASE)

# Exclude 4-digit year markers like "[1874]" at start
BRACKETED_YEAR_RE = re.compile(r'^\(?\[\s*\d{4}\s*\]')

# Common word-start footnote cues (paragraph-start): "Note:", "Footnote:", "Reference:"
WORD_FOOTNOTE_RE = re.compile(r'^(note|footnote|ref|reference)\b[:.\s]?', re.IGNORECASE)

# Asterisk / symbol-based footnotes when they start the paragraph: "*", "†", etc.
SYMBOL_FN_RE = re.compile(r'^[\*\u2020\u2713]\s+')  # include dagger U+2020 and checkmark as example


# ---------- STEP 5 ----------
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

            # Skip already processed
            if out_path.exists():
                print(f"⏭️ Skipping {filename} (already processed).")
                continue

            print(f"\n📄 Processing: {filename}")

            abs_in = str(in_path.resolve())

            # Check placeholder files
            if not in_path.exists():
                print(f"❌ File missing: {abs_in}")
                continue

            size = in_path.stat().st_size
            if size == 0:
                print(f"⚠️ Placeholder file detected (size=0). Sync OneDrive first. Skipping.")
                continue

            doc = None
            opened_from_temp = False
            temp_file_path = None

            try:
                try:
                    doc = word.Documents.Open(abs_in)
                except Exception as e_open:
                    print(f"⚠️ Word failed to open file. Trying temp copy. Error: {e_open}")
                    tmp_dir = Path(tempfile.gettempdir())
                    temp_file_path = tmp_dir / filename
                    shutil.copy2(abs_in, temp_file_path)

                    doc = word.Documents.Open(str(temp_file_path))
                    opened_from_temp = True
                    print(f"→ Opened temp copy: {temp_file_path}")

                # ---------- MAIN PARAGRAPH LOOP ----------
                for para in doc.Paragraphs:
                    # Raw paragraph text
                    text = para.Range.Text or ""
                    stripped = text.strip()

                    # ------------------------------
                    # CONDITION 1: Misaligned block paragraphs (existing behavior)
                    # ------------------------------
                    left_indent_cm = para.Format.LeftIndent / 28.35
                    is_misaligned = left_indent_cm > MISALIGNED_THRESHOLD_CM

                    # ------------------------------
                    # CONDITION 2: Footnotes / NOTES detection (enhanced)
                    # Only consider paragraph-start markers — inline references won't match.
                    # ------------------------------
                    is_footnote = False
                    if stripped:
                        # Avoid treating simple years like [1874] as footnotes
                        if BRACKETED_YEAR_RE.match(stripped):
                            is_footnote = False

                        else:
                            
                            if BRACKETED_FOOTNOTE_COLON_RE.match(stripped):
                                is_footnote = True 
                            
                            elif BRACKETED_FN_RE.match(stripped):
                                is_footnote = True

                            # 2) bracketed numeric markers like [1], [29b], [A]
                            elif BRACKETED_NUM_RE.match(stripped):
                                is_footnote = True

                            # 3) word-based starts like "Note:", "Footnote:", "Reference:"
                            elif WORD_FOOTNOTE_RE.match(stripped):
                                is_footnote = True

                            # 4) symbol-based starts: "* text", "† text" at paragraph start
                            elif SYMBOL_FN_RE.match(stripped):
                                is_footnote = True

                            # 5) numbered-list style at start e.g. "1. " (treat as footnote if single-number + period)
                            elif re.match(r'^\d+\.\s+', stripped):
                                # Add extra guard: treat as footnote only if the paragraph is relatively short
                                # (helps avoid capturing numbered lists that are normal body text)
                                if len(stripped) < 200:
                                    is_footnote = True

                    # ------------------------------
                    # APPLY ALIGNMENT FIX if either condition true
                    # ------------------------------
                    if is_misaligned or is_footnote:
                        try:
                            para.Format.LeftIndent = cm_to_points(LEFT_INDENT_CM)
                            para.Format.RightIndent = cm_to_points(RIGHT_INDENT_CM)
                        except Exception as e:
                            # protect against unexpected Word COM errors
                            print(f"   ⚠️ Could not adjust indents for a paragraph: {e}")

                # ---------- SAVE ----------
                doc.SaveAs(str(out_path.resolve()))
                doc.Close(False)
                print(f"✅ Saved: {out_path}")

            except Exception as e:
                print(f"⚠️ Error processing {filename}: {e}")
                try:
                    if doc:
                        doc.Close(False)
                except:
                    pass

            finally:
                if opened_from_temp and temp_file_path and temp_file_path.exists():
                    try:
                        temp_file_path.unlink()
                    except:
                        pass

    finally:
        try:
            word.Quit()
        except:
            pass
        pythoncom.CoUninitialize()

    print("\n🎉 Step 6 completed successfully!")


if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    align_misaligned_paragraphs(INPUT_FOLDER, STEP5_OUTPUT)
