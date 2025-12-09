import os
import shutil
import tempfile
import win32com.client as win32
import pythoncom
from pathlib import Path

# ---------- CONFIG ----------
INPUT_FOLDER = Path("output_step4")
STEP5_OUTPUT = Path("output_step5")

LEFT_INDENT_CM = 1.27
RIGHT_INDENT_CM = 1.0
MISALIGNED_THRESHOLD_CM = 1.4

def cm_to_points(cm):
    return cm * 28.35

# ---------- STEP 5 ----------
def align_misaligned_paragraphs(input_folder: Path, output_folder: Path):

    if not input_folder.exists():
        print(f"❌ Input folder '{input_folder}' does not exist.")
        return

    output_folder.mkdir(exist_ok=True)

    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False

    print(f"\n🟩 Step 5: Aligning misaligned paragraphs from '{input_folder}' → '{output_folder}'")

    try:
        for filename in os.listdir(input_folder):

            if not filename.lower().endswith((".docx", ".doc")):
                continue

            in_path = input_folder / filename
            out_path = output_folder / filename

            # skip already processed
            if out_path.exists():
                print(f"⏭️ Skipping {filename} (already processed).")
                continue

            print(f"\n📄 Processing: {filename}")

            abs_in = str(in_path.resolve())

            # check placeholder / size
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

                # now process paragraphs
                for para in doc.Paragraphs:
                    left_indent_cm = para.Format.LeftIndent / 28.35
                    if left_indent_cm > MISALIGNED_THRESHOLD_CM:
                        para.Format.LeftIndent = cm_to_points(LEFT_INDENT_CM)
                        para.Format.RightIndent = cm_to_points(RIGHT_INDENT_CM)

                # save final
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
        try: word.Quit()
        except: pass
        pythoncom.CoUninitialize()

    print("\n🎉 Step 5 completed successfully!")

if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    align_misaligned_paragraphs(INPUT_FOLDER, STEP5_OUTPUT)
