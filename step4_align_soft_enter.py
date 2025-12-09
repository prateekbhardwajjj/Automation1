import os
import shutil
import tempfile
import win32com.client as win32
import pythoncom
from pathlib import Path

# ---------- CONFIG ----------
INPUT_FOLDER = Path("final_output1")
STEP4_OUTPUT = Path("output_step4")

LEFT_INDENT_CM = 1.27
RIGHT_INDENT_CM = 1.0

def cm_to_points(cm):
    return cm * 28.35

# ---------- STEP 4: Fix soft-enter paragraphs (robust open) ----------
def align_soft_enter_paragraphs(input_folder: Path, output_folder: Path):
    # check input exists
    if not input_folder.exists() or not input_folder.is_dir():
        print(f"❌ Input folder '{input_folder}' doesn't exist or is not a directory. Exiting.")
        return

    output_folder.mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    print(f"\n🟦 Step 4: Aligning soft-enter paragraphs from '{input_folder}' → '{output_folder}'")

    try:
        for filename in os.listdir(input_folder):
            if not filename.lower().endswith((".docx", ".doc")):
                continue

            in_path = input_folder / filename
            out_path = output_folder / filename

            # === SKIP IF ALREADY PROCESSED ===
            if out_path.exists():
                print(f"⏭️ Skipping {filename} (already processed).")
                continue

            # Ensure absolute path and print diagnostic info
            abs_in = str(in_path.resolve())
            exists = in_path.exists()
            size = None
            try:
                size = in_path.stat().st_size
            except Exception:
                size = None

            print(f"\n   Opening: {filename}")
            print(f"      → abs path: {abs_in}")
            print(f"      → exists: {exists}, size: {size}")

            if not exists:
                print(f"❌ File not found on disk: {abs_in} -- skipping.")
                continue

            if size is None or size == 0:
                print(f"⚠️ File appears empty or is a placeholder (size={size}). This may be an OneDrive online-only file. Please sync it locally and retry. Skipping.")
                continue

            doc = None
            opened_from_temp = False
            temp_file_path = None

            try:
                # Attempt to open file directly (absolute path)
                try:
                    doc = word.Documents.Open(abs_in)
                except Exception as e_open:
                    # If opening failed, try copying to a short temp path and open that
                    print(f"   ⚠️ Word failed to open original file. Attempting to copy to temp and open that. Error: {e_open}")
                    tmp_dir = Path(tempfile.gettempdir())
                    # ensure a short filename in temp
                    safe_temp_name = filename
                    # create temp path
                    temp_file_path = tmp_dir / safe_temp_name
                    try:
                        shutil.copy2(abs_in, temp_file_path)
                        opened_from_temp = True
                        print(f"   → Copied to temp: {temp_file_path}")
                        doc = word.Documents.Open(str(temp_file_path))
                    except Exception as e_temp:
                        print(f"   ❌ Failed to open from temp copy: {e_temp}. Skipping this file.")
                        # cleanup temp if created
                        try:
                            if temp_file_path and temp_file_path.exists():
                                temp_file_path.unlink()
                        except:
                            pass
                        continue

                # If doc opened successfully, process paragraphs
                for para in doc.Paragraphs:
                    text = para.Range.Text
                    if "\v" in text:  # soft enter
                        para.Format.LeftIndent = cm_to_points(LEFT_INDENT_CM)
                        para.Format.RightIndent = cm_to_points(RIGHT_INDENT_CM)
                        para.Format.Alignment = 0

                # Save to output path (absolute)
                out_path_abs = str(out_path.resolve())
                doc.SaveAs(out_path_abs)
                doc.Close(False)
                print(f"   ✅ Saved: {out_path_abs}")

            except Exception as e:
                print(f"   ⚠️ Error processing {filename}: {e}")
                try:
                    if doc is not None:
                        doc.Close(False)
                except:
                    pass
            finally:
                # ensure temp cleanup
                if opened_from_temp and temp_file_path:
                    try:
                        if temp_file_path.exists():
                            temp_file_path.unlink()
                            # print(f"   → Removed temp file: {temp_file_path}")
                    except Exception:
                        pass

    finally:
        try:
            word.Quit()
        except:
            pass
        try:
            pythoncom.CoUninitialize()
        except:
            pass

    print("Step 4 completed successfully.")

if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    print("Working directory:", os.getcwd())

    align_soft_enter_paragraphs(INPUT_FOLDER, STEP4_OUTPUT)
    print("\n🎉 Step 4 completed successfully!")
