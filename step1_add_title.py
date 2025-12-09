import os
import sys
import tempfile
import traceback
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml.ns import qn

# docxcompose is required for safe append
from docxcompose.composer import Composer

# Optional: pywin32 fallback (Word COM) for stubborn/corrupt files
try:
    import pythoncom
    import win32com.client as win32
    HAS_COM = True
except Exception:
    HAS_COM = False


# ====== CONFIG (change these defaults if you want) ======
DEFAULT_INPUT_FOLDER = Path.cwd() / "downloaded_docx"
DEFAULT_OUTPUT_FOLDER = Path.cwd() / "step2_output"
# =======================================================


def make_title_doc(title: str, subtitle: str | None, author: str | None, path_out: str):
    """
    Create and save a small docx that contains the title page exactly as you wanted.
    Uses Times New Roman and sizes you specified.
    """
    d = Document()
    d.add_paragraph("\n\n\n")

    def add_centered_run(par_text, size_pt=18, bold=False):
        p = d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(par_text)
        # best-effort: set Times New Roman for ascii/hAnsi/eastAsia slots
        try:
            run.font.name = "Times New Roman"
            rPr = run._element.rPr
            if rPr is None:
                rPr = run._element.get_or_add_rPr()
            rfonts = rPr.rFonts
            rfonts.set(qn('w:ascii'), "Times New Roman")
            rfonts.set(qn('w:hAnsi'), "Times New Roman")
            rfonts.set(qn('w:eastAsia'), "Times New Roman")
        except Exception:
            pass
        run.font.size = Pt(size_pt)
        run.bold = bold

    add_centered_run(title.upper(), size_pt=24, bold=True)
    if subtitle:
        d.add_paragraph()
        add_centered_run(subtitle.upper(), size_pt=18, bold=True)
    add_centered_run("BY", size_pt=18, bold=True)
    add_centered_run((author or "UNKNOWN AUTHOR").upper(), size_pt=18, bold=True)

    d.add_page_break()
    d.save(path_out)

from copy import deepcopy

def add_titlepage_preserve(original_path: str, output_path: str) -> bool:
    """
    Create a temporary title doc and then insert its XML elements at the start of the
    original document. Because we keep the original document's style definitions and
    only insert paragraph elements into its body, we avoid overwriting the original
    styles (so headings/fonts in the original are preserved).
    Returns True on success.
    """
    # try to extract metadata from original using python-docx (non-invasive)
    try:
        src = Document(original_path)
    except Exception as e:
        print(f"⚠️ python-docx failed to open {original_path}: {e}")
        return False

    title = subtitle = author = None
    for p in src.paragraphs[:80]:
        t = p.text.strip()
        if not t:
            continue
        tl = t.lower()
        if tl.startswith("title:"):
            title = t.split(":", 1)[1].strip()
        elif tl.startswith("subtitle:"):
            subtitle = t.split(":", 1)[1].strip()
        elif tl.startswith("author:"):
            author = t.split(":", 1)[1].strip()

    if title and not subtitle:
        if ":" in title:
            left, right = title.split(":", 1)
            if right.strip():
                title, subtitle = left.strip(), right.strip()
        else:
            if "—" in title:
                left, right = title.split("—", 1); title, subtitle = left.strip(), right.strip()
            elif " - " in title:
                left, right = title.split(" - ", 1); title, subtitle = left.strip(), right.strip()

    if not title:
        title = "UNTITLED WORK"
    if not author:
        author = "UNKNOWN AUTHOR"

    # create a temporary title document as you already do
    tmp_dir = tempfile.gettempdir()
    tmp_title_path = os.path.join(tmp_dir, f"__title_temp_{os.path.basename(original_path)}.docx")
    try:
        make_title_doc(title, subtitle, author, tmp_title_path)
    except Exception as e:
        print("❌ Failed to create title doc:", e)
        return False

    # Now insert the title doc's body elements at the start of the original document.
    try:
        # load both docs
        original_doc = Document(original_path)
        title_doc = Document(tmp_title_path)

        # copy each element from the title_doc body into the original_doc body, at the front
        original_body = original_doc.element.body
        title_elems = list(title_doc.element.body)  # paragraphs + last section/page-breaks etc

        # insert title elements in reverse order so their original order is preserved
        for elem in reversed(title_elems):
            original_body.insert(0, deepcopy(elem))

        # Save to output_path (don't overwrite original unless that's intended)
        original_doc.save(output_path)
        return True

    except Exception as e:
        print("⚠️ Inline-insert failed:", e)
        traceback.print_exc()
        # cleanup tmp title
        try:
            os.remove(tmp_title_path)
        except Exception:
            pass

        # If inline insert fails, fallback to your COM method if available
        if HAS_COM:
            print("ℹ️ Falling back to Word COM method...")
            try:
                ok = add_titlepage_via_word_com(original_path, output_path)
                return ok
            except Exception as e2:
                print("❌ COM fallback failed:", e2)
                return False
        else:
            print("⚠️ No COM available. As a last resort will try docxcompose (may change styles).")
            try:
                master = Document(tmp_title_path)
                composer = Composer(master)
                composer.append(Document(original_path))
                composer.save(output_path)
                return True
            except Exception as e3:
                print("❌ docxcompose fallback also failed:", e3)
                traceback.print_exc()
                return False
    finally:
        # ensure tmp title removed
        try:
            if os.path.exists(tmp_title_path):
                os.remove(tmp_title_path)
        except Exception:
            pass


def add_titlepage_via_word_com(original_path: str, output_path: str) -> bool:
    """
    Windows-only fallback: use Word COM to create the title page and InsertFile the original.
    This tends to preserve everything and can OpenAndRepair.
    """
    if not HAS_COM:
        print("❌ pywin32 is not available for COM fallback.")
        return False

    pythoncom.CoInitialize()
    word = None
    newdoc = None
    doc_orig = None
    try:
        word = win32.gencache.EnsureDispatch('Word.Application')
        word.Visible = False

        # Extract metadata quickly using python-docx (non-invasive)
        try:
            from docx import Document as DocxDocument
            src = DocxDocument(original_path)
            title = subtitle = author = None
            for p in src.paragraphs[:80]:
                t = p.text.strip()
                if not t: continue
                tl = t.lower()
                if tl.startswith("title:"):
                    title = t.split(":", 1)[1].strip()
                elif tl.startswith("subtitle:"):
                    subtitle = t.split(":", 1)[1].strip()
                elif tl.startswith("author:"):
                    author = t.split(":", 1)[1].strip()
            if title and not subtitle:
                if ":" in title:
                    left, right = title.split(":", 1)
                    if right.strip():
                        title, subtitle = left.strip(), right.strip()
            if not title: title = "UNTITLED WORK"
            if not author: author = "UNKNOWN AUTHOR"
        except Exception:
            title, subtitle, author = "UNTITLED WORK", None, "UNKNOWN AUTHOR"

        # Create blank doc and insert title page via Word
        newdoc = word.Documents.Add()
        rng = newdoc.Range(0, 0)
        rng.InsertAfter("\n\n\n")
        rng.Collapse(0)
        def insert_centered(text, bold=False, size=18):
            newdoc.Paragraphs.Add(rng)
            p = newdoc.Paragraphs(newdoc.Paragraphs.Count)
            p.Range.Text = text
            p.Range.Font.Name = "Times New Roman"
            try:
                p.Range.Font.Size = size
            except Exception:
                pass
            p.Range.Font.Bold = -1 if bold else 0
            p.Alignment = win32.constants.wdAlignParagraphCenter
            return p
        insert_centered(title.upper(), bold=True, size=24)
        if subtitle:
            insert_centered("", bold=False, size=12)
            insert_centered(subtitle.upper(), bold=True, size=18)
        insert_centered("BY", bold=True, size=18)
        insert_centered((author or "UNKNOWN AUTHOR").upper(), bold=True, size=18)
        newdoc.Content.InsertBreak(win32.constants.wdPageBreak)

        # Try InsertFile (preserves everything). If file is corrupt, InsertFile will raise,
        # in which case we try OpenAndRepair + copy/paste as another fallback.
        try:
            end_range = newdoc.Range(newdoc.Content.End - 1, newdoc.Content.End - 1)
            end_range.InsertFile(os.path.abspath(original_path))
        except Exception:
            # try OpenAndRepair and copy content
            try:
                doc_orig = word.Documents.Open(os.path.abspath(original_path),
                                               ConfirmConversions=False,
                                               ReadOnly=True,
                                               AddToRecentFiles=False,
                                               Visible=False,
                                               OpenAndRepair=True)
                doc_orig.Content.Copy()
                end_range = newdoc.Range(newdoc.Content.End - 1, newdoc.Content.End - 1)
                end_range.Paste()
            except Exception as e:
                print("⚠️ Word COM failed to InsertFile or OpenAndRepair:", e)
                raise

        # Save as docx (FileFormat=16)
        newdoc.SaveAs(os.path.abspath(output_path), FileFormat=16)
        return True

    except Exception as e:
        print("❌ Word COM error:", e)
        traceback.print_exc()
        return False
    finally:
        try:
            if doc_orig is not None:
                doc_orig.Close(False)
        except:
            pass
        try:
            if newdoc is not None:
                newdoc.Close(False)
        except:
            pass
        try:
            if word is not None:
                word.Quit()
        except:
            pass
        try:
            pythoncom.CoUninitialize()
        except:
            pass


def process_folder_safe(input_folder: str | Path, output_folder: str | Path):
    input_folder = Path(input_folder)
    output_folder = Path(output_folder)
    if not input_folder.exists() or not input_folder.is_dir():
        print(f"❌ Input folder not found: {input_folder}")
        return

    output_folder.mkdir(parents=True, exist_ok=True)

    docx_files = sorted([p for p in input_folder.iterdir() if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$")])
    if not docx_files:
        print("⚠️ No .docx files found in input folder.")
        return

    for src in docx_files:
        dst = output_folder / src.name
        print(f"\nProcessing {src.name} ...")
        # first try safe python-docx + docxcompose method
        ok = add_titlepage_preserve(str(src), str(dst))
        if ok:
            print("✅ Saved (docxcompose):", dst)
            continue

        # if that failed and we have COM available, try COM fallback
        if HAS_COM:
            print("ℹ️ Trying Word COM fallback (Insert/OpenAndRepair)...")
            ok2 = add_titlepage_via_word_com(str(src), str(dst))
            if ok2:
                print("✅ Saved (Word COM):", dst)
                continue
            else:
                print(f"❌ Both docxcompose and Word COM failed for {src.name}. Copying original for inspection.")
        else:
            print("⚠️ docxcompose failed and Word COM not available. Copying original for inspection.")

        # copy original to output so you have something to inspect
        try:
            import shutil
            shutil.copy2(src, output_folder / (src.stem + ".orig" + src.suffix))
            print("Copied original to output with .orig suffix for inspection.")
        except Exception as e:
            print("❌ Failed to copy original:", e)

    print("\nAll done. Outputs are in:", output_folder)


if __name__ == "__main__":
    # CLI: python add_titlepage_batch_safe.py [input_folder] [output_folder]
    if len(sys.argv) >= 3:
        inp = Path(sys.argv[1])
        outp = Path(sys.argv[2])
    else:
        inp = DEFAULT_INPUT_FOLDER
        outp = DEFAULT_OUTPUT_FOLDER

    print("Input folder:", inp)
    print("Output folder:", outp)
    process_folder_safe(inp, outp)
