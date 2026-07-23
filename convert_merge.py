import sys
import subprocess
import tempfile
import shutil
from pathlib import Path
from dotenv import load_dotenv
import os

load_dotenv()

INPUT_PATH  = os.getenv("INPUT_PATH")
OUTPUT_PATH = os.getenv("OUTPUT_PATH")

if not INPUT_PATH or not OUTPUT_PATH:
    print("[ERROR] INPUT_PATH and OUTPUT_PATH must be set in .env")
    sys.exit(1)


# ── Whole-workbook converters ──────────────────────────────────────────────────

def _merge_windows(src: str, dest: str):
    import win32com.client

    tmp_dir  = Path(tempfile.mkdtemp())
    tmp_file = tmp_dir / Path(src).name
    with open(src, "rb") as f_in, open(tmp_file, "wb") as f_out:
        f_out.write(f_in.read())

    subprocess.run(
        ["powershell", "-Command", f'Unblock-File -Path "{tmp_file}"'],
        capture_output=True
    )

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(str(tmp_file), UpdateLinks=0, ReadOnly=True)

        if wb is None:
            for pvw in excel.ProtectedViewWindows:
                wb = pvw.Edit()
                break

        if wb is None:
            raise RuntimeError(f"Could not open file (possibly corrupt or password-protected): {src}")

        wb.ExportAsFixedFormat(0, dest)  # export all sheets as one PDF
        wb.Close(False)

    finally:
        excel.Quit()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _merge_macos(src: str, dest: str):
    try:
        script = f'''
        tell application "Microsoft Excel"
            open "{src}"
            set wb to active workbook
            save as wb filename "{dest}" file format PDF file format
            close wb saving no
        end tell
        '''
        subprocess.run(["osascript", "-e", script], check=True)

    except Exception:
        _merge_libreoffice(src, dest)


def _merge_libreoffice(src: str, dest: str):
    output_dir = str(Path(dest).parent)
    stem       = Path(dest).stem

    tmp_dir = Path(tempfile.mkdtemp())
    try:
        result = subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf",
             "--outdir", str(tmp_dir), src],
            capture_output=True, text=True
        )

        if result.returncode == 0:
            converted = tmp_dir / (Path(src).stem + ".pdf")
            shutil.move(str(converted), dest)
        else:
            raise RuntimeError(f"LibreOffice failed: {result.stderr}")

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


# ── Main file handler ──────────────────────────────────────────────────────────

def excel_to_pdf(src: str, output_dir: str):
    src_path   = Path(src).resolve()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    dest = str(output_dir / f"{src_path.stem}.pdf")  # output/p1/filename.pdf

    try:
        if sys.platform == "win32":
            _merge_windows(str(src_path), dest)
        elif sys.platform == "darwin":
            _merge_macos(str(src_path), dest)
        else:
            _merge_libreoffice(str(src_path), dest)

        return {"file": src_path.name, "status": "success", "output": dest}

    except Exception as e:
        return {"file": src_path.name, "status": "failed", "error": str(e)}


# ── Batch converter ────────────────────────────────────────────────────────────

def convert_multiple(sources, output_dir: str):
    input_root = None

    if isinstance(sources, str) and Path(sources).is_dir():
        input_root = Path(sources).resolve()
        files = list(input_root.rglob("*.xlsx")) + list(input_root.rglob("*.xls"))
    else:
        files = [Path(f) for f in sources]

    if not files:
        print("No Excel files found.")
        return

    print(f"Found {len(files)} file(s)...\n")

    all_results = []

    for f in files:
        if input_root:
            relative_subdir = f.parent.relative_to(input_root)
            file_output_dir = str(Path(output_dir) / relative_subdir)
        else:
            file_output_dir = output_dir

        result = excel_to_pdf(str(f), file_output_dir)
        all_results.append(result)

        icon = "✓" if result["status"] == "success" else "✗"
        print(f"{icon} {result['file']}")
        if result["status"] == "failed":
            print(f"   Error: {result['error']}")

    total_success = sum(1 for r in all_results if r["status"] == "success")
    total_failed  = sum(1 for r in all_results if r["status"] == "failed")

    print(f"\n{'─' * 40}")
    print(f"Done: {total_success} PDFs created, {total_failed} failed")

    return all_results


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print(f"Input  : {INPUT_PATH}")
    print(f"Output : {OUTPUT_PATH}\n")

    convert_multiple(INPUT_PATH, OUTPUT_PATH)
