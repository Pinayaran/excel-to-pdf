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
LAYOUT      = os.getenv("LAYOUT", "P").upper()  # default Portrait if not set

if not INPUT_PATH or not OUTPUT_PATH:
    print("[ERROR] INPUT_PATH and OUTPUT_PATH must be set in .env")
    sys.exit(1)

if LAYOUT not in ("L", "P"):
    print("[ERROR] LAYOUT must be L (Landscape) or P (Portrait) in .env")
    sys.exit(1)

# xlPortrait = 1, xlLandscape = 2
ORIENTATION = 2 if LAYOUT == "L" else 1


# ── Per-sheet converters ───────────────────────────────────────────────────────

def _sheets_windows(src: str, output_dir: Path, stem: str):
    import win32com.client

    tmp_dir  = Path(tempfile.mkdtemp())
    tmp_file = tmp_dir / Path(src).name
    with open(src, "rb") as f_in, open(tmp_file, "wb") as f_out:
        f_out.write(f_in.read())

    # Remove Zone.Identifier ADS — OneDrive re-stamps it even after raw byte copy
    subprocess.run(
        ["powershell", "-Command", f'Unblock-File -Path "{tmp_file}"'],
        capture_output=True
    )

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(str(tmp_file), UpdateLinks=0, ReadOnly=False)

        if wb is None:
            for pvw in excel.ProtectedViewWindows:
                wb = pvw.Edit()
                break

        if wb is None:
            raise RuntimeError(f"Could not open file (possibly corrupt or password-protected): {src}")

        results = []
        for sheet in wb.Sheets:
            safe_name = _safe_name(sheet.Name)
            dest = str(output_dir / f"{stem}_{safe_name}.pdf")
            try:
                sheet.PageSetup.Orientation = ORIENTATION  # set L or P before export
                sheet.ExportAsFixedFormat(0, dest)
                results.append({"sheet": sheet.Name, "status": "success", "output": dest})
            except Exception as e:
                results.append({"sheet": sheet.Name, "status": "failed", "error": str(e)})

        wb.Close(False)
        return results

    finally:
        excel.Quit()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _sheets_macos(src: str, output_dir: Path, stem: str):
    orientation_code = 2 if LAYOUT == "L" else 1  # 1=portrait, 2=landscape in Excel VBA

    try:
        import openpyxl
        wb_data = openpyxl.load_workbook(src, read_only=True)
        sheet_names = wb_data.sheetnames
        wb_data.close()

        results = []
        for name in sheet_names:
            safe_name = _safe_name(name)
            dest = str(output_dir / f"{stem}_{safe_name}.pdf")
            script = f'''
            tell application "Microsoft Excel"
                open "{src}"
                set wb to active workbook
                set ws to sheet "{name}" of wb
                activate object ws
                set orientation of page setup of ws to {orientation_code}
                save as wb filename "{dest}" file format PDF file format
                close wb saving no
            end tell
            '''
            try:
                subprocess.run(["osascript", "-e", script], check=True)
                results.append({"sheet": name, "status": "success", "output": dest})
            except Exception as e:
                results.append({"sheet": name, "status": "failed", "error": str(e)})

        return results

    except Exception:
        return _sheets_libreoffice(src, output_dir, stem)


def _sheets_libreoffice(src: str, output_dir: Path, stem: str):
    import openpyxl

    wb = openpyxl.load_workbook(src)
    results = []
    tmp_dir = Path(tempfile.mkdtemp())

    try:
        for sheet_name in wb.sheetnames:
            safe_name = _safe_name(sheet_name)
            dest = output_dir / f"{stem}_{safe_name}.pdf"

            tmp_wb = openpyxl.Workbook()
            tmp_ws = tmp_wb.active
            tmp_ws.title = sheet_name

            # set orientation on the temp sheet before saving
            tmp_ws.page_setup.orientation = "landscape" if LAYOUT == "L" else "portrait"

            for row in wb[sheet_name].iter_rows(values_only=True):
                tmp_ws.append([cell if cell is not None else "" for cell in row])

            tmp_file = tmp_dir / f"{safe_name}.xlsx"
            tmp_wb.save(str(tmp_file))

            result = subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf",
                 "--outdir", str(tmp_dir), str(tmp_file)],
                capture_output=True, text=True
            )

            if result.returncode == 0:
                shutil.move(str(tmp_dir / f"{safe_name}.pdf"), str(dest))
                results.append({"sheet": sheet_name, "status": "success", "output": str(dest)})
            else:
                results.append({"sheet": sheet_name, "status": "failed", "error": result.stderr})

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        wb.close()

    return results


# ── Main file handler ──────────────────────────────────────────────────────────

def excel_sheets_to_pdf(src: str, output_dir: str) -> list:
    src_path = Path(src).resolve()
    file_dir = Path(output_dir).resolve()
    file_dir.mkdir(parents=True, exist_ok=True)

    if sys.platform == "win32":
        return _sheets_windows(str(src_path), file_dir, src_path.stem)
    elif sys.platform == "darwin":
        return _sheets_macos(str(src_path), file_dir, src_path.stem)
    else:
        return _sheets_libreoffice(str(src_path), file_dir, src_path.stem)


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
    print(f"Layout : {'Landscape' if LAYOUT == 'L' else 'Portrait'}\n")

    all_results = {}

    for f in files:
        if input_root:
            relative_subdir = f.parent.relative_to(input_root)
            file_output_dir = str(Path(output_dir) / relative_subdir)
        else:
            file_output_dir = output_dir

        sheet_results = excel_sheets_to_pdf(str(f), file_output_dir)
        all_results[f.name] = sheet_results

        print(f"📄 {f.name} — {len(sheet_results)} tab(s)")
        for r in sheet_results:
            icon = "✓" if r["status"] == "success" else "✗"
            print(f"   {icon} {r['sheet']}")
            if r["status"] == "failed":
                print(f"      Error: {r['error']}")

    total_success = sum(1 for sheets in all_results.values() for r in sheets if r["status"] == "success")
    total_failed  = sum(1 for sheets in all_results.values() for r in sheets if r["status"] == "failed")

    print(f"\n{'─' * 40}")
    print(f"Done: {total_success} PDFs created, {total_failed} failed")

    return all_results


# ── Helpers ────────────────────────────────────────────────────────────────────

def _safe_name(name: str) -> str:
    for ch in r'\/:*?"<>|':
        name = name.replace(ch, "_")
    return name.strip()


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print(f"Input  : {INPUT_PATH}")
    print(f"Output : {OUTPUT_PATH}")
    print(f"Layout : {'Landscape' if LAYOUT == 'L' else 'Portrait'}\n")

    convert_multiple(INPUT_PATH, OUTPUT_PATH)
