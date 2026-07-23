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
    sys.exit(1)  # stop the program immediately with error code 1


# ── Per-sheet converters ───────────────────────────────────────────────────────

def _sheets_windows(src: str, output_dir: Path, stem: str):
    # stem = filename without extension (e.g. "report" from "report.xlsx")
    import win32com.client # lets Python talk to Microsoft Excel via Windows COM

    # Write raw bytes to temp file — avoids copying Zone.Identifier (MOTW)
    # which causes Excel to open in Protected View even from temp folder
    tmp_dir = Path(tempfile.mkdtemp())
    tmp_file = tmp_dir / Path(src).name

    with open(src, "rb") as f_in, open(tmp_file, "wb") as f_out:
        f_out.write(f_in.read())

    # Remove Zone.Identifier ADS — OneDrive re-stamps it even after raw byte copy
    subprocess.run(
        ["powershell", "-Command", f'Unblock-File -Path "{tmp_file}"'],
        capture_output=True
    )

    excel = win32com.client.Dispatch("Excel.Application") #launch exel
    excel.Visible = False           # hide Excel window from screen
    excel.DisplayAlerts = False     # suppress Excel pop-up dialogs

    try:
        wb = excel.Workbooks.Open(str(tmp_file), UpdateLinks=0, ReadOnly=True)

        if wb is None: #when it in the protect view
            for pvw in excel.ProtectedViewWindows:
                wb = pvw.Edit()  # promote it to a normal editable workbook
                break

        if wb is None:
            raise RuntimeError(f"Could not open file (possibly corrupt or password-protected): {src}")

        results = []
        for sheet in wb.Sheets:
            safe_name = _safe_name(sheet.Name)
            dest = str(output_dir / f"{stem}_{safe_name}.pdf")
            try:
                sheet.ExportAsFixedFormat(0, dest) # 0 = PDF format
                results.append({"sheet": sheet.Name, "status": "success", "output": dest})
            except Exception as e:
                results.append({"sheet": sheet.Name, "status": "failed", "error": str(e)})

        wb.Close(False) # close workbook, False = don't save changes
        return results

    finally:
        excel.Quit()    # always close Excel even if an error occurred
        shutil.rmtree(tmp_dir, ignore_errors=True) 


def _sheets_macos(src: str, output_dir: Path, stem: str):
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
                open "{src}"                        # open the Excel file
                set wb to active workbook           # grab the opened workbook
                set ws to sheet "{name}" of wb      # select this specific tab
                activate object ws                  # make it the active sheet
                save as wb filename "{dest}" file format PDF file format  # export as PDF
                close wb saving no                  # close without saving
            end tell
            '''
            # this is AppleScript — macOS scripting language that controls apps
            try:
                subprocess.run(["osascript", "-e", script], check=True)
                results.append({"sheet": name, "status": "success", "output": dest})
            except Exception as e:
                results.append({"sheet": name, "status": "failed", "error": str(e)})

        return results

    except Exception:
        return _sheets_libreoffice(src, output_dir, stem)

#for linux ans macOS that doesn't have exel
def _sheets_libreoffice(src: str, output_dir: Path, stem: str):
    import openpyxl

    wb = openpyxl.load_workbook(src)
    results = []
    tmp_dir = Path(tempfile.mkdtemp())

    try:
        for sheet_name in wb.sheetnames:
            safe_name = _safe_name(sheet_name)
            dest = output_dir / f"{stem}_{safe_name}.pdf"

            tmp_wb = openpyxl.Workbook()        # create a brand new empty workbook
            tmp_ws = tmp_wb.active              # get its only sheet
            tmp_ws.title = sheet_name           # rename it to match the original tab

            for row in wb[sheet_name].iter_rows(values_only=True):
                tmp_ws.append([cell if cell is not None else "" for cell in row])
            # copy every row from the original sheet into the temp workbook
            # values_only=True = get cell values, not formula objects
            # None cells become "" to avoid errors

            tmp_file = tmp_dir / f"{safe_name}.xlsx"
            tmp_wb.save(str(tmp_file))

            result = subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf",
                 "--outdir", str(tmp_dir), str(tmp_file)],
                capture_output=True, text=True
            )

            if result.returncode == 0: # 0 = success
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
        # rglob() finds files recursively inside all subfolders
    else:
        files = [Path(f) for f in sources]

    if not files:
        print("No Excel files found.")
        return

    print(f"Found {len(files)} file(s)...\n")

    all_results = {}  # dictionary: filename → list of sheet results

    for f in files:
        if input_root:
            # mirror subfolder structure: input/p1/file.xlsx → output/p1/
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
    print(f"Output : {OUTPUT_PATH}\n")

    convert_multiple(INPUT_PATH, OUTPUT_PATH)
