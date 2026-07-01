from __future__ import annotations

from pathlib import Path
import shutil

from openpyxl import load_workbook


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    workbook_path = base_dir / WORKBOOK_NAME
    backup_path = base_dir / "Housing Market Dashboard pre_excel_normalize_backup.xlsx"
    temp_path = base_dir / "Housing Market Dashboard normalized.xlsx"

    shutil.copy2(workbook_path, backup_path)
    wb = load_workbook(workbook_path)
    wb.save(temp_path)

    # Validate the normalized file can be read before replacing the main workbook.
    check = load_workbook(temp_path, read_only=True, data_only=True)
    print(f"Normalized workbook sheets: {len(check.sheetnames)}")
    print(f"First sheet: {check.sheetnames[0]}; last sheet: {check.sheetnames[-1]}")
    check.close()

    shutil.copy2(temp_path, workbook_path)
    temp_path.unlink()
    print(f"Replaced {workbook_path.name} with openpyxl-normalized workbook.")
    print(f"Backup retained: {backup_path.name}")


if __name__ == "__main__":
    main()
