from __future__ import annotations

import argparse
import os
import re
from pathlib import Path


def _safe_sheet_name(name: object, used: set[str]) -> str:
    """
    Excel sheet names max 31 chars and cannot contain: : \\ / ? * [ ]
    """
    s = str(name)
    s = re.sub(r"[:\\/?*\[\]]", "_", s).strip()
    if not s:
        s = "sheet"
    s = s[:31]
    base = s
    n = 1
    while s in used:
        suffix = f"_{n}"
        s = (base[: 31 - len(suffix)] + suffix)[:31]
        n += 1
    used.add(s)
    return s


def split_to_files(df, col: str, output_dir: Path) -> None:
    """
    Write one .xlsx per distinct value in `col`.

    Performance notes:
    - Uses groupby to avoid re-filtering the entire DataFrame for each key.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    for key, group in df.groupby(col, sort=False, dropna=False):
        out_path = output_dir / f"{key}.xlsx"
        # xlsxwriter is usually faster for creating new files.
        group.to_excel(out_path, sheet_name="data", index=False, engine="xlsxwriter")


def split_to_sheets(df, col: str, output_path: Path) -> None:
    """
    Write one sheet per distinct value in `col` into a single workbook.

    Performance notes:
    - Writes the workbook once (old version rewrote it len(cols) times).
    - Uses groupby to avoid O(n*k) filtering.
    """
    used_names: set[str] = set()
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        for key, group in df.groupby(col, sort=False, dropna=False):
            sheet = _safe_sheet_name(key, used_names)
            group.to_excel(writer, sheet_name=sheet, index=False)


def main() -> int:
    parser = argparse.ArgumentParser(description="Split an Excel file into multiple sheets or files.")
    parser.add_argument("file", nargs="?", help="Input Excel file path.")
    parser.add_argument("--column", default=None, help="Column to split by.")
    parser.add_argument(
        "--mode",
        choices=("sheets", "files"),
        default=None,
        help="Split into one workbook with many sheets, or many workbooks.",
    )
    parser.add_argument(
        "--output",
        default=None,
        help="Output path. For sheets: output .xlsx file. For files: output directory.",
    )
    args = parser.parse_args()

    try:
        import pandas as pd
    except ModuleNotFoundError as e:  # pragma: no cover
        raise ModuleNotFoundError(
            "Missing dependency 'pandas'. Install with: pip install pandas openpyxl xlsxwriter"
        ) from e

    # Backward compatible interactive prompts if args omitted.
    in_file = args.file or input("File Path: ").strip()
    df = pd.read_excel(in_file)
    colpick = args.column or input("Select Column: ").strip()
    if colpick not in df.columns:
        raise KeyError(f"Column {colpick!r} not found. Available: {list(df.columns)!r}")

    # Compute preview values without building an unordered set (keeps stable order).
    # This is for UX only; processing uses groupby.
    preview = df[colpick].drop_duplicates().astype(str).tolist()
    print(
        "Your data will split based on these values {} and create {} files or sheets based on next selection.".format(
            ", ".join(preview[:50]) + (" ..." if len(preview) > 50 else ""),
            len(preview),
        )
    )

    mode = args.mode
    if mode is None:
        while True:
            x = input('If you are ready to proceed type "Y". Hit "N" to exit: ').strip().lower()
            if x == "n":
                print("\nThanks for using this program.")
                return 0
            if x == "y":
                break
        while True:
            s = input("Split into different Sheets or Files (S/F): ").strip().lower()
            if s in ("s", "f"):
                mode = "sheets" if s == "s" else "files"
                break

    pth = Path(os.path.dirname(in_file) or ".").resolve()
    base = Path(in_file).stem

    if mode == "files":
        out_dir = Path(args.output).resolve() if args.output else (pth / f"{base}_split")
        split_to_files(df, colpick, out_dir)
        print(f"\nCompleted: wrote files to {out_dir}")
    else:
        out_path = Path(args.output).resolve() if args.output else (pth / f"{base}_split.xlsx")
        split_to_sheets(df, colpick, out_path)
        print(f"\nCompleted: wrote workbook {out_path}")

    print("Thanks for using this program.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
