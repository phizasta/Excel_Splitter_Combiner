from __future__ import annotations

import argparse
import glob
import os
from pathlib import Path


def combine_excels(
    input_dir: Path,
    pattern: str = "*.xls*",
    output: Path | None = None,
    sheet_name: str = "combined",
) -> Path:
    """
    Combine all Excel files matching `pattern` in `input_dir` into one workbook.

    Performance notes:
    - Uses a list + single `pd.concat` (avoids quadratic `DataFrame.append`).
    - Reads each source file once.
    """
    try:
        import pandas as pd
    except ModuleNotFoundError as e:  # pragma: no cover
        raise ModuleNotFoundError(
            "Missing dependency 'pandas'. Install with: pip install pandas openpyxl xlsxwriter"
        ) from e

    input_dir = input_dir.resolve()
    if output is None:
        output = input_dir / "combined.xlsx"
    else:
        output = output.resolve()

    files = sorted(
        (Path(p) for p in glob.glob(os.path.join(str(input_dir), pattern))),
        key=lambda p: p.name,
    )
    if not files:
        raise FileNotFoundError(f"No files matched {pattern!r} in {str(input_dir)!r}")

    frames: list[pd.DataFrame] = []
    for f in files:
        # Let pandas infer engine; keeps behavior compatible with .xls/.xlsx.
        frames.append(pd.read_excel(f))

    combined = pd.concat(frames, ignore_index=True, copy=False)
    combined.to_excel(output, sheet_name=sheet_name, index=False)
    return output


def main() -> int:
    parser = argparse.ArgumentParser(description="Combine multiple Excel files into one workbook.")
    parser.add_argument(
        "path",
        nargs="?",
        help="Path to any file in the directory to combine, or the directory itself.",
    )
    parser.add_argument("--pattern", default="*.xls*", help="Glob pattern to match input files.")
    parser.add_argument("--output", default=None, help="Output .xlsx path (default: <dir>/combined.xlsx).")
    parser.add_argument("--sheet-name", default="combined", help="Sheet name for the combined output.")
    args = parser.parse_args()

    # Backward compatible with the old interactive prompt if no CLI arg passed.
    user_path = args.path or input("File Path (file or directory): ").strip()
    p = Path(user_path)
    input_dir = p if p.is_dir() else p.parent
    output = Path(args.output) if args.output else None

    out = combine_excels(input_dir=input_dir, pattern=args.pattern, output=output, sheet_name=args.sheet_name)
    print(f"Completed: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())