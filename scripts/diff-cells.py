"""按单元格比较两次运行的输出，列出差异行与前几处差异单元格。

用法：uv run -q --with openpyxl python -I scripts/diff-cells.py <旧运行根目录> <新运行根目录> [每个文件最多列出的行数，默认5]
先用 scripts/compare-outputs.sh 找出不一致的文件，再用本脚本看具体单元格。
"""
import itertools
import sys
from pathlib import Path

import openpyxl

old_root, new_root = Path(sys.argv[1]), Path(sys.argv[2])
limit = int(sys.argv[3]) if len(sys.argv) > 3 else 5

for folder in ("国补明细", "国补报表"):
    old_dir, new_dir = old_root / folder, new_root / folder
    old_names = {p.name for p in old_dir.glob("*.xlsx")} if old_dir.is_dir() else set()
    new_names = {p.name for p in new_dir.glob("*.xlsx")} if new_dir.is_dir() else set()
    for name in sorted(old_names - new_names):
        print(f"{folder}/{name}：仅旧运行存在")
    for name in sorted(new_names - old_names):
        print(f"{folder}/{name}：仅新运行存在")
    for name in sorted(old_names & new_names):
        old_file, new_file = old_dir / name, new_dir / name
        old_book = openpyxl.load_workbook(old_file, read_only=True)
        new_book = openpyxl.load_workbook(new_file, read_only=True)
        try:
            changed, shown = 0, []
            if old_book.sheetnames != new_book.sheetnames:
                shown.append(f"  工作表 {old_book.sheetnames} → {new_book.sheetnames}")
            # 按名称配对，避免插入、删除或调序后错位比较。
            common = [sheet for sheet in old_book.sheetnames if sheet in new_book.sheetnames]
            for old_sheet, new_sheet in ((old_book[n], new_book[n]) for n in common):
                old_rows = list(old_sheet.iter_rows(values_only=True))
                new_rows = list(new_sheet.iter_rows(values_only=True))
                if len(old_rows) != len(new_rows):
                    shown.append(
                        f"  [{old_sheet.title}] 行数 {len(old_rows)} → {len(new_rows)}"
                    )
                for index, (old_row, new_row) in enumerate(zip(old_rows, new_rows), start=1):
                    if old_row == new_row:
                        continue
                    changed += 1
                    if len(shown) < limit:
                        cells = [
                            f"{openpyxl.utils.get_column_letter(col)}: {a!r} → {b!r}"
                            for col, (a, b) in enumerate(
                                itertools.zip_longest(old_row, new_row), start=1
                            )
                            if a != b
                        ]
                        shown.append(
                            f"  [{old_sheet.title}] 第{index}行 " + "；".join(cells[:3])
                        )
            if changed or shown:
                print(f"{folder}/{name}：{changed} 行不同")
                print("\n".join(shown))
        finally:
            old_book.close()
            new_book.close()
