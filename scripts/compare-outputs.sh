#!/usr/bin/env bash
# 逐字节比较两次运行的 国补明细/ 与 国补报表/ 输出（比较 xlsx zip 内部各成员，忽略记录生成时间的 docProps/core.xml）。
# 用法：scripts/compare-outputs.sh <旧运行根目录> <新运行根目录>
# 退出码：0 全部一致；1 有差异（逐个列出文件）；2 目录或参数错误。
set -euo pipefail

if [[ $# -ne 2 ]]; then
  echo "用法：$0 <旧运行根目录> <新运行根目录>" >&2
  exit 2
fi

python3 -I - "$1" "$2" <<'PY'
import sys
import zipfile
from pathlib import Path

old_root, new_root = Path(sys.argv[1]), Path(sys.argv[2])
folders = ("国补明细", "国补报表")

for root in (old_root, new_root):
    for folder in folders:
        if not (root / folder).is_dir():
            print(f"缺少输出目录：{root / folder}", file=sys.stderr)
            sys.exit(2)

status = 0
for folder in folders:
    old_dir, new_dir = old_root / folder, new_root / folder
    old_names = {p.name for p in old_dir.glob("*.xlsx")}
    new_names = {p.name for p in new_dir.glob("*.xlsx")}
    for name in sorted(old_names - new_names):
        print(f"仅旧运行存在：{folder}/{name}")
        status = 1
    for name in sorted(new_names - old_names):
        print(f"仅新运行存在：{folder}/{name}")
        status = 1
    for name in sorted(old_names & new_names):
        with zipfile.ZipFile(old_dir / name) as z_old, zipfile.ZipFile(new_dir / name) as z_new:
            m_old = sorted(m for m in z_old.namelist() if m != "docProps/core.xml")
            m_new = sorted(m for m in z_new.namelist() if m != "docProps/core.xml")
            if m_old != m_new or any(z_old.read(m) != z_new.read(m) for m in m_old):
                print(f"不一致：{folder}/{name}")
                status = 1

if status == 0:
    print("全部一致")
sys.exit(status)
PY
