#!/usr/bin/env python3
"""Remove the Finder Services installed by this project."""

import shutil
import subprocess
from pathlib import Path


SERVICES = [
    "新建 Word 文档.workflow",
    "新建 PowerPoint 演示文稿.workflow",
    "新建 Excel 工作簿.workflow",
    "新建 文本文档.workflow",
    "当前文件夹新建 Word 文档.workflow",
    "当前文件夹新建 PowerPoint 演示文稿.workflow",
    "当前文件夹新建 Excel 工作簿.workflow",
    "当前文件夹新建 文本文档.workflow",
]


def main() -> int:
    services_dir = Path.home() / "Library" / "Services"
    scripts_dir = Path.home() / "Library" / "Scripts" / "NewFileQuickActions"

    removed = 0
    for name in SERVICES:
        path = services_dir / name
        if path.exists():
            shutil.rmtree(path)
            removed += 1

    if scripts_dir.exists():
        shutil.rmtree(scripts_dir)

    subprocess.run(["/System/Library/CoreServices/pbs", "-flush"], check=False)
    subprocess.run(["killall", "Finder"], check=False)

    print(f"Removed {removed} Finder Services.")
    print(f"Removed helper scripts: {scripts_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
