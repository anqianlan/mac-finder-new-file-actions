#!/usr/bin/env python3
"""Smoke test for create_new_file.py."""

import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path


def main() -> int:
    root = Path(__file__).resolve().parent
    script = root / "create_new_file.py"

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        for kind in ("docx", "pptx", "xlsx", "txt"):
            subprocess.run([sys.executable, str(script), kind, str(tmp_path)], check=True)

        expected = [
            tmp_path / "新建 Word 文档.docx",
            tmp_path / "新建 PowerPoint 演示文稿.pptx",
            tmp_path / "新建 Excel 工作簿.xlsx",
            tmp_path / "新建 文本文档.txt",
        ]

        for path in expected:
            if not path.exists():
                raise AssertionError(f"Missing expected file: {path}")

        for path in expected[:3]:
            with zipfile.ZipFile(path) as zf:
                bad = zf.testzip()
                if bad:
                    raise AssertionError(f"Bad zip member in {path}: {bad}")

    print("Smoke test passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
