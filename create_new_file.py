#!/usr/bin/env python3
"""Create blank Office/text files in the current Finder location."""

import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path


TYPES = {
    "docx": ("新建 Word 文档", "docx"),
    "pptx": ("新建 PowerPoint 演示文稿", "pptx"),
    "xlsx": ("新建 Excel 工作簿", "xlsx"),
    "txt": ("新建 文本文档", "txt"),
}


def run_osascript(script: str) -> str:
    try:
        result = subprocess.run(
            ["osascript", "-e", script],
            check=True,
            text=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
        )
        return result.stdout.strip()
    except subprocess.CalledProcessError:
        return ""


def finder_target(input_paths: list[str]) -> Path:
    if input_paths:
        first = Path(input_paths[0]).expanduser()
        return first if first.is_dir() else first.parent

    script = r'''
tell application "Finder"
    try
        if (count of Finder windows) > 0 then
            POSIX path of (target of front Finder window as alias)
        else
            POSIX path of (desktop as alias)
        end if
    on error
        POSIX path of (desktop as alias)
    end try
end tell
'''
    target = run_osascript(script)
    return Path(target).expanduser() if target else Path.home() / "Desktop"


def unique_path(directory: Path, stem: str, suffix: str) -> Path:
    candidate = directory / f"{stem}.{suffix}"
    if not candidate.exists():
        return candidate

    for index in range(2, 1000):
        candidate = directory / f"{stem} {index}.{suffix}"
        if not candidate.exists():
            return candidate

    raise RuntimeError("Could not choose an unused file name.")


def write_zip(path: Path, members: dict[str, str]) -> None:
    with tempfile.NamedTemporaryFile(delete=False, suffix=path.suffix) as tmp:
        tmp_path = Path(tmp.name)

    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name, data in members.items():
                zf.writestr(name, data)
        shutil.move(str(tmp_path), str(path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def create_docx(path: Path) -> None:
    try:
        from docx import Document

        Document().save(path)
        return
    except Exception:
        pass

    write_zip(
        path,
        {
            "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
""",
            "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
""",
            "word/document.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p/>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
""",
        },
    )


def create_pptx(path: Path) -> None:
    try:
        from pptx import Presentation

        Presentation().save(path)
        return
    except Exception:
        pass

    write_zip(
        path,
        {
            "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
</Types>
""",
            "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>
""",
            "ppt/presentation.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle/>
</p:presentation>
""",
        },
    )


def create_xlsx(path: Path) -> None:
    try:
        from openpyxl import Workbook

        Workbook().save(path)
        return
    except Exception:
        pass

    write_zip(
        path,
        {
            "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
""",
            "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
""",
            "xl/_rels/workbook.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
""",
            "xl/workbook.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
""",
            "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData/>
</worksheet>
""",
        },
    )


def reveal(path: Path) -> None:
    subprocess.run(["open", "-R", str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def notify(message: str, title: str = "新建文件") -> None:
    escaped = message.replace("\\", "\\\\").replace('"', '\\"')
    escaped_title = title.replace("\\", "\\\\").replace('"', '\\"')
    subprocess.run(
        ["osascript", "-e", f'display notification "{escaped}" with title "{escaped_title}"'],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def main() -> int:
    if len(sys.argv) < 2 or sys.argv[1] not in TYPES:
        print("Usage: create_new_file.py docx|pptx|xlsx|txt [finder-input...]", file=sys.stderr)
        return 2

    kind = sys.argv[1]
    stem, suffix = TYPES[kind]
    directory = finder_target(sys.argv[2:]).resolve()
    directory.mkdir(parents=True, exist_ok=True)
    path = unique_path(directory, stem, suffix)

    if kind == "docx":
        create_docx(path)
    elif kind == "pptx":
        create_pptx(path)
    elif kind == "xlsx":
        create_xlsx(path)
    elif kind == "txt":
        path.write_text("", encoding="utf-8")

    path.chmod(0o644)
    reveal(path)
    notify(f"已创建：{path.name}")
    print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
