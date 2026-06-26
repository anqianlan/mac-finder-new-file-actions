# macOS Finder New File Actions

Free macOS Finder Services for creating blank Word, PowerPoint, Excel, and text files.

This project uses built-in macOS Automator/Finder Services. It does not require paid right-click menu apps.

## Features

- Create blank `.docx`, `.pptx`, `.xlsx`, and `.txt` files.
- Works from selected files/folders in Finder via Services/Quick Actions.
- Works in the current front Finder window via menu bar Services or keyboard shortcuts.
- Automatically avoids overwriting existing files by appending ` 2`, ` 3`, etc.
- Reveals the created file in Finder and shows a notification.

## Install

```bash
/usr/bin/python3 install.py
```

The installer creates:

- Finder Services in `~/Library/Services`
- Helper script in `~/Library/Scripts/NewFileQuickActions`

If the items do not appear immediately, log out and back in, or open:

`System Settings -> Keyboard -> Keyboard Shortcuts -> Services -> Files and Folders`

Then enable the installed services.

## Usage

### Selected File Or Folder

Select a file or folder in Finder, then use:

`Right click -> Quick Actions` or `Right click -> Services`

Available actions:

- `新建 Word 文档`
- `新建 PowerPoint 演示文稿`
- `新建 Excel 工作簿`
- `新建 文本文档`

If a folder is selected, the new file is created inside that folder. If a file is selected, the new file is created beside that file.

### Current Finder Folder

With Finder active, use the menu bar:

`Finder -> Services`

Available actions:

- `当前文件夹新建 Word 文档`
- `当前文件夹新建 PowerPoint 演示文稿`
- `当前文件夹新建 Excel 工作簿`
- `当前文件夹新建 文本文档`

Default shortcuts:

- `Ctrl + Option + Cmd + W`: create Word document
- `Ctrl + Option + Cmd + P`: create PowerPoint presentation
- `Ctrl + Option + Cmd + E`: create Excel workbook
- `Ctrl + Option + Cmd + T`: create text file

## About Finder Background Right Click

macOS does not reliably expose arbitrary Automator Services directly in Finder's empty-background right-click menu. Stable background-menu integration normally requires a Finder extension or a third-party right-click menu app.

This project intentionally stays with the free, built-in macOS Services system. The current-folder services and keyboard shortcuts are the recommended free workflow.

## Optional Python Packages

The script can create minimal Office files without extra packages. If available, it will use these packages to create more standard blank Office documents:

```bash
python3 -m pip install python-docx python-pptx openpyxl
```

They are optional.

## Uninstall

```bash
/usr/bin/python3 uninstall.py
```

## License

MIT
