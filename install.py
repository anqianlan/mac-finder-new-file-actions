#!/usr/bin/env python3
"""Install Finder Services for creating new Word/PPT/Excel/text files."""

import plistlib
import shutil
import stat
import subprocess
import sys
import uuid
from pathlib import Path


ROOT = Path.home()
SERVICES_DIR = ROOT / "Library" / "Services"
SCRIPTS_DIR = ROOT / "Library" / "Scripts" / "NewFileQuickActions"

WORKFLOWS = [
    ("新建 Word 文档", "docx", "com.codex.newfile.word", True, ""),
    ("新建 PowerPoint 演示文稿", "pptx", "com.codex.newfile.powerpoint", True, ""),
    ("新建 Excel 工作簿", "xlsx", "com.codex.newfile.excel", True, ""),
    ("新建 文本文档", "txt", "com.codex.newfile.text", True, ""),
    ("当前文件夹新建 Word 文档", "docx", "com.codex.newfile.current.word", False, "^~@W"),
    ("当前文件夹新建 PowerPoint 演示文稿", "pptx", "com.codex.newfile.current.powerpoint", False, "^~@P"),
    ("当前文件夹新建 Excel 工作簿", "xlsx", "com.codex.newfile.current.excel", False, "^~@E"),
    ("当前文件夹新建 文本文档", "txt", "com.codex.newfile.current.text", False, "^~@T"),
]


def shell_script(kind: str) -> str:
    python = sys.executable or "/usr/bin/python3"
    script = str(SCRIPTS_DIR / "create_new_file.py")
    return f'''#!/bin/zsh
set -e
PYTHON={python!r}
SCRIPT={script!r}

if [ "$#" -gt 0 ]; then
  "$PYTHON" "$SCRIPT" {kind!r} "$@"
else
  "$PYTHON" "$SCRIPT" {kind!r}
fi
'''


def workflow_document(kind: str, accepts_input: bool) -> dict:
    action_uuid = str(uuid.uuid4()).upper()
    input_uuid = str(uuid.uuid4()).upper()
    output_uuid = str(uuid.uuid4()).upper()
    return {
        "actions": [
            {
                "action": {
                    "ActionBundlePath": "/System/Library/Automator/Run Shell Script.action",
                    "ActionName": "Run Shell Script",
                    "ActionParameters": {
                        "CheckedForUserDefaultShell": False,
                        "COMMAND_STRING": shell_script(kind),
                        "inputMethod": 1,
                        "shell": "/bin/zsh",
                        "source": "",
                    },
                    "AMAccepts": {
                        "Container": "List",
                        "Optional": True,
                        "Types": ["com.apple.cocoa.path"] if accepts_input else [],
                    },
                    "AMActionVersion": "2.0.3",
                    "AMApplication": ["Automator"],
                    "AMParameterProperties": {
                        "CheckedForUserDefaultShell": {},
                        "COMMAND_STRING": {},
                        "com.apple.Automator.Action.Input": {},
                        "com.apple.Automator.Action.Output": {},
                        "inputMethod": {},
                        "shell": {},
                        "source": {},
                    },
                    "AMProvides": {
                        "Container": "List",
                        "Types": ["com.apple.cocoa.string"],
                    },
                    "Application": ["Automator"],
                    "arguments": {
                        "0": {
                            "default value": "",
                            "name": "COMMAND_STRING",
                            "required": "0",
                            "type": "0",
                            "uuid": "0",
                        },
                        "1": {
                            "default value": "/bin/zsh",
                            "name": "shell",
                            "required": "0",
                            "type": "0",
                            "uuid": "1",
                        },
                        "2": {
                            "default value": 1,
                            "name": "inputMethod",
                            "required": "0",
                            "type": "0",
                            "uuid": "2",
                        },
                        "3": {
                            "default value": False,
                            "name": "CheckedForUserDefaultShell",
                            "required": "0",
                            "type": "0",
                            "uuid": "3",
                        },
                    },
                    "BundleIdentifier": "com.apple.RunShellScript",
                    "CanShowSelectedItemsWhenRun": False,
                    "CanShowWhenRun": True,
                    "Category": ["AMCategoryUtilities"],
                    "CFBundleVersion": "2.0.3",
                    "Class Name": "RunShellScriptAction",
                    "InputUUID": input_uuid,
                    "Keywords": ["Shell", "Script", "Command", "Run", "Unix"],
                    "OutputUUID": output_uuid,
                    "ShowWhenRun": False,
                    "UnlocalizedApplications": ["Automator"],
                    "UUID": action_uuid,
                },
                "isViewVisible": True,
            }
        ],
        "AMApplicationBuild": "521",
        "AMApplicationVersion": "2.10",
        "AMDocumentVersion": "2",
        "connectors": {},
        "state": {
            "AMLogTabViewSelectedIndex": 1,
            "workflowViewScrollPosition": "{{0, 0}, {640, 480}}",
        },
        "workflowMetaData": {
            "serviceApplicationBundleID": "com.apple.finder",
            "serviceApplicationPath": "/System/Library/CoreServices/Finder.app",
            "serviceInputTypeIdentifier": "com.apple.Automator.fileSystemObject"
            if accepts_input
            else "com.apple.Automator.nothing",
            "serviceOutputTypeIdentifier": "com.apple.Automator.nothing",
            "workflowTypeIdentifier": "com.apple.Automator.servicesMenu",
        },
    }


def info_plist(menu_name: str, bundle_id: str, accepts_input: bool, key_equivalent: str) -> dict:
    service = {
        "NSMenuItem": {"default": menu_name},
        "NSMessage": "runWorkflowAsService",
        "NSRequiredContext": {"NSApplicationIdentifier": "com.apple.finder"},
    }
    if accepts_input:
        service["NSSendFileTypes"] = ["public.item"]
    if key_equivalent:
        service["NSKeyEquivalent"] = {"default": key_equivalent}

    return {
        "CFBundleDevelopmentRegion": "zh_CN",
        "CFBundleIdentifier": bundle_id,
        "CFBundleName": menu_name,
        "CFBundleShortVersionString": "1.0",
        "CFBundleVersion": "1.0",
        "NSServices": [service],
    }


def write_plist(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("wb") as f:
        plistlib.dump(data, f, sort_keys=False)


def refresh_services() -> None:
    subprocess.run(["/System/Library/CoreServices/pbs", "-flush"], check=False)
    subprocess.run(["/System/Library/CoreServices/pbs", "-update", "zh_CN", "zh-Hans"], check=False)
    subprocess.run(["killall", "Finder"], check=False)


def main() -> int:
    SERVICES_DIR.mkdir(parents=True, exist_ok=True)
    SCRIPTS_DIR.mkdir(parents=True, exist_ok=True)

    source_script = Path(__file__).with_name("create_new_file.py")
    target_script = SCRIPTS_DIR / "create_new_file.py"
    shutil.copy2(source_script, target_script)
    target_script.chmod(target_script.stat().st_mode | stat.S_IXUSR)

    for menu_name, kind, bundle_id, accepts_input, key_equivalent in WORKFLOWS:
        workflow = SERVICES_DIR / f"{menu_name}.workflow"
        if workflow.exists():
            shutil.rmtree(workflow)
        write_plist(
            workflow / "Contents" / "Info.plist",
            info_plist(menu_name, bundle_id, accepts_input, key_equivalent),
        )
        write_plist(
            workflow / "Contents" / "Resources" / "document.wflow",
            workflow_document(kind, accepts_input),
        )

    refresh_services()
    print(f"Installed {len(WORKFLOWS)} Finder Services.")
    print(f"Helper script: {target_script}")
    print(f"Services: {SERVICES_DIR}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
