# -*- coding: utf-8 -*-
"""把 release/AIExpenseReport.zip 發佈成 GitHub Release（程式內的自動更新會從這裡下載）。
需要先安裝並登入 GitHub CLI（gh auth login）。用法：python tools/publish_github.py [更新說明]"""
import re
import subprocess
import sys
from pathlib import Path

root = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root))
from changelog import notes as _notes  # noqa: E402

ver = re.search(r'APP_VERSION = "([^"]+)"', (root / "crm_fill.py").read_text(encoding="utf-8")).group(1)
zf = root / "release" / "AIExpenseReport.zip"
if not zf.is_file():
    sys.exit("找不到 release/AIExpenseReport.zip，請先執行 build.bat")
tag = f"v{ver}"
notes = " ".join(sys.argv[1:]) or _notes(ver) or f"AI智能報帳系統 {tag}"
if subprocess.run(["gh", "release", "view", tag], cwd=root, capture_output=True).returncode == 0:
    cmd = ["gh", "release", "upload", tag, str(zf), "--clobber"]
else:
    cmd = ["gh", "release", "create", tag, str(zf), "--title", f"AI智能報帳系統 {tag}", "--notes", notes]
sys.exit(subprocess.run(cmd, cwd=root).returncode)
