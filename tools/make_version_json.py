# -*- coding: utf-8 -*-
"""build.bat 呼叫：讀 crm_fill.APP_VERSION，寫 release/version.json（共用資料夾更新用）"""
import datetime
import json
import re
import sys
from pathlib import Path

root = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root))
from changelog import notes  # noqa: E402

ver = re.search(r'APP_VERSION = "([^"]+)"', (root / "crm_fill.py").read_text(encoding="utf-8")).group(1)
out = root / "release" / "version.json"
out.parent.mkdir(exist_ok=True)
out.write_text(json.dumps({"version": ver, "zip": "AIExpenseReport.zip", "date": datetime.date.today().isoformat(),
                           "notes": notes(ver)}, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"version.json: v{ver}")
