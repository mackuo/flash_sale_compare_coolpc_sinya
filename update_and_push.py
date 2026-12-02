#!/usr/bin/env python3
"""
在「自己的電腦」（台灣 IP）抓資料、產生 docs/，再推送到 GitHub，網站就會更新。
用法：
    python update_and_push.py                 # 完整抓取並推送
    python update_and_push.py --no-deep       # 參數會原樣傳給 build_site.py
需求：已安裝 git，且這個資料夾是你的 repo（已 git clone 或 git init + 設好 remote）。
"""
import os
import subprocess
import sys
from datetime import datetime

os.chdir(os.path.dirname(os.path.abspath(__file__)))


def run(*cmd, check=True):
    print("$", " ".join(cmd))
    return subprocess.run(cmd, check=check)


run("git", "pull", "--rebase", "--autostash", check=False)      # 先同步，避免推送衝突
run(sys.executable, "build_site.py", *sys.argv[1:])             # 抓取失敗會在這裡中止，不會推送空資料
run("git", "add", "docs")
if subprocess.run(["git", "diff", "--cached", "--quiet"]).returncode == 0:
    print("網站內容沒有變動，不需要推送。")
    sys.exit(0)
run("git", "commit", "-m", f"update {datetime.now():%Y-%m-%d %H:%M}")
run("git", "push")
print("已推送，約 1 分鐘後網站更新。")
