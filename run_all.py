#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""45分ごとのWindowsタスクから呼ばれる入口。処理を順に実行し、失敗をデスクトップへ知らせる。

以前は bat に処理を書いていたが、改行コードや日本語の扱いで cmd が誤読し、
「タスクは成功・実際は何も実行されていない」状態が起きた（2026-12-23〜25）。
bat は本ファイルを呼ぶ1行だけにし、ロジックはすべてここに置く。
"""

from __future__ import annotations

import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
TASK_LOG = SCRIPT_DIR / "driver_sync_task.log"
ALERT = Path.home() / "Desktop" / "★ドライバー情報_同期エラー.txt"
STEPS = [
    ("ドライバー情報", "driver_sync.py"),
    ("貼り付け補正", "normalize_paste.py"),
    ("月次バックアップ", "monthly_backup.py"),
]
MAX_LOG_BYTES = 5_000_000


def main() -> int:
    if TASK_LOG.exists() and TASK_LOG.stat().st_size > MAX_LOG_BYTES:
        TASK_LOG.replace(TASK_LOG.with_suffix(".log.old"))
    env = dict(os.environ, DRIVER_SYNC_UNATTENDED="1", PYTHONIOENCODING="utf-8")
    failed: list[str] = []
    started = datetime.now()
    with TASK_LOG.open("a", encoding="utf-8") as log:
        log.write(f"==== {datetime.now():%Y-%m-%d %H:%M:%S} start\n")
        log.flush()
        for label, script in STEPS:
            try:
                code = subprocess.run(
                    [sys.executable, str(SCRIPT_DIR / script)],
                    cwd=SCRIPT_DIR, env=env, stdout=log, stderr=subprocess.STDOUT,
                    timeout=25 * 60,
                ).returncode
            except Exception as exc:  # タイムアウト等も失敗として扱う
                log.write(f"{script}: {exc}\n")
                code = -1
            if code != 0:
                failed.append(f"{label}(code={code})")
        # 「成功と出たのに実は書いていない」を防ぐ: 同期の状態ファイルが今回更新されたか確かめる
        status = SCRIPT_DIR / "driver_sync_status.json"
        if not status.exists() or status.stat().st_mtime < started.timestamp():
            failed.append("ドライバー情報(状態ファイルが更新されていない)")
        log.write(f"==== {datetime.now():%Y-%m-%d %H:%M:%S} end failed={failed}\n")
    if failed:
        ALERT.write_text(
            f"{datetime.now():%Y-%m-%d %H:%M} 失敗: {', '.join(failed)}\n"
            f"詳細は {TASK_LOG} を確認。\n"
            "ログイン切れなら driver_sync.py --login を実行。\n",
            encoding="utf-8-sig",
        )
    elif ALERT.exists():
        ALERT.unlink()
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
