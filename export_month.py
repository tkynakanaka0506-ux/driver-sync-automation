#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""営業用Excelから、指定月に出荷した行だけを抜き出して保存する。

書式・列・色・見出し・数式はそのまま。対象月の行を上に詰め、表の範囲外に残る
罫線・背景色・値・行高さは全て消す（Excelの表(table)の範囲も縮める）。
元の営業用Excel（OneDrive）には一切書き込まない。

使い方:
  python export_month.py 2026-11
  python export_month.py 2026-11 --src C:\\path\\to\\営業用コピー.xlsx   # ダウンロードせず手元のファイルを使う

保存先: Desktop/ドライバー情報バックアップ/YYYY-MM/ドライバー情報_YYYY-MM_出荷分.xlsx
"""

from __future__ import annotations

import argparse
import calendar
import copy
import json
import re
import sys
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.datetime import from_excel

sys.path.insert(0, str(Path(__file__).resolve().parent))
import monthly_backup as mb  # noqa: E402

TARGET_SHEETS = ("ドライバー情報", "出庫案件")
HEADER_ROW = 6
DATA_START_ROW = 7
SHIP_COL = 3  # C列=出荷日
VALUE_COLS = 14  # A〜N: データ有無の判定に使う列


def ship_date(value, year: int) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value).date()
        except (ValueError, OverflowError):
            return None
    if isinstance(value, str):
        m = re.match(r"^\s*(\d{1,2})/(\d{1,2})\s*$", value)
        if m:
            try:
                return date(year, int(m.group(1)), int(m.group(2)))
            except ValueError:
                return None
    return None


def shift_formula(value, src_row: int, dst_row: int):
    if not (isinstance(value, str) and value.startswith("=")) or src_row == dst_row:
        return value
    return re.sub(rf"(?<![\w])(\$?[A-Z]{{1,2}}){src_row}(?!\d)", rf"\g<1>{dst_row}", value)


def last_value_row(ws) -> int:
    last = HEADER_ROW
    for r in range(DATA_START_ROW, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, VALUE_COLS + 1)):
            last = r
    return last


def filter_sheet(ws, start: date, end: date) -> dict[str, int]:
    last = last_value_row(ws)
    src_total = last - HEADER_ROW
    keep = [
        r for r in range(DATA_START_ROW, last + 1)
        if (d := ship_date(ws.cell(r, SHIP_COL).value, start.year)) is not None and start <= d <= end
    ]
    max_col = ws.max_column
    old_max_row = ws.max_row

    # 上へ詰める（書込先の行番号 <= 読込元の行番号なので、昇順で処理すれば未処理の行を壊さない）
    for i, src in enumerate(keep):
        dst = DATA_START_ROW + i
        if dst == src:
            continue
        for c in range(1, max_col + 1):
            s, d = ws.cell(src, c), ws.cell(dst, c)
            d.value = shift_formula(s.value, src, dst)
            d._style = copy.copy(s._style)
        ws.row_dimensions[dst].height = ws.row_dimensions[src].height

    new_last = DATA_START_ROW + len(keep) - 1 if keep else HEADER_ROW
    tail_rows = old_max_row - new_last
    if tail_rows > 0:
        ws.delete_rows(new_last + 1, tail_rows)
    for r in [r for r in ws.row_dimensions if r > new_last]:
        del ws.row_dimensions[r]

    # Excelの表(table)の範囲を実データに合わせる
    for table in ws.tables.values():
        c1, r1, c2, _r2 = range_boundaries(table.ref)
        ref_last = max(new_last, r1 + 1)
        letter = openpyxl.utils.get_column_letter
        table.ref = f"{letter(c1)}{r1}:{letter(c2)}{ref_last}"
        if table.autoFilter is not None:
            table.autoFilter.ref = table.ref

    return {"source_rows": src_total, "kept": len(keep), "cleared_tail": max(tail_rows, 0), "last_row": new_last}


def main() -> int:
    ap = argparse.ArgumentParser(description="指定月の出荷分だけを書式そのままで抽出")
    ap.add_argument("month", help="対象月 YYYY-MM（例: 2026-11）")
    ap.add_argument("--src", help="ダウンロードせず使う営業用Excelのパス")
    args = ap.parse_args()

    m = re.match(r"^(\d{4})-(\d{2})$", args.month)
    if not m:
        print("月は YYYY-MM 形式で指定してください（例: 2026-11）")
        return 2
    year, month = int(m.group(1)), int(m.group(2))
    start, end = date(year, month, 1), date(year, month, calendar.monthrange(year, month)[1])

    if args.src:
        content = Path(args.src).read_bytes()
    else:
        config = json.loads(mb.CONFIG_PATH.read_text(encoding="utf-8"))
        remote = config.get("onedrive_output", {}).get("path", "/クロードコード/ドライバー情報_営業用.xlsx")
        print(f"[export_month] ダウンロード中: {remote}")
        content = mb.get_onedrive_file_bytes(mb.acquire_token(), remote)

    wb = openpyxl.load_workbook(BytesIO(content))
    print(f"[export_month] 対象: {start} 〜 {end} の出荷分")
    for name in TARGET_SHEETS:
        if name not in wb.sheetnames:
            print(f"  {name}: シートなし — スキップ")
            continue
        r = filter_sheet(wb[name], start, end)
        print(f"  {name}: 元{r['source_rows']}行 → {r['kept']}行を保持 / 範囲外{r['cleared_tail']}行を整理 / 最終行={r['last_row']}")

    out_dir = mb.BACKUP_FOLDER / args.month
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"ドライバー情報_{args.month}_出荷分.xlsx"
    wb.save(out_path)
    print(f"[export_month] 保存完了: {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
