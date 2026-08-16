# -*- coding: utf-8 -*-
"""
売上明細集計ツール
取引先から届く「売上明細」Excel（日別に販売数・売上金額が横並びの表）を読み込み、
1つの累積データにまとめたうえで、商品別の売れ筋ランキングを作成する。

使い方: 実行.bat をダブルクリック（直接 python 実行してもよい）
"""

import datetime
import shutil
import sys
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "01_取込フォルダ"
DONE_DIR = INPUT_DIR / "取込済み"
OUTPUT_DIR = BASE_DIR / "02_出力"
LOG_DIR = BASE_DIR / "03_ログ"
MASTER_FILE = OUTPUT_DIR / "売上_累積データ.xlsx"

DETAIL_SHEET = "明細データ"
RANK_ALL_SHEET = "商品別ランキング_全期間"
RANK_30D_SHEET = "商品別ランキング_直近30日"

DETAIL_COLUMNS = [
    "取引先", "店舗名", "商品名", "JANコード", "日付",
    "販売数", "売上金額", "取込元ファイル", "基準日時",
]


def log(message: str, log_lines: list) -> None:
    print(message)
    log_lines.append(message)


def guess_source_datetime(file_path: Path) -> datetime.datetime:
    """ファイル名の先頭 (例: 20260815_2046...) から基準日時を推定する。
    一致しない場合はファイルの更新日時を使う。"""
    stem = file_path.stem
    try:
        date_part, time_part = stem.split("_")[0], stem.split("_")[1]
        if len(date_part) == 8 and len(time_part) >= 4 and date_part.isdigit():
            return datetime.datetime.strptime(date_part + time_part[:4], "%Y%m%d%H%M")
    except (IndexError, ValueError):
        pass
    return datetime.datetime.fromtimestamp(file_path.stat().st_mtime)


def parse_sheet(ws, source_name: str, source_datetime: datetime.datetime) -> list:
    """1シート分を縦持ち（1行=1商品×1日）のレコードに変換する。"""
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 3:
        return []

    header_dates = rows[0]

    # 「日付」が入っている列だけを拾う → (販売数列, 売上金額列, 日付) の並び
    date_columns = []
    for idx, value in enumerate(header_dates):
        if isinstance(value, datetime.datetime):
            date_columns.append((idx, idx + 1, value.date()))
        elif isinstance(value, datetime.date):
            date_columns.append((idx, idx + 1, value))

    if "_売上明細" in source_name:
        partner_name = source_name.split("_売上明細")[0]
    else:
        partner_name = source_name

    records = []
    current_store = None
    for row in rows[2:]:
        product_name = row[1] if len(row) > 1 else None
        store_cell = row[0] if len(row) > 0 else None

        if store_cell not in (None, ""):
            current_store = store_cell

        if product_name in (None, "") or store_cell in ("合計", "総合計"):
            continue

        jan_code = row[2] if len(row) > 2 else None

        for qty_col, amount_col, sale_date in date_columns:
            qty = row[qty_col] if qty_col < len(row) else None
            amount = row[amount_col] if amount_col < len(row) else None
            if qty is None and amount is None:
                continue
            records.append({
                "取引先": partner_name,
                "店舗名": current_store,
                "商品名": product_name,
                "JANコード": str(jan_code) if jan_code is not None else None,
                "日付": sale_date,
                "販売数": qty or 0,
                "売上金額": amount or 0,
                "取込元ファイル": source_name,
                "基準日時": source_datetime,
            })
    return records


def load_master() -> pd.DataFrame:
    if MASTER_FILE.exists():
        df = pd.read_excel(MASTER_FILE, sheet_name=DETAIL_SHEET, dtype={"JANコード": str})
        df["日付"] = pd.to_datetime(df["日付"]).dt.date
        return df
    return pd.DataFrame(columns=DETAIL_COLUMNS)


def build_ranking(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=["順位", "商品名", "JANコード", "販売数合計", "売上金額合計"])
    grouped = (
        df.groupby(["商品名", "JANコード"], dropna=False)[["販売数", "売上金額"]]
        .sum()
        .reset_index()
        .rename(columns={"販売数": "販売数合計", "売上金額": "売上金額合計"})
        .sort_values("売上金額合計", ascending=False)
        .reset_index(drop=True)
    )
    grouped.insert(0, "順位", grouped.index + 1)
    return grouped


def write_output(detail_df: pd.DataFrame, rank_all_df: pd.DataFrame, rank_30d_df: pd.DataFrame) -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
        detail_df.to_excel(writer, sheet_name=DETAIL_SHEET, index=False)
        rank_all_df.to_excel(writer, sheet_name=RANK_ALL_SHEET, index=False)
        rank_30d_df.to_excel(writer, sheet_name=RANK_30D_SHEET, index=False)

    wb = openpyxl.load_workbook(MASTER_FILE)
    header_font = Font(name="Arial", bold=True)
    body_font = Font(name="Arial")

    for sheet_name in (DETAIL_SHEET, RANK_ALL_SHEET, RANK_30D_SHEET):
        ws = wb[sheet_name]
        ws.freeze_panes = "A2"
        for col_idx, cell in enumerate(ws[1], start=1):
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
            ws.column_dimensions[get_column_letter(col_idx)].width = 16
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = body_font

        if sheet_name == DETAIL_SHEET:
            date_col = DETAIL_COLUMNS.index("日付") + 1
            amount_col = DETAIL_COLUMNS.index("売上金額") + 1
            for row in ws.iter_rows(min_row=2, min_col=date_col, max_col=date_col):
                row[0].number_format = "yyyy/mm/dd"
            for row in ws.iter_rows(min_row=2, min_col=amount_col, max_col=amount_col):
                row[0].number_format = "#,##0"
        else:
            for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
                row[0].number_format = "#,##0"

    wb.save(MASTER_FILE)


def main():
    LOG_DIR.mkdir(exist_ok=True)
    DONE_DIR.mkdir(exist_ok=True)
    log_lines = []
    log(f"===== 売上集計ツール 実行開始 {datetime.datetime.now():%Y-%m-%d %H:%M:%S} =====", log_lines)

    input_files = sorted(
        p for p in INPUT_DIR.glob("*.xlsx")
        if p.is_file() and not p.name.startswith("~$")
    )

    if not input_files:
        log("01_取込フォルダ に新しいExcelファイルが見つかりませんでした。", log_lines)
        log("取引先から届いたファイルを 01_取込フォルダ に保存してから、もう一度実行してください。", log_lines)
        write_log(log_lines)
        return

    new_records = []
    for file_path in input_files:
        log(f"読み込み中: {file_path.name}", log_lines)
        source_datetime = guess_source_datetime(file_path)
        wb = openpyxl.load_workbook(file_path, data_only=True)
        file_record_count = 0
        for ws in wb.worksheets:
            records = parse_sheet(ws, ws.title, source_datetime)
            new_records.extend(records)
            file_record_count += len(records)
        log(f"  → {file_record_count} 件のデータを読み取りました。", log_lines)

    new_df = pd.DataFrame(new_records, columns=DETAIL_COLUMNS)
    master_df = load_master()

    combined = pd.concat([master_df, new_df], ignore_index=True)
    combined["基準日時"] = pd.to_datetime(combined["基準日時"])
    combined = combined.sort_values("基準日時")
    before_count = len(combined)
    combined = combined.drop_duplicates(
        subset=["取引先", "店舗名", "商品名", "JANコード", "日付"], keep="last"
    )
    combined = combined.sort_values(["取引先", "店舗名", "日付", "商品名"]).reset_index(drop=True)

    log(f"累積データ: {len(master_df)} 件 → 今回取込後 {len(combined)} 件"
        f"（重複整理により {before_count - len(combined)} 件を最新の内容で更新）", log_lines)

    rank_all_df = build_ranking(combined)

    if not combined.empty:
        latest_date = max(combined["日付"])
        period_start = latest_date - datetime.timedelta(days=29)
        recent_df = combined[combined["日付"] >= period_start]
        log(f"直近30日ランキングの対象期間: {period_start} 〜 {latest_date}", log_lines)
    else:
        recent_df = combined
    rank_30d_df = build_ranking(recent_df)

    write_output(combined, rank_all_df, rank_30d_df)
    log(f"出力ファイルを更新しました: {MASTER_FILE}", log_lines)

    for file_path in input_files:
        dest = DONE_DIR / file_path.name
        if dest.exists():
            dest = DONE_DIR / f"{file_path.stem}_{datetime.datetime.now():%H%M%S}{file_path.suffix}"
        shutil.move(str(file_path), str(dest))
    log(f"取込済みのファイルを 01_取込フォルダ/取込済み へ移動しました（{len(input_files)} 件）。", log_lines)

    log("===== 完了 =====", log_lines)
    write_log(log_lines)


def write_log(log_lines):
    log_file = LOG_DIR / f"log_{datetime.datetime.now():%Y%m%d_%H%M%S}.txt"
    log_file.write_text("\n".join(log_lines), encoding="utf-8")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"エラーが発生しました: {exc}")
        raise
