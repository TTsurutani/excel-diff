"""フォルダ比較のコアロジック。

CLI（--dir）と GUI（フォルダ比較タブ）の両方がここを呼ぶ。ペアの組み立て
（完全一致・ペアJSON・パターン）と DiffConfig の組み立ては呼び出し側の責務。
"""
from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

from .utils import resolve_excel_summary_path, save_workbook_or_raise


def compare_pairs(
    pairs: list,
    old_dir: str,
    new_dir: str,
    out_dir: str,
    config,
    *,
    strikethrough: bool = False,
    sheet: Optional[str] = None,
    sheet_old: Optional[str] = None,
    sheet_new: Optional[str] = None,
    log: Callable[[str], None] = print,
) -> tuple[list, list]:
    """old/new が揃ったペアを比較し、ペアごとの差分HTMLを out_dir に書き出す。

    戻り値は (results, skipped)。results は (pair, file_diff, html_path) のリスト、
    skipped は比較しなかったペアの旧ファイル名のリスト。
    読み込めないファイル（壊れたxlsx・存在しない等）を含むペア、シートパターンに
    合うシートがないペア、差分計算に失敗したペアは警告を出してスキップする。
    """
    from .reader import read_workbook, filter_sheets_by_pattern
    from .diff_engine import diff_files
    from .html_renderer import render

    os.makedirs(out_dir, exist_ok=True)
    results = []
    skipped = []
    for pair in pairs:
        old_path = os.path.join(old_dir, pair.old_name)
        new_path = os.path.join(new_dir, pair.new_name)

        try:
            old_sheets = read_workbook(old_path, strikethrough, sheet)
            if sheet_old and old_sheets:
                old_sheets = filter_sheets_by_pattern(old_sheets, sheet_old)
                if not old_sheets:
                    log(f"  警告: --sheet-old '{sheet_old}' にマッチするシートなし: {pair.old_name}  スキップします")
                    skipped.append(pair.old_name)
                    continue
        except Exception as e:
            log(f"  警告: 旧ファイルを読み込めません（スキップします）: {pair.old_name}  ({e})")
            skipped.append(pair.old_name)
            continue
        try:
            new_sheets = read_workbook(new_path, strikethrough, sheet)
            if sheet_new and new_sheets:
                new_sheets = filter_sheets_by_pattern(new_sheets, sheet_new)
                if not new_sheets:
                    log(f"  警告: --sheet-new '{sheet_new}' にマッチするシートなし: {pair.new_name}  スキップします")
                    skipped.append(pair.old_name)
                    continue
        except Exception as e:
            log(f"  警告: 新ファイルを読み込めません（スキップします）: {pair.new_name}  ({e})")
            skipped.append(pair.old_name)
            continue

        try:
            file_diff = diff_files(
                old_sheets, new_sheets,
                old_path, new_path,
                include_strike=strikethrough,
                config=config,
            )
            # 出力HTMLのファイル名は新ファイルのステムを使う
            out_path = os.path.join(out_dir, f"{Path(pair.new_name).stem}_diff.html")
            Path(out_path).write_text(render(file_diff), encoding="utf-8")
        except Exception as e:
            log(f"  警告: 比較できません（スキップします）: {pair.old_name}  ({e})")
            skipped.append(pair.old_name)
            continue

        results.append((pair, file_diff, out_path))
    return results, skipped


def write_outputs(
    results: list,
    unmatched: list,
    old_dir: str,
    new_dir: str,
    out_dir: str,
    *,
    excel_summary=None,
    header_row: int = 1,
    sub_key_cols: Optional[list[int]] = None,
) -> tuple[str, Optional[str]]:
    """★index.xlsx と、excel_summary 指定時は集約Excelを書き出す。

    戻り値は (インデックスのパス, 集約Excelのパス または None)。
    保存先が他プロセスで開かれていれば PermissionError を送出する。
    """
    index_path = os.path.join(out_dir, "★index.xlsx")
    write_index_xlsx(results, unmatched, old_dir, new_dir, index_path)

    summary_path = resolve_excel_summary_path(excel_summary, default_dir_summary_path(out_dir))
    if summary_path is not None:
        from .xlsx_diff_renderer import render as render_xlsx
        wb = render_xlsx(
            [fd for _, fd, _ in results],
            header_row=header_row,
            sub_key_cols=sub_key_cols,
        )
        save_workbook_or_raise(wb, summary_path, "集約Excel")
    return index_path, summary_path


def collect_pairs_exact(old_dir: str, new_dir: str):
    """完全一致ベースのペアリング（--pattern 未指定時）。"""
    from .file_pairing import FilePair
    old_files = {
        f for f in os.listdir(old_dir)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    }
    new_files = {
        f for f in os.listdir(new_dir)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    }
    all_names = sorted(old_files | new_files)
    return [
        FilePair(
            old_name=name if name in old_files else None,
            new_name=name if name in new_files else None,
            score=1.0,
            matched_by="exact",
        )
        for name in all_names
    ]


def diff_stats(file_diff) -> tuple[int, int, int]:
    """(削除行数, 追加行数, 変更行数) を返す。"""
    from .diff_engine import RowTag
    delete = sum(1 for sd in file_diff.sheet_diffs for rd in sd.row_diffs if rd.tag == RowTag.DELETE)
    insert = sum(1 for sd in file_diff.sheet_diffs for rd in sd.row_diffs if rd.tag == RowTag.INSERT)
    modify = sum(1 for sd in file_diff.sheet_diffs for rd in sd.row_diffs if rd.tag == RowTag.MODIFY)
    return delete, insert, modify


def default_dir_summary_path(out_dir: str) -> str:
    """フォルダ比較の集約Excel既定パス。

    <out_dir>/★<タイムスタンプ>_<out_dirのフォルダ名>.xlsx"""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(out_dir, f"★{ts}_{Path(out_dir).name}.xlsx")


def write_index_xlsx(
    results: list,
    unmatched: list,
    old_dir: str,
    new_dir: str,
    out_path: str,
) -> None:
    """フォルダ比較のインデックスを ★index.xlsx として書き出す。"""
    from datetime import datetime
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Side, Border
    from openpyxl.utils import get_column_letter

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    no_diff = [(pair, fd, op) for pair, fd, op in results if not fd.has_differences]
    has_diff = [(pair, fd, op) for pair, fd, op in results if fd.has_differences]
    old_label = Path(old_dir).name or old_dir
    new_label = Path(new_dir).name or new_dir

    wb = Workbook()
    ws = wb.active
    ws.title = "比較結果"

    # ---- スタイル定数 ----
    HEADER_FILL  = PatternFill("solid", fgColor="1F3864")
    HEADER_FONT  = Font(color="FFFFFF", bold=True, size=11)
    TITLE_FONT   = Font(bold=True, size=13)
    META_FONT    = Font(size=10, color="57606A")
    CARD_DIFF    = PatternFill("solid", fgColor="FFEEF0")
    CARD_NODIFF  = PatternFill("solid", fgColor="E6FFED")
    CARD_TOTAL   = PatternFill("solid", fgColor="F6F8FA")
    NUM_DIFF_DEL = Font(color="CF222E", bold=True)
    NUM_DIFF_INS = Font(color="1A7F37", bold=True)
    NUM_DIFF_MOD = Font(color="9A6700", bold=True)
    NUM_DIFF_TOT = Font(bold=True)
    NODIFF_FONT  = Font(color="8B949E")
    LINK_FONT    = Font(color="0000CD", underline="single")
    UNMATCH_FONT = Font(color="57606A", size=11)
    CENTER = Alignment(horizontal="center", vertical="center")
    RIGHT  = Alignment(horizontal="right",  vertical="center")
    LEFT   = Alignment(horizontal="left",   vertical="center")
    thin   = Side(style="thin", color="D0D7DE")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

    def set_border(cell):
        cell.border = BORDER

    # ---- タイトル行 ----
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "excel-diff 比較結果インデックス"
    c.font  = TITLE_FONT
    c.alignment = LEFT
    ws.row_dimensions[1].height = 22

    ws["A2"].value = f"旧: {old_dir}"
    ws["A2"].font  = META_FONT
    ws.merge_cells("A2:H2")
    ws["A3"].value = f"新: {new_dir}"
    ws["A3"].font  = META_FONT
    ws.merge_cells("A3:H3")
    ws["A4"].value = f"生成: {now}"
    ws["A4"].font  = META_FONT
    ws.merge_cells("A4:H4")

    # ---- サマリカード（行6-8, 列A-H を3列に分割） ----
    ws.row_dimensions[5].height = 8  # spacer
    card_data = [
        ("差分あり", len(has_diff), CARD_DIFF,  Font(color="CF222E", bold=True, size=18)),
        ("差分なし", len(no_diff),  CARD_NODIFF, Font(color="1A7F37", bold=True, size=18)),
        ("合計",     len(results),  CARD_TOTAL,  Font(bold=True, size=18)),
    ]
    col_map = [(1, 3), (4, 6), (7, 8)]  # (開始列, 終了列) ※1始まり
    for (label, count, fill, num_font), (cs, ce) in zip(card_data, col_map):
        cs_letter = get_column_letter(cs)
        ce_letter = get_column_letter(ce)
        top_ref    = f"{cs_letter}6:{ce_letter}6"
        bottom_ref = f"{cs_letter}7:{ce_letter}7"
        ws.merge_cells(top_ref)
        ws.merge_cells(bottom_ref)
        num_cell = ws[f"{cs_letter}6"]
        lbl_cell = ws[f"{cs_letter}7"]
        num_cell.value = count
        num_cell.font  = num_font
        num_cell.fill  = fill
        num_cell.alignment = CENTER
        lbl_cell.value = label
        lbl_cell.font  = Font(size=10)
        lbl_cell.fill  = fill
        lbl_cell.alignment = CENTER
        for r in (6, 7):
            for col in range(cs, ce + 1):
                ws.cell(row=r, column=col).fill = fill
    ws.row_dimensions[6].height = 28
    ws.row_dimensions[7].height = 18
    ws.row_dimensions[8].height = 8  # spacer

    # ---- 注釈 ----
    ws.merge_cells("A9:H9")
    note = ws["A9"]
    note.value = "※ 行数はファイル内の全シートを合算した値です。シート別の内訳は各差分HTMLを参照してください。"
    note.font  = Font(size=9, color="57606A")

    # ---- テーブルヘッダ ----
    headers = ["キー", old_label, new_label, "削除", "追加", "変更", "合計", "リンク"]
    for col_idx, hdr in enumerate(headers, 1):
        c = ws.cell(row=10, column=col_idx, value=hdr)
        c.font      = HEADER_FONT
        c.fill      = HEADER_FILL
        c.alignment = RIGHT if col_idx >= 4 else LEFT
        set_border(c)
    ws.row_dimensions[10].height = 18

    # ---- データ行 ----
    data_row = 11
    for pair, file_diff, out_file in has_diff:
        delete, insert, modify = diff_stats(file_diff)
        total_changes = delete + insert + modify
        rel = Path(out_file).name
        cells_vals = [
            (pair.key or "",  LEFT,  None),
            (pair.old_name,   LEFT,  None),
            (pair.new_name,   LEFT,  None),
            (delete,          RIGHT, NUM_DIFF_DEL),
            (insert,          RIGHT, NUM_DIFF_INS),
            (modify,          RIGHT, NUM_DIFF_MOD),
            (total_changes,   RIGHT, NUM_DIFF_TOT),
            ("開く",          CENTER, LINK_FONT),
        ]
        for col_idx, (val, align, fnt) in enumerate(cells_vals, 1):
            c = ws.cell(row=data_row, column=col_idx, value=val)
            c.alignment = align
            if fnt:
                c.font = fnt
            set_border(c)
        # ハイパーリンク
        link_cell = ws.cell(row=data_row, column=8)
        link_cell.hyperlink = rel
        link_cell.font = LINK_FONT
        ws.row_dimensions[data_row].height = 16
        data_row += 1

    for pair, file_diff, out_file in no_diff:
        rel = Path(out_file).name
        cells_vals = [
            (pair.key or "",  LEFT,   NODIFF_FONT),
            (pair.old_name,   LEFT,   NODIFF_FONT),
            (pair.new_name,   LEFT,   NODIFF_FONT),
            ("−",             CENTER, NODIFF_FONT),
            ("−",             CENTER, NODIFF_FONT),
            ("−",             CENTER, NODIFF_FONT),
            ("−",             CENTER, NODIFF_FONT),
            ("開く",          CENTER, LINK_FONT),
        ]
        for col_idx, (val, align, fnt) in enumerate(cells_vals, 1):
            c = ws.cell(row=data_row, column=col_idx, value=val)
            c.alignment = align
            if fnt:
                c.font = fnt
            set_border(c)
        link_cell = ws.cell(row=data_row, column=8)
        link_cell.hyperlink = rel
        link_cell.font = LINK_FONT
        ws.row_dimensions[data_row].height = 16
        data_row += 1

    # ---- 比較対象外 ----
    if unmatched:
        data_row += 1
        ws.merge_cells(f"A{data_row}:H{data_row}")
        h = ws[f"A{data_row}"]
        h.value = "比較対象外"
        h.font  = Font(bold=True, size=11)
        data_row += 1
        for p in unmatched:
            if p.old_name and not p.new_name:
                label = f"[旧のみ] {p.old_name}"
            elif p.new_name and not p.old_name:
                label = f"[新のみ] {p.new_name}"
            else:
                continue
            ws.merge_cells(f"A{data_row}:H{data_row}")
            c = ws[f"A{data_row}"]
            c.value = label
            c.font  = UNMATCH_FONT
            data_row += 1

    # ---- 列幅 ----
    col_widths = [15, 40, 40, 8, 8, 8, 8, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---- ウィンドウ固定（ヘッダ行） ----
    ws.freeze_panes = "A11"

    save_workbook_or_raise(wb, out_path, "インデックス")
