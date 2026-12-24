"""
差分エンジンのユニットテスト。
openpyxl に依存せず、データモデルを直接組み立てて検証する。

実行:
  python tests/test_diff.py
"""
from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from excel_diff.reader import CellData, RowData, SheetData
from excel_diff.diff_engine import diff_files, RowTag
from excel_diff.matcher import (
    MappingMatcher,
    EquivalenceMatcher,
    NumericMatcher,
    ChainMatcher,
    ALL_COLUMNS,
    DiffConfig,
    parse_col_spec,
    load_config,
)
from excel_diff.html_renderer import _render_cell_pair_diff, _render_row_pair
from excel_diff.diff_engine import RowDiff, CellDiff, SheetDiff, FileDiff
from excel_diff import xlsx_diff_renderer


# ---------------------------------------------------------------------------
# ヘルパー
# ---------------------------------------------------------------------------

def make_sheet(name: str, data: list[list]) -> SheetData:
    rows = [
        RowData(row_idx=i + 1, cells=[CellData(v) for v in row])
        for i, row in enumerate(data)
    ]
    max_col = max((len(r) for r in data), default=0)
    return SheetData(name=name, rows=rows, max_col=max_col)


def run_diff(old_data, new_data, matchers=None, config=None):
    old = {"Sheet1": make_sheet("Sheet1", old_data)}
    new = {"Sheet1": make_sheet("Sheet1", new_data)}
    return diff_files(old, new, "old.xlsx", "new.xlsx", matchers=matchers, config=config)


# ---------------------------------------------------------------------------
# テストケース
# ---------------------------------------------------------------------------

PASS = []
FAIL = []


def _run_test(name: str, fn):
    try:
        fn()
        print(f"  PASS  {name}")
        PASS.append(name)
    except AssertionError as e:
        print(f"  FAIL  {name}: {e}")
        FAIL.append(name)
    except Exception as e:
        print(f"  ERROR {name}: {type(e).__name__}: {e}")
        FAIL.append(name)


# --- 差分なし ---

def t_no_diff():
    result = run_diff([["A", "B"], [1, 2]], [["A", "B"], [1, 2]])
    assert not result.has_differences
    sd = result.sheet_diffs[0]
    assert all(rd.tag == RowTag.EQUAL for rd in sd.row_diffs)


# --- セル変更 ---

def t_cell_change():
    result = run_diff([["A", "B"], [1, 2]], [["A", "B"], [1, 99]])
    assert result.has_differences
    sd = result.sheet_diffs[0]
    modified = [rd for rd in sd.row_diffs if rd.tag == RowTag.MODIFY]
    assert len(modified) == 1
    assert len(modified[0].cell_diffs) == 1
    assert modified[0].cell_diffs[0].col_idx == 1
    assert modified[0].cell_diffs[0].old_cell.value == 2
    assert modified[0].cell_diffs[0].new_cell.value == 99


# --- 行挿入（中間） ---

def t_row_insert():
    result = run_diff(
        [["A"], ["B"], ["C"]],
        [["A"], ["X"], ["B"], ["C"]],
    )
    assert result.has_differences
    sd = result.sheet_diffs[0]
    tags = [rd.tag for rd in sd.row_diffs]
    assert RowTag.INSERT in tags
    # A, B, C はすべて EQUAL のまま残る
    equal_vals = [rd.new_row.cells[0].value for rd in sd.row_diffs if rd.tag == RowTag.EQUAL]
    assert "A" in equal_vals
    assert "B" in equal_vals
    assert "C" in equal_vals


# --- 行削除（中間） ---

def t_row_delete():
    result = run_diff(
        [["A"], ["B"], ["C"]],
        [["A"], ["C"]],
    )
    assert result.has_differences
    sd = result.sheet_diffs[0]
    tags = [rd.tag for rd in sd.row_diffs]
    assert RowTag.DELETE in tags
    deleted_vals = [rd.old_row.cells[0].value for rd in sd.row_diffs if rd.tag == RowTag.DELETE]
    assert "B" in deleted_vals


# --- 挿入と削除が混在 ---

def t_insert_and_delete():
    # B を削除して末尾に Y を追加 → DELETE と INSERT が両立する
    # Old: [H, A, B, C, D]
    # New: [H, A, C, D, Y]  ← B削除、Y追加
    # LCS = [H, A, C, D] → B:DELETE, Y:INSERT
    result = run_diff(
        [["ヘッダ"], ["A"], ["B"], ["C"], ["D"]],
        [["ヘッダ"], ["A"], ["C"], ["D"], ["Y"]],
    )
    assert result.has_differences
    sd = result.sheet_diffs[0]
    tags = [rd.tag for rd in sd.row_diffs]
    assert RowTag.INSERT in tags
    assert RowTag.DELETE in tags
    assert RowTag.EQUAL in tags


# --- シート追加 ---

def t_sheet_added():
    old = {"Sheet1": make_sheet("Sheet1", [["A"]])}
    new = {
        "Sheet1": make_sheet("Sheet1", [["A"]]),
        "Sheet2": make_sheet("Sheet2", [["B"]]),
    }
    result = diff_files(old, new, "old.xlsx", "new.xlsx")
    assert result.has_differences
    statuses = {sd.name: sd.status for sd in result.sheet_diffs}
    assert statuses["Sheet1"] == "equal"
    assert statuses["Sheet2"] == "added"


# --- シート削除 ---

def t_sheet_deleted():
    old = {
        "Sheet1": make_sheet("Sheet1", [["A"]]),
        "Sheet2": make_sheet("Sheet2", [["B"]]),
    }
    new = {"Sheet1": make_sheet("Sheet1", [["A"]])}
    result = diff_files(old, new, "old.xlsx", "new.xlsx")
    assert result.has_differences
    statuses = {sd.name: sd.status for sd in result.sheet_diffs}
    assert statuses["Sheet2"] == "deleted"


# --- カスタムマッチャー: 一致（差分なし）---

def t_matcher_equal():
    matcher = MappingMatcher(
        column_idx=1,
        sheet=None,
        pairs=[("旧コード", "新コード")],
    )
    result = run_diff(
        [["名前", "コード"], ["A商事", "旧コード"]],
        [["名前", "コード"], ["A商事", "新コード"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "マッチャー一致なのに差分ありと判定された"


# --- カスタムマッチャー: マッピング外（差分あり）---

def t_matcher_not_in_mapping():
    matcher = MappingMatcher(
        column_idx=1,
        sheet=None,
        pairs=[("旧コード", "新コード")],
    )
    result = run_diff(
        [["名前", "コード"], ["A商事", "旧コード"]],
        [["名前", "コード"], ["A商事", "未知コード"]],  # マッピング外
        matchers=[matcher],
    )
    assert result.has_differences, "マッピング外なのに差分なしと判定された"


# --- カスタムマッチャー: 一部列のみ一致、別列に差分 ---

def t_matcher_partial():
    matcher = MappingMatcher(
        column_idx=1,
        sheet=None,
        pairs=[("旧コード", "新コード")],
    )
    result = run_diff(
        [["名前", "コード", "金額"], ["A商事", "旧コード", 100]],
        [["名前", "コード", "金額"], ["A商事", "新コード", 999]],  # 金額変更
        matchers=[matcher],
    )
    assert result.has_differences
    sd = result.sheet_diffs[0]
    modified = [rd for rd in sd.row_diffs if rd.tag == RowTag.MODIFY]
    assert len(modified) == 1
    # col_idx=1 (コード列) は差分なし、col_idx=2 (金額列) だけ差分
    changed_cols = {cd.col_idx for cd in modified[0].cell_diffs}
    assert 2 in changed_cols, "金額の差分が検出されなかった"
    assert 1 not in changed_cols, "コード列がマッチャーで除外されなかった"


# --- カスタムマッチャー: シート指定（別シートには適用しない）---

def t_matcher_sheet_scope():
    matcher = MappingMatcher(
        column_idx=1,
        sheet="対象シート",  # このシートのみ適用
        pairs=[("旧コード", "新コード")],
    )
    old = {
        "対象シート":   make_sheet("対象シート",   [["X", "旧コード"]]),
        "対象外シート": make_sheet("対象外シート", [["X", "旧コード"]]),
    }
    new = {
        "対象シート":   make_sheet("対象シート",   [["X", "新コード"]]),  # マッチャー適用 → EQUAL
        "対象外シート": make_sheet("対象外シート", [["X", "新コード"]]),  # 適用外 → MODIFY
    }
    result = diff_files(old, new, "old.xlsx", "new.xlsx", matchers=[matcher])
    statuses = {sd.name: sd.status for sd in result.sheet_diffs}
    assert statuses["対象シート"]   == "equal",    "対象シートがEQUALにならなかった"
    assert statuses["対象外シート"] == "modified", "対象外シートがMODIFIEDにならなかった"


# --- カスタムマッチャー: equivalence（"-" と "" を同一視）---

def t_equivalence_hyphen_blank():
    matcher = EquivalenceMatcher(
        column_idx=1,
        sheet=None,
        values=["-", ""],
    )
    result = run_diff(
        [["名前", "備考"], ["A商事", "-"], ["B商事", ""], ["C商事", "変化なし"]],
        [["名前", "備考"], ["A商事", ""], ["B商事", "-"], ["C商事", "変化なし"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "「-」と空白の同一視で差分が検出された"


def t_equivalence_unchanged_not_flagged():
    """マッピングと違い、変化していない値まで誤検出しないこと。"""
    matcher = EquivalenceMatcher(
        column_idx=1,
        sheet=None,
        values=["-", ""],
    )
    result = run_diff(
        [["名前", "備考"], ["A商事", "-"], ["B商事", ""]],
        [["名前", "備考"], ["A商事", "-"], ["B商事", ""]],  # 完全に無変更
        matchers=[matcher],
    )
    assert not result.has_differences, "無変更の行が誤って差分ありと判定された"


def t_equivalence_outside_group_still_diffs():
    matcher = EquivalenceMatcher(
        column_idx=1,
        sheet=None,
        values=["-", ""],
    )
    result = run_diff(
        [["名前", "備考"], ["A商事", "-"]],
        [["名前", "備考"], ["A商事", "別の値"]],  # 同一視グループ外への変化
        matchers=[matcher],
    )
    assert result.has_differences, "グループ外への変化が差分なしと判定された"


def t_equivalence_all_columns_wildcard():
    matcher = EquivalenceMatcher(
        column_idx=ALL_COLUMNS,
        sheet=None,
        values=["-", ""],
    )
    result = run_diff(
        [["-", "値A"], ["", "値B"]],
        [["", "値A"], ["-", "値B"]],  # 全列で "-"/"" が入れ替わっているだけ
        matchers=[matcher],
    )
    assert not result.has_differences, "全列ワイルドカードで差分が検出された"


# --- カスタムマッチャー適用列でも _x000D_ / 改行コード差異を正規化する（issue #19）---

def t_equivalence_normalizes_x000d():
    """
    全列適用(ALL_COLUMNS)の equivalence マッチャーが指定されていても、
    Excel由来の _x000D_ (セル内改行の内部テキスト表現) や CRLF/CR の
    表記ゆれは差分として検出されないこと。
    """
    matcher = EquivalenceMatcher(
        column_idx=ALL_COLUMNS,
        sheet=None,
        values=["-", ""],
    )
    result = run_diff(
        [["名前", "選択肢"], ["A商事", "0:いいえ_x000D_\n1:はい"]],
        [["名前", "選択肢"], ["A商事", "0:いいえ\n1:はい"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "_x000D_ の表記ゆれがマッチャー適用列で誤検出された"


def t_mapping_matcher_normalizes_x000d():
    """MappingMatcher が適用される列でも同様に正規化されること。"""
    matcher = MappingMatcher(
        column_idx=1,
        sheet=None,
        pairs=[("旧コード", "新コード")],
    )
    result = run_diff(
        [["名前", "コード"], ["A商事", "説明\r\n続き"]],
        [["名前", "コード"], ["A商事", "説明\n続き"]],  # CRLF → LF のみの差
        matchers=[matcher],
    )
    assert not result.has_differences, "CRLF表記ゆれがMappingMatcher適用列で誤検出された"


def t_lcs_row_key_normalizes_x000d_unmatched_column():
    """
    マッチャー未適用列でも、LCSの行マッチング用キー生成(_normalize_row_key)が
    _x000D_ / 改行コードを正規化すること（他列は完全一致の行がEQUALになる）。
    """
    result = run_diff(
        [["No", "選択肢"], [1, "0:いいえ_x000D_\n1:はい"]],
        [["No", "選択肢"], [1, "0:いいえ\n1:はい"]],
    )
    assert not result.has_differences, "_x000D_ の表記ゆれがLCS行マッチングで誤検出された"


# --- カスタムマッチャー: numeric（数値/数字文字列の型違いを同一視、issue #14）---

def t_numeric_matcher_int_vs_str():
    """int(128) と str('128') が同一視されること。"""
    matcher = NumericMatcher(column_idx=1, sheet=None)
    result = run_diff(
        [["名前", "文字数上限"], ["A商事", 128]],
        [["名前", "文字数上限"], ["A商事", "128"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "int/str の型違いが数値として同一視されなかった"


def t_numeric_matcher_float_vs_str():
    """float と数字文字列も同一視されること。"""
    matcher = NumericMatcher(column_idx=1, sheet=None)
    result = run_diff(
        [["名前", "小数点"], ["A商事", 1.5]],
        [["名前", "小数点"], ["A商事", "1.5"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "float/str の型違いが数値として同一視されなかった"


def t_numeric_matcher_different_numbers_still_diff():
    """数値として値そのものが異なる場合は引き続き差分として検出されること。"""
    matcher = NumericMatcher(column_idx=1, sheet=None)
    result = run_diff(
        [["名前", "文字数上限"], ["A商事", 128]],
        [["名前", "文字数上限"], ["A商事", "129"]],
        matchers=[matcher],
    )
    assert result.has_differences, "数値として異なる値が差分なしと判定された"


def t_numeric_matcher_non_numeric_fallback():
    """"-" のような非数値は従来通り通常の文字列比較で区別されること。"""
    matcher = NumericMatcher(column_idx=1, sheet=None)
    result = run_diff(
        [["名前", "文字数上限"], ["A商事", "-"]],
        [["名前", "文字数上限"], ["A商事", "128"]],
        matchers=[matcher],
    )
    assert result.has_differences, "非数値から数値への変化が差分なしと判定された"


def t_numeric_matcher_non_numeric_unchanged():
    """非数値同士で値が同じ場合は差分なしのまま。"""
    matcher = NumericMatcher(column_idx=1, sheet=None)
    result = run_diff(
        [["名前", "文字数上限"], ["A商事", "-"]],
        [["名前", "文字数上限"], ["A商事", "-"]],
        matchers=[matcher],
    )
    assert not result.has_differences, "非数値の無変更行が誤って差分ありと判定された"


def t_numeric_matcher_lcs_row_key():
    """LCSの行マッチング（normalize_old/new）でも int/str が同一視されること。"""
    result = run_diff(
        [["No", "文字数上限"], [1, 128], [2, "-"]],
        [["No", "文字数上限"], [1, "128"], [2, "-"]],
        matchers=[NumericMatcher(column_idx=1, sheet=None)],
    )
    assert not result.has_differences, "LCS行キー生成でint/strの型違いが同一視されなかった"


# --- can_handle（issue #23: ChainMatcherのサブマッチャー選択に使う）---

def t_numeric_matcher_can_handle_true_when_both_numeric():
    matcher = NumericMatcher(column_idx=1, sheet=None)
    assert matcher.can_handle(128, "128") is True


def t_numeric_matcher_can_handle_false_when_either_non_numeric():
    matcher = NumericMatcher(column_idx=1, sheet=None)
    assert matcher.can_handle("-", "128") is False
    assert matcher.can_handle("-", "-") is False


def t_default_can_handle_is_always_true():
    """can_handle をオーバーライドしないマッチャーは常にTrue（後方互換）。"""
    matcher = MappingMatcher(column_idx=1, sheet=None, pairs=[("旧", "新")])
    assert matcher.can_handle("何でも", "任意の値") is True


def t_equivalence_can_handle_only_group_values():
    """equivalence は old/new のどちらかが値集合に含まれるときだけ True（issue #28）。"""
    matcher = EquivalenceMatcher(column_idx=1, sheet=None, values=["-", ""])
    assert matcher.can_handle("-", "別の値") is True
    assert matcher.can_handle("別の値", None) is True
    assert matcher.can_handle("何でも", "任意の値") is False


def t_equivalence_sentinel_text_not_in_group():
    """セル値が内部の目印と同じ文字列でも、集合の値とは同一視しない。"""
    matcher = EquivalenceMatcher(column_idx=1, sheet=None, values=["-", ""])
    assert not matcher.matches("__excel_diff_equiv__", "-")
    assert matcher.normalize_old("__excel_diff_equiv__") != matcher.normalize_new("-")


# --- ChainMatcher: 複数マッチャーの合成（issue #23、numericの空欄同一視版）---

def _numeric_then_blank_chain(col_idx=1, sheet=None):
    """numeric で扱えない値は equivalence("-"/空欄同一視) にフォールバックするchain。"""
    return ChainMatcher(
        column_idx=col_idx,
        sheet=sheet,
        sub_matchers=[
            NumericMatcher(col_idx, sheet),
            EquivalenceMatcher(col_idx, sheet, values=["-", ""]),
        ],
    )


def t_chain_matcher_numeric_int_vs_str():
    """chainの1段目(numeric)が扱える値は数値として同一視されること。"""
    result = run_diff(
        [["名前", "最大文字数"], ["A商事", 128]],
        [["名前", "最大文字数"], ["A商事", "128"]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert not result.has_differences, "chain経由でint/str同一視が機能しなかった"


def t_chain_matcher_falls_back_to_blank_equivalence():
    """
    numericでは扱えない「"-" と空欄(None)」が、chainの2段目(equivalence)で
    同一視されること（issue #20で発生した疑似差分の再発防止）。
    """
    result = run_diff(
        [["名前", "最小値"], ["A商事", "-"]],
        [["名前", "最小値"], ["A商事", None]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert not result.has_differences, "chainのフォールバックで「-」と空欄が同一視されなかった"


def t_chain_matcher_rejects_non_blank_diff():
    """chainのどの段でも扱えない変化は引き続き差分として検出されること。"""
    result = run_diff(
        [["名前", "最小値"], ["A商事", "-"]],
        [["名前", "最小値"], ["A商事", "別の値"]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert result.has_differences, "chainでグループ外への変化が差分なしと判定された"


def t_chain_matcher_numeric_priority_over_blank():
    """数値として異なる値は、equivalenceの"-"にたまたま合致しなければ差分あり。"""
    result = run_diff(
        [["名前", "最大文字数"], ["A商事", 128]],
        [["名前", "最大文字数"], ["A商事", "129"]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert result.has_differences, "chainで数値として異なる値が差分なしと判定された"


def t_chain_matcher_lcs_row_key_numeric():
    """LCSの行マッチングでもchainの1段目(numeric)による同一視が効くこと。"""
    result = run_diff(
        [["No", "最大文字数"], [1, 128], [2, "-"]],
        [["No", "最大文字数"], [1, "128"], [2, "-"]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert not result.has_differences, "LCS行キー生成でchainのnumeric同一視が効かなかった"


def t_chain_matcher_lcs_row_key_blank_fallback():
    """LCSの行マッチングでもchainのフォールバック(equivalence)による同一視が効くこと。"""
    result = run_diff(
        [["No", "最小値"], [1, "-"]],
        [["No", "最小値"], [1, None]],
        matchers=[_numeric_then_blank_chain()],
    )
    assert not result.has_differences, "LCS行キー生成でchainのblankフォールバックが効かなかった"


def t_chain_matcher_requires_at_least_one_sub_matcher():
    try:
        ChainMatcher(column_idx=1, sheet=None, sub_matchers=[])
        assert False, "空のsub_matchersでエラーにならなかった"
    except ValueError:
        pass


def t_load_config_reads_chain_matcher():
    """JSON設定ファイルから chain タイプ（numeric + equivalence フォールバック）を読み込めること。"""
    import json
    import tempfile

    config_data = {
        "matchers": [
            {"type": "chain", "column": "B", "of": [
                {"type": "numeric"},
                {"type": "equivalence", "values": ["-", ""]},
            ]},
        ],
    }
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".json", delete=False, encoding="utf-8"
    ) as f:
        json.dump(config_data, f)
        path = f.name
    try:
        config = load_config(path)
        matcher = config.matchers[0]
        assert isinstance(matcher, ChainMatcher)
        assert len(matcher.sub_matchers) == 2
        assert matcher.matches(128, "128"), "JSON経由のchainでnumeric同一視が機能しなかった"
        assert matcher.matches("-", None), "JSON経由のchainでblankフォールバックが機能しなかった"
    finally:
        os.unlink(path)


# --- ChainMatcher: equivalence を重ねる（issue #28）---

def _variant_then_blank_chain(col_idx=1):
    """表記ゆれ群の同一視と「-」/空欄の同一視を1列に重ねるchain。"""
    return ChainMatcher(
        column_idx=col_idx,
        sheet=None,
        sub_matchers=[
            EquivalenceMatcher(col_idx, None, values=["ユーザー ローカル", "ユーザーローカル"]),
            EquivalenceMatcher(col_idx, None, values=["-", ""]),
        ],
    )


def t_chain_equivalence_variants_equal():
    """chainの1段目の集合の値同士は差分なし。"""
    result = run_diff(
        [["名前", "区分"], ["A", "ユーザー ローカル"]],
        [["名前", "区分"], ["A", "ユーザーローカル"]],
        matchers=[_variant_then_blank_chain()],
    )
    assert not result.has_differences, "1段目の表記ゆれが同一視されなかった"


def t_chain_equivalence_second_group_reached():
    """1段目の集合に無い値は2段目に回り、「-」と空欄が同一視される。"""
    result = run_diff(
        [["名前", "区分"], ["A", "-"]],
        [["名前", "区分"], ["A", None]],
        matchers=[_variant_then_blank_chain()],
    )
    assert not result.has_differences, "2段目の「-」/空欄同一視に処理が回らなかった"


def t_chain_equivalence_cross_group_cell_diff():
    """1段目の集合の値と空欄の間の変化はセル比較で差分になる。"""
    m = _variant_then_blank_chain()
    assert not m.matches("ユーザーローカル", None)
    assert not m.matches(None, "ユーザー ローカル")
    assert not m.matches("-", "ユーザーローカル")


def t_chain_equivalence_cross_group_lcs_diff():
    """
    1段目の集合の値と空欄はLCSの行キーでも別物になり、差分として検出される
    （集合ごとに正規化キーを分けないと EQUAL 行として見逃す）。
    """
    result = run_diff(
        [["No", "区分"], [1, "ユーザー ローカル"]],
        [["No", "区分"], [1, None]],
        matchers=[_variant_then_blank_chain()],
    )
    assert result.has_differences, "LCS行キーで別集合の値が同一視された"
    tags = [rd.tag for rd in result.sheet_diffs[0].row_diffs]
    assert RowTag.EQUAL in tags and RowTag.MODIFY in tags, tags


def t_chain_equivalence_outside_both_groups_diff():
    """どちらの集合にも無い値の変化は差分あり。"""
    result = run_diff(
        [["名前", "区分"], ["A", "システム"]],
        [["名前", "区分"], ["A", "グローバル"]],
        matchers=[_variant_then_blank_chain()],
    )
    assert result.has_differences


# --- 行番号の正確性 ---

def t_row_numbers():
    result = run_diff(
        [["A"], ["B"], ["C"], ["D"]],
        [["A"], ["C"], ["D"]],  # B 削除
    )
    sd = result.sheet_diffs[0]
    deleted = [rd for rd in sd.row_diffs if rd.tag == RowTag.DELETE]
    assert len(deleted) == 1
    assert deleted[0].old_row.row_idx == 2, f"削除行の行番号が {deleted[0].old_row.row_idx} になった（期待値: 2）"

    # C, D の新側行番号が正しいか
    equal_rows = [rd for rd in sd.row_diffs if rd.tag == RowTag.EQUAL and rd.old_row is not None]
    old_idxs = [rd.old_row.row_idx for rd in equal_rows]
    new_idxs = [rd.new_row.row_idx for rd in equal_rows]
    assert old_idxs == [1, 3, 4], f"old行番号が {old_idxs} になった"
    assert new_idxs == [1, 2, 3], f"new行番号が {new_idxs} になった"


# ---------------------------------------------------------------------------
# 列フィルタ テスト
# ---------------------------------------------------------------------------

def t_parse_col_spec_single():
    """parse_col_spec: 単一列 "B" → {1}"""
    assert parse_col_spec("B") == {1}


def t_parse_col_spec_range():
    """parse_col_spec: 連続範囲 "A:C" → {0,1,2}"""
    assert parse_col_spec("A:C") == {0, 1, 2}


def t_parse_col_spec_noncontiguous():
    """parse_col_spec: 飛び地 "A,C,E" → {0,2,4}"""
    assert parse_col_spec("A,C,E") == {0, 2, 4}


def t_parse_col_spec_mixed():
    """parse_col_spec: 混在 "A:C,E" → {0,1,2,4}"""
    assert parse_col_spec("A:C,E") == {0, 1, 2, 4}


def t_col_filter_excludes_diff():
    """列フィルタ: 除外列の変更は差分として検出しない"""
    # 列A(idx=0)のみ比較、列B(idx=1)は除外
    # 列Bが変わっても差分なし
    config = DiffConfig(global_col_filter={0})
    result = run_diff(
        [["同じ", "旧値"]],
        [["同じ", "新値"]],
        config=config,
    )
    assert not result.has_differences, "除外列の変更が差分として検出された"


def t_col_filter_detects_included_diff():
    """列フィルタ: 対象列の変更は差分として検出し、除外列は cell_diffs に含まない"""
    # 列A・B(idx=0,1)を比較対象、列C(idx=2)は除外
    # 列B が変わる → MODIFY として検出され、cell_diffs は col_idx=1 のみ
    config = DiffConfig(global_col_filter={0, 1})
    result = run_diff(
        [["同じID", "旧値B", "除外列値"]],
        [["同じID", "新値B", "除外列値変更"]],
        config=config,
    )
    assert result.has_differences, "対象列の変更が検出されなかった"
    sd = result.sheet_diffs[0]
    modified = [rd for rd in sd.row_diffs if rd.tag == RowTag.MODIFY]
    assert len(modified) == 1, f"MODIFY行が {len(modified)} 件（期待値: 1）"
    changed_cols = {cd.col_idx for cd in modified[0].cell_diffs}
    assert 1 in changed_cols, "B列(idx=1)の差分が検出されなかった"
    assert 0 not in changed_cols, "A列(idx=0)が誤って差分に含まれた"
    assert 2 not in changed_cols, "除外列(idx=2)が cell_diffs に含まれた"


def t_col_filter_row_lcs():
    """列フィルタ: 除外列の相違がLCSに影響しない（行マッチが正しく行われる）"""
    # 列B(idx=1)は除外（列A=idx=0のみ比較）
    # 旧行: ["A", "X"]  新行: ["A", "Y"] → 除外列Bが違っても EQUAL
    config = DiffConfig(global_col_filter={0})
    result = run_diff(
        [["A", "X"]],
        [["A", "Y"]],
        config=config,
    )
    assert not result.has_differences


def t_col_filter_stored_in_sheet_diff():
    """SheetDiff に col_filter が格納されている"""
    config = DiffConfig(global_col_filter={0, 2})
    result = run_diff(
        [["A", "B", "C"]],
        [["A", "B", "C"]],
        config=config,
    )
    sd = result.sheet_diffs[0]
    assert sd.col_filter == {0, 2}


# ---------------------------------------------------------------------------
# 文字レベルdiff テスト (_render_cell_pair_diff)
# ---------------------------------------------------------------------------

def char_diff(old_val, new_val) -> tuple[str, str]:
    """CellData を作って _render_cell_pair_diff を呼ぶ薄いラッパー。"""
    return _render_cell_pair_diff(CellData(old_val), CellData(new_val))


def assert_marks(html_str: str, expected_texts: list[str], mark_class: str):
    """expected_texts のそれぞれが <mark class="..."> で囲まれているか検証する。"""
    for text in expected_texts:
        tag = f'<mark class="{mark_class}">{text}</mark>'
        assert tag in html_str, f'"{text}" が {mark_class} でマークされていない\n  actual: {html_str}'


def assert_raises(exc_type, fn):
    """fn() を実行し、exc_type が送出されることを検証する。"""
    try:
        fn()
    except exc_type:
        return
    except Exception as e:
        raise AssertionError(
            f"{exc_type.__name__} ではなく {type(e).__name__} が発生した: {e}"
        )
    raise AssertionError(f"{exc_type.__name__} が発生しなかった")


def assert_no_mark(html_str: str, texts: list[str]):
    """texts のいずれも <mark> で囲まれていないことを検証する。"""
    for text in texts:
        assert f'<mark' not in html_str.split(text)[0].rsplit('<mark', 1)[-1] \
               or text not in html_str, \
            f'"{text}" が意図せずマークされている\n  actual: {html_str}'


# --- 全角テキスト ---

def t_char_zenkaku_append():
    """全角: 末尾追加 "みかん" → "みかんジュース" """
    old_h, new_h = char_diff("みかん", "みかんジュース")
    assert "みかん" in old_h, "旧: 共通部分が消えた"
    assert_marks(new_h, ["ジュース"], "char-new")
    assert "char-del" not in old_h, "旧: 削除マークが出るはずない"


def t_char_zenkaku_prefix():
    """全角: 先頭追加 "東京" → "新東京" """
    old_h, new_h = char_diff("東京", "新東京")
    assert_marks(new_h, ["新"], "char-new")
    assert "東京" in new_h, "新: 共通部分が消えた"


def t_char_zenkaku_middle():
    """全角: 中間1文字変更 "東京都渋谷区" → "東京都新宿区" """
    old_h, new_h = char_diff("東京都渋谷区", "東京都新宿区")
    assert_marks(old_h, ["渋谷"], "char-del")
    assert_marks(new_h, ["新宿"], "char-new")
    assert "東京都" in old_h and "東京都" in new_h, "共通接頭辞が消えた"
    assert "区" in old_h and "区" in new_h, "共通接尾辞が消えた"


def t_char_zenkaku_full_replace():
    """全角: 完全置換 "りんご" → "バナナ" """
    old_h, new_h = char_diff("りんご", "バナナ")
    assert_marks(old_h, ["りんご"], "char-del")
    assert_marks(new_h, ["バナナ"], "char-new")


def t_char_zenkaku_trim():
    """全角: 末尾削除 "みかんジュース" → "みかん" """
    old_h, new_h = char_diff("みかんジュース", "みかん")
    assert_marks(old_h, ["ジュース"], "char-del")
    assert "char-new" not in new_h


# --- 半角英数 ---

def t_char_ascii_last():
    """半角: 末尾1文字変更 "ABC" → "ABD" """
    old_h, new_h = char_diff("ABC", "ABD")
    assert_marks(old_h, ["C"], "char-del")
    assert_marks(new_h, ["D"], "char-new")
    assert "AB" in old_h and "AB" in new_h


def t_char_ascii_middle():
    """半角: 中間変更 "商品コードA-001" → "商品コードB-001" """
    old_h, new_h = char_diff("商品コードA-001", "商品コードB-001")
    assert_marks(old_h, ["A"], "char-del")
    assert_marks(new_h, ["B"], "char-new")
    assert "商品コード" in old_h
    assert "-001" in old_h and "-001" in new_h


def t_char_version():
    """半角: バージョン番号 "v1.0.0" → "v1.2.0" """
    old_h, new_h = char_diff("v1.0.0", "v1.2.0")
    assert_marks(old_h, ["0"], "char-del")   # 2番目の0が変わる
    assert_marks(new_h, ["2"], "char-new")


# --- 数値 ---

def t_char_number_single():
    """数値: 1桁変更 60 → 70 """
    old_h, new_h = char_diff(60, 70)
    assert_marks(old_h, ["6"], "char-del")
    assert_marks(new_h, ["7"], "char-new")
    assert "0" in old_h and "0" in new_h


def t_char_number_middle():
    """数値: 4桁→4桁 1200 → 1400 """
    old_h, new_h = char_diff(1200, 1400)
    assert_marks(old_h, ["2"], "char-del")
    assert_marks(new_h, ["4"], "char-new")
    assert "1" in old_h and "00" in old_h


def t_char_number_digit_increase():
    """数値: 桁数増加 999 → 1000 """
    old_h, new_h = char_diff(999, 1000)
    # 全文字が変わる or 部分的にマークされる（どちらでも可）
    # 重要なのは old に char-del、new に char-new が含まれること
    assert "char-del" in old_h
    assert "char-new" in new_h


def t_char_float():
    """数値: 小数 3.14 → 3.15 """
    old_h, new_h = char_diff(3.14, 3.15)
    assert_marks(old_h, ["4"], "char-del")
    assert_marks(new_h, ["5"], "char-new")
    assert "3.1" in old_h and "3.1" in new_h


# --- 特殊ケース ---

def t_char_none_to_value():
    """空→値: None → "新規追加" """
    old_h, new_h = char_diff(None, "新規追加")
    assert old_h == "", f"旧: None は空文字列になるはず。actual: {old_h}"
    assert_marks(new_h, ["新規追加"], "char-new")


def t_char_value_to_none():
    """値→空: "削除予定" → None """
    old_h, new_h = char_diff("削除予定", None)
    assert_marks(old_h, ["削除予定"], "char-del")
    assert new_h == "", f"新: None は空文字列になるはず。actual: {new_h}"


def t_char_same_value():
    """同一値: 差分なし → mark タグなし """
    old_h, new_h = char_diff("変更なし", "変更なし")
    assert "char-del" not in old_h, "同一値なのに char-del が出た"
    assert "char-new" not in new_h, "同一値なのに char-new が出た"
    assert "変更なし" in old_h and "変更なし" in new_h


def t_char_zenkaku_numbers():
    """全角数字: "１２３" → "１２４" """
    old_h, new_h = char_diff("１２３", "１２４")
    assert_marks(old_h, ["３"], "char-del")
    assert_marks(new_h, ["４"], "char-new")
    assert "１２" in old_h and "１２" in new_h


def t_char_mixed_date():
    """混在: "2024年1月期" → "2024年3月期" """
    old_h, new_h = char_diff("2024年1月期", "2024年3月期")
    assert_marks(old_h, ["1"], "char-del")
    assert_marks(new_h, ["3"], "char-new")
    assert "2024年" in old_h and "月期" in old_h


# ---------------------------------------------------------------------------
# サブキー照合: DiffConfig バリデーション
# ---------------------------------------------------------------------------

def t_subkey_overlap_with_key_cols_raises():
    """主キー列とサブキー列に同じ列を指定するとエラー"""
    assert_raises(
        ValueError,
        lambda: DiffConfig(diff_mode="key", key_cols=[1, 2], sub_key_cols=[2, 3]),
    )


def t_subkey_without_key_mode_raises():
    """diff_mode が key でないのに sub_key_cols を指定するとエラー"""
    assert_raises(
        ValueError,
        lambda: DiffConfig(diff_mode="lcs", key_cols=[1], sub_key_cols=[2]),
    )


def t_subkey_without_key_cols_raises():
    """key_cols が空なのに sub_key_cols だけ指定するとエラー"""
    assert_raises(
        ValueError,
        lambda: DiffConfig(diff_mode="key", key_cols=[], sub_key_cols=[1]),
    )


def t_load_config_reads_sub_key_cols():
    """JSON設定ファイル（--matchers）から sub_key_cols を読み込める（key_colsと同様）。"""
    import json
    import tempfile
    data = {
        "diff_mode": "key",
        "key_cols": "A",
        "sub_key_cols": "B",
        "matchers": [],
    }
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".json", delete=False, encoding="utf-8"
    ) as f:
        json.dump(data, f)
        path = f.name
    try:
        config = load_config(path)
        assert config.key_cols == [0], f"key_cols が {config.key_cols}"
        assert config.sub_key_cols == [1], f"sub_key_cols が {config.sub_key_cols}"
    finally:
        os.remove(path)


# ---------------------------------------------------------------------------
# サブキー照合: コアロジック（diff_files 経由）
# ---------------------------------------------------------------------------

def t_subkey_rescues_unmatched_pair():
    """主キーで一致しなかった行同士が、一意なサブキーで救済される。
    救済されたペアでは主キー列も差分比較対象になる。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "S1", "X"], ["K2", "S2", "Y"]],
        [["K1", "S1", "X"], ["K3", "S2", "Z"]],
        config=config,
    )
    sd = result.sheet_diffs[0]

    # K1行は主キー一致でそのままEQUAL
    equal_rows = [rd for rd in sd.row_diffs if rd.tag == RowTag.EQUAL]
    assert len(equal_rows) == 1, f"EQUAL行が{len(equal_rows)}件（期待値: 1）"

    # K2/K3行はサブキー(S2)で救済されMODIFY。主キー列(col0)も差分に含まれる
    modified = [rd for rd in sd.row_diffs if rd.tag == RowTag.MODIFY]
    assert len(modified) == 1, f"MODIFY行が{len(modified)}件（期待値: 1）"
    rd = modified[0]
    assert rd.matched_by == "subkey", f"matched_by が {rd.matched_by}（期待値: 'subkey'）"
    changed_cols = {cd.col_idx for cd in rd.cell_diffs}
    assert 0 in changed_cols, "サブキー救済ペアで主キー列(col0)の差分が検出されなかった"
    assert 2 in changed_cols, "通常列(col2)の差分が検出されなかった"

    assert not any(rd.tag in (RowTag.DELETE, RowTag.INSERT) for rd in sd.row_diffs), \
        "サブキーで救済できるはずの行が削除/追加になった"


def t_subkey_ambiguous_match_falls_back():
    """サブキー値が旧側2件・新側1件など曖昧な場合は救済せず、
    そのままDELETE/INSERTになる（安全側フォールバック）。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "S1", "A"], ["K2", "SX", "B"], ["K3", "SX", "C"]],
        [["K1", "S1", "A"], ["K9", "SX", "D"]],
        config=config,
    )
    sd = result.sheet_diffs[0]

    assert not any(rd.matched_by == "subkey" for rd in sd.row_diffs), \
        "曖昧一致なのにサブキー救済されてしまった"
    deleted_keys = {rd.old_row.cells[0].value for rd in sd.row_diffs if rd.tag == RowTag.DELETE}
    inserted_keys = {rd.new_row.cells[0].value for rd in sd.row_diffs if rd.tag == RowTag.INSERT}
    assert deleted_keys == {"K2", "K3"}, f"DELETE行のキーが {deleted_keys}"
    assert inserted_keys == {"K9"}, f"INSERT行のキーが {inserted_keys}"


def t_subkey_blank_never_matches():
    """サブキー値が旧・新とも空欄の行同士はサブキー一致とみなさない。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "S1", "A"], ["K2", None, "B"]],
        [["K1", "S1", "A"], ["K9", None, "C"]],
        config=config,
    )
    sd = result.sheet_diffs[0]

    assert not any(rd.matched_by == "subkey" for rd in sd.row_diffs), \
        "空欄サブキー同士なのに救済されてしまった"
    tags = {rd.tag for rd in sd.row_diffs}
    assert RowTag.DELETE in tags and RowTag.INSERT in tags


def t_subkey_rescues_duplicate_key_overflow_row():
    """主キーが重複した行（2件目以降）も、サブキー救済の対象プールに含まれる。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "SA", "first"], ["K1", "SB", "second"]],   # K1が重複、2件目はold_nullへ
        [["K1", "SA", "first"], ["K2", "SB", "newsecond"]],  # K2は主キーで対応先なし
        config=config,
    )
    sd = result.sheet_diffs[0]

    rescued = [rd for rd in sd.row_diffs if rd.matched_by == "subkey"]
    assert len(rescued) == 1, f"サブキー救済された行が{len(rescued)}件（期待値: 1）"
    assert rescued[0].old_row.cells[2].value == "second"
    assert rescued[0].new_row.cells[2].value == "newsecond"


# ---------------------------------------------------------------------------
# サブキー照合: HTML出力の色分け (_render_row_pair)
# ---------------------------------------------------------------------------

def t_subkey_preserves_old_row_order_when_rescued():
    """サブキー救済されたペアも、旧ファイルの行順の位置に表示される
    （SPEC.md 5-6: 表示順は旧ファイルの行順を基準とする、という既存の不変条件）。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "SA", "a"], ["K2", "SB", "b"], ["K3", "SC", "c"]],
        [["K1", "SA", "a"], ["K3", "SC", "c"], ["K9", "SB", "d"]],
        config=config,
    )
    sd = result.sheet_diffs[0]
    keys = [
        (rd.old_row.cells[0].value if rd.old_row else None,
         rd.new_row.cells[0].value if rd.new_row else None)
        for rd in sd.row_diffs
    ]
    assert keys == [("K1", "K1"), ("K2", "K9"), ("K3", "K3")], (
        f"旧ファイルの行順（K1, K2/K9, K3）を保持していない: {keys}"
    )


def t_subkey_preserves_old_row_order_when_unrescued():
    """サブキーで救済されない（曖昧一致にもならない、単に候補がない）DELETE行も、
    旧ファイルの行順の位置に表示される。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [["K1", "SA"], ["K2", "SX"], ["K3", "SY"]],
        [["K1", "SA"], ["K3", "SY"]],
        config=config,
    )
    sd = result.sheet_diffs[0]
    keys = [
        (rd.old_row.cells[0].value if rd.old_row else None,
         rd.new_row.cells[0].value if rd.new_row else None)
        for rd in sd.row_diffs
    ]
    assert keys == [("K1", "K1"), ("K2", None), ("K3", "K3")], (
        f"旧ファイルの行順（K1, K2(削除), K3）を保持していない: {keys}"
    )


def t_subkey_old_row_index_stays_ascending():
    """不変条件: old_row を持つ行は、シート内のどこであっても
    old_row_idx が単調増加でなければならない（表示順が旧ファイルの
    行順から外れていないことの直接的な検証）。
    サブキーで救済されるかどうかに関わらず、ランダムなキー配置で検証する。"""
    config = DiffConfig(diff_mode="key", key_cols=[0], sub_key_cols=[1])
    result = run_diff(
        [
            ["K1", "SA", "a"], ["K2", "SB", "b"], ["K3", "SC", "c"],
            ["K4", "SD", "d"], ["K5", None, "e"], ["K5", "SF", "f"],  # K5重複
        ],
        [
            ["K1", "SA", "a"], ["K3", "SX", "c2"],  # K3は主キー一致(MODIFY)
            ["K9", "SB", "b2"],                      # K2をサブキー救済
            ["K10", "SD", "d2"],                     # K4をサブキー救済
            ["K11", "SF", "f2"],                     # 重複キー行2件目を救済
        ],
        config=config,
    )
    sd = result.sheet_diffs[0]
    old_indices = [rd.old_row.row_idx for rd in sd.row_diffs if rd.old_row is not None]
    assert old_indices == sorted(old_indices), (
        f"old_row_idx が単調増加でない（表示順が旧ファイルの行順から外れている）: {old_indices}"
    )


def t_subkey_matched_row_highlights_key_col():
    """サブキー救済ペアでは、旧主キー列のセルに専用クラス cell-modified-subkey が付く。
    サブキーと無関係な通常の変更列は従来通り cell-modified のまま。"""
    old_row = make_sheet("S", [["K2", "B"]]).rows[0]
    new_row = make_sheet("S", [["K9", "C"]]).rows[0]
    rd = RowDiff(
        RowTag.MODIFY,
        old_row,
        new_row,
        cell_diffs=[
            CellDiff(col_idx=0, old_cell=old_row.cells[0], new_cell=new_row.cells[0]),
            CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1]),
        ],
        matched_by="subkey",
    )
    left_tr, right_tr = _render_row_pair(rd, max_cols=2, col_filter=None, row_idx=1, key_cols=[0])

    assert 'class="cell-modified-subkey"' in left_tr, f"旧側に専用クラスが付かなかった: {left_tr}"
    assert 'class="cell-modified-subkey"' in right_tr, f"新側に専用クラスが付かなかった: {right_tr}"
    # col1（通常の変更列）は通常のcell-modifiedのまま
    assert left_tr.count('class="cell-modified"') == 1, f"通常列の扱いが変わった: {left_tr}"
    assert right_tr.count('class="cell-modified"') == 1, f"通常列の扱いが変わった: {right_tr}"


def t_normal_modify_row_has_no_subkey_class():
    """主キー一致による通常のMODIFY行には cell-modified-subkey は付かない。"""
    old_row = make_sheet("S", [["A", "old"]]).rows[0]
    new_row = make_sheet("S", [["A", "new"]]).rows[0]
    rd = RowDiff(
        RowTag.MODIFY,
        old_row,
        new_row,
        cell_diffs=[CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])],
    )
    left_tr, right_tr = _render_row_pair(rd, max_cols=2, col_filter=None, row_idx=1, key_cols=[0])

    assert "cell-modified-subkey" not in left_tr
    assert "cell-modified-subkey" not in right_tr


# ---------------------------------------------------------------------------
# xlsx_diff_renderer（集約Excel出力）
# ---------------------------------------------------------------------------

def t_xlsx_equal_sheet_skipped():
    """status=='equal' のシートは出力行を生成しない（ヘッダー行のみ）。"""
    sheet = SheetDiff(name="Eq", status="equal", max_cols=1, col_letters=["A"])
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet])
    wb = xlsx_diff_renderer.render([fd])
    ws = wb.active
    assert ws.max_row == 1, f"equalシートなのに行が出力された: max_row={ws.max_row}"


def t_xlsx_sheet_added_deleted_summary_row():
    """シート丸ごと追加・削除は要約1行のみ。種類列以外(E〜I)は空欄。"""
    added = SheetDiff(name="New", status="added", max_cols=2, col_letters=["A", "B"])
    deleted = SheetDiff(name="Old", status="deleted", max_cols=2, col_letters=["A", "B"])
    fd = FileDiff(
        old_path="o.xlsx", new_path="n.xlsx",
        sheet_diffs=[added, deleted], has_differences=True,
    )
    wb = xlsx_diff_renderer.render([fd])
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 2, f"要約行数が想定と異なる: {rows}"
    assert rows[0][2] == "New" and rows[0][3] == "シート追加"
    assert rows[0][4] is None, f"E列が空欄でない: {rows[0]}"
    assert rows[1][2] == "Old" and rows[1][3] == "シート削除"


def t_xlsx_row_delete_insert_key_only():
    """行単位の削除・追加は1行ずつ。E列(比較キー)のみ埋まり、F〜I列は空欄。"""
    old_row = make_sheet("S", [["K1", "x"]]).rows[0]
    new_row = make_sheet("S", [["K2", "y"]]).rows[0]
    sheet = SheetDiff(
        name="Sheet1", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0],
        row_diffs=[
            RowDiff(RowTag.DELETE, old_row=old_row),
            RowDiff(RowTag.INSERT, new_row=new_row),
        ],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 2

    assert rows[0][3] == "削除" and rows[0][4] == "K1"
    assert rows[0][5] is None and rows[0][6] is None
    assert rows[0][7] is None and rows[0][8] is None

    assert rows[1][3] == "追加" and rows[1][4] == "K2"
    assert rows[1][5] is None and rows[1][6] is None
    assert rows[1][7] is None and rows[1][8] is None


def t_xlsx_modify_splits_per_cell_and_resolves_header():
    """MODIFYは1 CellDiff=1行に分かれ、G列は header_row から解決される。"""
    header_row_data = make_sheet("S", [["ID", "Name", "Val"]]).rows[0]  # row_idx=1
    old_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("apple"), CellData("100")])
    new_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("apple2"), CellData("150")])
    cd_name = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    cd_val = CellDiff(col_idx=2, old_cell=old_row.cells[2], new_cell=new_row.cells[2])
    header_rd = RowDiff(RowTag.EQUAL, header_row_data, header_row_data)
    modify_rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd_name, cd_val])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=3, col_letters=["A", "B", "C"],
        key_cols=[0], row_diffs=[header_rd, modify_rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=1)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 2, f"1 CellDiff=1行になっていない: {rows}"
    assert rows[0][4] == "K1" and rows[0][6] == "Name"
    assert rows[1][4] == "K1" and rows[1][6] == "Val"


def t_xlsx_header_row_zero_falls_back_to_column_letter():
    """header_row=0（ヘッダーなし扱い）のとき、G列は列番号表記になる。"""
    old_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("a")])
    new_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("b")])
    cd = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0)
    ws = wb.active
    row = list(ws.iter_rows(min_row=2, values_only=True))[0]
    assert row[6] == "B", f"列番号表記へのフォールバックが働かない: {row[6]!r}"


def t_xlsx_header_not_found_falls_back_to_column_letter():
    """header_row を指定してもシート内にその行が存在しない場合、列番号表記になる。"""
    old_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("a")])
    new_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("b")])
    cd = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=5)  # シート内に row_idx==5 の行はない
    ws = wb.active
    row = list(ws.iter_rows(min_row=2, values_only=True))[0]
    assert row[6] == "B"


def t_xlsx_rich_text_char_diff_colors():
    """H列は変更部分が赤字+取り消し線、I列は変更部分が緑字+太字のリッチテキストになる。"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock

    old_cell = CellData("apple100")
    new_cell = CellData("apple150")
    old_val, new_val = xlsx_diff_renderer._render_cell_pair_rich(old_cell, new_cell)

    assert isinstance(old_val, CellRichText), f"H列がリッチテキストでない: {old_val!r}"
    assert any(
        isinstance(b, TextBlock) and b.font.color.rgb.endswith("CF222E") and b.font.strike
        for b in old_val
    ), f"H列に赤字+取り消し線のrunがない: {list(old_val)!r}"

    assert isinstance(new_val, CellRichText), f"I列がリッチテキストでない: {new_val!r}"
    assert any(
        isinstance(b, TextBlock) and b.font.color.rgb.endswith("1A7F37") and b.font.b
        for b in new_val
    ), f"I列に緑字+太字のrunがない: {list(new_val)!r}"


def t_xlsx_control_chars_are_stripped_from_output_xml():
    """セル値にXMLで不正な制御文字（\\x0b等）が含まれていても、保存されるXMLに
    そのまま混入しない（Excelが「修復」を要求する破損ファイルを防ぐ回帰テスト）。
    openpyxlはプレーン文字列には IllegalCharacterError を出すが、CellRichText
    経由の値はこの検証をすり抜けるため、レンダラー側で明示的にサニタイズする。"""
    import zipfile
    import re as _re

    bad_old = CellData("apple\x0bpie")   # \x0b = vertical tab
    bad_new = CellData("apple\x1fjuice")  # \x1f = unit separator
    old_row = RowData(row_idx=2, cells=[CellData("K1\x0c"), bad_old])
    new_row = RowData(row_idx=2, cells=[CellData("K1\x0c"), bad_new])
    cd = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)

    wb = xlsx_diff_renderer.render([fd], header_row=0)

    import tempfile
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        path = f.name
    try:
        wb.save(path)  # IllegalCharacterError等が飛ばずに保存できること自体も確認
        with zipfile.ZipFile(path) as z:
            xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
        illegal = _re.findall(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", xml)
        assert not illegal, f"保存XMLに不正な制御文字が残っている: {illegal!r}"
    finally:
        os.remove(path)


def t_xlsx_no_diff_char_returns_plain_string():
    """文字列自体は完全一致（strikethrough差のみ等）の場合、無駄なリッチテキストにしない。"""
    old_cell = CellData("同じ値")
    new_cell = CellData("同じ値")
    old_val, new_val = xlsx_diff_renderer._render_cell_pair_rich(old_cell, new_cell)
    assert old_val == "同じ値" and isinstance(old_val, str)
    assert new_val == "同じ値" and isinstance(new_val, str)


def t_xlsx_subkey_purple_only_on_key_col():
    """サブキー救済ペアでは主キー列の変更行のみH/I列が紫背景になり、行全体は塗られない。
    通常データ列の変更行は行全体の背景色を付けない（変更行は無色でユーザー確定済み）。
    同じ行ペア（同一RowDiff）に属する行はF列（準比較キー）が両方とも埋まる。"""
    old_row = RowData(row_idx=2, cells=[CellData("K2"), CellData("x")])
    new_row = RowData(row_idx=2, cells=[CellData("K9"), CellData("y")])
    cd_key = CellDiff(col_idx=0, old_cell=old_row.cells[0], new_cell=new_row.cells[0])
    cd_other = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(
        RowTag.MODIFY, old_row, new_row,
        cell_diffs=[cd_key, cd_other], matched_by="subkey",
    )
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0, sub_key_cols=[1])
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2))

    key_row = rows[0]   # col_idx=0（主キー列）の変更行
    other_row = rows[1]  # col_idx=1（通常列）の変更行

    PURPLE = "FFE8DCFF"

    assert key_row[7].fill.fgColor.rgb == PURPLE, "主キー列変更行のH列が紫でない"
    assert key_row[8].fill.fgColor.rgb == PURPLE, "主キー列変更行のI列が紫でない"
    assert key_row[3].fill.fill_type is None, "主キー列変更行のD列(行全体)が塗られている"
    assert key_row[5].value == "x", f"F列(準比較キー)がsub_key_colsの値でない: {key_row[5].value!r}"

    assert other_row[7].fill.fill_type is None, "通常列変更行のH列に背景色が付いている"
    assert other_row[3].fill.fill_type is None, "通常列変更行のD列(行全体)に背景色が付いている"
    assert other_row[5].value == "x", "同じ行ペアなのに通常列側のF列が埋まっていない"


def t_xlsx_normal_modify_no_purple_but_subkey_value_always_filled():
    """通常のMODIFY（matched_by未設定＝サブキー救済されていない行）でも、
    --sub-key-cols 指定時はF列（準比較キー）が漏れなく埋まる（ユーザー要望により、
    サブキー救済の有無に関わらず常に編集する仕様に変更）。H/I列は紫にならない。"""
    old_row = RowData(row_idx=2, cells=[CellData("A"), CellData("old")])
    new_row = RowData(row_idx=2, cells=[CellData("A"), CellData("new")])
    cd = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0, sub_key_cols=[1])
    ws = wb.active
    row = list(ws.iter_rows(min_row=2))[0]
    assert row[5].value == "old", f"matched_by無しでもF列(準比較キー)が埋まるべき: {row[5].value!r}"
    assert row[7].fill.fill_type is None, "通常の変更行H列に背景色が付いている"
    assert row[8].fill.fill_type is None, "通常の変更行I列に背景色が付いている"


def t_xlsx_row_delete_insert_subkey_value_filled():
    """行単位の削除・追加でも --sub-key-cols 指定時はF列が埋まる
    （追加/削除はサブキー救済の対象にならないが、F列自体は他の行と同様に埋める）。"""
    old_row = make_sheet("S", [["K1", "subA"]]).rows[0]
    new_row = make_sheet("S", [["K2", "subB"]]).rows[0]
    sheet = SheetDiff(
        name="Sheet1", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0],
        row_diffs=[
            RowDiff(RowTag.DELETE, old_row=old_row),
            RowDiff(RowTag.INSERT, new_row=new_row),
        ],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0, sub_key_cols=[1])
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    assert rows[0][5] == "subA", f"削除行のF列(準比較キー)が埋まっていない: {rows[0][5]!r}"
    assert rows[1][5] == "subB", f"追加行のF列(準比較キー)が埋まっていない: {rows[1][5]!r}"


def t_xlsx_modify_row_has_no_background_fill():
    """変更行は種類に関わらず行全体の背景色を付けない（黄色背景の廃止）。"""
    old_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("old")])
    new_row = RowData(row_idx=2, cells=[CellData("K1"), CellData("new")])
    cd = CellDiff(col_idx=1, old_cell=old_row.cells[1], new_cell=new_row.cells[1])
    rd = RowDiff(RowTag.MODIFY, old_row, new_row, cell_diffs=[cd])
    sheet = SheetDiff(
        name="S", status="modified", max_cols=2, col_letters=["A", "B"],
        key_cols=[0], row_diffs=[rd],
    )
    fd = FileDiff(old_path="o.xlsx", new_path="n.xlsx", sheet_diffs=[sheet], has_differences=True)
    wb = xlsx_diff_renderer.render([fd], header_row=0)
    ws = wb.active
    row = list(ws.iter_rows(min_row=2))[0]
    for cell in row:
        assert cell.fill.fill_type is None, f"変更行に背景色が付いている: 列{cell.column}"


# ---------------------------------------------------------------------------
# メイン
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    print("=" * 50)
    print("excel-diff ユニットテスト")
    print("=" * 50)

    print("--- 列フィルタ ---")
    _run_test("parse_col_spec: 単一列",              t_parse_col_spec_single)
    _run_test("parse_col_spec: 連続範囲",            t_parse_col_spec_range)
    _run_test("parse_col_spec: 飛び地",              t_parse_col_spec_noncontiguous)
    _run_test("parse_col_spec: 混在",                t_parse_col_spec_mixed)
    _run_test("列フィルタ: 除外列は差分なし",         t_col_filter_excludes_diff)
    _run_test("列フィルタ: 対象列の差分を検出",       t_col_filter_detects_included_diff)
    _run_test("列フィルタ: LCSに影響しない",          t_col_filter_row_lcs)
    _run_test("列フィルタ: SheetDiffに格納",          t_col_filter_stored_in_sheet_diff)

    print()
    print("--- 差分エンジン ---")
    _run_test("差分なし",                            t_no_diff)
    _run_test("セル変更",                            t_cell_change)
    _run_test("行挿入（中間）",                      t_row_insert)
    _run_test("行削除（中間）",                      t_row_delete)
    _run_test("挿入と削除が混在",                    t_insert_and_delete)
    _run_test("シート追加",                          t_sheet_added)
    _run_test("シート削除",                          t_sheet_deleted)
    _run_test("マッチャー: 一致→差分なし",           t_matcher_equal)
    _run_test("マッチャー: マッピング外→差分あり",   t_matcher_not_in_mapping)
    _run_test("マッチャー: 一部列のみ一致",           t_matcher_partial)
    _run_test("マッチャー: シートスコープ",           t_matcher_sheet_scope)
    _run_test("equiv: 「-」と空白を同一視",   t_equivalence_hyphen_blank)
    _run_test("equiv: 無変更を誤検出しない", t_equivalence_unchanged_not_flagged)
    _run_test("equiv: グループ外は差分あり", t_equivalence_outside_group_still_diffs)
    _run_test("equiv: 全列ワイルドカード",   t_equivalence_all_columns_wildcard)
    _run_test("equiv: _x000D_の表記ゆれを正規化",     t_equivalence_normalizes_x000d)
    _run_test("mapping: CRLF表記ゆれを正規化",         t_mapping_matcher_normalizes_x000d)
    _run_test("LCS行キー: 未適用列の_x000D_を正規化",  t_lcs_row_key_normalizes_x000d_unmatched_column)
    _run_test("numeric: int/strの型違いを同一視",       t_numeric_matcher_int_vs_str)
    _run_test("numeric: float/strの型違いを同一視",     t_numeric_matcher_float_vs_str)
    _run_test("numeric: 値が異なれば差分あり",           t_numeric_matcher_different_numbers_still_diff)
    _run_test("numeric: 非数値は通常比較にフォールバック", t_numeric_matcher_non_numeric_fallback)
    _run_test("numeric: 非数値の無変更は差分なし",       t_numeric_matcher_non_numeric_unchanged)
    _run_test("numeric: LCS行キーでも型違いを同一視",     t_numeric_matcher_lcs_row_key)
    _run_test("can_handle: numericは両方数値の時のみTrue", t_numeric_matcher_can_handle_true_when_both_numeric)
    _run_test("can_handle: numericは非数値混在でFalse",   t_numeric_matcher_can_handle_false_when_either_non_numeric)
    _run_test("can_handle: 未オーバーライドは常にTrue",    t_default_can_handle_is_always_true)
    _run_test("chain: numeric段でint/str同一視",          t_chain_matcher_numeric_int_vs_str)
    _run_test("chain: equivalence段で「-」/空欄を同一視", t_chain_matcher_falls_back_to_blank_equivalence)
    _run_test("chain: グループ外は差分あり",              t_chain_matcher_rejects_non_blank_diff)
    _run_test("chain: 数値として異なれば差分あり",         t_chain_matcher_numeric_priority_over_blank)
    _run_test("chain: LCS行キーでnumeric同一視",           t_chain_matcher_lcs_row_key_numeric)
    _run_test("chain: LCS行キーでblankフォールバック",     t_chain_matcher_lcs_row_key_blank_fallback)
    _run_test("chain: サブマッチャー0件はエラー",          t_chain_matcher_requires_at_least_one_sub_matcher)
    _run_test("chain: JSON設定から読み込める",             t_load_config_reads_chain_matcher)
    _run_test("can_handle: equivalenceは集合の値の時のみTrue", t_equivalence_can_handle_only_group_values)
    _run_test("equiv: 目印と同じ文字列は集合外", t_equivalence_sentinel_text_not_in_group)
    _run_test("chain: equivalence重ね・1段目の表記ゆれ同一視", t_chain_equivalence_variants_equal)
    _run_test("chain: equivalence重ね・2段目に回る",       t_chain_equivalence_second_group_reached)
    _run_test("chain: equivalence重ね・別集合はセル差分",   t_chain_equivalence_cross_group_cell_diff)
    _run_test("chain: equivalence重ね・別集合はLCSでも差分", t_chain_equivalence_cross_group_lcs_diff)
    _run_test("chain: equivalence重ね・集合外は差分",       t_chain_equivalence_outside_both_groups_diff)
    _run_test("行番号の正確性",                      t_row_numbers)

    print()
    print("--- サブキー照合 ---")
    _run_test("サブキー: 主キーと重複でエラー",       t_subkey_overlap_with_key_cols_raises)
    _run_test("サブキー: LCSモードで指定するとエラー", t_subkey_without_key_mode_raises)
    _run_test("サブキー: 主キー未指定でエラー",         t_subkey_without_key_cols_raises)
    _run_test("サブキー: JSON設定から読み込める",       t_load_config_reads_sub_key_cols)
    _run_test("サブキー: 一意な一致で救済",             t_subkey_rescues_unmatched_pair)
    _run_test("サブキー: 曖昧一致は安全側フォールバック", t_subkey_ambiguous_match_falls_back)
    _run_test("サブキー: 空欄同士は一致させない",         t_subkey_blank_never_matches)
    _run_test("サブキー: 重複キー行の残りも救済対象",     t_subkey_rescues_duplicate_key_overflow_row)
    _run_test("サブキー: 救済ペアも旧行順を保持",         t_subkey_preserves_old_row_order_when_rescued)
    _run_test("サブキー: 未救済DELETEも旧行順を保持",     t_subkey_preserves_old_row_order_when_unrescued)
    _run_test("サブキー: old_row_idxが常に単調増加",      t_subkey_old_row_index_stays_ascending)
    _run_test("サブキー: 主キー列に専用色クラス",         t_subkey_matched_row_highlights_key_col)
    _run_test("サブキー: 通常MODIFYには専用色が付かない", t_normal_modify_row_has_no_subkey_class)

    print()
    print("--- 文字レベルdiff ---")
    _run_test("全角: 末尾追加",                      t_char_zenkaku_append)
    _run_test("全角: 先頭追加",                      t_char_zenkaku_prefix)
    _run_test("全角: 中間変更",                      t_char_zenkaku_middle)
    _run_test("全角: 完全置換",                      t_char_zenkaku_full_replace)
    _run_test("全角: 末尾削除",                      t_char_zenkaku_trim)
    _run_test("半角: 末尾1文字変更",                 t_char_ascii_last)
    _run_test("半角: 中間変更",                      t_char_ascii_middle)
    _run_test("半角: バージョン番号",                 t_char_version)
    _run_test("数値: 1桁変更",                       t_char_number_single)
    _run_test("数値: 4桁変更",                       t_char_number_middle)
    _run_test("数値: 桁数増加",                      t_char_number_digit_increase)
    _run_test("数値: 小数",                          t_char_float)
    _run_test("特殊: None → 値",                    t_char_none_to_value)
    _run_test("特殊: 値 → None",                    t_char_value_to_none)
    _run_test("特殊: 同一値（markなし）",             t_char_same_value)
    _run_test("全角数字変更",                        t_char_zenkaku_numbers)
    _run_test("混在: 日付文字列",                     t_char_mixed_date)

    print()
    print("--- xlsx_diff_renderer（集約Excel） ---")
    _run_test("xlsx: equalシートは出力なし",              t_xlsx_equal_sheet_skipped)
    _run_test("xlsx: シート追加削除は要約1行",            t_xlsx_sheet_added_deleted_summary_row)
    _run_test("xlsx: 行追加削除はE列のみ",                t_xlsx_row_delete_insert_key_only)
    _run_test("xlsx: MODIFYは1セル1行・G列解決",          t_xlsx_modify_splits_per_cell_and_resolves_header)
    _run_test("xlsx: header_row=0は列番号表記",           t_xlsx_header_row_zero_falls_back_to_column_letter)
    _run_test("xlsx: header_row未検出も列番号表記",       t_xlsx_header_not_found_falls_back_to_column_letter)
    _run_test("xlsx: 文字diffの色（赤取消線/緑太字）",     t_xlsx_rich_text_char_diff_colors)
    _run_test("xlsx: 制御文字は保存XMLから除去される",     t_xlsx_control_chars_are_stripped_from_output_xml)
    _run_test("xlsx: 差分なしはプレーン文字列",           t_xlsx_no_diff_char_returns_plain_string)
    _run_test("xlsx: サブキー救済の主キー列は紫",         t_xlsx_subkey_purple_only_on_key_col)
    _run_test(
        "xlsx: 通常MODIFYもF列は常に埋まる",
        t_xlsx_normal_modify_no_purple_but_subkey_value_always_filled,
    )
    _run_test("xlsx: 削除/追加行もF列が埋まる",           t_xlsx_row_delete_insert_subkey_value_filled)
    _run_test("xlsx: 変更行は背景色を付けない",           t_xlsx_modify_row_has_no_background_fill)

    print("=" * 50)
    print(f"結果: {len(PASS)} PASS / {len(FAIL)} FAIL")
    if FAIL:
        sys.exit(1)
