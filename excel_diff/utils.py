"""汎用ユーティリティ関数。"""
from __future__ import annotations

import datetime
import os
import re
from pathlib import Path
from typing import Optional


def generate_output_dir(old_dir: str, new_dir: str, base_dir: str | None = None) -> str:
    """デフォルト出力フォルダ名を生成する。

    フォルダ名は ``{旧フォルダ名}_vs_{新フォルダ名}_{タイムスタンプ}`` の形式。
    base_dir を指定した場合はその配下のパスを返す。省略時はフォルダ名のみ返す。
    """
    old_name = Path(old_dir).name
    new_name = Path(new_dir).name
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    dirname = f"{old_name}_vs_{new_name}_{ts}"
    if base_dir is not None:
        return str(Path(base_dir) / dirname)
    return dirname


def normalize_excel_summary(v) -> Optional[str]:
    """集約Excel指定値（CLI引数・プロファイルTOML・GUIスナップショット共通）を正規化する。

    None: 出力しない（未指定 / false）。"": 既定パスに出力（true / 空文字）。
    それ以外: 明示パス。CLI と GUI は必ずこの関数を通して解釈すること。
    """
    if v is None or v is False:
        return None
    if v is True:
        return ""
    return str(v).strip()


def resolve_excel_summary_path(v, default_path: str) -> Optional[str]:
    """集約Excelの保存先を返す（出力しない場合は None）。"""
    s = normalize_excel_summary(v)
    if s is None:
        return None
    return s or default_path


def _close_workbook_if_open_in_excel(path: str) -> bool:
    """起動中のExcelで path を開いているブックがあれば、保存せずに閉じる。

    閉じられた場合 True、Excelが起動していない・対象ブックが見つからない・
    pywin32が使えない等の場合は False を返す（呼び出し元は False ならフォール
    バックの通常エラーにする）。
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False

    target = os.path.abspath(path)
    pythoncom.CoInitialize()
    try:
        try:
            excel = win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            return False  # Excelが起動していない

        closed = False
        for wb_open in list(excel.Workbooks):
            try:
                if os.path.abspath(wb_open.FullName) == target:
                    wb_open.Close(SaveChanges=False)
                    closed = True
            except Exception:
                continue
        return closed
    finally:
        pythoncom.CoUninitialize()


_T_ELEM_RE = re.compile(rb"<t>([^<]*)</t>")
_WS_BYTES = (b" ", b"\t", b"\n")


def _add_xml_space_preserve(data: bytes) -> bytes:
    """`<t>...</t>` の内容が空白文字（半角空白・タブ・LF）で始まる/終わる場合に
    `xml:space="preserve"` 属性を付与する。

    openpyxl（3.1.5で確認）は、プレーンセル・リッチテキストのrunどちらでも、
    `<t>` 要素の内容が空白のみ（例: 差分が改行1文字だけの場合の変更run）や
    前後が空白の場合でも `xml:space="preserve"` を付与しない既知の制限がある。
    OOXMLの仕様上これが無いと空白を保持できない/文字列プロパティとして
    不正と判定され、Excel起動時に「修復されたレコード」警告の原因になる。
    """
    def repl(m: "re.Match[bytes]") -> bytes:
        content = m.group(1)
        if content and (content[:1] in _WS_BYTES or content[-1:] in _WS_BYTES):
            return b'<t xml:space="preserve">' + content + b"</t>"
        return m.group(0)

    return _T_ELEM_RE.sub(repl, data)


def _fix_crlf_in_saved_xlsx(path: str) -> None:
    """保存済みxlsx内のXMLパートに対し、openpyxlの既知の書き込み上の問題を
    後処理で修正する（Excel起動時の「修復されたレコード」警告の回避）。

    1. セル文字列中の \\r\\n / \\r を \\n に正規化する。openpyxl（3.1.5で確認）は、
       セル値に含まれる \\n を保存時のXMLシリアライズで \\r\\n として書き出して
       しまう既知の挙動がある。OOXMLのST_Xstring往復仕様上、生の \\r はXML
       パーサーが暗黙的に \\n へ正規化してしまうため本来 &#13; でエスケープ
       すべきところであり、これも上記警告の原因になる。
       本関数はこちら側の入力を既に \\n へ正規化済み（xlsx_diff_renderer._strip_ctrl等）
       という前提のもと、保存後のXMLに残る \\r をopenpyxl側の副作用とみなして
       一括で取り除く（構造上の空白に対して行っても実害はない）。
    2. `<t>` 要素が空白のみ/前後が空白の場合、`xml:space="preserve"` を付与する
       （`_add_xml_space_preserve()`、上記と同根の別の既知の制限）。
    """
    import io
    import zipfile

    with zipfile.ZipFile(path, "r") as zin:
        infos = zin.infolist()
        contents = {info.filename: zin.read(info.filename) for info in infos}

    changed = False
    for name, data in contents.items():
        if not name.endswith(".xml"):
            continue
        new_data = data
        if b"\r" in new_data:
            new_data = new_data.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
        new_data = _add_xml_space_preserve(new_data)
        if new_data != data:
            contents[name] = new_data
            changed = True

    if not changed:
        return

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info, contents[info.filename])

    with open(path, "wb") as f:
        f.write(buf.getvalue())


def save_workbook_or_raise(wb, path: str, label: str) -> None:
    """Workbook を保存する。保存先が別プロセスで開かれていて PermissionError に
    なった場合、起動中のExcelで開かれているブックであれば自動的に閉じて
    （保存確認なしで破棄）1回だけ保存を再試行する。それでも失敗する場合や
    Excel以外のプロセスが握っている場合は、分かりやすいメッセージに変換して
    PermissionErrorを再送出する。

    保存成功時は _fix_crlf_in_saved_xlsx() でopenpyxlの \\r\\n 書き込みの
    副作用を後処理で修正する。

    CLI側の呼び出し元はこれを捕捉して エラー: 表示 + sys.exit(1) する。GUI側の呼び出し元
    （ワーカースレッド経由）は捕捉せずそのまま伝播させれば、Worker._loop() が
    ("err", exc) としてキューに積み、各タブの _poll()/_poll_compare() が
    str(exc)（＝このメッセージ）をログに表示する。
    """
    try:
        wb.save(path)
        _fix_crlf_in_saved_xlsx(path)
        return
    except PermissionError as e:
        first_error = e

    if _close_workbook_if_open_in_excel(path):
        print(f"（{label}が既にExcelで開かれていたため閉じて保存し直します: {path}）")
        try:
            wb.save(path)
            _fix_crlf_in_saved_xlsx(path)
            return
        except PermissionError as e:
            first_error = e

    raise PermissionError(
        f"{label}を保存できません。別のプロセス（Excel等）で開いている"
        f"可能性があります。閉じてから再実行してください: {path}"
    ) from first_error
