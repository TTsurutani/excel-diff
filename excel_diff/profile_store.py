"""設定セット（プロファイル）の本体／ローカル上書きの分割・マージ（CLI・GUI 共通）。

profiles/<name>.toml       : 業務ルール（追跡対象）
profiles/local/<name>.toml : 個人のローカルパス（.gitignore 対象）
"""
import tomllib
from pathlib import Path

from excel_diff.utils import normalize_excel_summary

# ローカル側に置くパス系フィールド（GUI で FileSelectRow を使うフィールド）。
# 新しいパスフィールドをタブに追加したら、ここにも追記すること。
# excel_summary は特別扱い: 本体に ON/OFF、ローカルに保存先パス（指定時のみ）。
PATH_KEYS: dict[str, set[str]] = {
    "dir_diff":      {"output_dir", "matchers", "excel_summary"},
    "pair_build":    {"old_dir", "new_dir", "pairs_file"},
    "file_diff":     {"old_file", "new_file", "output", "matchers",
                      "excel_summary"},
    "split":         {"book_file", "output_dir"},
    "sheet_compare": {"old_file", "new_file", "output_dir"},
}


def local_path(body_path: Path) -> Path:
    """本体 profiles/<name>.toml に対応するローカル上書きファイルのパス。"""
    return body_path.parent / "local" / body_path.name


def split_snapshot(snapshot: dict) -> tuple[dict, dict]:
    """スナップショットを (本体, ローカル) に分ける。"""
    body: dict = {}
    local: dict = {}
    for tab, vals in snapshot.items():
        keys = PATH_KEYS.get(tab, set())
        body[tab] = {k: v for k, v in vals.items() if k not in keys}
        loc = {k: v for k, v in vals.items()
               if k in keys and k != "excel_summary"}
        if "excel_summary" in keys and "excel_summary" in vals:
            s = normalize_excel_summary(vals["excel_summary"])
            body[tab]["excel_summary"] = s is not None
            if s:
                loc["excel_summary"] = s
        if loc:
            local[tab] = loc
    return body, local


def merge(body: dict, local: dict) -> dict:
    """本体の TOML データにローカルのパス系フィールドを上書きした結果を返す。"""
    merged = {k: (dict(v) if isinstance(v, dict) else v)
              for k, v in body.items()}
    for tab, vals in local.items():
        if not isinstance(vals, dict):
            continue
        keys = PATH_KEYS.get(tab, set())
        dst = merged.setdefault(tab, {})
        for k, v in vals.items():
            if k not in keys:
                continue
            # 本体で集約Excelが OFF ならローカルの保存先パスで ON にしない
            if k == "excel_summary" and not dst.get("excel_summary"):
                continue
            dst[k] = v
    return merged


def load(body_path: Path) -> dict:
    """本体を読み、ローカル上書きがあればマージした TOML データを返す。"""
    with open(body_path, "rb") as f:
        body = tomllib.load(f)
    lp = local_path(body_path)
    if not lp.is_file():
        return body
    with open(lp, "rb") as f:
        return merge(body, tomllib.load(f))
