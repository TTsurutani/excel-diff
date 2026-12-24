# excel-diff 仕様書

## 1. 概要

Excelファイルの差分をHTMLで出力するCLIツール。
行の挿入・削除があっても位置ズレを起こさず、WinMerge風のサイドバイサイドdiff表示を実現する。

---

## 2. 動作環境

- OS: Windows 10/11
- 実行形式: `excel-diff.exe`（PyInstallerでビルド）またはPython直接実行
- Pythonランタイム不要（exeに同梱）

---

## 3. ファイル構成

```
excel_diff/
├── __init__.py
├── __main__.py          CLIエントリポイント
├── folder_compare.py    フォルダ比較のコア（ペア比較ループ・★index.xlsx・集約Excel出力。CLI と GUI が共用）
├── utils.py             共通ヘルパー（出力フォルダ名生成・xlsx保存・集約Excel指定値の解釈）
├── profile_store.py     設定セットの本体（profiles/<名前>.toml）とローカル上書き（profiles/local/<名前>.toml）の分割・マージ（CLI と GUI が共用）
├── reader.py            Excelファイル読込
├── matcher.py           カスタムマッチャー・列フィルタ・DiffConfig定義
├── diff_engine.py       差分アルゴリズム（LCS・キーJOIN両モード）
├── html_renderer.py     HTML出力
├── xlsx_diff_renderer.py 集約Excel出力（--excel-summary、複数FileDiffを1ブックに集約）
├── file_pairing.py      ファイルペアリング（discover / 正規表現生成・検証 / パターン適用）
├── patterns.py          パターン定義の永続化（PatternStore / patterns.json）
└── splitter.py          ブックをシート単位ファイルに分解

tests/
├── make_fixtures.py     テスト用Excelファイル生成
└── test_diff.py         ユニットテスト

SPEC.md
README.md
TODO.md                  未対応課題・実装予定
requirements.txt         依存ライブラリ（openpyxlのみ）
build.bat                PyInstallerビルドスクリプト
patterns.json            保存済みパターン定義（ユーザー作成）
```

---

## 4. CLI仕様

### 4-1. ファイル比較

```
excel-diff.exe <旧ファイル.xlsx> <新ファイル.xlsx> [オプション]
```

### 4-2. フォルダ一括比較

```
excel-diff.exe --dir <旧フォルダ> <新フォルダ> [オプション]
```

両フォルダ内のxlsxファイルをペアリングして比較する。  
ペアリングの優先順: `--pairs` > `--pattern` > 完全一致（デフォルト）。  
片方にしか存在しないファイルは「比較対象外」としてコンソールに報告する。  
ファイルの読み込みに失敗した場合（破損ファイル等）は警告を出し、空ファイルとして比較を続行する。

**比較完了後の出力**

比較完了後、出力フォルダに以下を生成する：

| ファイル | 内容 |
|---|---|
| `<新ファイル名>_diff.html` | 各ファイルの差分HTML（ペア数ぶん生成） |
| `★index.xlsx` | 比較結果一覧（サマリカード＋ファイル別差分リンク） |

`★index.xlsx` は比較完了後にExcelで自動的に開かれる（`--no-open` で抑制可）。  
ファイル名先頭の `★` はフォルダ内ソートで一覧ファイルが先頭に来るようにするためのものである。

`★index.xlsx` の列構成: **キー / 旧 / 新 / 削除 / 追加 / 変更 / 合計 / リンク**（8列）。  
「キー」列は正規表現ペアリング使用時のみ値が入る（正規表現の第1キャプチャグループで抽出した値）。それ以外は空欄。  
差分行数（削除・追加・変更・合計）は**そのファイル内の全シートを合算した値**である。シート別の内訳は各差分HTMLを参照すること。

**ペアごとのエラー処理（CLI・GUI共通、`folder_compare.compare_pairs()`）:** 読み込めないファイル（壊れたxlsx・存在しない等）を含むペア、旧新どちらかのシートパターンに合うシートがないペア、差分計算に失敗したペアは、警告を出してスキップする（差分HTMLを作らず、★index.xlsx・集約Excelにも載らない）。

**保存失敗時のエラーハンドリング:** `★index.xlsx`・`★<タイムスタンプ>_<出力フォルダ名>.xlsx`（後述の集約Excel）の
保存先が起動中のExcelで開かれていて書き込めない場合、`utils.save_workbook_or_raise()`
ヘルパーがそのブックを自動的に閉じ（`Workbook.Close(SaveChanges=False)`、保存確認なしで
破棄）、保存を1回だけリトライする（pywin32 の `win32com.client.GetActiveObject
("Excel.Application")` でパスの一致するブックを探索）。それでも保存できない場合
（Excel以外のプロセスが握っている、Excel未起動等）は、生の `PermissionError` を
「保存できません。別のプロセス（Excel等）で開いている可能性があります。閉じてから
再実行してください」という分かりやすいメッセージに変換して再送出する。CLIはこれを
捕捉して `エラー: ...` 表示＋`sys.exit(1)` で終了し、GUIはワーカースレッドの例外
ハンドラ経由でそのままログに表示される。

**openpyxlのCRLF書き込み問題の後処理:** openpyxl（3.1.5で確認）は、セル値に
含まれる `\n` を保存時のXMLシリアライズで `\r\n` として書き出してしまう既知の
挙動があり、生の `\r` はOOXMLのST_Xstring往復仕様上、XMLパーサーが暗黙的に
`\n` へ正規化してしまうため本来数値文字参照 `&#13;` でエスケープすべきところ
であり、これがExcel起動時の「修復されたレコード」警告（対象ワークシートXML
パート内の文字列プロパティ）の原因になる。`save_workbook_or_raise()` は保存
成功後に `_fix_crlf_in_saved_xlsx()` を呼び、保存済みzip内の全 `.xml` パートに
残る `\r\n`・`\r` を `\n` に正規化してから書き戻す（`folder_compare.write_index_xlsx()`・
集約Excelの両方の保存経路で共通に適用される）。

同関数はさらに、`<t>` 要素の内容が空白文字（半角空白・タブ・LF）のみ、または
前後が空白の場合に `xml:space="preserve"` 属性を付与する
（`_add_xml_space_preserve()`）。openpyxlはプレーンセル・リッチテキストの
runいずれでもこの属性を付与しない既知の制限があり（例: 文字単位diffの
変更部分がLF1文字のみの場合の変更run）、これも上記と同根の別の「修復」
原因になる。

**ペアリング方式**

| 方式 | オプション | 用途 |
|---|---|---|
| 完全一致 | なし | 旧・新フォルダのファイル名が同一 |
| ペアJSON | `--pairs FILE` | `--discover` で探索・確認済みのペアを直接使用 |
| パターン | `--pattern ID` | 保存済み正規表現パターンで繰り返し比較 |

### 4-2-1. 集約Excel出力（`--excel-summary`）

```
excel-diff.exe <旧> <新> --key-cols C --excel-summary [PATH]
excel-diff.exe --dir <旧フォルダ> <新フォルダ> --key-cols C --excel-summary [PATH]
```

ファイル比較・フォルダ比較の両方で使用可能な、複数ファイルの差分を1つのExcelファイルに
集約するオプション。単一ファイル比較の場合も内部的には「要素数1の `FileDiff` リスト」として
同じレンダラー（`xlsx_diff_renderer.render()`）を通す。

**前提条件:** `--diff-mode key`（`--key-cols` 指定）が必須。`lcs` モードで指定した場合は
`_build_config()` 内でエラー終了する（`--diff-mode key` 未指定時の既存エラーパターンに倣う）。

**パス省略時の既定値:**

| モード | 既定パス |
|---|---|
| ファイル比較 | `<新ファイル名>_diff.xlsx` |
| フォルダ比較 | `<出力先フォルダ>/★<タイムスタンプ>_<出力フォルダ名>.xlsx` |

タイムスタンプは集約Excel出力時の `%Y%m%d_%H%M%S`。出力先フォルダ省略時はフォルダ名
（`<旧>_vs_<新>_<タイムスタンプ>`）にもタイムスタンプが含まれるため、ファイル名には2回現れる
（例: `★20261106_153001_old_vs_new_20261106_153000.xlsx`）。

フォルダ比較時は既存の `★index.xlsx`（ファイルペアごとのサマリ＋リンク一覧）とは
別ファイルとして共存する。役割を分けることでそれぞれの列構成をシンプルに保つ。

**出力列仕様（1シート「差分一覧」、A〜I列、1行目はヘッダー行）:**

| 列 | 内容 |
|---|---|
| A | 旧ファイル（フルパス） |
| B | 新ファイル（フルパス） |
| C | シート名 |
| D | 種類：`追加` / `削除` / `変更` / `シート追加` / `シート削除` |
| E | 比較キー（`key_cols` の値。複数キー列はカンマ区切りで1セルに結合） |
| F | 準比較キー（`--sub-key-cols` 指定時、サブキー救済の有無に関わらず全ての行に値を入れる） |
| G | 項目（ヘッダー行から解決した列名。解決できない場合は列番号表記、例: `"F"`） |
| H | 旧項目値（文字単位diffをリッチテキストで表現） |
| I | 新項目値（文字単位diffをリッチテキストで表現） |

**行の生成ルール:**

- EQUAL行（変更なし）は出力しない
- 行単位の追加・削除（`RowTag.DELETE` / `RowTag.INSERT`）: 1差分＝1行。種類・比較キー・
  準比較キー列のみ埋め、項目・旧項目値・新項目値は空欄
- シート丸ごと追加・削除（`SheetDiff.status in ("added", "deleted")`）: シート内の行を
  1行ずつ列挙せず、要約1行のみ出力。他の列（比較キー〜新項目値）は空欄
- 変更（`RowTag.MODIFY`）: **1変更セル（`CellDiff` 1件）＝1行**。同一行内で複数列が
  変わった場合は同じ比較キーで複数行に分かれる

**色・書式ルール（HTML版 `html_renderer.py` の配色を流用）:**

- 行全体の背景色: 追加・シート追加＝薄緑（`#e6ffed`相当）、削除・シート削除＝薄赤
  （`#ffeef0`相当）。**変更行は行全体の背景色を付けない**（視認性がうるさいとの
  ユーザー確定により、H/I列の文字色分けと紫背景のみで示す）
- 文字単位のdiff（`SequenceMatcher` のopcodesを `html_renderer._render_cell_pair_diff` と
  同じロジックで計算し、openpyxlの `CellRichText`/`TextBlock`/`InlineFont` で表現）:
  H列は削除された文字部分のみ赤字＋取り消し線、I列は追加された文字部分のみ緑字＋太字
  - 元セルに `CellData.strikethrough`（`--strikethrough` 指定時）が立っている場合、
    セル全体（全run）に取り消し線を追加適用する
- 紫背景（HTMLの `cell-modified-subkey` 相当）: `CellDiff.col_idx` が `key_cols` に含まれ、
  かつ `RowDiff.matched_by == "subkey"` の場合のみ、H列・I列を紫背景（`#e8dcff`相当）で
  上書きする（行全体の種類色より優先し、行全体は塗らない）

**XML不正制御文字のサニタイズ:** openpyxlはプレーン文字列セルには
`ILLEGAL_CHARACTERS_RE`（`\x00-\x08` / `\x0B-\x0C` / `\x0E-\x1F`）による検証があり
`IllegalCharacterError` を送出するが、`CellRichText`/`TextBlock` 経由の値はこの検証を
通らず、そのまま壊れたXMLとして書き込まれてしまう（Excel起動時に「修復されたレコード」
警告が発生する原因）。そのため `xlsx_diff_renderer.py` は全ての出力テキスト
（A〜G列のプレーン値、H/I列のリッチテキストの各run）に対して、同じ正規表現による
サニタイズ（該当文字を除去）を明示的に適用する。

**`--header-row N` オプション:**

G列（項目名）のラベル解決にのみ使用し、**差分計算そのものには一切影響しない**
（`reader.py` の行読み込み・`diff_engine.py` の比較ロジックは変更されない）。
1始まりで、デフォルトは `1`。`0` はヘッダーなし扱いで、常に列番号表記にフォールバックする。
old側・new側で指定行の値が食い違う場合はold側を優先し、old側に値がなければnew側を使う。

**GUI・プロファイル連携:** `_PROFILE_FIELD_MAP["dir_diff"]` / `["file_diff"]` と
`excel_diff_gui/tab_dir_diff.py` / `tab_file_diff.py` に `excel_summary` / `header_row` が
対応しており、GUIでもプロファイル保存・復元の対象になる。

**値の解釈（CLI・GUI共通）:** `excel_summary` の値は次の意味を持つ。

| 値 | 意味 |
|---|---|
| 未指定 / `false` | 出力しない |
| `true` / `""`（CLIでのパス省略） | 既定パスに出力（上表） |
| パス文字列 | そのパスに出力 |

解釈は `utils.normalize_excel_summary()`、保存先の決定は `resolve_excel_summary_path(値, 既定パス)` に一本化されている
（既定パスは `_default_excel_summary_path(new_file)` / `folder_compare.default_dir_summary_path(out_dir)`）。
GUI は「集約Excelを出力」チェック（BooleanVar）＋保存先欄（StringVar）で表現し、
`excel_diff_gui.settings.summary_to_ui()` / `summary_from_ui()` で上記の値と相互変換する
（チェックOFF → `false`、ON・空欄 → `true`、ON・パスあり → パス文字列。プロファイルにキーがなければOFF）。
プロファイル保存時は、本体（`profiles/<名前>.toml`、追跡対象）に `true` / `false` だけを書き、
保存先パスがあればローカル上書き（`profiles/local/<名前>.toml`、追跡対象外）に `excel_summary = "<パス>"` として書く
（`profile_store.split_snapshot`）。読み込み時はローカルの値で上書きするが、本体が `false` のときは上書きしない
（`profile_store.merge`）。マージ後の値は上の表の3種類のままになる。
実行時のkeyモード前提チェック・出力先決定も同じ関数を通す。

> **設計上の注意:** CLI と GUI の両方から使う設定値は、解釈ロジックを共通関数に置き、GUI 側で
> `.strip()` 判定等を独自実装しないこと。過去に GUI が `StringVar.set(True)` で `true` を `"1"` に
> 化けさせ、カレントディレクトリに `1` というファイルを出力していた（CLI は正しく `★summary.xlsx` に出力）。

### 4-3. ペアリング候補の探索

```
excel-diff.exe --discover <旧フォルダ> <新フォルダ> [-o pairs.json] [--threshold 0.6]
```

類似度スコアでペア候補を探索し、JSONに保存する（人手で確認・修正するためのたたき台）。

### 4-4. パターンの生成・保存

```
excel-diff.exe --gen-pattern pairs.json --id <ID> --name <名前> [--regex <正規表現>]
```

確認済みペアJSONから `key_regex` を自動生成し `patterns.json` に保存する。
自動生成に失敗した場合は `--regex` で正規表現を手動指定できる（その場合も検証を実行）。

### 4-5. パターン一覧表示

```
excel-diff.exe --list-patterns [--patterns-file FILE]
```

### 4-6. ブックのシート分解

```
excel-diff.exe --split <ブック.xlsx> [--prefix TEXT] [--suffix TEXT] [--name-regex PATTERN] [--output-dir DIR]
```

1つのブックを「1シート = 1ファイル」に分解する。
出力ファイル名は `<prefix><ファイル名ベース><suffix>.xlsx`。
シート名にファイル名不正文字（`\ / : * ? " < > |`）が含まれる場合は `_` に置換する。

**`--name-regex` によるファイル名ベース抽出**

正規表現の第1キャプチャグループにマッチした文字列をファイル名ベースとして使用する。

| ケース | 動作 |
|---|---|
| マッチあり | キャプチャグループ1の値をファイル名ベースとして使用 |
| マッチなし | シート名全体にフォールバックし、`warnings.warn` で警告を出力 |
| キャプチャグループなし | `ValueError` を送出してエラー終了 |

例: シート名 `売上(Sales)` / `売上（Sales）` に `--name-regex "^([^(（]+)"` を適用 → `売上.xlsx`（半角・全角括弧の両方に対応）

**名前定義（defined names）の自動クリーンアップ**

分割ループ内で `wb.defined_names` に登録されている全名前定義をメモリ上から削除してから保存する。  
これにより削除されたシートへの参照（`#REF!`）や Excel 警告を防ぐ。  
オプション指定不要・`--split` 実行時は常時適用。

### 4-7. オプション一覧

**ファイル比較・フォルダ比較**

| オプション | 説明 | デフォルト |
|---|---|---|
| `-o`, `--output PATH` | 出力HTMLファイルパス | `<新ファイル名>_diff.html` |
| `--output-dir DIR` | フォルダ比較時の出力先フォルダ | `<旧フォルダ>_vs_<新フォルダ>_YYYYMMDD_HHMMSS/` |
| `--pairs FILE` | フォルダ比較時に使用するペアJSONファイル（`--discover` で生成） | なし |
| `--pattern ID` | フォルダ比較時のペアリングパターンID（`--pairs` より低優先） | なし（完全一致） |
| `--patterns-file FILE` | パターン定義ファイルのパス | `patterns.json` |
| `--sheet NAME` | 比較対象シートを絞り込み（完全一致） | 全シート |
| `--sheet-old PATTERN` | old側の比較対象シートを正規表現で指定（部分一致）。複数マッチ時は先頭を使用 | なし |
| `--sheet-new PATTERN` | new側の比較対象シートを正規表現で指定（部分一致）。複数マッチ時は先頭を使用 | なし |
| `--strikethrough` | 取り消し線の有無も差分として扱う | 無効（値のみ比較） |
| `--matchers FILE` | カスタムマッチャー／列フィルタ設定JSONファイル | なし |
| `--include-cols SPEC` | 比較対象列の指定（例: `B:U`） | 全列比較 |
| `--key-cols SPEC` | キーJOIN差分モードのキー列（例: `C` / `B,C`）。指定するとキーモードが有効になる | なし |
| `--sub-key-cols SPEC` | 主キーで対応が確定しなかった行を救済する2段目のキー列（例: `D`）。`--key-cols`（keyモード）と併用時のみ有効 | なし |
| `--diff-mode MODE` | 差分モード: `lcs` または `key` | `lcs` |
| `--excel-summary [PATH]` | 全差分を1つのExcelに集約出力（パス省略時は既定パス）。`--diff-mode key` が前提 | 未指定（HTMLのみ） |
| `--header-row N` | 集約Excelの項目名（G列）解決に使う行番号（1始まり、`0`=ヘッダーなし） | `1` |
| `--open` / `--no-open` | ファイル比較: 生成HTMLをブラウザで開く。フォルダ比較: ★index.xlsx をExcelで開く | 有効 |

**ペアリングパターン管理**

| オプション | 説明 |
|---|---|
| `--discover OLD NEW` | ファイルペア候補を探索してJSONに保存 |
| `--threshold SCORE` | `--discover` の類似度しきい値（0〜1） デフォルト: 0.3 |
| `--gen-pattern FILE` | 確認済みペアJSONからパターンを生成・保存 |
| `--id ID` | `--gen-pattern`: パターンID |
| `--name NAME` | `--gen-pattern`: パターン名 |
| `--regex REGEX` | `--gen-pattern`: 正規表現を手動指定 |
| `--list-patterns` | 保存済みパターンを一覧表示 |

**ブック分解**

| オプション | 説明 | デフォルト |
|---|---|---|
| `--split FILE` | 分解するブックのパス | — |
| `--prefix TEXT` | 出力ファイル名の前置文字列 | なし |
| `--suffix TEXT` | 出力ファイル名の後置文字列（拡張子の前） | なし |
| `--name-regex PATTERN` | シート名からファイル名ベースを抽出する正規表現（第1キャプチャグループを使用）。例: `"^([^(（]+)"` で括弧より前の名前を抽出（半角・全角両対応） | なし（シート名をそのまま使用） |
| `--output-dir DIR` | 出力先フォルダ | ブックと同フォルダ |

---

## 5. 差分アルゴリズム

### 5-1. 全体フロー

```
[Excelファイル読込]
    ↓
[シートのマッチング]  ← 同名シートを対応付け
    ↓
[行レベルdiff]  ← diff_mode により分岐
    │
    ├─ lcs モード: SequenceMatcherでLCS計算
    │       ↓
    │   [replaceブロックの行ペアリング]  ← 類似度スコアで最適ペアを選択
    │
    └─ key モード: key_cols でキーJOIN
            ↓
        [キー一致行の対応付け]  ← DELETE / INSERT / MODIFY を確定
    ↓
[セルレベルdiff]      ← MODIFYの行のみ、比較対象列で比較
    ↓
[文字レベルdiff]      ← 変更セルの値を文字単位でdiff
    ↓
[HTML出力]
```

### 5-2. Excelファイル読込

- `openpyxl` を使用、`data_only=True` で計算済み値を取得
- マージセル: slave cell（値がNoneのセル）はそのままNoneとして扱う
- 末尾の空行（全セルNone）はトリミングして除去

### 5-3. シートマッチング

ファイル名が異なるファイル同士を比較する場合（`--pairs` / `--pattern` 使用時）、シート名も異なることがある。
このケースに対応するため、シート名の完全一致に加えて位置ベースのフォールバックを行う。

**マッチング優先順**

1. **同名シート**: 旧・新で同名のシートを対応付け
2. **位置フォールバック（シート数が同じ場合）**: 名前が異なっても順番通りにペアを作り、新側の名前を旧側に統一して比較
3. **位置フォールバック（シート数が異なる場合）**: 名前一致を優先し、残りを順番でペア

| 状況 | 扱い |
|---|---|
| 両方に存在するシート（同名） | 同名で対応付け、差分比較 |
| シート数が同じ・名前が異なる | 順番通りに対応付け、差分比較 |
| 旧ファイルにのみ存在 | 「シート削除」として全行DELETE表示 |
| 新ファイルにのみ存在 | 「シート追加」として全行INSERT表示 |

### 5-4. セル値の正規化

比較・表示の前に以下の正規化を行う：

| 処理 | 内容 |
|---|---|
| None と空文字列の同一視 | `None` と `""` を等値として扱う |
| `_x000D_` の除去 | Excel内部のCR表現 `_x000D_` をテキストから除去 |
| 改行コードの統一 | `\r\n` / `\r` を `\n` に変換（ファイル間の改行コード差異を吸収） |

### 5-5. LCSモード（`diff_mode="lcs"`）

1. 各行を「行ハッシュ（tuple）」に変換（比較対象列のみ使用）
2. `difflib.SequenceMatcher(autojunk=False)` でLCS計算
3. 結果のopcodeに基づき行操作を分類

| opcode | 行操作 |
|---|---|
| `equal` | EQUAL（変更なし） |
| `delete` | DELETE（旧ファイルの行が削除） |
| `insert` | INSERT（新ファイルの行が追加） |
| `replace` | replaceブロック内で類似度ペアリング → MODIFY or DELETE/INSERT |

**replaceブロックのペアリング**

`replace` ブロック内の旧行と新行を類似度スコアで最適にペアリングする。

- 比較対象列における一致セル数 ÷ 比較対象列数 をスコアとする
- スコアの高い順にグリーディーにペア確定（各行は1回のみ使用）
- スコアが 0.0（比較対象列で1セルも一致しない）場合はペア化せず DELETE/INSERT として扱う

### 5-6. キーJOINモード（`diff_mode="key"`）

`key_cols` で指定した列の値をキーとして、旧行・新行をJOINして差分を判定する。
行の並び替えがあっても、同じキーの行同士が正確に対応付けられる。

**処理フロー**

```
old_map = { (key_cols の値のtuple): row }  for row in old_rows
new_map = { (key_cols の値のtuple): row }  for row in new_rows

all_keys = old の出現順 ∪ (new にのみ存在するキーを末尾に追加)

for key in all_keys:
    旧有・新有 → セル単位比較 → EQUAL または MODIFY
    旧有・新無 → DELETE
    旧無・新有 → INSERT
```

**制約・フォールバック**

| 状況 | 扱い |
|---|---|
| キー値に None を含む行 | キー扱いせず末尾でLCSにフォールバック |
| キー重複行（先頭以外） | キー扱いせず末尾でLCSにフォールバック |
| `key_cols` が空の場合 | LCSモードにフォールバック |

キー列自体の値が変わった行は「DELETE + INSERT」として表示される（キーが変わったら別行扱い）。

### 5-6-1. サブキーによる救済照合（`sub_key_cols`）

主キーで対応が確定しなかった行（キー値が空欄／重複していた行、および有効な一意キーだが
相手側に存在しない行）を「未マッチプール」とし、主キー照合の直後・既存LCSフォールバック
の前に、`sub_key_cols` で指定した列によるもう一段の照合を試みる。key-JOINモード限定。

```
old_pool = 空欄キー行 + 重複キー行(2件目以降) + (有効キーだが相手不在の行)
new_pool = 同上（new側）

サブキー値ごとに old_pool / new_pool をグルーピング:
    旧1件・新1件のみ → 確定マッチ（セル単位比較。主キー列も比較対象に含む）
    それ以外（0件・2件以上） → 曖昧一致として救済しない
サブキー値に None を含む行（空欄サブキー） → 一致対象にしない
```

救済できなかった残りは元の由来ごとに行き先が分かれる：

| 元の由来 | 救済できなかった場合の扱い |
|---|---|
| 空欄キー行・重複キー行 | 従来通り既存のLCSフォールバックへ |
| 有効な一意キーだが相手不在だった行 | そのままDELETE/INSERTに確定（LCSは経由しない） |

サブキーの一致判定は主キーと同一の制約に従う：マッチャー（mapping/equivalence）は使わず
正規化済みの生値の厳密一致のみ、`include_cols`によるフィルタとは独立、実行全体で1つの
グローバル設定（シート単位の個別指定は不可）。`key_cols`と`sub_key_cols`への同一列の
重複指定、および`sub_key_cols`指定時に`diff_mode`が`key`でない場合や`key_cols`が空の
場合は`DiffConfig`構築時にエラーとなる（`DiffConfig.validate_subkey_config()`）。

サブキーで対応付いたペアに限り、旧・新の主キー列も通常のセルレベルdiff対象に含まれる
（主キー列自体の値が食い違っているため）。HTML出力ではこの列のセルに専用クラス
`cell-modified-subkey`（背景色 `#e8dcff`）が付き、通常のMODIFYセル（`cell-modified`、
`#fff8c5`）と区別される。行番号セルの着色（EQUAL/DELETE/INSERT/MODIFYの4分類）は
変更しない。詳細は [`docs/adr/0001-subkey-fallback-matching.md`](docs/adr/0001-subkey-fallback-matching.md) を参照。

### 5-7. セルレベルdiff（MODIFYの行のみ）

1. 旧行・新行の列数を `max(旧列数, 新列数)` に揃えてNoneでパディング
2. 比較対象列のみ列ごとに比較し、異なるセルを `CellDiff` としてリスト化
3. `--strikethrough` 指定時は値に加えて取り消し線の有無も比較

### 5-8. 文字レベルdiff

変更セル（`CellDiff`）の旧値・新値を文字列化し、`difflib.SequenceMatcher` で文字単位のdiffを計算。
削除文字は `<mark class="char-del">` 、追加文字は `<mark class="char-new">` でHTMLマーク。

---

## 6. 比較列フィルタ

### 6-1. 用途

ファイル単位またはシート単位で「比較する列」を限定する。
指定外の列は差分計算から除外されるが、HTML上では薄いグレーで値を表示して文脈を維持する。

### 6-2. 列範囲の指定形式

**範囲指定（`parse_col_spec`）** — `--include-cols` などに使用

| 指定例 | 対象列 |
|---|---|
| `A` | A列のみ |
| `A:C` | A〜C列（連続） |
| `A,C,E` | A・C・E列（飛び地） |
| `A:C,E` | A〜C列とE列（混在） |

**順序付きリスト（`parse_col_list`）** — `--key-cols` などに使用

| 指定例 | 結果 |
|---|---|
| `C` | [C列] |
| `B,C` | [B列, C列]（指定順を保持） |
| `C,B` | [C列, B列]（複合キーの順序が意味を持つ場合に使用） |

### 6-3. 指定方法

**CLIオプション（全シートに適用）**

```
excel-diff.exe old.xlsx new.xlsx --include-cols "B:U"
```

**設定ファイル（シート別指定も可能）**

```json
{
  "include_cols": "B:U",
  "sheets": {
    "売上": { "include_cols": "A,C:F" }
  },
  "matchers": []
}
```

- `include_cols`（ルート）: 全シートに適用するグローバルフィルタ
- `sheets.<シート名>.include_cols`: シート個別フィルタ（グローバル設定より優先）
- `--include-cols` CLIオプションはJSON設定のグローバルフィルタを上書きする

### 6-4. 除外列の扱い

- 行ハッシュ計算（LCS用）から除外
- 行類似度スコア計算から除外
- セルdiff対象から除外（除外列のセル変化は差分として報告しない）
- HTML表示: グレー文字 + 薄いグレー背景（`.cell-excluded` クラス）でそのまま表示

---

## 7. カスタムマッチャー

### 7-1. 用途

特定列の新旧値が「意図的な変換」である場合に、差分なしとして扱う。

例：コードマスタの改番があり、変換前→変換後のペア一覧が存在する場合。
対比表通りの変換は差分なし、対比表外の変換は差分ありとして報告する。

### 7-2. 設定ファイル（JSON）

**新形式（列フィルタとマッチャーを同一ファイルで指定）**

```json
{
  "include_cols": "A:C",
  "matchers": [
    {
      "type": "mapping",
      "column": "B",
      "sheet": null,
      "pairs": [
        ["旧コード001", "新コード001"],
        ["旧コード002", "新コード002"]
      ]
    },
    {
      "type": "mapping_file",
      "column": "C",
      "sheet": "売上",
      "file": "code_mapping.csv",
      "old_col": 0,
      "new_col": 1,
      "has_header": true
    }
  ]
}
```

キーJOINモードも同一設定ファイルに記述できる：

```json
{
  "diff_mode": "key",
  "key_cols": ["B", "C"],
  "include_cols": "B:U",
  "matchers": []
}
```

サブキー（`sub_key_cols`）も同様に文字列（`"D"` / `"D,E"`）または配列（`["D"]`）で指定できる。
`key_cols`と併用時のみ有効：

```json
{
  "diff_mode": "key",
  "key_cols": ["A"],
  "sub_key_cols": ["B"],
  "matchers": []
}
```

**旧形式（後方互換: 配列形式）**

```json
[
  { "type": "mapping", "column": "B", "pairs": [["旧コード001", "新コード001"]] }
]
```

| フィールド | 説明 |
|---|---|
| `type` | `"mapping"`（インライン）／`"mapping_file"`（外部ファイル）／`"equivalence"`（値集合の同一視）／`"numeric"`（数値/数字文字列の型違いの同一視）／`"chain"`（複数マッチャーの合成） |
| `column` | 対象列（Excelの列記号: `"A"`, `"B"` ... または 0始まり整数）。`"*"` を指定するとシート内の全列に一括適用される |
| `sheet` | 対象シート名（`null` の場合は全シートに適用） |
| `pairs` | `[旧値, 新値]` のリスト（typeが `mapping` の場合） |
| `file` | CSVまたはxlsxファイルパス（typeが `mapping_file` の場合） |
| `old_col` | 対比表の「変換前」列インデックスまたは列名 |
| `new_col` | 対比表の「変換後」列インデックスまたは列名 |
| `has_header` | 対比ファイルの1行目がヘッダか（デフォルト: `false`） |
| `values` | 常に同一視する値のリスト（typeが `equivalence` の場合） |
| `of` | サブマッチャーの定義配列（typeが `chain` の場合。詳細は[7-8](#7-8-chain-タイプ複数マッチャーの合成issue-20--23)） |

### 7-3. マッチャーの動作（mapping / mapping_file）

カスタムマッチャーが設定された列は、ハッシュ計算時に値を「正規化キー」に変換する。

```
マッピング: {"旧コード001": "新コード001"}
列Bに適用

旧行の列B: "旧コード001" → ハッシュキー: ("__mapped__", "旧コード001")
新行の列B: "新コード001" → 逆引きして → ハッシュキー: ("__mapped__", "旧コード001")

→ 同一ハッシュ → LCSがEQUALと判定
```

これによりカスタムマッチャーが行整列（LCS）とセル比較の両方に一貫して効く。

マッチャーの `matches()` / `normalize_old()` / `normalize_new()` に渡す値は、渡す前に必ず 5-4 のセル値正規化（None/空文字列の同一視、`_x000D_` 除去、改行コード統一）を経る。マッチャー自身が独自に改行コード等を正規化する必要はない（`equivalence` の `"-"`/`""` 同一視のように、正規化後の値に対する追加の同一視だけを担う）。

### 7-4. 対応外の値の扱い（mapping / mapping_file）

- 旧値がマッピングのキーに存在しない → 通常比較（差分として扱う）
- 旧値がマッピングのキーに存在するが、新値が期待値と異なる → 差分として扱う

`mapping` / `mapping_file` は「旧値→新値への変換が完了しているか」を検証する**非対称**な仕組みである点に注意する。値が変化していない行（旧値・新値とも変換前のまま）は「変換されていない」とみなされ、差分として報告される。

### 7-5. equivalence タイプ（値集合の対称な同一視）

「特定の値同士を常に区別しない」という対称な同一視には `equivalence` タイプを使う。`mapping` と異なり変換の完了検証は行わず、`values` に列挙した値はどの組み合わせでも（変化の有無・方向を問わず）差分なしとして扱う。

```json
{
  "matchers": [
    { "type": "equivalence", "column": "*", "values": ["-", ""] }
  ]
}
```

- 列に `"-"` と `""`（未入力セルを含む）が指定した `values` の集合に属する場合、両者を含むあらゆる組み合わせ（`"-"→""`、`""→"-"`、`"-"→"-"`、`""→""` など無変更のケースを含む）が差分なしとなる。
- `values` に空文字 `""` を含めると、未入力セル（`None`）も自動的に同じグループとして扱われる。
- `values` の集合に属さない値は通常比較のまま（他の値への変化は差分として報告される）。
- `column` に `"*"` を指定すると、シート内の全列に一括適用される（列ごとに個別のマッチャーを列挙する必要がない）。

### 7-6. マッチャーの優先順位（列ごとの上書き）

1列に対して複数のマッチャーが該当する場合、`matchers` 配列の**先頭から順に走査し、最初に該当したマッチャーのみ**が使われる（以降のマッチャーは評価されない）。そのため `column: "*"` の全列ルールと特定列のルールを併用する場合は、**特定列のルールを `"*"` より前に**記述する必要がある。

```json
{
  "matchers": [
    { "type": "equivalence", "column": "H", "values": ["シンプル", "", "-"] },
    { "type": "equivalence", "column": "G", "values": ["テキスト", "", "-", "なし"] },
    { "type": "equivalence", "column": "*", "values": ["-", ""] }
  ]
}
```

上記の例では、G列・H列はそれぞれの `values` 集合が優先され、それ以外の列は `"*"` ルール（`"-"` と `""` の同一視）が適用される。順序を逆にすると `"*"` が先に該当してしまい、G列・H列の個別ルールが機能しない。

### 7-7. numeric タイプ（数値/数字文字列の型違いの同一視、issue #14）

セル値の比較は Python の `==` を使うため、表示上は同じ数字でも型（`int`/`float`/`str`）が異なると差分として検出される（例: CRM自動生成データの `128`（int）と手動メンテ原本の `'128'`（str、セル書式が文字列のため））。`numeric` タイプはこれを型を問わず数値として同一視する。

```json
{
  "matchers": [
    { "type": "numeric", "column": "I", "sheet": "ユーザー(systemuser)" }
  ]
}
```

| フィールド | 説明 |
|---|---|
| `column` | 対象列。`equivalence` 同様 `"*"` で全列一括適用も可能 |
| `sheet` | 対象シート名（`null` で全シート） |

- `old_val` / `new_val` の両方が `float()` に変換できる場合のみ `can_handle()` が `True` を返し、変換後の値同士を `==` で比較する（`128` と `"128"` → `128.0 == 128.0` → 同一視）
- どちらか一方でも数値に変換できない場合（`"-"` など）は `can_handle()` が `False` を返す。単体で（`chain` を介さずに）使う場合は通常の等値比較にフォールバックする
- `bool` は `int` のサブクラスで `True == 1` と評価されてしまうため、意図しない一致を避けるためにこのマッチャーの数値変換対象からは除外している（`bool` 値同士は通常比較にフォールバックする）

### 7-8. chain タイプ（複数マッチャーの合成、issue #20 / #23）

7-6の優先順位ルールにより、特定列の `numeric` を全列適用（`column: "*"`）の `equivalence`（`"-"`/`""` 同一視）より前に置くと、その列では `"*"` の空欄同一視が効かなくなる（Issue #20 で実際に複数シートの疑似差分として発生を確認）。根本原因は「1列につき配列先頭から最初に該当したマッチャーだけを使う」という排他選択の設計にある（Issue #23 参照）。

`chain` は、複数のマッチャーを `of` に列挙し、**順に `can_handle(old_val, new_val)` を試して最初に `True` を返したマッチャーの `matches()`/`normalize_old()`/`normalize_new()` を採用する**合成マッチャーである。

```json
{
  "matchers": [
    { "type": "chain", "column": "I", "of": [
        { "type": "numeric" },
        { "type": "equivalence", "values": ["-", ""] }
    ] }
  ]
}
```

| フィールド | 説明 |
|---|---|
| `column` | 対象列 |
| `sheet` | 対象シート名（`null` で全シート） |
| `of` | サブマッチャーの定義配列（1つ以上必須）。各要素は通常のマッチャーエントリと同じ形式だが `column`/`sheet` は不要（chain全体の値を継承する） |

- `ColumnMatcher` は `can_handle(old_val, new_val) -> bool` を持つ（デフォルト `True`）。`numeric` はこれをオーバーライドし、両方が数値変換できる場合のみ `True` を返す。`equivalence` もオーバーライドし、old/new のどちらかが `values` の集合に含まれる場合のみ `True` を返す（issue #28）。`mapping` はデフォルトのまま（＝常に判定を引き受ける）
- 全サブマッチャーが `False` の場合は最後の要素の判定を採用する。最後の要素が `equivalence` なら、集合外の値は通常の等値比較になる（単体の `equivalence` と同じ結果）
- `normalize_old`/`normalize_new`（LCS用キー生成）では、相手側の値がまだ分からないため `can_handle(val, val)` で自己判定してサブマッチャーを選ぶ
- 実運用の `profiles/matchers.json` はI,J,K,L列（最大文字数・小数点以下の桁数・最小値・最大値）で `numeric` → `equivalence`（`"-"`/`""`同一視）の2段chainを使用している。旧実装（`numeric` 単体＋専用 `blank_values` オプション）と本番データ全量で結果が完全一致することを確認済み

#### equivalence を重ねる（issue #28）

`equivalence` は集合に含まれる値のときだけ判定を引き受けるため、別々の値集合を chain で重ねられる。

```json
{
  "matchers": [
    { "type": "chain", "column": "M", "of": [
        { "type": "equivalence", "values": ["ユーザー ローカル", "ユーザーローカル"] },
        { "type": "equivalence", "values": ["-", ""] }
    ] }
  ]
}
```

- 各集合の値同士は差分なし（「ユーザー ローカル」と「ユーザーローカル」、`"-"` と空欄）
- 別の集合の値の間の変化（例: 「ユーザーローカル」→空欄）は差分あり。`can_handle` は old/new のどちらかが集合に含まれれば `True` なので、1段目の集合の値を含む組は1段目が判定し、相手が集合外なら不一致になる
- LCS 用の正規化キーは集合ごとに分ける（`(_EQUIV_SENTINEL, frozenset(集合))`）。全集合で共通の目印にすると、別々の集合に属する値が行整列で同一視されてしまう
- `equivalence` の後ろに別のマッチャーを置くと、集合に無い値はその後ろのマッチャーで判定される（issue #28 以前は `equivalence` がすべての値を引き受け、後ろの段は使われなかった）

---

## 8. HTML出力仕様

### 8-1. 構造

- 1ファイルに全シートを収める（CSS/JS内包の自己完結型）
- トップバー: 比較ファイルパス・比較日時
- インフォバー: 変更行数サマリ・ツールバー（各種トグルボタン）
- シートナビゲーション: シート名リンク（変更ステータスバッジ付き）
- 各シートのdiffパネル（サイドバイサイドまたは上下レイアウト）

### 8-2. サイドバイサイド表示（デフォルト）

旧ファイルと新ファイルを左右2パネルに並べる。

```
[ ファイルパス（旧）          ] [ ファイルパス（新）          ]
[ # | A | B | C | ...        ] [ # | A | B | C | ...        ]
[ 行データ...                 ] [ 行データ...                 ]
```

- DELETE行: 左パネルに赤背景、右パネルにグレー空行（phantom行）
- INSERT行: 左パネルにグレー空行（phantom行）、右パネルに緑背景
- MODIFY行: 両パネルに白背景で表示、**変更セルのみ**黄背景
- EQUAL行: 両パネルに白背景
- phantom行と実行の高さを `equalizeRowHeights()` で均一化

### 8-3. 上下表示

「上下表示」ボタンで切替。旧ファイルパネルが上、新ファイルパネルが下に並ぶ。
各パネルは独立スクロール（高さはJSで動的計算）。

### 8-4. 色分け

| 状態 | 表示 |
|---|---|
| 変更なし行（EQUAL） | 白背景 |
| 削除行（DELETE） | 全セル薄赤（`#ffeef0`）、行番号濃赤（`#ffd7dc`） |
| 追加行（INSERT） | 全セル薄緑（`#e6ffed`）、行番号濃緑（`#ccffd8`） |
| 変更行（MODIFY） | 行番号のみ薄黄（`#fff5b1`）、**変更セルのみ**黄（`#fff8c5`） |
| 対応なし側空行（phantom） | グレー（`#f0f0f0`） |
| 変更セルの削除文字 | `<mark class="char-del">` 赤マーク（`#ffc0c0`） |
| 変更セルの追加文字 | `<mark class="char-new">` 緑マーク（`#2da44e`） |
| 比較除外列 | グレー文字（`#bbb`）・グレー背景（`#f8f8f8`） |

### 8-5. ツールバー

インフォバー右側にグループ化されて配置。

**ボタンの状態表示方針（パターンB：状態インジケーター方式）**

ボタンラベルは固定テキスト。**青背景+太字（`btn-on` クラス）= 機能がON**であることを示す。
ホバー時のツールチップ（`title` 属性）は状態に応じて動的に更新され、現在の状態と押下後の動作を補足する。

例:
- `変更行のみ`（白）: 「押下で変更行のみ表示に変更（現在: 全行表示中）」
- `変更行のみ`（青）: 「押下で全行表示に変更（現在: 変更行のみ表示中）」

**表示グループ**

| ボタンID | ラベル | 機能 | デフォルト |
|---|---|---|---|
| `btnToggleEqual` | 変更行のみ | EQUAL行・phantom行の表示/非表示 | OFF（全行表示） |
| `btnToggleLayout` | 上下表示 | 左右 ⇄ 上下レイアウト切替 | OFF（左右並列表示） |

**スクロールグループ**

| ボタンID | ラベル | 機能 | デフォルト |
|---|---|---|---|
| `btnFreezeCol` | 3列固定 | 先頭3列（A/B/C）を横スクロール時にスティッキー固定 | OFF |
| `btnVSync` | 垂直同期 | 左右パネルの垂直スクロール同期 | ON |
| `btnHSync` | 水平同期 | 左右パネルの水平スクロール同期 | ON |

### 8-6. スクロール動作

- 垂直・水平スクロールはデフォルトで左右パネルが同期
- 各同期ボタンで独立スクロールに切替可能
- 列ヘッダ（A/B/C...）: 各パネル内でスティッキー（縦スクロール中も固定）
- 行番号列: 各パネル内でスティッキー（横スクロール中も固定）

### 8-7. パネル高さの動的計算

`resizePanels()` JS関数がページ読み込み時・ウィンドウリサイズ時・レイアウト切替時に実行される。
トップバー・インフォバー・シートヘッダ・ファイルタイトル行の実測値から各 `.panel` の `height` を直接設定する。
これにより行数が多い場合でも水平スクロールバーが常にビューポート内のパネル底部に表示される。

### 8-8. デフォルト動作

ページ読み込み時に自動的に以下を実行：
1. `resizePanels()` — パネル高さを計算・設定
2. `equalizeRowHeights()` — 左右パネルのphantom行と実行の高さを揃える

初期状態は全行表示（`btnToggleEqual` はOFF）。ユーザーが「変更行のみ」ボタンを押すことでフィルターを有効にする。

---

## 9. データモデル

```
CellData
  value: Any               セル値（計算済み・正規化済み）
  strikethrough: bool      取り消し線あり/なし

RowData
  row_idx: int             元ファイルでの行番号（1始まり）
  cells: list[CellData]

SheetData
  name: str                シート名
  rows: list[RowData]
  max_col: int             最大列数

ColumnMatcher（抽象）
  column_idx: int | "*"    対象列（0始まり、または ALL_COLUMNS="*" で全列）
  sheet: Optional[str]     対象シート名（Noneは全シート）
  matches(old, new) → bool
  normalize_old(val) → Any    LCS用正規化キー（旧ファイル側）
  normalize_new(val) → Any    LCS用正規化キー（新ファイル側）

MappingMatcher（ColumnMatcherの実装）
  forward: dict            {旧値: 新値}
  reverse: dict            {新値: 旧値}（逆引き用）

EquivalenceMatcher（ColumnMatcherの実装）
  group: set               同一視する値の集合（""を含む場合はNoneも自動追加）
  matches/normalize_old/normalize_new は対称（旧新の区別なく同じ正規化を適用）

DiffConfig
  matchers: list[ColumnMatcher]
  global_col_filter: Optional[set[int]]   全シート共通フィルタ（0始まり列インデックス集合）
  sheet_col_filters: dict[str, set[int]]  シート別フィルタ（グローバルより優先）
  diff_mode: str                          "lcs"（デフォルト）または "key"
  key_cols: list[int]                     キーJOIN時のキー列（0始まり、順序保持）
  sub_key_cols: list[int]                 主キーで対応が確定しなかった行を救済する
                                           2段目のキー列（0始まり、順序保持）
  get_col_filter(sheet_name) → Optional[set[int]]
  validate_subkey_config() → None         sub_key_cols の妥当性検証（不正時に ValueError）

CellDiff
  col_idx: int             変更列（0始まり）
  old_cell: CellData
  new_cell: CellData

RowDiff
  tag: RowTag              EQUAL / DELETE / INSERT / MODIFY
  old_row: Optional[RowData]
  new_row: Optional[RowData]
  cell_diffs: list[CellDiff]   MODIFYの場合のみ
  matched_by: Optional[str]   "subkey"のときのみ設定（サブキー救済ペア）

SheetDiff
  name: str
  status: str              "equal" / "modified" / "added" / "deleted"
  row_diffs: list[RowDiff]
  max_cols: int
  col_letters: list[str]   ["A", "B", "C", ...]
  col_filter: Optional[set[int]]   比較対象列（Noneは全列）
  key_cols: list[int]      キーJOINモードの主キー列（HTML描画でのサブキー色分け判定用）

FileDiff
  old_path: str
  new_path: str
  sheet_diffs: list[SheetDiff]
  has_differences: bool
  matcher_count: int        適用されたマッチャー数

FilePair                    （file_pairing.py）
  old_name: Optional[str]   旧フォルダ内ファイル名（Noneは新規追加ファイル）
  new_name: Optional[str]   新フォルダ内ファイル名（Noneは削除ファイル）
  score: float              類似度スコア（0.0〜1.0）
  matched_by: str           'exact' | 'pattern' | 'auto' | 'unmatched_old' | 'unmatched_new'

ValidationError             （file_pairing.py）
  kind: str                 'no_match' | 'key_mismatch' | 'key_collision' | 'invalid_regex'
  details: str              エラーの詳細説明

PatternDef                  （patterns.py）
  id: str                   パターンID（ユーザー定義）
  name: str                 パターン名（表示用）
  key_regex: str            キャプチャグループ1をキーとする正規表現
  description: str          説明（省略可）
  example_old_dir: str      生成時に使用した旧フォルダパス（省略可）
  example_new_dir: str      生成時に使用した新フォルダパス（省略可）
  created_at: str           作成日（ISO 8601）

PatternStore                （patterns.py）
  path: str                 patterns.jsonのパス
  get(id) → Optional[PatternDef]
  add_or_update(pattern)
  list_all() → list[PatternDef]
  save()
```

---

## 10. ファイルペアリングパターン管理

### 10-1. 概要

月次レポートなど、定期的にファイル名の一部（日付・バージョン番号）が変わるフォルダ比較に対応する。

### 10-2. ワークフロー

```
① discover
    ↓
② 手動確認・編集（pairs.json）
    ↓
③ --pairs で直接比較（1回限りの比較・パターン化できない命名規則にも対応）
    ↓
④ gen-pattern（正規表現パターンを生成・保存）※ 繰り返し比較が必要な場合のみ
    ↓
⑤ --pattern で繰り返し使用
```

`--pairs` はペアJSONをそのまま比較に使うため、正規表現に落とし込めない命名規則（例: 日本語のテーブル定義書など）でも使用できる。`gen-pattern` / `--pattern` は定期的な繰り返し比較を効率化するオプションとして位置付ける。

### 10-3. key_regex の仕様

- 正規表現のキャプチャグループ1（`(...)` 部分）がペアリングキーになる
- 旧ファイル名と新ファイル名で group(1) が一致したもの同士をペアとする
- パターンにマッチしないファイルは「比較対象外」として扱う

**自動生成ロジック**

`_split_stem()` でファイルステムを `(prefix, sep, variable)` に分割し、可変部分を正規表現に変換する。

| 可変部分の例 | 変換後 |
|---|---|
| `20240101` / `20240201` | `\d{8}` |
| `202401` / `202402` | `\d{6}` |
| `v1` / `v2` | `v\d+` |
| `001` / `002` | `\d+` |

生成例: `^(.+?)_(?:\d{8}|v\d+)\.xlsx$`

### 10-4. 検証ルール

| エラー種別 | 内容 |
|---|---|
| `invalid_regex` | 正規表現の文法エラー |
| `no_match` | 確認済みペアのいずれかのファイル名が正規表現にマッチしない |
| `key_mismatch` | 旧ファイルのキー ≠ 新ファイルのキー |
| `key_collision` | 同一キーに複数ファイルがマッチ |

---

## 11. 制約・スコープ外

| 項目 | 扱い |
|---|---|
| 列の挿入・削除 | スコープ外。列数は固定として扱う |
| セルの書式（色・フォント等） | スコープ外。`--strikethrough` のみ対応 |
| マージセル範囲の変更 | スコープ外。値比較のみ（slave cellはNone扱い） |
| 数式テキストの比較 | スコープ外（`data_only=True` で計算済み値のみ） |
| グラフ・画像 | 無視 |
| .xls 形式（旧形式） | 非対応（.xlsxのみ） |

---

## 12. テスト方針

- `tests/make_fixtures.py` でテスト用Excelファイルを自動生成（外部ファイル依存なし）
- `tests/test_diff.py` でdiffエンジンのユニットテスト（openpyxlを使わずデータモデル直接）
- `tests/test_cli.py` でCLI引数（argparse）→ `DiffConfig` 変換のユニットテスト
- GUI（`excel_diff_gui/`）は自動テスト対象外。手動確認、またはIDE診断・コンパイルチェックで代替する

---

## 13. ビルド手順

```bat
:: 初回セットアップ
python -m venv .venv
.venv\Scripts\activate
pip install openpyxl pyinstaller

:: テスト実行
python tests/make_fixtures.py
python tests/test_diff.py

:: exeビルド
pyinstaller --onefile --name excel-diff --clean excel_diff/__main__.py

:: 成果物
:: dist/excel-diff.exe（約25MB）
```

---

## 14. 未対応課題・将来の拡張候補

詳細は [TODO.md](TODO.md) を参照。

| ID | 内容 | 状態 |
|---|---|---|
| TODO-001 | キーJOIN方式の差分モード追加（`--diff-mode key` / `--key-cols`） | ✅ 完了 |
| TODO-002 | 水平スクロールバーが一画面未満の場合に表示されない問題 | ✅ 完了 |
| — | 列レベルのLCS diff（列挿入・削除への対応） | 低優先度 |
| — | GUIモード（ファイル選択ダイアログ） | 低優先度 |
| — | .xls 形式のサポート | 低優先度 |
| — | マッチャータイプの追加（正規表現、数値許容誤差など） | 低優先度 |
| ✅ | `--sheet-old` / `--sheet-new`（old/new で異なるシート名の1対1比較） | 完了 |
