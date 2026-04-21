# 学術講演会プログラム作成アプリ

応募データ（Excel）からセッションとタイムテーブルを組み立て、プログラム冊子用の Excel を出力する Streamlit アプリケーション。

## 必要なもの

- Windows / macOS / Linux
- Python 3.11 以上
- [uv](https://docs.astral.sh/uv/)（Python パッケージマネージャ）

uv のインストール（未導入の場合）:

```powershell
# Windows (PowerShell)
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
```

```bash
# macOS / Linux
curl -LsSf https://astral.sh/uv/install.sh | sh
```

## セットアップ

プロジェクトルート（`pyproject.toml` のあるディレクトリ）で初回のみ実行:

```bash
uv sync
```

これで `.venv/` に依存関係がインストールされます。

## 起動方法

```bash
uv run streamlit run src/conference_program/app.py
```

または、登録済みのコンソールスクリプト経由:

```bash
uv run conference-program
```

起動後、ブラウザで http://localhost:8501 を開いてください（Streamlit が自動で開く場合もあります）。

停止は実行中のターミナルで `Ctrl+C`。

## 主な機能

- **応募データの取り込み**: Excel (.xlsx / .xls) をアップロードし、GUI 上でカラムを意味的フィールド（タイトル／著者／所属など）にマッピング。区切り文字は行ごとに自動判定、`氏名（所属）` 形式の解析や任意カスタムフィールドの追加に対応
- **スケジュール設定**: 会期日・会場・時間範囲・グリッド刻みをサイドバーから設定
- **セッションの作成と編集**: 日付タブから追加、セル編集で時刻・会場・タイトル・座長・1講演の長さを設定
- **講演の入れ子配置**: セッション内に任意数の講演を自動時間計算で追加。複数カラムでの絞り込みにも対応
- **自動割り当て**: セッションの一括作成、条件に一致する講演の自動配置
- **可視化**: Google カレンダー風のタイムテーブル（会場列 × 時間軸）、講演タイルは横並びで表示
- **Excel 出力**: 日付ごとのシート、会場ごとに 3 列（開始・終了・内容）の並列レイアウトでプログラム冊子用に出力。出力項目（番号・タイトル・著者・所属）は選択可能
- **プロジェクトの保存/読込**: 作業状態を JSON で保存し、後日そのまま復元可能

## ディレクトリ構成

```
programmer/
├── pyproject.toml          # 依存関係とビルド設定
├── uv.lock                 # 依存のロックファイル
├── src/
│   └── conference_program/
│       ├── __init__.py     # 公開 Python API
│       ├── app.py          # Streamlit UI 層
│       ├── cli.py          # コンソールスクリプトのエントリ
│       └── core.py         # UI 非依存のデータモデルとロジック
├── samples/
│   ├── generate_sample.py           # サンプル Excel 生成スクリプト
│   ├── submissions_sample.xlsx      # 通常形式のサンプル
│   └── submissions_sample_nested.xlsx  # 「氏名（所属）」形式のサンプル
└── tests/
```

## サンプルデータ

```bash
uv run python samples/generate_sample.py
```

で `samples/submissions_sample.xlsx` と `submissions_sample_nested.xlsx` が（再）生成されます。動作確認に利用してください。

## Python API の利用

コアロジックは UI に依存せず、ライブラリとしても利用できます:

```python
from conference_program import ColumnMapping, load_submissions_from_excel

mapping = ColumnMapping(title="演題", authors="発表者", authors_include_affiliations=True)
submissions = load_submissions_from_excel("submissions.xlsx", mapping)
for s in submissions:
    print(s.id, s.title, s.authors)
```
