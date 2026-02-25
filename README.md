# vbaCopilot

Excel VBAコードをテキストファイルとして抽出し、VS Code等のモダンエディタで編集・Git管理を可能にするCLIツール。

## 技術スタック

| カテゴリ | 技術 |
|---|---|
| 言語 | Python 3.10+ |
| Excel連携 | pywin32 (COM Automation) |
| CLI | argparse |
| パッケージ管理 | pip / setuptools |
| 対象OS | Windows |

## アーキテクチャ

ヘキサゴナルアーキテクチャを採用。  

```
                    ┌────────────────────────────────────────────┐
                    │               Core 層                      │
                    │                                            │
 ターミナル          │  ┌──────────────┐     ┌──────────────┐     │          Excel
 (CLI入力)          │  │              │     │              │     │       / VBProject
    │               │  │   Usecase    │────▶│     Port     │     │            ▲
    ▼               │  │              │     │              │     │            │
┌───────────┐       │  │  ・vba init  │     │  Excel Port  │     │    ┌───────────────┐
│           │──────▶│  │  ・vba run   │     │              │     │    │               │
│  CLI      │       │  └──────────────┘     └──────────────┘     │───▶│  Excel COM    │
│  Adapter  │       │                                            │    │  Adapter      │
│           │       └────────────────────────────────────────────┘    │               │
└───────────┘                                                          └───────────────┘
```

## ディレクトリ構造

```
vbaCopilot/
├─ app/                          # CLIツール本体
│   ├─ src/agent/
│   │   ├─ adapter/              # 外部システム連携
│   │   │   ├─ cli_adapter.py    # CLIエントリポイント
│   │   │   ├─ excel_com_adapter.py  # pywin32によるExcel操作
│   │   │   └─ util/
│   │   │       └─ com_guard.py  # COM操作の安全実行ラッパー
│   │   ├─ core/                 # ビジネスロジック
│   │   │   ├─ usecases/
│   │   │   │   ├─ export_project_assets.py  # vba init
│   │   │   │   └─ apply_changes_and_execute.py  # vba run
│   │   │   ├─ ports/
│   │   │   │   └─ excel_port.py  # Excelインターフェース定義
│   │   │   └─ util/
│   │   │       └─ project_files.py  # パス解決ユーティリティ
│   │   └─ util/
│   │       └─ sheet_verifier.py  # シート内容検証ツール
│   └─ pyproject.toml
└─ playground/                   # 作業用Excelファイル置き場
```

```
playground/
└─ my_project/
    ├─ my_project.xlsm       # 対象Excelファイル
    ├─ vba_project.json       # 自動生成: プロジェクト設定
    ├─ vba/                   # 自動生成: 抽出されたVBAコード
    └─ results/               # 自動生成: マクロ実行結果
```

## セットアップ

前提条件: Windows + Microsoft Excel + Python 3.10以上


```bash
cd app
pip install -e .
```

## 使い方

### vba init — VBAコードの抽出

ExcelファイルからVBAコードをテキストファイルとして抽出し、プロジェクトフォルダを生成する。

```bash
vba init "<対象エクセルの絶対パス>"
vba init "<対象エクセルの絶対パス>" --overwrite   # 既存のvba/を全削除して再抽出。強制的に上書きしたい場合に使用する
```

### vba run — コード反映・マクロ実行

テキストファイルとして編集したVBAコードをExcelに書き戻し、指定したマクロを実行する。

```bash
# Excel起動 → コード反映 → マクロ実行
vba run "<対象エクセルの絶対パス>" --macro "MacroName"

# Excel起動 → コード反映（マクロは実行しない）
vba run "<対象エクセルの絶対パス>"

# Excelを起動せず、設定ファイルとパスの事前確認のみ
vba run "<対象エクセルの絶対パス>" --dry-run
```

### sheet_verifier — シート内容の検証

Excelファイルの全シート内容をCSVファイルとしてダンプする。
マクロ実行後の計算結果を確認したい場合に使用する。

```bash
python -m agent.util.sheet_verifier "<対象エクセルの絶対パス>"
```

## ライセンス

MIT License
