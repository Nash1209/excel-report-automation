# Excel Report Automation

不動産管理会社・バックオフィス部門を想定した、Excel/CSV自動集計レポート作成ツールです。  
`input/` フォルダに配置した複数のExcelまたはCSVを一括読み込みし、売上・入金・経費・粗利益を検証・統合・集計して、複数シート構成のExcelレポートを出力します。

> GitHubポートフォリオとして、単なる学習用サンプルではなく「社内DX・情シス・バックオフィス業務改善」で実際に使うことを意識して設計しています。  
> サンプルデータはすべて架空データです。個人情報・実取引データは含みません。

---

## 1. プロジェクト概要

Excel Report Automation は、複数部署・複数担当者から集まる売上/請求/入金/経費データを自動集計するPythonバッチです。

主な処理は以下です。

1. `input/` フォルダ内の `.xlsx`, `.xlsm`, `.csv` を一括読み込み
2. データを1つのDataFrameに統合
3. 日付・金額・区分・ステータスをバリデーション
4. 粗利益・入金差額を自動計算
5. 月別・物件別・担当者別・区分別に集計
6. フォーマット済みExcelレポートを出力
7. 不正データは `error_log` シートと実行ログに記録

---

## 2. 解決する業務課題

バックオフィス業務では、以下のような課題がよく発生します。

- 担当者ごとにExcel形式が微妙に異なり、集計前の確認に時間がかかる
- CSV/Excelを手作業でコピー&ペーストしており、転記ミスが起きやすい
- 日付や金額の入力ゆれがあり、月次集計がずれる
- エラー行の原因追跡に時間がかかる
- 毎月同じ集計作業を繰り返している

本ツールは、これらを **Python + pandas + openpyxl** で自動化し、月次締め作業・請求確認・入金管理・経費管理の効率化を狙います。

---

## 3. 主な機能

- Excel/CSVファイルの一括読み込み
- 複数ファイルの自動統合
- CSV文字コードのフォールバック読み込み（UTF-8/UTF-8 BOM/CP932）
- 日付形式チェック
- 金額形式チェック（カンマ・円記号・括弧マイナスに対応）
- 区分・ステータスの許容値チェック
- 売上・入金・経費・粗利益・入金差額の自動計算
- 月別集計
- 物件別集計
- 担当者別集計
- 区分別集計
- 複数シートのExcelレポート出力
- エラーログシート出力
- 実行ログファイル保存
- `config.yaml` による設定管理
- コマンドライン実行

---

## 4. 使用技術

| 技術 | 用途 |
|---|---|
| Python | バッチ処理・CLI |
| pandas | データ読み込み、整形、集計 |
| openpyxl | Excel出力、書式設定、グラフ作成 |
| PyYAML | 設定ファイル管理 |
| pathlib | OS非依存のパス操作 |
| logging | 実行ログ・障害調査 |
| argparse | コマンドライン引数 |

---

## 5. フォルダ構成

```text
excel-report-automation/
├── README.md
├── requirements.txt
├── config.yaml
├── main.py
├── src/
│   ├── __init__.py
│   ├── data_loader.py
│   ├── validator.py
│   ├── aggregator.py
│   ├── report_writer.py
│   └── logger.py
├── input/
│   └── sample_data.xlsx
├── output/
│   └── .gitkeep
├── logs/
│   └── .gitkeep
├── docs/
│   ├── requirements.md
│   ├── workflow.md
│   └── sample_output.md
└── sample-data/
    └── sample_transactions.csv
```

---

## 6. セットアップ方法

### 6.1 リポジトリを取得

```bash
git clone https://github.com/your-account/excel-report-automation.git
cd excel-report-automation
```

### 6.2 仮想環境を作成

```bash
python -m venv .venv
```

Windows PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

macOS / Linux:

```bash
source .venv/bin/activate
```

### 6.3 依存パッケージをインストール

```bash
pip install -r requirements.txt
```

---

## 7. 実行方法

### 7.1 標準実行

```bash
python main.py
```

標準では以下を使用します。

- 入力：`input/`
- 設定：`config.yaml`
- 出力：`output/backoffice_report.xlsx`
- ログ：`logs/`

### 7.2 入力フォルダ・出力先を指定して実行

```bash
python main.py --input-dir input --output output/monthly_report_2026_06.xlsx
```

### 7.3 検証エラーがある場合に異常終了させる

CIや定期実行で品質チェックとして使う場合は以下です。

```bash
python main.py --fail-on-validation-errors
```

---

## 8. 入力データ形式

必須カラムは以下です。

| カラム | 内容 | 例 |
|---|---|---|
| 日付 | 取引日・請求日・入金日など | 2026-06-30 |
| 物件名 | 対象物件 | 青山グリーンレジデンス |
| 顧客名 | 契約者・取引先 | 株式会社サンプルA |
| 区分 | 取引区分 | 賃料 / 管理手数料 / 修繕費 |
| 売上金額 | 請求・売上金額 | 185000 |
| 入金金額 | 実入金額 | 185000 |
| 経費 | 関連経費 | 22000 |
| 担当者 | 担当者名 | 佐藤 |
| ステータス | 処理状態 | 入金済 / 請求済 / 一部入金 |

対応形式：

- `.xlsx`
- `.xlsm`
- `.csv`

---

## 9. 出力レポート内容

出力Excelには以下のシートを作成します。

| シート | 内容 |
|---|---|
| raw_data | 検証済み明細データ。粗利益・入金差額・年月を追加 |
| monthly_summary | 年月別の売上・入金・経費・粗利益・入金率・粗利益率 |
| property_summary | 物件別集計 |
| staff_summary | 担当者別集計 |
| category_summary | 区分別集計 |
| error_log | 不正データや読み込みエラーの一覧 |

Excel出力では以下も行います。

- ヘッダーの強調表示
- オートフィルター
- テーブル化
- 列幅自動調整
- 金額・日付・パーセントの表示形式設定
- 月別集計、担当者別集計の簡易グラフ追加

---

## 10. サンプル画面・出力イメージ

### 実行ログ例

```text
2026-07-09 10:00:00 | INFO | excel_report_automation | Discovered 1 input file(s) in input
2026-07-09 10:00:00 | INFO | excel_report_automation | Loaded 23 row(s): sample_data.xlsx
2026-07-09 10:00:01 | INFO | excel_report_automation | Validation completed: valid=19, errors=4
2026-07-09 10:00:01 | INFO | excel_report_automation | Report written successfully: output/backoffice_report.xlsx
```

### monthly_summary イメージ

| 年月 | 売上金額 | 入金金額 | 経費 | 粗利益 | 件数 | 入金率 |
|---|---:|---:|---:|---:|---:|---:|
| 2026-01 | 213,000 | 213,000 | 70,500 | 142,500 | 3 | 100.0% |
| 2026-02 | 447,000 | 381,000 | 106,500 | 340,500 | 3 | 85.2% |

> 実際の数値はサンプルデータの検証結果に応じて変わります。

---

## 11. 工夫した点

- **実務データの揺れを想定**  
  CSV文字コード、金額のカンマ、円記号、空欄、日付不正などを処理します。

- **エラーを捨てずに可視化**  
  不正データは例外で止めるだけでなく、`error_log` シートへ出力します。

- **バックオフィス担当者が見やすいExcel出力**  
  テーブル、フィルター、列幅、金額書式、グラフを自動設定します。

- **設定値の外出し**  
  入力フォルダ、出力先、許容ステータス、許容区分を `config.yaml` で管理します。

- **ログ設計**  
  実行ごとに `logs/` へログファイルを保存し、障害調査や運用引き継ぎに使えるようにしています。

- **GitHubで見せやすい構成**  
  コードだけでなく、要件定義・業務フロー・出力仕様を `docs/` に整理しています。

---

## 12. 今後の改善案

- Web画面（Streamlit/FastAPI）からファイルアップロードして実行
- Slack/Teamsへの完了通知
- 請求システム・会計ソフトAPIとの連携
- 部署別・拠点別の権限分離
- 出力Excelテンプレートのデザインカスタマイズ
- pytestによる自動テスト追加
- GitHub Actionsによる静的解析・テスト自動化
- エラー修正用の差し戻しCSV自動生成

---

## 13. 注意事項

- このリポジトリのデータはすべて架空のサンプルです。
- 実務導入時は、社内の取引区分・ステータス・ファイルレイアウトに合わせて `config.yaml` を調整してください。
- 個人情報・機密情報をGitHubへコミットしないでください。
- `.xlsx` 出力には `openpyxl` が必要です。

---

## 14. ポートフォリオとしての見せ方

職務経歴書・スキルシートでは、以下のように説明できます。

> 不動産管理会社のバックオフィス業務を想定し、複数Excel/CSVの売上・入金・経費データを自動集計するPythonツールを作成。pandasでデータ統合・検証・集計を行い、openpyxlで複数シートのExcelレポートを自動生成。設定値はYAML管理、実行ログ・エラーログ出力も実装し、社内DX/情シス運用を想定した構成にした。

アピールできるスキル：

- Pythonによる業務自動化
- pandasによるExcel/CSVデータ処理
- openpyxlによるExcel帳票作成
- 要件定義・業務フロー整理
- ログ設計・エラーハンドリング
- GitHub公開を意識したプロジェクト構成
