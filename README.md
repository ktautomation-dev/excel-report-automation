# Excel Report Automation

CSV形式の売上データを読み込み、担当者別・商品別の売上を自動集計して、Excel形式の売上報告書を生成するPythonツールです。

日々の売上データから報告書を作成する定型業務を想定し、集計からExcelファイルへの出力までを自動化しています。

## 主な機能

* CSV形式の売上データを自動読み込み
* 担当者別の売上金額を自動集計
* 商品別の売上金額を自動集計
* 合計売上を自動計算
* データ件数を自動集計
* Excelテンプレートへの自動入力
* 金額を「円」表記で自動整形
* 実行日時付きのExcel報告書を自動生成
* 入力データやファイル構成のエラーチェック

## 使用技術

* Python 3
* openpyxl
* csv
* pathlib
* collections
* datetime

## フォルダ構成

```text
Excel_Report_Automation/
│
├─ report_automation.py
│
├─ input/
│   └─ 売上データ.csv
│
├─ template/
│   └─ 売上報告書テンプレート.xlsx
│
└─ output/
    └─ 売上報告書_YYYYMMDD_HHMMSS.xlsx
```

## 入力CSV

`input/売上データ.csv` に売上データを配置します。

必要な列は以下の5列です。

```csv
日付,担当者,商品,数量,単価
2026/8/1,佐藤,商品A,2,3000
2026/8/1,鈴木,商品B,1,5000
2026/8/2,佐藤,商品C,3,2000
```

## 実行方法

必要なライブラリをインストールします。

```bash
pip install openpyxl
```

プロジェクトフォルダで以下を実行します。

```bash
python report_automation.py
```

Windows環境でPython Launcherを使用する場合は、以下でも実行できます。

```bash
py report_automation.py
```

## スクリーンショット

### 自動生成されたExcel売上報告書

![Excel売上報告書](images/report_sample.png)

### Python実行結果

![Python実行結果](images/execution_result.png)


## 実行結果

正常に処理が完了すると、ターミナルに処理結果が表示されます。

```text
売上報告書の作成が完了しました。
データ件数 : 8
合計売上   : 47,000円
保存先     : ...\output\売上報告書_YYYYMMDD_HHMMSS.xlsx
```

`output` フォルダには実行日時を含むExcelファイルが生成されます。

## Excel報告書の内容

生成されるExcel報告書には、以下の情報が自動入力されます。

* 報告書作成日時
* 担当者別売上
* 商品別売上
* 合計売上
* データ件数

Excelテンプレートを使用するため、集計結果を単純に出力するだけでなく、定型フォーマットの報告書として生成できます。

## エラーチェック

以下の場合は処理を中止し、原因をターミナルに表示します。

* 入力CSVが存在しない
* Excelテンプレートが存在しない
* CSVに必要な列が存在しない
* 数量または単価に数値以外の値が含まれている
* 有効な売上データが存在しない

不正なデータのまま報告書を作成しないようにしています。

## 想定用途

* 日次・週次・月次の売上報告書作成
* CSVデータからExcelへの転記作業
* 担当者別・商品別の集計作業
* 定型Excelレポート作成業務の自動化
* 手作業による集計・転記ミスの削減

## カスタマイズ例

業務内容に応じて、以下のような拡張が可能です。

* 集計項目の追加
* 部門別・店舗別集計
* 月別集計
* グラフの自動生成
* Excelレイアウトの変更
* 複数CSVの一括処理
* PDF報告書の自動出力

## License

This project is for portfolio and demonstration purposes.
