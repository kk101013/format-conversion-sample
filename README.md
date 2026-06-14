# 受注CSVフォーマット変換（サンプル）

百貨店・ECモールなどから受け取った受注CSVを、物流・在庫管理システムへ取り込むCSV形式に変換するサンプルです。

実務でよくある「列名が違う」「日付形式がバラバラ」「電話番号や郵便番号の表記が違う」「エラー行を分けたい」という作業を想定しています。

## できること

- 日本語列名の受注CSVを、英語列名の取込用CSVへ変換
- 日付を `YYYY-MM-DD` に統一
- 郵便番号・電話番号を数字だけに正規化
- 支払方法を取込コードへ変換
- 数量・単価・明細金額を数値化
- エラー行を別CSVに分離
- 変換結果、エラー行、元データをExcelの複数シートに出力

## 実行結果

```
フォーマット変換レポート
====================================
- 入力行数       : 6 行
- 変換成功行数   : 3 行
- エラー行数     : 3 行
- 出力CSV        : logistics_import.csv
- エラーCSV      : error_rows.csv
- 確認用Excel    : conversion_result.xlsx
```

## ファイル構成

```
format-conversion-sample/
├─ raw/department_store_orders.csv
├─ convert_orders.py
├─ output/
│  ├─ logistics_import.csv
│  ├─ error_rows.csv
│  ├─ conversion_result.xlsx
│  └─ conversion_report.txt
├─ requirements.txt
└─ README.md
```

## 使い方

```bash
pip install -r requirements.txt
python convert_orders.py
```

## 技術メモ

- Python / pandas / openpyxl
- `pd.to_datetime` による日付変換
- `pd.to_numeric` による数値変換
- `unicodedata.normalize("NFKC", ...)` による全角・半角正規化
- 正規表現による電話番号・郵便番号の整形

---
*列名、出力フォーマット、エラーチェック条件は案件ごとに調整できます。*
