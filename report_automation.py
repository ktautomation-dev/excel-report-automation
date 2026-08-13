from pathlib import Path
import csv
from datetime import datetime
from collections import defaultdict

from openpyxl import load_workbook


def main():
    base_dir = Path(__file__).resolve().parent

    input_path = base_dir / "input" / "売上データ.csv"
    template_path = base_dir / "template" / "売上報告書テンプレート.xlsx"
    output_dir = base_dir / "output"

    output_dir.mkdir(exist_ok=True)

    if not input_path.exists():
        print("入力CSVが見つかりません。")
        print(f"確認先: {input_path}")
        return

    if not template_path.exists():
        print("Excelテンプレートが見つかりません。")
        print(f"確認先: {template_path}")
        return

    staff_sales = defaultdict(int)
    product_sales = defaultdict(int)

    total_sales = 0
    data_count = 0

    with input_path.open(
        "r",
        encoding="utf-8-sig",
        newline=""
    ) as csv_file:

        reader = csv.DictReader(csv_file)

        required_columns = {"日付", "担当者", "商品", "数量", "単価"}

        if reader.fieldnames is None:
            print("CSVのヘッダーが見つかりません。")
            return

        missing_columns = required_columns - set(reader.fieldnames)

        if missing_columns:
            print("CSVの列構成が正しくありません。")
            print("不足している列: " + ", ".join(sorted(missing_columns)))
            return        

        for row in reader:

            if not any(value.strip() for value in row.values() if value is not None):
                continue

            staff = row["担当者"]
            product = row["商品"]

            try:
                quantity = int(row["数量"])
                unit_price = int(row["単価"])

            except ValueError:
                print("数量または単価に数値以外の値が含まれています。")
                print(f"対象行: {reader.line_num}")
                return

            sales = quantity * unit_price

            staff_sales[staff] += sales
            product_sales[product] += sales

            total_sales += sales
            data_count += 1

    if data_count == 0:
        print("売上データがありません。")
        return

    workbook = load_workbook(template_path)
    worksheet = workbook["売上報告書"]

    worksheet["B3"] = datetime.now().strftime("%Y/%m/%d %H:%M")

    staff_start_row = 6
    staff_end_row = staff_start_row + len(staff_sales) - 1

    product_start_row = 6
    product_end_row = product_start_row + len(product_sales) - 1

    row_number = staff_start_row

    for staff, sales in staff_sales.items():
        worksheet[f"A{row_number}"] = staff
        worksheet[f"B{row_number}"] = sales
        row_number += 1

    row_number = 6

    for product, sales in product_sales.items():
        worksheet[f"D{row_number}"] = product
        worksheet[f"E{row_number}"] = sales
        row_number += 1

    summary_row = max(
        staff_end_row,
        product_end_row
    ) + 2

    worksheet[f"A{summary_row}"] = "合計売上"
    worksheet[f"B{summary_row}"] = total_sales

    worksheet[f"D{summary_row}"] = "データ件数"
    worksheet[f"E{summary_row}"] = data_count

    worksheet[f"B{summary_row}"].number_format = '#,##0"円"'

    for row in range(staff_start_row, staff_end_row + 1):
        worksheet[f"B{row}"].number_format = '#,##0"円"'

    for row in range(product_start_row, product_end_row + 1):
        worksheet[f"E{row}"].number_format = '#,##0"円"'

    output_name = f"売上報告書_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    output_path = output_dir / output_name

    workbook.save(output_path)

    print("売上報告書の作成が完了しました。")
    print(f"データ件数 : {data_count}")
    print(f"合計売上   : {total_sales:,}円")
    print(f"保存先     : {output_path}")


if __name__ == "__main__":
    main()