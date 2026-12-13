import csv
import sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def format_excel(wb):
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="244663"
            )
            cell.alignment = Alignment(horizontal="center")

    ws_summary = wb["売上概要"]
    ws_product = wb["商品別"]
    ws_store = wb["店舗別"]
    ws_staff = wb["営業担当者別"]

    ws_summary.column_dimensions["A"].width = 24
    ws_summary.column_dimensions["B"].width = 18

    ws_product.column_dimensions["A"].width = 16
    ws_product.column_dimensions["B"].width = 24
    ws_product.column_dimensions["C"].width = 16
    ws_product.column_dimensions["D"].width = 18

    ws_store.column_dimensions["A"].width = 16
    ws_store.column_dimensions["B"].width = 24
    ws_store.column_dimensions["C"].width = 16
    ws_store.column_dimensions["D"].width = 18

    ws_staff.column_dimensions["A"].width = 24
    ws_staff.column_dimensions["B"].width = 16
    ws_staff.column_dimensions["C"].width = 18

    ws_staff.column_dimensions["C"].width = 18

    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, int):
                    cell.number_format = "#,##0"

    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if cell.row % 2 == 0:
                    cell.fill = PatternFill(
                        fill_type= "solid",
                        fgColor="EDF3F8"
                    )

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"

def get_unique_path(output_path):
    original_path = Path(output_path)
    output_path = original_path
    number = 1

    while output_path.exists():
        output_path = original_path.with_stem(
            f"{original_path.stem}_{number}"
        )
        number += 1

    return output_path

def export_errors(errors):
    wb = Workbook()
    ws = wb.active
    ws.title = "エラー一覧"
    ws.append(["行番号", "伝票番号", "列名", "エラー内容"])

    for error in errors:
        ws.append([
            error["row"],
            error["invoice"],
            error["column"],
            error["message"]
        ])

    output_path = get_unique_path("output/エラー一覧.xlsx")
    wb.save(output_path)

def calculate_sales(valid_rows):
    total_quantity = 0
    total_sales = 0
    return_count = 0
    cancel_count = 0 

    product_totals = {}
    store_totals = {}
    staff_totals = {}

    for item in valid_rows:
        row_data = item["data"]
        quantity = int(row_data["販売数量"])
        sales_amount = int(row_data["売上金額"])
        transaction = row_data["取引区分"].strip()

        product_code = row_data["商品コード"].strip()
        product_name = row_data["商品名"].strip()

        if product_code not in product_totals:
            product_totals[product_code] = {
                "name": product_name,
                "quantity": 0,
                "sales": 0
            }

        store_code = row_data["店舗コード"].strip()
        store_name = row_data["店舗名"].strip()

        if store_code not in store_totals:
            store_totals[store_code] = {
                "name": store_name,
                "quantity": 0,
                "sales": 0
            }

        staff_name = row_data["営業担当者"].strip()

        if staff_name not in staff_totals:
            staff_totals[staff_name] = {
                "quantity" : 0,
                "sales": 0
            }

        if transaction == "通常":
            total_quantity += quantity
            total_sales += sales_amount
            product_totals[product_code]["quantity"] += quantity
            product_totals[product_code]["sales"] += sales_amount
            store_totals[store_code]["quantity"] += quantity
            store_totals[store_code]["sales"] += sales_amount
            staff_totals[staff_name]["quantity"] += quantity
            staff_totals[staff_name]["sales"] += sales_amount

        elif transaction == "返品":
            total_quantity -= quantity
            total_sales -= sales_amount
            return_count += 1
            product_totals[product_code]["quantity"] -= quantity
            product_totals[product_code]["sales"] -= sales_amount
            store_totals[store_code]["quantity"] -= quantity
            store_totals[store_code]["sales"] -= sales_amount
            staff_totals[staff_name]["quantity"] -= quantity
            staff_totals[staff_name]["sales"] -= sales_amount

        elif transaction == "取消":
            cancel_count += 1    

    return {
        "total_quantity": total_quantity,
        "total_sales": total_sales,
        "return_count": return_count,
        "cancel_count": cancel_count,
        "product_totals": product_totals,
        "store_totals": store_totals,
        "staff_totals": staff_totals
    }

def export_excel(results):
    total_quantity = results["total_quantity"]
    total_sales = results["total_sales"]
    return_count = results["return_count"]
    cancel_count = results["cancel_count"]

    product_totals = results["product_totals"]
    store_totals = results["store_totals"]
    staff_totals = results["staff_totals"]

    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "売上概要"

    ws_summary.append(["項目", "集計結果"])
    ws_summary.append(["販売数量合計", total_quantity])
    ws_summary.append(["売上金額合計", total_sales])
    ws_summary.append(["返品件数", return_count])
    ws_summary.append(["取消件数", cancel_count])

    ws_product = wb.create_sheet("商品別")
    ws_product.append(["商品コード", "商品名", "販売数量", "売上金額"])

    for product_code, totals in product_totals.items():
        ws_product.append([
            product_code,
            totals["name"],
            totals["quantity"],
            totals["sales"]
        ])

    ws_store = wb.create_sheet("店舗別")
    ws_store.append(["店舗コード", "店舗名", "販売数量", "売上金額"])

    for store_code, totals in store_totals.items():
        ws_store.append([
            store_code,
            totals["name"],
            totals["quantity"],
            totals["sales"]
        ])

    ws_staff = wb.create_sheet("営業担当者別")
    ws_staff.append(["営業担当者", "販売数量", "売上金額"])

    for staff_name, totals in staff_totals.items():
        ws_staff.append([
            staff_name,
            totals["quantity"],
            totals["sales"]
        ])

    format_excel(wb)

    output_path = get_unique_path("output/売上集計.xlsx")
    wb.save(output_path)
    print(f"\nExcel出力完了 : {output_path}")

def load_csv(file_path):
    with open(file_path, "r", encoding="cp932", newline="") as f:
        reader = csv.reader(f)

        try:
            header = next(reader)
        except StopIteration:
            sys.exit("エラー：CSVファイルが空です")

        rows = list(reader)

    return header, rows

def validate_data(header, rows, required_headers, numeric_columns, allowed_transactions):
    missing_headers = []

    for required_header in required_headers:
        if required_header not in header:
            missing_headers.append(required_header)

    if missing_headers:
            print(f"不足項目：{missing_headers}")
            sys.exit("エラー：必要な項目が不足しています")

    extra_headers = []

    for column in header:
        if column not in required_headers:
            extra_headers.append(column)

    if extra_headers:
        print(f"警告 : 追加項目があります : {extra_headers} ")
        answer = input("処理を続けますか？（y/n）: ")

        if answer != "y":
            sys.exit("処理を中止しました")

    filtered_header = []

    for column in header:
        if column in required_headers:
            filtered_header.append(column)

    if filtered_header != required_headers:
        sys.exit("エラー：CSVの項目順序が異なります")


    count = 0
    errors = []
    seen_rows = set()
    duplicates = []
    valid_rows = []
    product_names = {}
    
    for row in rows:
        count += 1

        if len(row) != len(header):
            errors.append({
                "row": count + 1,
                "invoice": "-",
                "column": "列数",
                "message": "列数が一致しません"
            })
            continue

        row_data = dict(zip(header, row))

        row_key = tuple(row_data[colume] for colume in required_headers)

        valid_rows.append({
            "row": count + 1,
            "data": row_data
        })

        if row_key in seen_rows:
            duplicates.append({
                "row" : count + 1,
                "invoice" : row_data["伝票番号"]
            })
        else:
            seen_rows.add(row_key)

        for column in required_headers:
            value = row_data.get(column,"")

            if value.strip() == "":
                errors.append({
                    "row": count + 1,
                    "invoice": row_data.get("伝票番号").strip() or "-",
                    "column": column,
                    "message": "未入力です"
                })

        product_code = row_data["商品コード"].strip()
        product_name = row_data["商品名"].strip()

        if product_code and product_name:
            if product_code not in product_names:
                product_names[product_code] = product_name

            elif product_names[product_code] != product_name:
                errors.append({
                    "row": count + 1,
                    "invoice": row_data.get("伝票番号", "").strip() or "-",
                    "column": "商品名",
                    "message": f"商品名不一致（登録：{product_names[product_code]}、入力 : {product_name})"
                })

        transaction = row_data["取引区分"].strip()

        if transaction and transaction not in allowed_transactions:
            errors.append({
                "row": count + 1,
                "invoice": row_data.get("伝票番号","").strip() or "-",
                "column": "取引区分",
                "message": f"不明な取引区分です（入力 :{transaction}) "
            })

        for column in numeric_columns:
            value = row_data[column].strip()

            if value == "":
                continue

            try:
                int(value)
            except ValueError:
                errors.append({
                    "row": count + 1,
                    "invoice": row_data.get("伝票番号", "").strip() or "―",
                    "column": column,
                    "message": "整数ではありません"
                })

        try:
            quantity = int(row_data["販売数量"])
            unit_price = int(row_data["販売単価"])
            sales_amount = int(row_data["売上金額"])
        except ValueError:
                continue

        expected_amount = quantity * unit_price

        if expected_amount != sales_amount:
            errors.append({
                "row": count + 1,
                "invoice": row_data.get("伝票番号", "").strip() or "-",
                "column": "売上金額",
                "message": f"金額不一致 (正 : {expected_amount}円、入力 : {sales_amount}円)"
            })
    
    print(f"データ件数 : {count}件")

    if errors:
        print(f"エラー件数 : {len(errors)}件")

        for error in errors:
            print(f"{error['row']}行目 {error['column']} : {error['message']}")

        export_errors(errors)

        sys.exit("エラー : データに異常があります。処理を中止しました")

    if duplicates:
        print(f"重複候補 : {len(duplicates)}件")

        for duplicate in duplicates:
            print(f"{duplicate['row']}行目 : 伝票番号 {duplicate['invoice']}")

        print("1 : 重複候補を含める")
        print("2 : 重複候補を除外する")
        print("3 : 処理を中止する")

        choice = input("処理方法を選択してください (1/2/3) :")

        if choice == "1":
            print("重複候補を含めて処理します")

        elif choice == "2":
            duplicate_rows = {duplicate["row"] for duplicate in duplicates}

            valid_rows = [
                item for item in valid_rows if item["row"] not in duplicate_rows
            ]

            print("重複候補を除外して処理します")

        elif choice == "3":
            sys.exit("処理を中止しました")

        else:
            sys.exit("エラー：無効な選択肢です。")


    if count == 0:
        # エラーメッセージを出力して異常終了（ステータス1）
        sys.exit("エラー：売上データがありません")
    else:
        print(f"読み込み完了（{count}件）")
        print(f"集計対象件数：{len(valid_rows)}件")

    return valid_rows

def main():
    file_path = "data/sales_202611_sample.csv"

    required_headers = ["売上日", "伝票番号", "商品コード", "商品名", "商品分類", "販売数量", "販売単価", "売上金額", "店舗コード", "店舗名", "営業担当者", "取引区分"]

    numeric_columns = ["販売数量", "販売単価", "売上金額"]

    allowed_transactions = ["通常", "返品", "取消"]

    header, rows = load_csv(file_path)


    valid_rows = validate_data(
        header,
        rows,
        required_headers,
        numeric_columns,
        allowed_transactions
    )
                
    results = calculate_sales(valid_rows)

    total_quantity = results["total_quantity"]
    total_sales = results["total_sales"]
    return_count = results["return_count"]
    cancel_count = results["cancel_count"]

    product_totals = results["product_totals"]
    store_totals = results["store_totals"]
    staff_totals = results["staff_totals"]

    print("\n【売上集計結果】")

    print(f"販売数量合計 : {total_quantity:,}個")
    print(f"売上金額合計 : {total_sales:,}円")
    print(f"返品件数 : {return_count:,}件")
    print(f"取消件数 : {cancel_count:,}件")

    print("\n【商品別売上集計】")

    for product_code, totals in product_totals.items():
        print(f"{product_code}：{totals['name']}：{totals['quantity']:,}個：{totals['sales']:,}円")

    print("\n【店舗別売上集計】")

    for store_code, totals in store_totals.items():
        print(f"{store_code} : {totals['name']} : {totals['quantity']:,}個 :{totals['sales']:,}円")

    print("\n【営業担当者別売上集計】")

    for staff_name, totals in staff_totals.items():
            print(f"{staff_name}：{totals['quantity']:,}個：{totals['sales']:,}円")

    export_excel(results)

if __name__ == "__main__":
    main()