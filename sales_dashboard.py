import csv
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, Reference


def analyze_sales(filename):
    product_sales = defaultdict(float)
    product_quantity = defaultdict(int)

    total_revenue = 0
    total_units = 0

    with open(filename, "r", newline="") as file:
        reader = csv.DictReader(file)

        for row in reader:
            product = row["Product"]
            quantity = int(row["Quantity"])
            price = float(row["Price"])

            revenue = quantity * price

            product_sales[product] += revenue
            product_quantity[product] += quantity

            total_revenue += revenue
            total_units += quantity

    return (
        product_sales,
        product_quantity,
        total_revenue,
        total_units
    )


def generate_dashboard(data):
    sales, quantities, revenue, units = data

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales Dashboard"

    sheet["A1"] = "SALES ANALYTICS DASHBOARD"
    sheet["A1"].font = Font(bold=True, size=16)

    sheet["A3"] = "Total Revenue"
    sheet["B3"] = revenue

    sheet["A4"] = "Total Units Sold"
    sheet["B4"] = units

    best_product = max(sales, key=sales.get) if sales else "None"

    sheet["A5"] = "Top Revenue Product"
    sheet["B5"] = best_product

    sheet["A7"] = "Product"
    sheet["B7"] = "Quantity Sold"
    sheet["C7"] = "Revenue"

    for cell in sheet[7]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )

    row = 8

    for product in sales:
        sheet.cell(row, 1, product)
        sheet.cell(row, 2, quantities[product])
        sheet.cell(row, 3, sales[product])
        row += 1

    chart = BarChart()
    chart.title = "Product Revenue"
    chart.x_axis.title = "Products"
    chart.y_axis.title = "Revenue"

    chart_data = Reference(
        sheet,
        min_col=3,
        min_row=7,
        max_row=row - 1
    )

    categories = Reference(
        sheet,
        min_col=1,
        min_row=8,
        max_row=row - 1
    )

    chart.add_data(chart_data, titles_from_data=True)
    chart.set_categories(categories)

    sheet.add_chart(chart, "E7")

    sheet.column_dimensions["A"].width = 25
    sheet.column_dimensions["B"].width = 20
    sheet.column_dimensions["C"].width = 20

    workbook.save("sales_dashboard.xlsx")

    print("\n===== SALES REPORT =====")
    print("Total Revenue: Rs.", revenue)
    print("Total Units Sold:", units)
    print("Top Revenue Product:", best_product)
    print("\nExcel dashboard generated successfully!")


def main():
    try:
        data = analyze_sales("sales.csv")
        generate_dashboard(data)

    except FileNotFoundError:
        print("sales.csv file not found!")

    except (ValueError, KeyError) as error:
        print("Invalid sales data:", error)


if __name__ == "__main__":
    main()
