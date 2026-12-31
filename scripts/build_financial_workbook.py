#!/usr/bin/env python3
"""
Generate/refresh the two standard charts in an existing workbook.
Expected sheet '图表数据':
A: Calendar quarter label, B: Revenue, C: Operating profit, D: Operating margin.
Run: python scripts/build_financial_workbook.py input.xlsx output.xlsx
Requires: openpyxl
"""
import sys
from copy import copy
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList

def main(src, dst):
    wb = load_workbook(src)
    if "图表数据" not in wb.sheetnames:
        raise ValueError("Missing sheet: 图表数据")
    data = wb["图表数据"]
    last = data.max_row
    while last > 1 and data.cell(last, 1).value in (None, ""):
        last -= 1
    if last < 2:
        raise ValueError("图表数据 sheet has no quarter rows")

    for name in ("收入图表", "经营利润图表"):
        if name not in wb.sheetnames:
            wb.create_sheet(name)
        ws = wb[name]
        ws.delete_rows(1, ws.max_row)
        ws._charts = []

    cats = Reference(data, min_col=1, min_row=2, max_row=last)

    revenue = BarChart()
    revenue.type = "col"
    revenue.style = 10
    revenue.title = "收入变化趋势"
    revenue.y_axis.title = "收入"
    revenue.x_axis.title = "自然年季度"
    revenue.add_data(Reference(data, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    revenue.set_categories(cats)
    revenue.height, revenue.width = 10, 25
    revenue.legend = None
    wb["收入图表"].add_chart(revenue, "A4")
    wb["收入图表"]["A1"] = "收入变化趋势（自然年口径）"

    profit = BarChart()
    profit.type = "col"
    profit.style = 10
    profit.title = "经营利润变化趋势"
    profit.y_axis.title = "经营利润"
    profit.x_axis.title = "自然年季度"
    profit.add_data(Reference(data, min_col=3, min_row=1, max_row=last), titles_from_data=True)
    profit.set_categories(cats)
    profit.height, profit.width = 10, 25

    margin = LineChart()
    margin.y_axis.axId = 200
    margin.y_axis.title = "经营利润率"
    margin.y_axis.numFmt = "0.0%"
    margin.add_data(Reference(data, min_col=4, min_row=1, max_row=last), titles_from_data=True)
    margin.set_categories(cats)
    margin.y_axis.crosses = "max"
    profit += margin
    wb["经营利润图表"].add_chart(profit, "A4")
    wb["经营利润图表"]["A1"] = "经营利润变化趋势（柱状图）及经营利润率（折线）"

    wb.save(dst)

if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit("Usage: python build_financial_workbook.py input.xlsx output.xlsx")
    main(sys.argv[1], sys.argv[2])
