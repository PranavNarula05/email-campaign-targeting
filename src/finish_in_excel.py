r"""
Step 3 of 3: open the workbook in Microsoft Excel, add PivotTables + slicers + a PivotChart, calculate, save.

openpyxl (used in build_workbook.py) cannot create real PivotTables, so this script drives Excel itself through
its COM automation interface (the pywin32 package). Needs Windows + Excel installed.

Run:  .venv\Scripts\python src\finish_in_excel.py
"""
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "excel" / "email_campaign_targeting.xlsx"

# Excel constants (numbers Excel uses internally)
XL_DATABASE, XL_ROW, XL_COLUMN = 1, 1, 2
XL_AVERAGE, XL_SUM, XL_COUNT = -4106, -4157, -4112
XL_COLUMN_CLUSTERED = 51

xl = win32.DispatchEx("Excel.Application")     # a separate, hidden Excel instance
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(str(XLSX))
    ws = wb.Worksheets("Pivots")
    cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData="tblData")

    def pivot(row, name, rows, value_field, func, caption, fmt, title):
        # (explicit addresses: pywin32's Range.Offset counts from 1, which is easy to get wrong)
        ws.Range(f"B{row}").Value = title                     # title above the pivot
        dest = ws.Range(f"B{row + 2}")
        pt = cache.CreatePivotTable(TableDestination=dest, TableName=name)
        for i, r in enumerate(rows, start=1):
            f = pt.PivotFields(r)
            f.Orientation, f.Position = XL_ROW, i
        pt.PivotFields("arm").Orientation = XL_COLUMN
        df = pt.AddDataField(pt.PivotFields(value_field), caption, func)
        df.NumberFormat = fmt
        pt.RowAxisLayout(1)                                    # tabular layout: one column per row field
        pt.HasAutoFormat = False                               # stop Excel from shrinking column widths on refresh
        return pt

    p1 = pivot(3, "ptRevenuePerCustomer", ["past_category"], "spend", XL_AVERAGE,
               "Revenue per customer ($)", "$#,##0.00", "Revenue per customer by past purchase category and e-mail")
    p2 = pivot(13, "ptConversion", ["customer_type"], "conversion", XL_AVERAGE,
               "Conversion rate", "0.00%", "Conversion rate: new vs existing customers")
    p3 = pivot(22, "ptRecencyVisits", ["recency_band"], "visit", XL_AVERAGE,
               "Visit rate", "0.0%", "Visit rate by months since last purchase")
    p4 = pivot(33, "ptCellRevenue", ["target_cell"], "spend", XL_SUM,
               "Revenue ($)", "$#,##0", "Total revenue by targeting cell")
    cnt = p4.AddDataField(p4.PivotFields("customer_id"), "Customers", XL_COUNT)
    cnt.NumberFormat = "#,##0"

    # Show the control group first: No E-Mail, Mens, Womens (default order is alphabetical)
    for pt in (p1, p2, p3, p4):
        af = pt.PivotFields("arm")
        for pos, item in enumerate(["No E-Mail", "Mens E-Mail", "Womens E-Mail"], start=1):
            af.PivotItems(item).Position = pos

    # Put recency bands in time order instead of alphabetical ("10-12" would sort before "4-6")
    rf = p3.PivotFields("recency_band")
    for pos, item in enumerate(["1-3 months", "4-6 months", "7-9 months", "10-12 months"], start=1):
        rf.PivotItems(item).Position = pos

    # Slicers: click a button to filter all four pivots at once
    left = ws.Range("L3").Left                                 # right of the widest pivot
    for i, field in enumerate(["channel", "zip_code", "recency_band"]):
        sc = wb.SlicerCaches.Add2(p1, field)
        for other in (p2, p3, p4):
            sc.PivotTables.AddPivotTable(other)
        sl = sc.Slicers.Add(SlicerDestination=ws, Name=f"sl_{field}", Caption=field.replace("_", " ").title())
        sl.Top, sl.Left, sl.Width, sl.Height = ws.Range("A3").Top, left + i * 150, 140, 130

    # A PivotChart for the first pivot
    shp = ws.Shapes.AddChart2(201, XL_COLUMN_CLUSTERED, left, ws.Range("A13").Top, 440, 250)
    chart = shp.Chart
    chart.SetSourceData(p1.TableRange1)
    chart.HasTitle = True
    chart.ChartTitle.Text = "Revenue per customer by past category and e-mail"
    # same colours as everywhere else: grey = No E-Mail, blue = Mens, orange = Womens (Excel uses BGR order)
    for i, (r, g, b) in enumerate([(0xB9, 0xB8, 0xB3), (0x2A, 0x78, 0xD6), (0xEB, 0x68, 0x34)], start=1):
        chart.SeriesCollection(i).Format.Fill.ForeColor.RGB = r + g * 256 + b * 65536

    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 26                           # row labels (targeting cells are long)
    ws.Columns("C:K").ColumnWidth = 14
    xl.CalculateFull()
    wb.Worksheets("About").Activate()
    wb.Save()
    print("pivots added, workbook calculated and saved:", XLSX)
finally:
    xl.Quit()
