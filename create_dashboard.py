import os
import shutil
import win32com.client
import pandas as pd

def rgb_color(r, g, b):
    """Convert RGB to Excel COM Color format (BGR integer)."""
    return r + (g * 256) + (b * 65536)

def main():
    source_file = "Sample-Superstore.xlsx"
    dest_file = "Excel_Sales_Dashboard.xlsx"

    print("Step 1: Cleaning data and preparing sheets using Pandas...")
    
    # Check if source file exists
    if not os.path.exists(source_file):
        raise FileNotFoundError(f"Source file {source_file} not found!")

    # Copy original file to destination
    shutil.copyfile(source_file, dest_file)

    # Read all sheets to preserve them
    xls = pd.ExcelFile(dest_file)
    sheets = {sheet_name: pd.read_excel(xls, sheet_name) for sheet_name in xls.sheet_names}

    # Clean the 'Orders' sheet
    df_orders = sheets['Orders']
    print(f"Original row count: {len(df_orders)}")
    
    # 1. Strip leading/trailing whitespaces from object columns
    for col in df_orders.select_dtypes(include='object').columns:
        df_orders[col] = df_orders[col].astype(str).str.strip()
    
    # 2. Convert date columns
    df_orders['Order Date'] = pd.to_datetime(df_orders['Order Date'])
    df_orders['Ship Date'] = pd.to_datetime(df_orders['Ship Date'])
    
    # 3. Drop exact duplicates
    df_orders = df_orders.drop_duplicates()
    print(f"Cleaned row count: {len(df_orders)}")

    # 4. Add 'Order Month' as a date (first of the month) for chronological sorting
    df_orders['Order Month'] = df_orders['Order Date'].dt.to_period('M').dt.to_timestamp()

    # Save all sheets back to destination file
    sheets['Orders'] = df_orders
    with pd.ExcelWriter(dest_file, engine='openpyxl') as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name, index=False)

    print("Data cleaning completed successfully.")
    
    print("Step 2: Starting Excel COM Automation to build the dashboard...")
    excel = None
    wb = None
    try:
        # Initialize Excel Application
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Open the cleaned workbook
        abs_dest_path = os.path.abspath(dest_file)
        wb = excel.Workbooks.Open(abs_dest_path)
        
        # Remove old sheets if they already exist
        for sheet in list(wb.Sheets):
            if sheet.Name in ["Dashboard", "PivotData"]:
                sheet.Delete()
                
        # Add new sheets
        dashboard_sheet = wb.Sheets.Add(Before=wb.Sheets(1))
        dashboard_sheet.Name = "Dashboard"
        
        pivot_data_sheet = wb.Sheets.Add(After=dashboard_sheet)
        pivot_data_sheet.Name = "PivotData"
        
        # Hide PivotData sheet to keep the workbook clean
        pivot_data_sheet.Visible = 0 # xlSheetHidden
        
        orders_sheet = wb.Sheets("Orders")
        last_row = orders_sheet.Cells(orders_sheet.Rows.Count, 1).End(-4162).Row # -4162 is xlUp
        last_col = orders_sheet.Cells(1, orders_sheet.Columns.Count).End(-4159).Column # -4159 is xlToLeft
        
        print(f"Data source range: Orders!A1:{orders_sheet.Cells(last_row, last_col).Address.replace('$', '')}")
        src_range = orders_sheet.Range(orders_sheet.Cells(1, 1), orders_sheet.Cells(last_row, last_col))
        
        # Create Pivot Cache
        pivot_cache = wb.PivotCaches().Create(SourceType=1, SourceData=src_range) # 1 is xlDatabase
        
        # -------------------------------------------------------------
        # Pivot Table 1: Sales Trend (Monthly) -> placed in PivotData
        # -------------------------------------------------------------
        print("Creating Pivot Table 1 for Sales Trend...")
        pt_sales = pivot_cache.CreatePivotTable(
            TableDestination=pivot_data_sheet.Range("A3"),
            TableName="SalesTrendPT"
        )
        pt_sales.HasAutoFormat = False
        
        # Row Field: Order Month
        row_field = pt_sales.PivotFields("Order Month")
        row_field.Orientation = 1 # xlRowField
        row_field.Position = 1
        row_field.NumberFormat = "yyyy-mm"
        
        # Data Field: Sum of Sales
        sales_field = pt_sales.PivotFields("Sales")
        sales_field.Orientation = 4 # xlDataField
        sales_field.Function = -4157 # xlSum
        sales_field.NumberFormat = "$#,##0"
        
        # -------------------------------------------------------------
        # Pivot Table 2: Category Profit (Chart Source) -> placed in PivotData
        # -------------------------------------------------------------
        print("Creating Pivot Table 2 for Category Profit Chart...")
        pt_cat_chart = pivot_cache.CreatePivotTable(
            TableDestination=pivot_data_sheet.Range("E3"),
            TableName="CategoryProfitPT"
        )
        pt_cat_chart.HasAutoFormat = False
        
        # Row Fields: Category and Sub-Category
        cat_field_chart = pt_cat_chart.PivotFields("Category")
        cat_field_chart.Orientation = 1
        cat_field_chart.Position = 1
        
        subcat_field_chart = pt_cat_chart.PivotFields("Sub-Category")
        subcat_field_chart.Orientation = 1
        subcat_field_chart.Position = 2
        
        # Sort sub-categories descending by profit
        profit_field_chart = pt_cat_chart.PivotFields("Profit")
        profit_field_chart.Orientation = 4
        profit_field_chart.Function = -4157
        profit_field_chart.NumberFormat = "$#,##0"
        subcat_field_chart.AutoSort(2, profit_field_chart.Name) # 2 is xlDescending

        # -------------------------------------------------------------
        # Pivot Table 3: Dashboard Grid Table -> placed in Dashboard!B25
        # -------------------------------------------------------------
        print("Creating Pivot Table 3 for Dashboard Grid...")
        pt_cat_table = pivot_cache.CreatePivotTable(
            TableDestination=dashboard_sheet.Range("B25"),
            TableName="DashboardGridPT"
        )
        pt_cat_table.HasAutoFormat = False
        
        # Row Fields
        cat_field_table = pt_cat_table.PivotFields("Category")
        cat_field_table.Orientation = 1
        cat_field_table.Position = 1
        
        subcat_field_table = pt_cat_table.PivotFields("Sub-Category")
        subcat_field_table.Orientation = 1
        subcat_field_table.Position = 2
        
        # Data Fields: Sales & Profit
        sales_field_table = pt_cat_table.PivotFields("Sales")
        sales_field_table.Orientation = 4
        sales_field_table.Function = -4157
        sales_field_table.NumberFormat = "$#,##0"
        
        profit_field_table = pt_cat_table.PivotFields("Profit")
        profit_field_table.Orientation = 4
        profit_field_table.Function = -4157
        profit_field_table.NumberFormat = "$#,##0"
        
        # Sort Sub-Categories by Sales descending inside their Categories
        subcat_field_table.AutoSort(2, sales_field_table.Name)

        # -------------------------------------------------------------
        # Dashboard Styling & Structure
        # -------------------------------------------------------------
        print("Styling Dashboard sheet...")
        dashboard_sheet.Activate()
        excel.ActiveWindow.DisplayGridlines = False
        
        # Paint entire sheet dark (Slate 900)
        dashboard_sheet.Cells.Interior.Color = rgb_color(15, 23, 42)
        
        # Set column widths
        col_widths = {
            "A": 3, "B": 15, "C": 18, "D": 3, "E": 15, "F": 15, 
            "G": 3, "H": 15, "I": 15, "J": 3, "K": 15, "L": 15, "M": 3
        }
        for col, width in col_widths.items():
            dashboard_sheet.Columns(col).ColumnWidth = width
            
        # Top Header Banner
        dashboard_sheet.Range("B2:L2").Merge()
        title_cell = dashboard_sheet.Range("B2")
        title_cell.Value = "SUPERSTORE SALES PERFORMANCE"
        title_cell.Font.Name = "Segoe UI"
        title_cell.Font.Size = 20
        title_cell.Font.Bold = True
        title_cell.Font.Color = rgb_color(255, 255, 255)
        title_cell.VerticalAlignment = -4108 # xlCenter
        
        dashboard_sheet.Range("B3:L3").Merge()
        subtitle_cell = dashboard_sheet.Range("B3")
        subtitle_cell.Value = "EXECUTIVE KEY PERFORMANCE INDICATORS & SALES TRENDS"
        subtitle_cell.Font.Name = "Segoe UI"
        subtitle_cell.Font.Size = 10
        subtitle_cell.Font.Bold = True
        subtitle_cell.Font.Color = rgb_color(14, 165, 233) # Cyan
        
        # KPI Card formatting helper
        def make_kpi_card(label, formula, value_color, col_start, col_end):
            # Label Row 5
            lbl_range = dashboard_sheet.Range(dashboard_sheet.Cells(5, col_start), dashboard_sheet.Cells(5, col_end))
            lbl_range.Merge()
            lbl_range.Value = label
            lbl_range.Font.Name = "Segoe UI"
            lbl_range.Font.Size = 9
            lbl_range.Font.Bold = True
            lbl_range.Font.Color = rgb_color(148, 163, 184) # Slate 400
            lbl_range.Interior.Color = rgb_color(30, 41, 59) # Slate 800
            lbl_range.HorizontalAlignment = -4108 # xlCenter
            lbl_range.VerticalAlignment = -4108
            
            # Value Rows 6:7
            val_range = dashboard_sheet.Range(dashboard_sheet.Cells(6, col_start), dashboard_sheet.Cells(7, col_end))
            val_range.Merge()
            val_range.Formula = formula
            val_range.Font.Name = "Segoe UI"
            val_range.Font.Size = 18
            val_range.Font.Bold = True
            val_range.Font.Color = value_color
            val_range.Interior.Color = rgb_color(30, 41, 59) # Slate 800
            val_range.HorizontalAlignment = -4108
            val_range.VerticalAlignment = -4108
            
            # Draw borders around the whole card (B5:C7 etc.)
            card_range = dashboard_sheet.Range(dashboard_sheet.Cells(5, col_start), dashboard_sheet.Cells(7, col_end))
            border_color = rgb_color(71, 85, 105) # Slate 600
            for border_id in [7, 8, 9, 10]: # Left, Right, Top, Bottom
                border = card_range.Borders(border_id)
                border.LineStyle = 1 # xlContinuous
                border.Weight = 2 # xlThin
                border.Color = border_color
        
        # Create KPI Cards
        print("Adding KPI Cards...")
        make_kpi_card("TOTAL SALES", "=SUM(Orders!R:R)", rgb_color(14, 165, 233), 2, 3)     # B5:C7 - Cyan
        make_kpi_card("TOTAL PROFIT", "=SUM(Orders!U:U)", rgb_color(16, 185, 129), 5, 6)    # E5:F7 - Mint Green
        make_kpi_card("PROFIT MARGIN", "=E6/B6", rgb_color(245, 158, 11), 8, 9)             # H5:I7 - Amber
        make_kpi_card("TOTAL TRANSACTIONS", "=COUNTA(Orders!B:B)-1", rgb_color(168, 85, 247), 11, 12) # K5:L7 - Purple

        # Number format for KPI value cells
        dashboard_sheet.Range("B6").NumberFormat = "$#,##0"
        dashboard_sheet.Range("E6").NumberFormat = "$#,##0"
        dashboard_sheet.Range("H6").NumberFormat = "0.0%"
        dashboard_sheet.Range("K6").NumberFormat = "#,##0"

        # -------------------------------------------------------------
        # Create and Style Pivot Charts
        # -------------------------------------------------------------
        print("Creating Pivot Charts...")
        # 1. Sales Trend Line Chart (aligned B9:F22)
        chart_obj_sales = dashboard_sheet.ChartObjects().Add(
            Left=dashboard_sheet.Range("B9").Left,
            Top=dashboard_sheet.Range("B9").Top,
            Width=dashboard_sheet.Range("G9").Left - dashboard_sheet.Range("B9").Left - 5,
            Height=dashboard_sheet.Range("B23").Top - dashboard_sheet.Range("B9").Top - 5
        )
        chart_sales = chart_obj_sales.Chart
        chart_sales.SetSourceData(pt_sales.TableRange2)
        chart_sales.ChartType = 4 # 4 is xlLine
        chart_sales.HasTitle = True
        chart_sales.ChartTitle.Text = "Monthly Sales Trend"
        chart_sales.HasLegend = False
        
        # Style Chart Area and Plot Area
        chart_sales.ChartArea.Format.Fill.ForeColor.RGB = rgb_color(30, 41, 59) # Slate 800
        chart_sales.PlotArea.Format.Fill.ForeColor.RGB = rgb_color(30, 41, 59)
        chart_sales.ChartArea.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105) # Slate 600
        chart_sales.ChartArea.Format.Line.Weight = 1
        
        # Title font
        chart_sales.ChartTitle.Font.Name = "Segoe UI"
        chart_sales.ChartTitle.Font.Size = 11
        chart_sales.ChartTitle.Font.Bold = True
        chart_sales.ChartTitle.Font.Color = rgb_color(255, 255, 255)
        
        # Format axes
        ax_x = chart_sales.Axes(1)
        ax_x.TickLabels.Font.Name = "Segoe UI"
        ax_x.TickLabels.Font.Size = 8
        ax_x.TickLabels.Font.Color = rgb_color(148, 163, 184)
        ax_x.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105)
        
        ax_y = chart_sales.Axes(2)
        ax_y.TickLabels.Font.Name = "Segoe UI"
        ax_y.TickLabels.Font.Size = 8
        ax_y.TickLabels.Font.Color = rgb_color(148, 163, 184)
        ax_y.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105)
        ax_y.HasMajorGridlines = True
        ax_y.MajorGridlines.Format.Line.ForeColor.RGB = rgb_color(51, 65, 85) # Slate 700
        
        # Line series styling
        series_sales = chart_sales.SeriesCollection(1)
        series_sales.Format.Line.ForeColor.RGB = rgb_color(14, 165, 233) # Cyan
        series_sales.Format.Line.Weight = 2.5
        series_sales.Smooth = True

        # 2. Profit by Category Horizontal Bar Chart (aligned H9:L22)
        chart_obj_cat = dashboard_sheet.ChartObjects().Add(
            Left=dashboard_sheet.Range("H9").Left,
            Top=dashboard_sheet.Range("H9").Top,
            Width=dashboard_sheet.Range("M9").Left - dashboard_sheet.Range("H9").Left - 5,
            Height=dashboard_sheet.Range("H23").Top - dashboard_sheet.Range("H9").Top - 5
        )
        chart_cat = chart_obj_cat.Chart
        chart_cat.SetSourceData(pt_cat_chart.TableRange2)
        chart_cat.ChartType = 57 # 57 is xlBarClustered
        chart_cat.HasTitle = True
        chart_cat.ChartTitle.Text = "Profit by Product Category & Sub-Category"
        chart_cat.HasLegend = False
        
        # Style Chart Area and Plot Area
        chart_cat.ChartArea.Format.Fill.ForeColor.RGB = rgb_color(30, 41, 59)
        chart_cat.PlotArea.Format.Fill.ForeColor.RGB = rgb_color(30, 41, 59)
        chart_cat.ChartArea.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105)
        chart_cat.ChartArea.Format.Line.Weight = 1
        
        # Title font
        chart_cat.ChartTitle.Font.Name = "Segoe UI"
        chart_cat.ChartTitle.Font.Size = 11
        chart_cat.ChartTitle.Font.Bold = True
        chart_cat.ChartTitle.Font.Color = rgb_color(255, 255, 255)
        
        # Format axes
        ax_x_cat = chart_cat.Axes(1)
        ax_x_cat.TickLabels.Font.Name = "Segoe UI"
        ax_x_cat.TickLabels.Font.Size = 8
        ax_x_cat.TickLabels.Font.Color = rgb_color(148, 163, 184)
        ax_x_cat.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105)
        
        ax_y_cat = chart_cat.Axes(2)
        ax_y_cat.TickLabels.Font.Name = "Segoe UI"
        ax_y_cat.TickLabels.Font.Size = 8
        ax_y_cat.TickLabels.Font.Color = rgb_color(148, 163, 184)
        ax_y_cat.Format.Line.ForeColor.RGB = rgb_color(71, 85, 105)
        ax_y_cat.HasMajorGridlines = True
        ax_y_cat.MajorGridlines.Format.Line.ForeColor.RGB = rgb_color(51, 65, 85)
        
        # Bar series styling
        series_cat = chart_cat.SeriesCollection(1)
        series_cat.Format.Fill.ForeColor.RGB = rgb_color(16, 185, 129) # Mint Green

        # -------------------------------------------------------------
        # Style the Dashboard Grid Pivot Table
        # -------------------------------------------------------------
        print("Formatting Dashboard Grid Pivot Table...")
        
        # Set Header Label above the Pivot Table
        dashboard_sheet.Range("B24:E24").Merge()
        header_table_cell = dashboard_sheet.Range("B24")
        header_table_cell.Value = "PRODUCT CATEGORY & SUB-CATEGORY BREAKDOWN"
        header_table_cell.Font.Name = "Segoe UI"
        header_table_cell.Font.Size = 11
        header_table_cell.Font.Bold = True
        header_table_cell.Font.Color = rgb_color(255, 255, 255)
        header_table_cell.VerticalAlignment = -4108
        
        # Refresh the Pivot Table to ensure it exists and displays correctly
        pt_cat_table.Update()
        
        # Disable auto-format to protect our manual styling
        pt_cat_table.HasAutoFormat = False
        
        # Base table ranges
        table_range = pt_cat_table.TableRange2
        table_range.Font.Name = "Segoe UI"
        table_range.Font.Size = 9.5
        table_range.Font.Color = rgb_color(241, 245, 249) # Slate 100
        
        # Apply dark styling to the data cells
        body_range = pt_cat_table.DataBodyRange
        body_range.Interior.Color = rgb_color(30, 41, 59) # Slate 800
        
        # Apply styling to labels area
        row_range = pt_cat_table.RowRange
        row_range.Interior.Color = rgb_color(30, 41, 59) # Slate 800
        row_range.Font.Color = rgb_color(241, 245, 249)
        
        # Format the Header Rows specifically (first two rows of the table range)
        header_range = pt_cat_table.TableRange2.Rows(1)
        header_range.Interior.Color = rgb_color(51, 65, 85) # Slate 700
        header_range.Font.Bold = True
        header_range.Font.Color = rgb_color(255, 255, 255)
        
        header_range_2 = pt_cat_table.TableRange2.Rows(2)
        header_range_2.Interior.Color = rgb_color(51, 65, 85) # Slate 700
        header_range_2.Font.Bold = True
        header_range_2.Font.Color = rgb_color(255, 255, 255)
        
        # Set Column Alignment for values
        # Column C is Sales, Column D is Profit
        pt_cat_table.DataBodyRange.Columns(1).HorizontalAlignment = -4152 # xlRight
        pt_cat_table.DataBodyRange.Columns(2).HorizontalAlignment = -4152 # xlRight

        # -------------------------------------------------------------
        # Apply Conditional Formatting to the Grid
        # -------------------------------------------------------------
        print("Applying Conditional Formatting (Data Bars)...")
        # Column 1: Sales -> Cyan Data Bar
        sales_cells = pt_cat_table.DataBodyRange.Columns(1)
        sales_cells.FormatConditions.Delete()
        sales_db = sales_cells.FormatConditions.AddDatabar()
        sales_db.BarColor.Color = rgb_color(14, 165, 233) # Cyan
        
        # Column 2: Profit -> Mint Green/Red Data Bar
        profit_cells = pt_cat_table.DataBodyRange.Columns(2)
        profit_cells.FormatConditions.Delete()
        profit_db = profit_cells.FormatConditions.AddDatabar()
        profit_db.BarColor.Color = rgb_color(16, 185, 129) # Mint Green
        try:
            profit_db.NegativeBarFormat.ColorType = 0 # xlDataBarColor
            profit_db.NegativeBarFormat.Color.Color = rgb_color(239, 68, 68) # Red
        except Exception as e:
            print("Negative data bars formatting details:", e)

        # Force refresh all pivot tables
        wb.RefreshAll()
        
        # Save and close
        wb.Save()
        print(f"Workbook successfully created and saved as: {dest_file}")
        
    except Exception as e:
        print("Error during Excel COM Automation:", e)
        import traceback
        traceback.print_exc()
    finally:
        # Properly close workbook and quit Excel
        if wb:
            try:
                wb.Close(SaveChanges=True)
            except Exception:
                pass
        if excel:
            try:
                excel.Quit()
            except Exception:
                pass
        
        # Clean up COM references in Python
        wb = None
        excel = None
        import gc
        gc.collect()

if __name__ == "__main__":
    main()
