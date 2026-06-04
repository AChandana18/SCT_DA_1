import os
import win32com.client

def main():
    excel = None
    wb = None
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        wb_path = os.path.abspath("Excel_Sales_Dashboard.xlsx")
        wb = excel.Workbooks.Open(wb_path)
        sheet = wb.Sheets("Dashboard")
        
        # Configure page setup to fit on one landscape page
        sheet.PageSetup.Orientation = 2 # xlLandscape
        sheet.PageSetup.Zoom = False
        sheet.PageSetup.FitToPagesWide = 1
        sheet.PageSetup.FitToPagesTall = 1
        
        # Export as PDF (0 is xlTypePDF)
        pdf_path = os.path.abspath("Dashboard.pdf")
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
            
        sheet.ExportAsFixedFormat(0, pdf_path)
        print(f"Successfully exported Dashboard to PDF: {pdf_path}")
        
    except Exception as e:
        print("Error exporting to PDF:", e)
    finally:
        if wb:
            wb.Close(False)
        if excel:
            excel.Quit()

if __name__ == "__main__":
    main()
