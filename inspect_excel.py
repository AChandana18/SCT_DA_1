import openpyxl
import os

path = "Sample-Superstore.xlsx"
if os.path.exists(path):
    print("File exists")
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        print("Sheets:", wb.sheetnames)
        for name in wb.sheetnames:
            ws = wb[name]
            print(f"\n--- Sheet: {name} ---")
            # In read_only mode, we can iterate rows
            count = 0
            for row in ws.iter_rows(values_only=True):
                print(row)
                count += 1
                if count >= 5:
                    break
    except Exception as e:
        print("Error reading with openpyxl:", e)
else:
    print("File does not exist")
