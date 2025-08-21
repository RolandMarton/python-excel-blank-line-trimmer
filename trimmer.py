from openpyxl import load_workbook

# Load workbook
wb = load_workbook("test.xlsx")

# Loop through every worksheet
for ws in wb.worksheets:
    print(f"Cleaning sheet: {ws.title}")

    # Go backwards (to avoid index shifting when deleting rows)
    for row in range(ws.max_row, 0, -1):
        # Check if every cell in this row is empty
        if all(cell.value is None for cell in ws[row]):
            ws.delete_rows(row, 1)

# Save cleaned file
wb.save("cleaned_file.xlsx")
print("All blank rows removed and saved as cleaned_file.xlsx")