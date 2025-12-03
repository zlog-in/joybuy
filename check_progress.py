import openpyxl

wb = openpyxl.load_workbook('output.xlsx')
ws = wb['PE']

filled = 0
total = 0

for row in range(5, ws.max_row + 1):
    ean_code = ws.cell(row=row, column=4).value
    link = ws.cell(row=row, column=19).value

    if ean_code:
        total += 1
        if link and str(link).strip() and str(link).strip() != '':
            filled += 1
            if filled <= 5:  # Show first 5 links
                print(f"  {ean_code}: {link}")

print(f"\nProgress: {filled}/{total} EAN codes processed ({filled/total*100:.1f}%)")
