import os
import pandas as pd
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
# Company information
ordering_company_name = input('Enter ordering company name: ')
ordering_company_address = input('Enter ordering company address: ')
ordering_company_phone_number = input('Enter ordering company phone number: ')
ordering_company_email = input('Enter ordering company email: ')

supplier_company_name = input('Enter supplier company name: ')
order_placed_by = input('Enter your name: ')

# Create an empty list
order = []

# Order Number
now = datetime.now()
supplier_name = supplier_company_name.replace(' ', '_')
order_number = f'ORDER-{supplier_name}-{now.strftime('%Y%m%d')}'

# Today's date
order_date = now.strftime('%d/%m/%Y')

# Order details
while True:
    item_number = input('Enter item number: ')
    item_name = input('Enter item name: ')
    boxes_number = int(input('Enter number of boxes: '))
    item = {'Item number': item_number,
            'Item name': item_name,
            'Boxes': boxes_number}
    order.append(item)

    while True:
        another_item = input('Add another item? (yes/no): ').lower()
        if another_item == 'yes' or another_item == 'no':
            break
        print('Invalid answer. Please enter yes/no.')
    if another_item == 'no':
        break

# Calculate total number of boxes
total_boxes = 0
for item in order:
    total_boxes += item['Boxes']
print(f'Total number of boxes: {total_boxes}')

# Convert order list into a DataFrame
order_df = pd.DataFrame(order)
print(order_df)

# EXCEL WORKBOOK
wb = Workbook()
ws = wb.active
ws.title = 'order'

# Order Information
ws['A1'] = 'ORDER'
ws['A3'] = 'Order number'
ws['B3'] = order_number

ws['A4'] = 'Order date'
ws['B4'] = order_date

ws['A6'] = 'Company'
ws['B6'] = ordering_company_name

ws['A7'] = 'Address'
ws['B7'] = ordering_company_address

ws['A8'] = 'Phone number'
ws['B8'] = ordering_company_phone_number

ws['A9'] = 'Email'
ws['B9'] = ordering_company_email

ws['A10'] = 'Order for'
ws['B10'] = supplier_company_name

ws['A11'] = 'Order placed by'
ws['B11'] = order_placed_by

# Item Headings
ws['A13'] = 'Item number'
ws['B13'] = 'Item name'
ws['C13'] = 'Boxes'

row = 14
for item in order:
    ws.cell(row=row, column=1, value=item['Item number'])
    ws.cell(row=row, column=2, value=item['Item name'])
    ws.cell(row=row, column=3, value=item['Boxes'])
    row += 1
ws.cell(row=row, column=1, value='Total boxes')
ws.cell(row=row, column=3, value=total_boxes)

ws.merge_cells('A1:C1')
ws['A1'].font = Font(bold=True, size=18, color='FFFFFF')
ws['A1'].alignment = Alignment(horizontal='center',
                               vertical='center')
ws['A1'].fill = PatternFill(start_color='1F4E78',
                          end_color='1F4E78',
                          fill_type='solid')
ws.row_dimensions[1].height = 35
# Create header background
header_fill = PatternFill(start_color='1F4E78',
                          end_color='1F4E78',
                          fill_type='solid')
# Create table border
thin_side = Side(style='thin', color='000000')
table_border = Border(left=thin_side, right=thin_side,
                      top=thin_side, bottom=thin_side)

for cell in ws[13]:
    cell.font = Font(bold=True, color='FFFFFF')
    cell.fill = header_fill

for cells in ws.iter_rows(min_row=13, max_row=row,
                          min_col=1, max_col=3):
    for cell in cells:
        cell.border = table_border
        cell.alignment = Alignment(horizontal='center',
                                   vertical='center')
ws.cell(row=row, column=1).font = Font(bold=True)
ws.cell(row=row, column=3).font = Font(bold=True)

for row in range(3,12):
    ws.cell(row=row, column=1).font = Font(bold=True)
for row in range(14, ws.max_row):
    ws.cell(row=row, column=2).alignment = Alignment(
        horizontal='left',
        vertical='center')

ws.column_dimensions['A'].width = 22
ws.column_dimensions['B'].width = 45
ws.column_dimensions['C'].width = 15


# Save order as Excel file
filename = f'{order_number}.xlsx'
counter = 1

while os.path.exists(filename):
    filename = f'{order_number}-{counter}.xlsx'
    counter += 1

try:
    wb.save(filename)
    print(f'Order saved successfully as {filename}!')
except PermissionError:
    print('ERROR: Unable to save the file.')