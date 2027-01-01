
import openpyxl as xl
from pathlib import Path
from openpyxl.chart import BarChart, Reference

# Load workbook
file_path = Path(__file__).parent / 'transactions.xlsx'
wb = xl.load_workbook(file_path)

# Select worksheet
sheet = wb['Sheet1']

# Correct prices by 10%
for row in range(2, sheet.max_row + 1):
    cell = sheet.cell(row, 3)

    corrected_price = cell.value * 0.9

    corrected_price_cell = sheet.cell(row, 4)
    corrected_price_cell.value = corrected_price

# Save the updated workbook
output_file = Path(__file__).parent / 'transactions2.xlsx'
wb.save(output_file)

# Create a bar chart
values = Reference(
    sheet,
    min_row=1,
    max_row=sheet.max_row,
    min_col=4,
    max_col=4
)

chart = BarChart()
chart.add_data(values, titles_from_data=True)

sheet.add_chart(chart, 'E2')

# Save again with the chart
wb.save(output_file)

print("Project completed successfully!")
