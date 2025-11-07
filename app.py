import openpyxl as xl
from openpyxl.chart import BarChart, Reference

def process_workbook(filename):
    # Load the Excel workbook
    wb = xl.load_workbook(filename)
    
    # Select the sheet we want to work with
    sheet = wb['Sheet1']
    
    # Loop through all rows in column 3 (starting from row 2 if row 1 is a header)
    for row in range(2, sheet.max_row + 1):
        # Get the cell in column 3 (the original price)
        cell = sheet.cell(row, 3)
        
        # Calculate the corrected price (10% discount)
        corrected_price = cell.value * 0.9
        
        # Add the corrected price to column 4
        corrected_price_cell = sheet.cell(row, 4)
        corrected_price_cell.value = corrected_price

    # Create a Reference for the data in column 4 (the corrected prices)
    Values = Reference(sheet,
                       min_row=2,
                       max_row=sheet.max_row,
                       min_col=4,
                       max_col=4)  # This variable now holds all the data from column 4

    # Create a bar chart
    Chart = BarChart()
    
    # Add data to the chart
    Chart.add_data(Values)
    
    # Insert the chart into the sheet starting from cell E2
    sheet.add_chart(Chart, 'E2')

    # Save the workbook (overwrite the original file)
    wb.save(filename)

    #  print a message to confirm completion
    print("Workbook processed and chart added successfully!")


#testing 
process_workbook('transactions.xlsx')
