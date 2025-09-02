import openpyxl as xl
from openpyxl.chart import BarChart, Reference

wb =  xl.load_workbook('transactions.xlsx')
sheet = wb['Sheet1']
print(sheet)
cell =sheet['d4']
print(cell)
print("--------------------") 


# Access the whole table
for row in sheet.iter_rows(values_only=True):          
    print(row)   # Each row is returned as a tuple


print("--------------------") 

#Access a Particular cell
#cell = sheet.cell(4,4)                                 
#print(cell.value)      

#print("--------------------")

#Append a new row at the end
#sheet.append([108, 8, 540 ,'Blazer'])

#For deletion of last Row
#sheet.delete_rows(9)

Values = Reference(sheet, min_row=2, max_row=sheet.max_row, min_col = 3, max_col = 3 )
chart = BarChart()
chart.add_data(Values)
sheet.add_chart(chart,'f2')

# Save changes
wb.save("transactions.xlsx")

#for row in sheet.iter_rows(values_only=True):
    #print(row)   # Each row is returned as a tuple


