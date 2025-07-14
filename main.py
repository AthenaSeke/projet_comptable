import openpyxl

wb = openpyxl.load_workbook('videogamesales.xlsx')
ws = wb.active
print('Total number of rows: '+str(ws.max_row)+'. And total number of columns: '+str(ws.max_column))
print('The value in cell A1 is: '+ws['A1'].value)
values = [ws.cell(row=1,column=i).value for i in range(1,ws.max_column+1)]
print(values)
wb.save('videogamesales.xlsx')
wb.close()
