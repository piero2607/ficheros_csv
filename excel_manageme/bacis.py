import  openpyxl as ox

workbook=ox.load_workbook("Libro1.xlsx")
ws=workbook.active
print(type(workbook))
hojas=workbook.sheetnames
print(hojas)

hoja=workbook["Hoja1"]
print(hoja)

print(f"numero de columnas: " +str(ws.max_column) + "\nnumero de filas: " +str(ws.max_row))

for fila in range(2,ws.max_row+1):
    nombre=ws.cell(row=fila,column=1).value
    print(nombre)
notas=[]
for col in range(2,ws.max_column+1):
    notas.append(ws.cell(row=fila,column=col).value)
    promedio=sum(notas)/len(notas)
    print(promedio)