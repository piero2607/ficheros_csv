import openpyxl as ox
workbook=ox.load_workbook("censuspopdata.xlsx")
hoja=workbook.sheetnames
print(hoja)
hoja_counties=workbook.active
hoja=workbook["Population by Census Tract"]
columna=str(hoja_counties.max_column)
filas=str(hoja_counties.max_row)
print(f"numero de filas;{filas}\n Numero de columnas={columna}")


datos={
    "nation":"united states",
    "states":{}
}

for i in range(2,hoja_counties+1):
     census=hoja_counties.cell(1,1).value
     state_name=hoja_counties.cell(1,2).value
     county=hoja_counties.cell(1,3).value
     pop=hoja_counties.cell(1,4).value

     if state_name not in datos["states"]:
         datos["states"][state_name]={
             "counties":{},
             "state_pop":0,
             "state_counties":0
         }
    datos["states"][state_name]["state_pop"]+=pop

    if county not in datos["states"][state_name]["countis"]:
        datos["states"][state_name][county]={
            "county_pop":0,
            "county_trace":0
        }
    datos["states"][state_name]["counties"][county]["county_pop"]+=pop


