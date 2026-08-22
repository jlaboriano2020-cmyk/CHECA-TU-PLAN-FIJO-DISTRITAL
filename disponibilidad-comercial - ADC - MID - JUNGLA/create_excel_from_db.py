import mysql.connector
import os, re, pprint
import openpyxl
from colorama import init, Fore
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from timeit import default_timer


START_TIME = default_timer()


# INICIO: ===================== EXPORT DB TABLE TO EXCEL ============================


init(autoreset=True)

print(Fore.CYAN + '====================================================================')

def crearExcelAPartirDeTablaMySQL(dataBaseName,tableName,excelName):

    fechaActualizacion = re.sub("[^0-9-]","",excelName)

    mydb = mysql.connector.connect(
        host="localhost",
        user="root",
        password="",
        database=dataBaseName
    )


    # Creando el Excel ==================================================

    book = Workbook()


    # Hoja N° 1 ========================================

    sheet = book.active
    sheet.title = "Hoja " + fechaActualizacion
    sheet.column_dimensions["E"].width = 20
    sheet.column_dimensions["F"].width = 20
    sheet.column_dimensions["G"].width = 30


    def copyFieldsToFirstRowTitles(mydb, tableName, sheet):

        mycursor = mydb.cursor()

        mycursor.execute("DESCRIBE " + tableName)

        registros = mycursor.fetchall()

        cantColumnas = len(registros)

        def normalizar(valor):

            nuevoValor1 = valor.upper()

            nuevoValor2 = re.sub(r"_Y(.+)", r' Y \1', nuevoValor1) #modificsr texto _Y a Y

            return nuevoValor2

        for col in range(cantColumnas-1):

            celda = sheet.cell(row=1, column=col+1)

            celda.value = normalizar(registros[col+1][0])

            celda.font = Font(bold=True)


    copyFieldsToFirstRowTitles(mydb, tableName, sheet)


    # ==================================================


    def copyTableValuesToSheet(mydb, tableName, sheet):

        mycursor = mydb.cursor()

        mycursor.execute("SELECT * FROM " + tableName)

        registros = mycursor.fetchall()

        cantColumnas = len(registros[0])

        row = 2

        for reg in registros:

            for col in range(cantColumnas-1):

                sheet.cell(row=row, column=col+1).value = reg[col+1]

            row = row+1


    copyTableValuesToSheet(mydb, tableName, sheet)


    # ==================================================

    mydb.close()
    book.save(excelName+'.xlsx')
    print(Fore.CYAN +f'Excel creado exitosamente\nRuta: {excelName}.xlsx')



# EXCEL_BD_NACIONAL = "CHECATUPLAN FIJO NACIONAL 2023-03-27.xlsx"
# fechaExcelBDNacional = re.sub("[^0-9-]","",EXCEL_BD_NACIONAL)

# crearExcelAPartirDeTablaMySQL(
#     dataBaseName='python_checa_nacional',
#     tableName='disponibilidad_mas_atributos',
#     excelName=f'Z-DISP COMER DISTRITAL + ATRIBUTOS/DISP COMER + atributos {fechaExcelBDNacional}'
#     )


