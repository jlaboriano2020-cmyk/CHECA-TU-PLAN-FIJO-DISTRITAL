import mysql.connector
import os, re, pprint
import openpyxl
from colorama import init, Fore
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from timeit import default_timer

START_TIME = default_timer()

# INICIO: ========================= DISPONIBILIDAD TÉCNICA ================================

init(autoreset=True)
print(Fore.CYAN + '====================================================================')

mydb = mysql.connector.connect(
    host="localhost",
    user="root",
    password="",
    database="checa_nacional"
)


def reiniarValoresDeDisponibilidad():

    mycursor = mydb.cursor()
    mycursor.execute(
        "DELETE FROM disponibilidad_tecnica WHERE TRUE"
    )
    mydb.commit()

    excel = openpyxl.load_workbook("C:/xampp/htdocs/cobertura/DISTRITOS.xlsx")
    distritosSheet = excel.active
    registrosLength = distritosSheet.max_row

    for row in range(registrosLength-1):
        sql = "INSERT INTO disponibilidad_tecnica (id,departamento,provincia,distrito,ubigeo,empresas_ytecnologias) VALUES ('{}','{}','{}','{}','{}','{}')"
        mycursor.execute(
            sql.format(
                row+1,
                distritosSheet.cell(row=row+2, column=1).value,
                distritosSheet.cell(row=row+2, column=2).value,
                distritosSheet.cell(row=row+2, column=3).value,
                distritosSheet.cell(row=row+2, column=4).value,
                ""
            )
        )
    mydb.commit()


reiniarValoresDeDisponibilidad()


ruta = "C:/xampp/htdocs\cobertura/BASE ORIGINAL/2021-II/F94"

gestorDirectorio = os.listdir(ruta)


def encontrarTecnologiasDeEmp(empresaSheet):
    tecDeEmpArray = []

    for letra in range(20):  # Arbitrariamente definimos una búsqueda de 20 tecnologías
        tecnologiaEmp = empresaSheet.cell(row=18, column=letra+7).value

        if tecnologiaEmp == None:
            break
        else:
            tecnologiaEmp = re.sub(
                "( *\(.specif.+\))|( *\(.*[0-9]+.*\))", "", tecnologiaEmp)
            tecDeEmpArray.append(tecnologiaEmp)

    return tecDeEmpArray


for ruta_F94_xlsx in gestorDirectorio:

    if re.match("(^094)|(^94)", ruta_F94_xlsx):
        razon_social = re.sub(
            "(^(094 *))|(^94 *)|( *\(.*antes.+\))|( *[0-9]+\.[0-9]+\.+[0-9]+)*\.xlsx", "", ruta_F94_xlsx)

        F94_xlsx = openpyxl.load_workbook(ruta + "/"+ruta_F94_xlsx)
        empresaSheet = F94_xlsx.active
        cantDistSheet = empresaSheet.max_row

        print(str(cantDistSheet) + "\t filas | " + razon_social)

        tecDeEmpArray = encontrarTecnologiasDeEmp(empresaSheet)

        salir = False

        for ccpp in range(cantDistSheet):

            if salir:
                break

            for tec in range(len(tecDeEmpArray)):

                celda = empresaSheet.cell(row=ccpp+19, column=tec+7).value

                ubigeoCCPP = str(empresaSheet.cell(
                    row=ccpp+19, column=6).value)

                if ubigeoCCPP == "None":
                    salir = True
                    break

                if celda == 'X':

                    if len(ubigeoCCPP) == 10:

                        # print(ubigeoCCPP, type(ubigeoCCPP))
                        ubigeoDist = ubigeoCCPP[0:6]

                        mycursor = mydb.cursor()
                        mycursor.execute(
                            "SELECT empresas_ytecnologias FROM disponibilidad_tecnica WHERE ubigeo = {}".format(ubigeoDist))

                        nombre_tecnologia = tecDeEmpArray[tec]
                        empresasYTecnologia = mycursor.fetchone()[0]

                        pos = empresasYTecnologia.find(
                            razon_social + "|" + nombre_tecnologia)

                        if pos == -1:
                            if empresasYTecnologia == "":
                                empresasYTecnologia = (
                                    razon_social + "|" + nombre_tecnologia + "|cantCCPP:1")
                            else:
                                empresasYTecnologia = (
                                    empresasYTecnologia + "\n" + razon_social + "|" + nombre_tecnologia + "|cantCCPP:1")
                        else:
                            empTecArray = empresasYTecnologia.split("\n")

                            for i in range(len(empTecArray)):

                                empresaTec = empTecArray[i]
                                pos = empresaTec.find(
                                    razon_social + "|" + nombre_tecnologia)

                                if pos != -1:

                                    cantCCPP = int(
                                        re.sub(".+cantCCPP:", "", empresaTec))
                                    cantCCPP = str(cantCCPP + 1)

                                    newValue = (
                                        razon_social + '|' + nombre_tecnologia + '|cantCCPP:' + cantCCPP )
                                    empTecArray[i] = newValue
                                    break  # desbordamos el iterador para salir del bucle for

                            empresasYTecnologia = "\n".join(empTecArray)

                        print(ubigeoCCPP + " -- " + empresasYTecnologia)

                        sql = "UPDATE disponibilidad_tecnica SET empresas_ytecnologias='{}' WHERE ubigeo = '{}'"
                        mycursor.execute(
                            sql.format(empresasYTecnologia, ubigeoDist)
                        )
                        mydb.commit()


# FIN: ============================ DISPONIBILIDAD TÉCNICA ================================

END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = "TIEMPO DE EJECUCIÓN:\n \t"+cantSegundos + \
    " segundos\n \t"+cantMinutos+" minutos"
print(Fore.CYAN + mensaje)
