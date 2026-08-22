import mysql.connector
import os
import re
import pprint
import openpyxl
from colorama import init, Fore, Back, Style
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from timeit import default_timer
from collections import Counter

from bs4 import BeautifulSoup
import requests
import operator
import xlsxwriter
import sys
def normalize(s):
    s = f'{s}' #convertimos a texto el argumento que llega
    replacements = (
        ("á", "a"),
        ("é", "e"),
        ("í", "i"),
        ("ó", "o"),
        ("ú", "u"),
    )
    for a, b in replacements:
        s = s.replace(a, b).replace(a.upper(), b.upper())
    return s
def convertirExcelDeFormatoAlternativoEnText(rutaExcel):

    excelFormatoAlter = openpyxl.load_workbook(rutaExcel)
    empresaSheet = excelFormatoAlter.active
    empresaSheetLength = empresaSheet.max_row

    textExcel = ''

    for row in range(empresaSheetLength-1):
        codigosSIRTTelef = normalize(empresaSheet.cell(row=row+2, column=1).value).upper()
        depaExcFormatAltern = normalize(empresaSheet.cell(row=row+2, column=2).value).upper()
        provExcFormatAltern = normalize(empresaSheet.cell(row=row+2, column=3).value).upper()
        distExcFormatAltern = normalize(empresaSheet.cell(row=row+2, column=4).value).upper()
        ubigExcFormatAltern = normalize(empresaSheet.cell(row=row+2, column=5).value)

        codigosSIRTTelef = re.sub(" *\n+ *", ",", codigosSIRTTelef)
        depaExcFormatAltern = re.sub(" *\n+ *", ",", depaExcFormatAltern)
        provExcFormatAltern = re.sub(" *\n+ *", ",", provExcFormatAltern)
        distExcFormatAltern = re.sub(" *\n+ *", ",", distExcFormatAltern)
        ubigExcFormatAltern = re.sub(" *\n+ *", ",", ubigExcFormatAltern)

        textExcel = f"{textExcel};\n[{codigosSIRTTelef};{depaExcFormatAltern};{provExcFormatAltern};{distExcFormatAltern};{ubigExcFormatAltern}]"

    textExcel = re.sub("\?", "ñ", textExcel)
    return textExcel
TEXT_EXCEL_CLARO1 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2023-03-22.xlsx")
TEXT_EXCEL_CLARO2 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-02-08.xlsx")
TEXT_EXCEL_CLARO3 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-02-15.xlsx")
TEXT_EXCEL_CLARO4 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-05-30.xlsx")
TEXT_EXCEL_CLARO5 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-05-31.xlsx")
TEXT_EXCEL_CLARO6 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-07-03.xlsx")
TEXT_EXCEL_CLARO7 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-07-10.xlsx")
TEXT_EXCEL_CLARO8 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-11-27.xlsx")
TEXT_EXCEL_CLARO9 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2024-11-28.xlsx")
TEXT_EXCEL_CLARO10 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2025-02-11.xlsx")
TEXT_EXCEL_CLARO11 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2025-08-29.xlsx")
TEXT_EXCEL_CLARO12 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2025-12-05.xlsx")
print(TEXT_EXCEL_CLARO12)
def buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_FORMATO_ALTERNATIVO):

    #spanLblCodigo = soup.find('span', id='IdlblCodigo')

    #spanCodigoText = normalize(spanLblCodigo.text).upper()
    spanCodigoText = "TEINT2024000068"

    ###################################

    coincidencias = re.findall(f'\[.*{spanCodigoText}.+[^\n]*\]', TEXT_EXCEL_FORMATO_ALTERNATIVO)

    # print(Fore.GREEN + f'--coincidencias: {coincidencias}')

    #TO_PRINT = f'{Fore.YELLOW} [{spanCodigoText} - cantCoincidencias: {len(coincidencias)}]'
    #PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

    #TO_PRINT = f'{Fore.GREEN}--inicio: coincidencias en TEXT_EXCEL_FORMATO_ALTERNATIVO {razon_social} *************'
    #PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

    for coinci in coincidencias:
        elementosCoinci = coinci.split(';')
        depaExcFormatAltern = elementosCoinci[1]
        provExcFormatAltern = elementosCoinci[2]
        distExcFormatAltern = elementosCoinci[3]
        ubigExcFormatAltern = elementosCoinci[4].replace(']','')
        # print(f'[{depaExcFormatAltern}-{provExcFormatAltern}-{distExcFormatAltern}]:: ubig:{ubigExcFormatAltern}')

        # print("[<<<")
        TO_PRINT = f"{Fore.CYAN}CÓDIGO SIRT de base nacional ENCONTRADO en TEXT_EXCEL_FORMATO_ALTERNATIVO:\n{Fore.MAGENTA}distExcAlter: {distExcFormatAltern} ubigExcAlter: {ubigExcFormatAltern} \n{Fore.CYAN}[codSIRT:{spanCodigoText} - infoAGuardar:{infoAGuardar}]"
        #PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        try:
            mycursor = mydb.cursor(buffered=True)

            def obtenerConsultaSQLIntercalandoSZenProvDist(provincia, distrito):

                texto= f"{provincia}|{distrito}"

                # print(Fore.CYAN + f"INICIO texto: {texto}")

                ZyS = re.findall("[SZ]",texto)
                cantLetrasEncon = len(ZyS)

                sql = "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE\n"
                posAux = 0
                arrayDePosSyZ = []

                for pos in range(cantLetrasEncon):

                    letra = ZyS[pos]
                    posLetra = texto.find(letra, posAux)
                    posAux = posLetra+1
                    elemento = {"letra": letra ,"pos": posLetra}
                    arrayDePosSyZ.append(elemento)
                    # print(Fore.BLUE + f"arrayDePosSyZ[{pos}]:{arrayDePosSyZ[pos]}")

                for num in range(2**cantLetrasEncon):
                    binario = re.sub("0b","",bin(num))
                    cerosQueFaltan = "0"*(cantLetrasEncon-len(binario))
                    binario = cerosQueFaltan+binario

                    combinatorioZyS = re.sub("0","S",binario)
                    combinatorioZyS = re.sub("1","Z",combinatorioZyS)
                    # print(Fore.WHITE + f'--combinatorioZyS: {combinatorioZyS}')

                    copiaTexto = texto

                    for i in range(cantLetrasEncon):
                        listTextoCopia = list(copiaTexto)
                        listTextoCopia[arrayDePosSyZ[i]["pos"]] = combinatorioZyS[i]
                        copiaTexto = "".join(listTextoCopia)

                    provincia = re.sub('[|].+',"",copiaTexto)
                    distrito = re.sub('.+[|]',"",copiaTexto)

                    sqlTextProv = f'%{provincia}%'
                    sqlTextDist = f'%{distrito}%'

                    if len(provincia)<=5:
                        sqlTextProv = f'{provincia}'

                    if len(distrito)<=5:
                        sqlTextDist = f'{distrito}'

                    sql = f"{sql} provincia LIKE '{sqlTextProv}' AND distrito LIKE '{sqlTextDist}' OR\n"
                    # print(Fore.WHITE + f"combinatorioZyS: {combinatorioZyS}", Fore.GREEN + f" copiaTexto: {copiaTexto}")

                sql = re.sub("OR\n$",";",sql)
                # print(Fore.YELLOW + f'--sql: {sql}')

                return sql

            sqlCombinandoSyZ = obtenerConsultaSQLIntercalandoSZenProvDist(provExcFormatAltern, distExcFormatAltern)


            mycursor.execute(sqlCombinandoSyZ)

            RESULTADO_BD = mycursor.fetchone()
            UBIGEO_BD = RESULTADO_BD[0]
            DEPA_BD = RESULTADO_BD[1]
            PROV_BD = RESULTADO_BD[2]
            DIST_BD = RESULTADO_BD[3]

            arrayUbicacionesEncontradas.append({
                'ubigeo': UBIGEO_BD,
                'textoDeFila': DIST_BD,
                'infoAGuardar': infoAGuardar
            })

            if ubigExcFormatAltern != UBIGEO_BD:
                TO_PRINT = f"{Fore.RED}DIFERENCIA UBIGEO TELEF Y UBIGEO EN BD: ubigTelef [{ubigExcFormatAltern}] - UBIGEO_BD:[{UBIGEO_BD}]"
                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

            TO_PRINT = f'{Fore.CYAN}SE ENCONTRÓ EN BD LA UBICACIÓN{Fore.MAGENTA} [{DEPA_BD}-{PROV_BD}-{DIST_BD}] {Fore.CYAN}DEL EXCEL_FORMATO_ALTERNATIVO'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)


        except:
            TO_PRINT = Fore.RED+f"ERROR CONSULTANDO EN BD LA UBICACIÓN ({depaExcFormatAltern}-{provExcFormatAltern}-{distExcFormatAltern}) DEL EXCEL_FORMATO_ALTERNATIVO"
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)


            arrayUbicacionesEncontradas.append({
                'ubigeo': ubigExcFormatAltern,
                'textoDeFila': distExcFormatAltern,
                'infoAGuardar': infoAGuardar
            })
        # print(">>>]")

    TO_PRINT = f'{Fore.GREEN}--fin: coincidencias en TEXT_EXCEL_FORMATO_ALTERNATIVO {razon_social} *************'
    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        ###################################

        COUNT(DISTINCT CASE WHEN codservicio = '010107' THEN codigo END) AS "010107_OTROS",
        COUNT(DISTINCT CASE WHEN codservicio = '010108' THEN codigo END) AS "010108_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '0102' THEN codigo END) AS "0102_TELEFONIA_PUBLICA_URBANA",
        COUNT(DISTINCT CASE WHEN codservicio = '010302' THEN codigo END) AS "010302_TARIFAS_LOCALES_Y_PLANES",
        COUNT(DISTINCT CASE WHEN codservicio = '010303' THEN codigo END) AS "010303_TARIFA_RURAL_-_MOVIL",
        COUNT(DISTINCT CASE WHEN codservicio = '010305' THEN codigo END) AS "010305_OTROS",
        COUNT(DISTINCT CASE WHEN codservicio = '0104' THEN codigo END) AS "0104_TELEFONIA_PUBLICA_RURAL",
        COUNT(DISTINCT CASE WHEN codservicio = '010501' THEN codigo END) AS "010501_PRESELECCION",
        COUNT(DISTINCT CASE WHEN codservicio = '010502' THEN codigo END) AS "010502_LLAMADA_POR_LLAMADA",
        COUNT(DISTINCT CASE WHEN codservicio = '010503' THEN codigo END) AS "010503_PLAN_DE_LARGA_DISTANCIA",
        COUNT(DISTINCT CASE WHEN codservicio = '010504' THEN codigo END) AS "010504_COLLECT",
        COUNT(DISTINCT CASE WHEN codservicio = '010505' THEN codigo END) AS "010505_OTROS",
        COUNT(DISTINCT CASE WHEN codservicio = '0106' THEN codigo END) AS "0106_RDSI_/_TRONCALES",
        COUNT(DISTINCT CASE WHEN codservicio = '0107' THEN codigo END) AS "0107_TARJETAS_DE_PAGO_(físicas_y_virtuales)",
        COUNT(DISTINCT CASE WHEN codservicio = '0108' THEN codigo END) AS "0108_OTROS_SERVICIOS",
        COUNT(DISTINCT CASE WHEN codservicio = '02' THEN codigo END) AS "02_TELEFONIA_MOVIL",
        COUNT(DISTINCT CASE WHEN codservicio = '0201' THEN codigo END) AS "0201_PLANES_PREPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '0202' THEN codigo END) AS "0202_PLANES_POSTPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '0203' THEN codigo END) AS "0203_PLANES_CONTROL",
        COUNT(DISTINCT CASE WHEN codservicio = '0204' THEN codigo END) AS "0204_LARGA_DISTANCIA_INTERNACIONAL_-_LLAMADA_POR_LLAMADA",
        COUNT(DISTINCT CASE WHEN codservicio = '0205' THEN codigo END) AS "0205_TARIFA_MOVIL_-_RURAL",
        COUNT(DISTINCT CASE WHEN codservicio = '0206' THEN codigo END) AS "0206_SERVICIOS_PREMIUM",
        COUNT(DISTINCT CASE WHEN codservicio = '0207' THEN codigo END) AS "0207_ROAMING",
        COUNT(DISTINCT CASE WHEN codservicio = '0208' THEN codigo END) AS "0208_OTROS_SERVICIOS",
        COUNT(DISTINCT CASE WHEN codservicio = '0209' THEN codigo END) AS "0209_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '03' THEN codigo END) AS "03_CABLE",
        COUNT(DISTINCT CASE WHEN codservicio = '030101' THEN codigo END) AS "030101_ACCESO_Y_PLANES_POSTPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '030102' THEN codigo END) AS "030102_SERVICIO_PREPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '030103' THEN codigo END) AS "030103_OTROS(Prepago_y_postpago)",
        COUNT(DISTINCT CASE WHEN codservicio = '030104' THEN codigo END) AS "030104_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '030201' THEN codigo END) AS "030201_ACCESO_Y_PLANES_POSTPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '030202' THEN codigo END) AS "030202_SERVICIO_PREPAGO",
        COUNT(DISTINCT CASE WHEN codservicio = '030203' THEN codigo END) AS "030203_OTROS(Prepago_y_postpago)",
        COUNT(DISTINCT CASE WHEN codservicio = '030204' THEN codigo END) AS "030204_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '0303' THEN codigo END) AS "0303_OTROS_SERVICIOS",
        COUNT(DISTINCT CASE WHEN codservicio = '04' THEN codigo END) AS "04_INTERNET",
        COUNT(DISTINCT CASE WHEN codservicio = '040101' THEN codigo END) AS "040101_ACCESO_Y_PLANES",
        COUNT(DISTINCT CASE WHEN codservicio = '040102' THEN codigo END) AS "040102_OTROS",
        COUNT(DISTINCT CASE WHEN codservicio = '040103' THEN codigo END) AS "040103_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '040201' THEN codigo END) AS "040201_ACCESO_Y_PLANES",
        COUNT(DISTINCT CASE WHEN codservicio = '040202' THEN codigo END) AS "040202_OTROS",
        COUNT(DISTINCT CASE WHEN codservicio = '040203' THEN codigo END) AS "040203_PAQUETES_ADICIONALES_AL_PLAN",
        COUNT(DISTINCT CASE WHEN codservicio = '05' THEN codigo END) AS "05_ARRENDAMIENTO_DE_CIRCUITOS",
        COUNT(DISTINCT CASE WHEN codservicio = '0501' THEN codigo END) AS "0501_ARRENDAMIENTO_DE_LINEAS_Y_CIRCUITOS",
        COUNT(DISTINCT CASE WHEN codservicio = '0502' THEN codigo END) AS "0502_TRANSMISION_DE_DATOS_MEDIANTE_DIAGRAMAS_IP",
        COUNT(DISTINCT CASE WHEN codservicio = '0503' THEN codigo END) AS "0503_TRANSMISOIN_DE_DATOS_MEDIANTE_CIRCUITOS_VIRTUALES",
        COUNT(DISTINCT CASE WHEN codservicio = '0504' THEN codigo END) AS "0504_ALQUILER_DE_CIRCUITOS_NACIONALES",
        COUNT(DISTINCT CASE WHEN codservicio = '0505' THEN codigo END) AS "0505_ALQUILER_DE_CIRCUITOS_E1_PARA_SERVICOS_DE_TELECOMUNICACIONES",
        COUNT(DISTINCT CASE WHEN codservicio = '0506' THEN codigo END) AS "0506_OTROS_SERVICIOS",
        COUNT(DISTINCT CASE WHEN codservicio = '06' THEN codigo END) AS "06_OTROS_SERVICIOS"