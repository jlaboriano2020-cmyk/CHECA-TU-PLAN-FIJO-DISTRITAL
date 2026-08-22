import mysql.connector
import os
import re
import pprint
import openpyxl
from colorama import init, Fore
from openpyxl.styles import Border, Side, Font, PatternFill, Alignment
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from timeit import default_timer

from bs4 import BeautifulSoup
import requests

START_TIME = default_timer()

# INICIO: ========================= DISPONIBILIDAD ================================

init(autoreset=True)
print(Fore.CYAN + '====================================================================')


# :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
# :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::

# DISPO COMERCIAL ==========================================================

def armarExcelDeDispoComercial():
    # :::::::::::::::::::::::::::::::::::::f::::::::::::::::::::::::

    def armarExcelDeDispoComercialProvincial():

        excel = openpyxl.load_workbook(
            "C:/xampp/htdocs/cobertura/PROVINCIAS.xlsx")
        provinciasSheet = excel.active
        registrosProvLength = provinciasSheet.max_row

        excel = openpyxl.load_workbook("DISPO COMERCIAL DISTRITAL.xlsx")
        dispoDistrital = excel.active
        registrosDistLength = dispoDistrital.max_row

        book = Workbook()
        disponibilidad = book.active
        disponibilidad.title = "DISPO COMERCIAL PROV"
        disponibilidad.column_dimensions["E"].width = 90

        disponibilidad.cell(1, 1).value = 'DEPARTAMENTO'
        disponibilidad.cell(1, 2).value = 'PROVINCIA'
        disponibilidad.cell(1, 3).value = 'DISTRITO'
        disponibilidad.cell(1, 4).value = 'UBIGEO'
        disponibilidad.cell(1, 5).value = 'CODIGOS URL DE REGISTROS SIRT'
        for i in range(1, 6):
            disponibilidad.cell(1, i).font = Font(bold=True)

        posDeBusqueda = 2

        for dispoIndex in range(registrosProvLength-1):

            depa_provSheet = provinciasSheet.cell(
                row=dispoIndex+2, column=1).value
            prov_provSheet = provinciasSheet.cell(
                row=dispoIndex+2, column=2).value
            ubig_provSheet = provinciasSheet.cell(
                row=dispoIndex+2, column=4).value

            disponibilidad.cell(
                row=dispoIndex+2, column=1).value = depa_provSheet
            disponibilidad.cell(
                row=dispoIndex+2, column=2).value = prov_provSheet
            disponibilidad.cell(row=dispoIndex+2, column=3).value = 'TODOS'
            disponibilidad.cell(
                row=dispoIndex+2, column=4).value = ubig_provSheet

            #FRED print(dispoIndex,'-',depa_provSheet,'-', prov_provSheet)

            disp_dist_texto = ''

            for distIndex in range(posDeBusqueda, registrosDistLength+1):

                depa_distSheet = dispoDistrital.cell(
                    row=distIndex, column=1).value
                prov_distSheet = dispoDistrital.cell(
                    row=distIndex, column=2).value
                dist_distSheet = dispoDistrital.cell(
                    row=distIndex, column=3).value
                ubig_distSheet = dispoDistrital.cell(
                    row=distIndex, column=4).value
                disp_distSheet = dispoDistrital.cell(
                    row=distIndex, column=5).value
                if disp_distSheet == None:
                    disp_distSheet = ''
                disp_distSheet = re.sub('\|cant.+[0-9]*', '', disp_distSheet)

                #FRED print(Fore.RED+str(distIndex)+':'+depa_distSheet+'-'+ prov_distSheet+'-'+dist_distSheet)

                if (depa_provSheet == depa_distSheet) & (prov_provSheet == prov_distSheet):

                    # if disp_dist_texto == '':
                    #     disp_dist_texto = disp_distSheet
                    # else:

                    #     if disp_distSheet == '':
                    #         disp_dist_texto = disp_dist_texto + disp_distSheet
                    #     else:
                    #         disp_dist_texto = disp_dist_texto +"\n"+ disp_distSheet

                    #     array_disp_dist_texto = disp_dist_texto.split("\n")
                    #     valoresNoRepetidos = list(set(array_disp_dist_texto))
                    #     valoresNoRepetidos.sort()
                    #     disp_dist_texto = "\n".join(valoresNoRepetidos)

                    disp_dist_texto = disp_dist_texto + "\n" + disp_distSheet
                    disp_dist_texto = re.sub("^\n+|\n+$", "", disp_dist_texto)
                    array_disp_dist_texto = disp_dist_texto.split("\n")
                    valoresNoRepetidos = list(set(array_disp_dist_texto))
                    # valoresNoRepetidos.sort()

                    disp_dist_texto = "\n".join(valoresNoRepetidos)

                    disponibilidad.cell(
                        row=dispoIndex+2, column=5).value = disp_dist_texto

                else:

                    posDeBusqueda = distIndex
                    break

        book.save('DISPO COMERCIAL PROVINCIAL.xlsx')

    armarExcelDeDispoComercialProvincial()

    def armarExcelDeDispoComercialDepartamental():

        excel = openpyxl.load_workbook(
            "C:/xampp/htdocs/cobertura/DEPARTAMENTOS.xlsx")
        provinciasSheet = excel.active
        registrosProvLength = provinciasSheet.max_row

        excel = openpyxl.load_workbook("DISPO COMERCIAL DISTRITAL.xlsx")
        dispoDistrital = excel.active
        registrosDistLength = dispoDistrital.max_row

        book = Workbook()
        disponibilidad = book.active
        disponibilidad.title = "DISPO COMERCIAL DEPA"
        disponibilidad.column_dimensions["E"].width = 90

        disponibilidad.cell(1, 1).value = 'DEPARTAMENTO'
        disponibilidad.cell(1, 2).value = 'PROVINCIA'
        disponibilidad.cell(1, 3).value = 'DISTRITO'
        disponibilidad.cell(1, 4).value = 'UBIGEO'
        disponibilidad.cell(1, 5).value = 'CODIGOS URL DE REGISTROS SIRT'
        for i in range(1, 6):
            disponibilidad.cell(1, i).font = Font(bold=True)

        posDeBusqueda = 2

        for dispoIndex in range(registrosProvLength-1):

            depa_provSheet = provinciasSheet.cell(
                row=dispoIndex+2, column=1).value
            ubig_provSheet = provinciasSheet.cell(
                row=dispoIndex+2, column=4).value

            disponibilidad.cell(
                row=dispoIndex+2, column=1).value = depa_provSheet
            disponibilidad.cell(row=dispoIndex+2, column=2).value = 'TODOS'
            disponibilidad.cell(row=dispoIndex+2, column=3).value = 'TODOS'
            disponibilidad.cell(
                row=dispoIndex+2, column=4).value = ubig_provSheet

            # print(dispoIndex,'-',depa_provSheet,'-', prov_provSheet)

            disp_dist_texto = ''

            for distIndex in range(posDeBusqueda, registrosDistLength+1):

                depa_distSheet = dispoDistrital.cell(
                    row=distIndex, column=1).value
                prov_distSheet = dispoDistrital.cell(
                    row=distIndex, column=2).value
                dist_distSheet = dispoDistrital.cell(
                    row=distIndex, column=3).value
                ubig_distSheet = dispoDistrital.cell(
                    row=distIndex, column=4).value
                disp_distSheet = dispoDistrital.cell(
                    row=distIndex, column=5).value
                if disp_distSheet == None:
                    disp_distSheet = ''
                disp_distSheet = re.sub('\|cant.+[0-9]*', '', disp_distSheet)

                # print(Fore.RED+str(distIndex)+':'+depa_distSheet+'-'+ prov_distSheet+'-'+dist_distSheet)

                if (depa_provSheet == depa_distSheet):

                    disp_dist_texto = disp_dist_texto + "\n" + disp_distSheet
                    disp_dist_texto = re.sub("^\n+|\n+$", "", disp_dist_texto)
                    array_disp_dist_texto = disp_dist_texto.split("\n")
                    valoresNoRepetidos = list(set(array_disp_dist_texto))
                    # valoresNoRepetidos.sort()

                    disp_dist_texto = "\n".join(valoresNoRepetidos)

                    disponibilidad.cell(
                        row=dispoIndex+2, column=5).value = disp_dist_texto

                else:

                    posDeBusqueda = distIndex
                    break

        book.save('DISPO COMERCIAL DEPARTAMENTAL.xlsx')

    armarExcelDeDispoComercialDepartamental()

    def armarExcelDeDispoComercialNacional():

        excel = openpyxl.load_workbook("DISPO COMERCIAL DISTRITAL.xlsx")
        dispoDistrital = excel.active
        registrosDistLength = dispoDistrital.max_row

        book = Workbook()
        disponibilidad = book.active
        disponibilidad.title = "DISPO COMERCIAL PERÚ"
        disponibilidad.column_dimensions["E"].width = 90

        disponibilidad.cell(1, 1).value = 'DEPARTAMENTO'
        disponibilidad.cell(1, 2).value = 'PROVINCIA'
        disponibilidad.cell(1, 3).value = 'DISTRITO'
        disponibilidad.cell(1, 4).value = 'UBIGEO'
        disponibilidad.cell(1, 5).value = 'CODIGOS URL DE REGISTROS SIRT'
        for i in range(1, 6):
            disponibilidad.cell(1, i).font = Font(bold=True)

        posDeBusqueda = 2

        disponibilidad.cell(row=2, column=1).value = 'TODOS'
        disponibilidad.cell(row=2, column=2).value = 'TODOS'
        disponibilidad.cell(row=2, column=3).value = 'TODOS'
        disponibilidad.cell(row=2, column=4).value = 'XXXXXX'

        disp_dist_texto = ''
        valoresNoRepetidos = []

        for distIndex in range(posDeBusqueda, registrosDistLength+1):

            depa_distSheet = dispoDistrital.cell(row=distIndex, column=1).value
            prov_distSheet = dispoDistrital.cell(row=distIndex, column=2).value
            dist_distSheet = dispoDistrital.cell(row=distIndex, column=3).value
            ubig_distSheet = dispoDistrital.cell(row=distIndex, column=4).value
            # print(depa_distSheet,prov_distSheet,dist_distSheet)
            disp_distSheet = dispoDistrital.cell(row=distIndex, column=5).value
            if disp_distSheet == None:
                disp_distSheet = ''
            disp_distSheet = re.sub('\|cant.+[0-9]*', '', disp_distSheet)

            # print(Fore.RED+str(distIndex)+':'+depa_distSheet+'-'+ prov_distSheet+'-'+dist_distSheet)

            # if disp_dist_texto == '':
            #     disp_dist_texto = disp_distSheet
            # else:

            #     if disp_distSheet == '':
            #         disp_dist_texto = disp_dist_texto + disp_distSheet
            #     else:
            #         disp_dist_texto = disp_dist_texto +"\n"+ disp_distSheet

            #     array_disp_dist_texto = disp_dist_texto.split("\n")
            #     valoresNoRepetidos = list(set(array_disp_dist_texto))
            #     valoresNoRepetidos.sort()
            #     disp_dist_texto = "\n".join(valoresNoRepetidos)

            # ================

            disp_dist_texto = disp_dist_texto + "\n" + disp_distSheet
            disp_dist_texto = re.sub("^\n+|\n+$", "", disp_dist_texto)
            array_disp_dist_texto = disp_dist_texto.split("\n")
            valoresNoRepetidos = list(set(array_disp_dist_texto))
            # valoresNoRepetidos.sort()

            disp_dist_texto = "\n".join(valoresNoRepetidos)

        # valoresNoRepetidos = list(set(array_disp_dist_texto))
        # disp_dist_texto = "\n".join(valoresNoRepetidos)
        # print(disp_dist_texto)
        # disponibilidad.cell(row=3, column=5).value = str(disp_dist_texto)

        # valoresNoRepetidos_ordenado = sorted(valoresNoRepetidos)
        # disp_dist_texto = "\n".join(valoresNoRepetidos_ordenado)
        # print(disp_dist_texto)
        disponibilidad.cell(row=2, column=5).value = str(disp_dist_texto)

        book.save('DISPO COMERCIAL NACIONAL.xlsx')

    armarExcelDeDispoComercialNacional()

    # ==========================================================

    def unirDispoDistritalProvincialDepartamentalNacional():

        book = Workbook()
        disponibilidad = book.active
        disponibilidad.title = "DISPO COMERCIAL PERÚ"
        disponibilidad.column_dimensions["E"].width = 90

        disponibilidad.cell(1, 1).value = 'DEPARTAMENTO'
        disponibilidad.cell(1, 2).value = 'PROVINCIA'
        disponibilidad.cell(1, 3).value = 'DISTRITO'
        disponibilidad.cell(1, 4).value = 'UBIGEO'
        disponibilidad.cell(1, 5).value = 'CODIGOS URL DE REGISTROS SIRT'
        for i in range(1, 6):
            disponibilidad.cell(1, i).font = Font(bold=True)

        MAIN_DISP_INDEX = 2

        def adjuntarExcel(tituloDeExcel, MAIN_DISP_INDEX):

            excel = openpyxl.load_workbook(tituloDeExcel)
            dispoSheet = excel.active
            registrosLength = dispoSheet.max_row

            for dispIndex in range(registrosLength-1):
                disponibilidad.cell(MAIN_DISP_INDEX, 1).value = dispoSheet.cell(
                    dispIndex+2, 1).value
                disponibilidad.cell(MAIN_DISP_INDEX, 2).value = dispoSheet.cell(
                    dispIndex+2, 2).value
                disponibilidad.cell(MAIN_DISP_INDEX, 3).value = dispoSheet.cell(
                    dispIndex+2, 3).value
                disponibilidad.cell(MAIN_DISP_INDEX, 4).value = dispoSheet.cell(
                    dispIndex+2, 4).value
                disponibilidad.cell(MAIN_DISP_INDEX, 5).value = dispoSheet.cell(
                    dispIndex+2, 5).value
                MAIN_DISP_INDEX = MAIN_DISP_INDEX + 1

            return MAIN_DISP_INDEX

        MAIN_DISP_INDEX = adjuntarExcel(
            "DISPO COMERCIAL DISTRITAL.xlsx", MAIN_DISP_INDEX)
        MAIN_DISP_INDEX = adjuntarExcel(
            "DISPO COMERCIAL PROVINCIAL.xlsx", MAIN_DISP_INDEX)
        MAIN_DISP_INDEX = adjuntarExcel(
            "DISPO COMERCIAL DEPARTAMENTAL.xlsx", MAIN_DISP_INDEX)
        MAIN_DISP_INDEX = adjuntarExcel(
            "DISPO COMERCIAL NACIONAL.xlsx", MAIN_DISP_INDEX)

        name_excel = "DISPO COMERCIAL --- RECOPILACIÓN COMPLETA"
        book.save(f'{name_excel}.xlsx')
        print(Fore.CYAN + f'Excel final: \n{name_excel}.xlsx')
        print(Fore.CYAN + f'==================================================')

    unirDispoDistritalProvincialDepartamentalNacional()

    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


# armarExcelDeDispoComercial()


# # FIN: ============================ DISPONIBILIDAD  ================================

END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = f"TIEMPO DE EJECUCIÓN:\n \t{cantSegundos} segundos\n \t{cantMinutos} minutos"
# print(Fore.MAGENTA + mensaje)
