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


START_TIME = default_timer()

init(autoreset=True)

def imprimirTextoNotorioEnCMD(texto):
    messageToShowInCMD = texto
    sizeColumsCMD = os.get_terminal_size().columns
    numOfLeftSpaces = round(sizeColumsCMD/2)  - round(len(messageToShowInCMD)/2)
    numOfRightSpaces = sizeColumsCMD - numOfLeftSpaces - len(messageToShowInCMD)

    print(Fore.CYAN + Back.CYAN+ f"{':'*sizeColumsCMD}\n{' '*numOfLeftSpaces}{messageToShowInCMD}{' '*numOfRightSpaces}\n{':'*sizeColumsCMD}")


def normalize(s):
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




# INICIO: ========================= DISPONIBILIDAD COMERCIAL ================================



ruta_raiz = r"C:\Users\mgjuarez\Downloads\MAR-DESC\LUCÍA\ccpp"
archivo = "COLUMNAS CCPP.xlsx"

# Ruta completa del archivo
ruta_completa = os.path.join(ruta_raiz, archivo)

excel = openpyxl.load_workbook(ruta_completa)
sheet = excel.active
registrosLength = sheet.max_row

texto = ''

for row in range(registrosLength-1):
    excelRowBDNacional= row+2
    valorCelda = sheet.cell(excelRowBDNacional, 5).value 
    texto = str(texto) + ';' + str(valorCelda)


for row in range(registrosLength-1):
    excelRowBDNacional= row+2
    valorCelda = str(sheet.cell(excelRowBDNacional, 4).value) 
    depa = str(sheet.cell(excelRowBDNacional, 1).value) 
    prov = str(sheet.cell(excelRowBDNacional, 2).value) 
    dist = str(sheet.cell(excelRowBDNacional, 3).value) 

    if valorCelda in texto:
        pass
    else:   
        print(f'{depa}, {prov}, {dist}, {valorCelda}')

    




# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = f"TIEMPO DE EJECUCIÓN:\n \t{cantSegundos} segundos\n \t{cantMinutos} minutos"
print(Fore.CYAN + mensaje)

imprimirTextoNotorioEnCMD(" FIN DEL PROGRAMA ")
