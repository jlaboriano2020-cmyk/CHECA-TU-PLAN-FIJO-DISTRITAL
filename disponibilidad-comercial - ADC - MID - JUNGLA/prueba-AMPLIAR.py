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




# INICIO: ==============================================================
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::



import pandas as pd

# Cargar datos desde el archivo de entrada Excel
archivo_entrada = "DISPO COMERCIAL DISTRITAL.xlsx"
df_a = pd.read_excel(archivo_entrada, sheet_name="DISPO COMERCIAL DISTRITAL")

df_a = df_a[['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'UBIGEO', 'CODIGOS_URL_DE_REGISTROS_SIRT']]

# # Dividir los valores de CODIGOS_URL_DE_REGISTROS_SIRT y crear nuevas filas
df_a['CODIGOS_URL_DE_REGISTROS_SIRT'] = df_a['CODIGOS_URL_DE_REGISTROS_SIRT'].str.split('\n')
df_a = df_a.explode('CODIGOS_URL_DE_REGISTROS_SIRT')




# Dividir la columna 'CODIGOS_URL_DE_REGISTROS_SIRT' en 'EMPRESA' y 'CÓDIGO SIRT'
df_a[['IDTARIFA','COD SIRT','EMPRESA','MODALIDAD','SERVICIO','VALOR PLAN', 'VEL DESCARGA','VAL SERV INT', 'TECNOLOGÍA']] = df_a['CODIGOS_URL_DE_REGISTROS_SIRT'].str.split('|', expand=True)




# Eliminar la columna original 'CODIGOS_URL_DE_REGISTROS_SIRT'
df_a = df_a.drop(columns=['CODIGOS_URL_DE_REGISTROS_SIRT'])

# Convertir la columna 'UBIGEO' a tipo de dato texto con 6 dígitos completados con ceros a la izquierda
df_a['UBIGEO'] = df_a['UBIGEO'].astype(str).str.zfill(6)

# Guardar los resultados en un archivo Excel de salida
archivo_salida = "DISPO COMERCIAL DISTRITAL - ampliado.xlsx"
df_a.to_excel(archivo_salida, index=False, sheet_name="DISPO COMERCIAL DISTRITAL", engine="openpyxl")

print("Conversión completada. Se ha creado el archivo de salida:", archivo_salida)









# FIN: =================================================================
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::



END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = f"TIEMPO DE EJECUCIÓN:\n \t{cantSegundos} segundos\n \t{cantMinutos} minutos"
print(Fore.CYAN + mensaje)

imprimirTextoNotorioEnCMD(" FIN DEL PROGRAMA ")
