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
archivo_entrada = "DISPO COMER TELEFÓNICA FICHAS 2023-10-06.xlsx"  # Reemplaza con el nombre de tu archivo de entrada
df = pd.read_excel(archivo_entrada)


#con inplace=True se aplica la operación directamente en el objeto DataFrame
df['DEPARTAMENTO'].fillna(method='ffill', inplace=True)
df['PROVINCIA'].fillna(method='ffill', inplace=True)
df['DISTRITO'].fillna(method='ffill', inplace=True)
df['UBIGEO'].fillna(method='ffill', inplace=True)

df['CODIGOS'] = df['CODIGOS'].str.split()
df = df.explode('CODIGOS')

df.dropna(subset=['CODIGOS'], inplace=True)
df = df.drop_duplicates()
df = df.sort_values(by=['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'CODIGOS'])

df['UBIGEO'] = df['UBIGEO'].astype(int)
df['UBIGEO'] = df['UBIGEO'].astype(str).str.zfill(6)



# Guardar los resultados en un archivo Excel de salida
archivo_salida = "DISPO COMER TELEFÓNICA FICHAS 2023-10-06 -ampliado.xlsx"  # Reemplaza con el nombre que desees para el archivo de salida
df.to_excel(archivo_salida, index=False, engine="openpyxl")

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
