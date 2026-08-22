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



# SI QUEREMOS GENERAR UN ARCHIVO DE SALIDA
import sys

class DualOutput:
    def __init__(self, filename):
        self.terminal = sys.stdout  # Guardamos el stdout original
        self.log = open(filename, "a")

    def write(self, message):
        self.terminal.write(message)  # Escribir en la terminal
        self.log.write(message)       # Escribir en el archivo

    def flush(self):
        self.terminal.flush()
        self.log.flush()

# Crear el archivo de salida y redirigir stdout a DualOutput
sys.stdout = DualOutput("salida.log")




START_TIME = default_timer()

# INICIO: ========================= DISPONIBILIDAD COMERCIAL ================================

init(autoreset=True)

def imprimirLineaEnCMD(character, sizePercent, coloramaStyle):
    sizeColumsCMD = os.get_terminal_size().columns
    TO_PRINT = f"{coloramaStyle}{character*round(sizePercent*sizeColumsCMD)}"
    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

def imprimirTextoNotorioEnCMD(texto):
    messageToShowInCMD = texto
    sizeColumsCMD = os.get_terminal_size().columns
    numOfLeftSpaces = round(sizeColumsCMD/2)  - round(len(messageToShowInCMD)/2)
    numOfRightSpaces = sizeColumsCMD - numOfLeftSpaces - len(messageToShowInCMD)

    print(Fore.CYAN + Back.CYAN+ f"{':'*sizeColumsCMD}\n{' '*numOfLeftSpaces}{messageToShowInCMD}{' '*numOfRightSpaces}\n{':'*sizeColumsCMD}")

imprimirTextoNotorioEnCMD(" INICIO DEL PROGRAMA ")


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


# INICIO: Crear DB y tabla, Luego reiniciar valores =========================================

DB_NAME = "PYTHON_CHECA_NACIONAL"

def createDBAndTableDispoComerPython():

    mydb = mysql.connector.connect(
        host="localhost",
        user="root",
        password=""
    )        
    mycursor = mydb.cursor(buffered=True)
    mycursor.execute(f'CREATE DATABASE IF NOT EXISTS {DB_NAME}')
    
    mydb = mysql.connector.connect(
        host="localhost",
        user="root",
        password="",
        database=DB_NAME
    )
    mycursor = mydb.cursor(buffered=True)
    mycursor.execute('''
        CREATE TABLE IF NOT EXISTS disponibilidad_comercial (
        id INT PRIMARY KEY,
        departamento VARCHAR(100) NOT NULL,
        provincia VARCHAR(125) NOT NULL,
        distrito VARCHAR(255) NOT NULL,
        ubigeo VARCHAR(10) NOT NULL,
        codigos_url_de_registros_sirt VARCHAR(120000),
        codigos_de_tarifa_sirt VARCHAR(150000),
        empresas_rz VARCHAR(5000),
        cantidad_de_empresas INT,
        tecnologias VARCHAR(1000)
        );
    '''    
    )
    return mydb


mydb = createDBAndTableDispoComerPython()

RUTA_EXCEL_DISTRITOS = "C:/xampp/htdocs/cobertura/DISTRITOS.xlsx"

def reiniciarValoresDeDisponibilidad():

    mycursor = mydb.cursor(buffered=True)
    mycursor.execute(
        "DELETE FROM disponibilidad_comercial WHERE TRUE"
    )
    mydb.commit()

    excel = openpyxl.load_workbook(RUTA_EXCEL_DISTRITOS)
    distritosSheet = excel.active
    registrosLength = distritosSheet.max_row
    
    valuesText = ''
    
    for row in range(registrosLength-1):
        valuesText = valuesText + "('{}','{}','{}','{}','{}','{}','{}','{}','{}','{}'),".format(
            row+1,
            distritosSheet.cell(row=row+2, column=1).value,
            distritosSheet.cell(row=row+2, column=2).value,
            distritosSheet.cell(row=row+2, column=3).value,
            distritosSheet.cell(row=row+2, column=4).value,
            '',
            '',
            '',
            0,
            ''
        )
    
    
        
    mycursor.execute(
        '''
            INSERT INTO disponibilidad_comercial 
            (
                id,departamento,provincia,distrito,ubigeo,
                codigos_url_de_registros_sirt,
                codigos_de_tarifa_sirt, 
                empresas_rz, 
                cantidad_de_empresas,
                tecnologias
            )        
            VALUES {}
        '''.format(valuesText[0:-1]) #Tomamos todo el texto, mas no la última coma (,)
    )
    mydb.commit()
    excel.close()

    #===================================

    mycursor.execute(f"DROP TABLE IF EXISTS disponibilidad_mas_atributos")
    mycursor.execute('''
        CREATE TABLE IF NOT EXISTS disponibilidad_mas_atributos (
        id INT AUTO_INCREMENT PRIMARY KEY,
        departamento VARCHAR(255) NOT NULL,
        provincia VARCHAR(255) NOT NULL,
        distrito VARCHAR(255) NOT NULL,
        
        ubigeo VARCHAR(10) NOT NULL,
        codURL VARCHAR(15) NOT NULL,
        codSIRT VARCHAR(20) NOT NULL,
        razon_social VARCHAR(500),
        idModalidad VARCHAR(100),
        IdlblServicio VARCHAR(100),
        lblDValPlan VARCHAR(100),
        lblDVelMaxInt VARCHAR(100),
        lblINTValPlan VARCHAR(100),
        lblTecVelMax VARCHAR(100)
        );
    ''')
    mydb.commit()

reiniciarValoresDeDisponibilidad()

# FIN: Crear DB y tabla, Luego reiniciar valores ===========================================



# ==========================================================





def consultarUbigeoEnBDyGuardarInfoDeRegSIRT(ubigeoDist, nombreDist, infoAGuardar):
    
    mycursor = mydb.cursor(buffered=True)
    mycursor.execute(
        """
        SELECT 
            codigos_url_de_registros_sirt, 
            codigos_de_tarifa_sirt, 
            empresas_rz, 
            cantidad_de_empresas,
            tecnologias,
            departamento, provincia, distrito

        FROM disponibilidad_comercial 
        
        WHERE ubigeo = {}
        """.format(ubigeoDist)
        )

    RESULTADO_BD = mycursor.fetchone()

    if(RESULTADO_BD):

        onlyCodigoURL = infoAGuardar["codURL"]
        TO_PRINT = f'BUSQ EN BD OK: [ubigeoDist: {Fore.MAGENTA}{ubigeoDist} :: {nombreDist}{Fore.WHITE}] - {Fore.BLUE}infoAGuardar: RazSocial|Tecno|{onlyCodigoURL}'
        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        
        codigos_url_de_registros_sirt = RESULTADO_BD[0]
        codigos_de_tarifa_sirt = RESULTADO_BD[1]
        empresas_rz = RESULTADO_BD[2]
        cantidad_de_empresas = RESULTADO_BD[3]
        tecnologias = RESULTADO_BD[4]
        
        ubicacion = {"departamento": RESULTADO_BD[5], "provincia": RESULTADO_BD[6], "distrito": RESULTADO_BD[7], "ubigeo": ubigeoDist}
        

        def agregarInfoYObtenerTextoNoRepetido(RESULT_BD, infoAGuardar):

            textoParaGuardarEnBD = f"{RESULT_BD}\n{infoAGuardar}"
            textoParaGuardarEnBD = re.sub("^ *\n* *", "", textoParaGuardarEnBD)
            textoParaGuardarEnBD = re.sub(" *\n* *$", "", textoParaGuardarEnBD)
            textoParaGuardarEnBD = re.sub("\n+", "\n", textoParaGuardarEnBD)
            
            listInfoNoRepetParaGuardarEnBD = list(set(textoParaGuardarEnBD.split("\n")))
            listInfoNoRepetParaGuardarEnBD.sort() #genera eliminación de caracteres si se elimina
            TextInfoNoRepetParaGuardarEnBD = "\n".join(listInfoNoRepetParaGuardarEnBD) 
            
            return TextInfoNoRepetParaGuardarEnBD


        #==================================================================================================================
        #==================================================================================================================

        def guardarTodosLosAtributosDeTarifasConDispo(ubicacion, infoAGuardar):

            mycursor = mydb.cursor(buffered=True)
            mycursor.execute(f"SELECT * FROM disponibilidad_mas_atributos WHERE ubigeo ='{ubicacion['ubigeo']}' AND codURL ='{infoAGuardar['codURL']}' ")
            
            RESULTADO_BD = mycursor.fetchone()


            if RESULTADO_BD:
                TO_PRINT = f"PROCESS TABLE disponibilidad_mas_atributos - El valor ya existe,\n ubigeo: {Fore.MAGENTA}{ubicacion['ubigeo']} {Fore.WHITE}:: codURL: {Fore.MAGENTA}{infoAGuardar['codURL']}"
                print(TO_PRINT)
                print(RESULTADO_BD)
                pass
            else:
                print("PROCESS TABLE disponibilidad_mas_atributos - Guardamos el valor")
                mycursor = mydb.cursor(buffered=True)

                consultaSQL = """
                    INSERT INTO disponibilidad_mas_atributos 
                    (
                    departamento, provincia, distrito, ubigeo, 
                    codURL, codSIRT, 
                    razon_social, idModalidad, IdlblServicio, 
                    lblDValPlan, lblDVelMaxInt, lblINTValPlan, lblTecVelMax
                    )
                    VALUES 
                    ('{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}', '{}')
                """

                mycursor.execute(consultaSQL.format(
                    ubicacion['departamento'], ubicacion['provincia'], ubicacion['distrito'], ubicacion['ubigeo'],
                    infoAGuardar['codURL'],
                    infoAGuardar['codSIRT'],
                    infoAGuardar['razon_social'],
                    infoAGuardar['idModalidad'],
                    infoAGuardar['IdlblServicio'],
                    infoAGuardar['lblDValPlan'],
                    infoAGuardar['lblDVelMaxInt'],
                    infoAGuardar['lblINTValPlan'],
                    infoAGuardar['lblTecVelMax']
                ))
                mydb.commit()


            return True

        #Comentar/descomentar la siguiente línea para no guardar todos los atributos, también comentar/descomentar el llamado de la función completar_distritos_sin_dispo()
        # guardarTodosLosAtributosDeTarifasConDispo(ubicacion, infoAGuardar)


        #==================================================================================================================
        #==================================================================================================================
        #==================================================================================================================





        # Modificación únicamente de la línea siguiente para aumentar más datos de las FICHAS SIRT ===========================================

        textoAGuardar = f"{infoAGuardar['razon_social']}|{infoAGuardar['codURL']}"
        codigos_url_de_registros_sirt = agregarInfoYObtenerTextoNoRepetido(codigos_url_de_registros_sirt, textoAGuardar)

        textoAGuardar = f"{infoAGuardar['razon_social']}|{infoAGuardar['codSIRT']}"
        codigos_de_tarifa_sirt = agregarInfoYObtenerTextoNoRepetido(codigos_de_tarifa_sirt, textoAGuardar)

        empresas_rz = agregarInfoYObtenerTextoNoRepetido(empresas_rz, infoAGuardar["razon_social"])
        cantidad_de_empresas = len(empresas_rz.split('\n'))
        
        textoAGuardar = f"{infoAGuardar['tecnologia_plan']}|{infoAGuardar['razon_social']}"
        tecnologias = agregarInfoYObtenerTextoNoRepetido(tecnologias, textoAGuardar)

        consultaSQL = """
            UPDATE disponibilidad_comercial 
            SET 
                codigos_url_de_registros_sirt='{}', 
                codigos_de_tarifa_sirt='{}', 
                empresas_rz='{}', 
                cantidad_de_empresas='{}', 
                tecnologias='{}' 
                
            WHERE ubigeo = '{}'
            """
            
        if len(consultaSQL) < 2000:
            
            mycursor.execute(
                consultaSQL.format(
                        codigos_url_de_registros_sirt,
                        codigos_de_tarifa_sirt,
                        empresas_rz,
                        cantidad_de_empresas,
                        tecnologias,
                        ubigeoDist)
            )
            mydb.commit()
            
        else:
            consultaSQL1 = """
            UPDATE disponibilidad_comercial 
            SET 
                codigos_url_de_registros_sirt='{}'
                
            WHERE ubigeo = '{}'
            """
            consultaSQL2 = """
            UPDATE disponibilidad_comercial 
            SET 
                codigos_de_tarifa_sirt='{}', 
                empresas_rz='{}', 
                cantidad_de_empresas='{}', 
                tecnologias='{}' 
                
            WHERE ubigeo = '{}'
            """
            mycursor.execute(
                consultaSQL1.format(
                        codigos_url_de_registros_sirt,
                        ubigeoDist)
            )
            mydb.commit()
            
            mycursor.execute(
                consultaSQL2.format(
                        codigos_de_tarifa_sirt,
                        empresas_rz,
                        cantidad_de_empresas,
                        tecnologias,
                        ubigeoDist)
            )
            mydb.commit()            
    else:
        TO_PRINT = f'No existe ubigeo en la lista oficial {Fore.MAGENTA}{ubigeoDist} :: {nombreDist}'
        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)









# ===============================================================================================================
# ===============================================================================================================

EXCEL_BD_NACIONAL = "CHECATUPLAN FIJO NACIONAL 2026-08-32.xlsx"

# ===============================================================================================================
# ===============================================================================================================


CMDMessagesExcel = xlsxwriter.Workbook('MENSAJES CMD-TERMINAL DISPO COMER.xlsx',{'strings_to_urls': False})
CMDMessagesSheet = CMDMessagesExcel.add_worksheet()
posCMDExcel = 2

def getXlsxColor(color):
    xlsxColor = CMDMessagesExcel.add_format({'bold': False, 'color': f'{color}'})
    return xlsxColor


GG_dictColores = {
        "FORE_WHITE":{
            "foreColor": Fore.WHITE,
            "xlsxColor": getXlsxColor('#f8f8f8')
            },
        "FORE_MAGENTA":{
            "foreColor": Fore.MAGENTA,
            "xlsxColor" : getXlsxColor('#FF44AA')
            },
        "FORE_RED":{
            "foreColor": Fore.RED,
            "xlsxColor" : getXlsxColor('#dd2200')
            },
        "FORE_YELLOW":{
            "foreColor": Fore.YELLOW,
            "xlsxColor" : getXlsxColor('#ffffaa')
            },
        "FORE_CYAN":{
            "foreColor": Fore.CYAN,
            "xlsxColor" : getXlsxColor('#00aaff')
            },
        "FORE_GREEN":{
            "foreColor": Fore.GREEN,
            "xlsxColor" : getXlsxColor('#44BB55')
            },
        "FORE_BLUE":{
            "foreColor": Fore.BLUE,
            "xlsxColor" : getXlsxColor('#5588ff')
            },
        "FORE_BLACK":{
            "foreColor": Fore.BLACK,
            "xlsxColor" : getXlsxColor('#DDAA00')
            },


        "BACK_WHITE":{
            "foreColor": Back.WHITE,
            "xlsxColor": ""
            },
        "BACK_MAGENTA":{
            "foreColor": Back.MAGENTA,
            "xlsxColor" : ""
            },
        "BACK_RED":{
            "foreColor": Back.RED,
            "xlsxColor" : ""
            },
        "BACK_YELLOW":{
            "foreColor": Back.YELLOW,
            "xlsxColor" : ""
            },
        "BACK_CYAN":{
            "foreColor": Back.CYAN,
            "xlsxColor" : ""
            },
        "BACK_GREEN":{
            "foreColor": Back.GREEN,
            "xlsxColor" : ""
            },
        "BACK_BLUE":{
            "foreColor": Back.BLUE,
            "xlsxColor" : ""
            },
        "BACK_BLACK":{
            "foreColor": Back.BLACK,
            "xlsxColor" : ""
            },
    }



def configurarInicioYFormatoDeCMDMessagesExcel():

    global EXCEL_BD_NACIONAL
    darkFormatConBorde = CMDMessagesExcel.add_format({
            'bg_color':'#131313','border_color':'#444444',
            'font_color':'#f8f8f8','border':1, 'valign':'vcenter',
        })
    darkFormatSinBorde = CMDMessagesExcel.add_format({
            'bg_color':'#131313','border_color':'#444444',
            'font_color':'#f8f8f8','text_wrap':'true'
        })

    titleFormat = CMDMessagesExcel.add_format({
        'align': 'center', 'valign':'vcenter','text_wrap':'true',
        'bold': True,'bg_color':'#0c66aa','color':'#f8f8f8',
        'border_color':'#f8f8f8','border':3
        })

    CMDMessagesSheet.set_row(0, 35)
    CMDMessagesSheet.set_column('A2:A2', 5, darkFormatConBorde)
    CMDMessagesSheet.set_column('B2:B2', 1, darkFormatSinBorde)
    CMDMessagesSheet.set_column('C2:C2', 100, darkFormatSinBorde)
    CMDMessagesSheet.set_column('D2:H2', 16, darkFormatConBorde)
    CMDMessagesSheet.set_column('E2:E2', 34, darkFormatConBorde)

    CMDMessagesSheet.autofilter('A1:A1')
    CMDMessagesSheet.autofilter('D1:F1')
    CMDMessagesSheet.freeze_panes(1, 0) #freeze first row

    CMDMessagesSheet.write('A1','ID',titleFormat)
    CMDMessagesSheet.merge_range('B1:C1',f'MENSAJES DE CMD/TERMINAL AL PROCESAR DISPONIBILIDAD EN EXCEL:\n{EXCEL_BD_NACIONAL}',titleFormat)
    CMDMessagesSheet.write('D1','ROW EXCEL\n BD NACIONAL',titleFormat)
    CMDMessagesSheet.write('E1','RAZÓN SOCIAL',titleFormat)
    CMDMessagesSheet.write('F1','TIPO DE MENSAJE',titleFormat)
    CMDMessagesSheet.write('G1','URL FICHA SIRT',titleFormat)
    CMDMessagesSheet.set_default_row(hide_unused_rows=True) #ocultar y no mostrar todas las filas no usadas
    CMDMessagesSheet.set_column('H:XFD', None, None, {'hidden': True}) #ocultar y no mostrar todas las columnas de G en adelante

configurarInicioYFormatoDeCMDMessagesExcel()



def PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT):


    def buscarPosicionesDeForeColor(TO_PRINT):

        arrayDePosCOLOR = [] #Es una lista que almacena en diccionarios la posición en donde se encuentra los Fore.COLOR
        global GG_dictColores

        for keyDict in GG_dictColores:

            posAux = 0
            while True: #Generamos un bucle inf porque queremos iniciar la BUSQ:: es decir, estado = "inicia busqueda"

                posColor = TO_PRINT.find(GG_dictColores[keyDict]["foreColor"],posAux)
                if posColor == -1:
                    break #ningún elemento encontrado, así q salimos del bucle :: es decir, estado = "ninguna resultado encontrada"

                posAux = posColor + 5
                elemento = {"color": keyDict ,"pos": posColor, "xlsxColor" : GG_dictColores[keyDict]["xlsxColor"]}
                arrayDePosCOLOR.append(elemento)
                # print(Fore.CYAN + f"{arrayDePosCOLOR}")

        arrayDePosCOLOR = sorted(arrayDePosCOLOR, key=operator.itemgetter('pos'), reverse=False)

        # print(f"{arrayDePosCOLOR}")
        return arrayDePosCOLOR

    arrayDePosCOLOR = buscarPosicionesDeForeColor(TO_PRINT)


    def armarArrayToPrint(arrayDePosCOLOR, TO_PRINT):
        arrayTO_PRINT = []
        arrayTO_PRINT_V2 = []
        posAux = 0

        for dictColor in arrayDePosCOLOR:

            nTexto = TO_PRINT[posAux:dictColor["pos"]]
            arrayTO_PRINT.append(nTexto)
            arrayTO_PRINT.append(dictColor["xlsxColor"])

            arrayTO_PRINT_V2.append(nTexto)
            arrayTO_PRINT_V2.append(dictColor["color"])

            posAux = dictColor["pos"]+5

        arrayTO_PRINT.append(TO_PRINT[posAux:]) #Añadimos la última parte del texto (TO_PRINT) a arrayTO_PRINT
        arrayTO_PRINT_V2.append(TO_PRINT[posAux:]) #Añadimos la última parte del texto (TO_PRINT) a arrayTO_PRINT

        return (arrayTO_PRINT, "".join(arrayTO_PRINT_V2))

    arrayTO_PRINT, textTO_PRINT = armarArrayToPrint(arrayDePosCOLOR, TO_PRINT)

    # print(Fore.CYAN + f'INICIO arrayTO_PRINT: {arrayTO_PRINT}')



    def eliminarElementosNulosYConTypeRepetido(arrayTO_PRINT):

        arrayTO_PRINT = list(filter(None, arrayTO_PRINT))


        filteredList2 = []

        for i in range(len(arrayTO_PRINT)):

            element = arrayTO_PRINT[i]

            # print(Fore.GREEN + f'[i: {i}] len(arrayTO_PRINT): { len(arrayTO_PRINT)-1}')

            if i == len(arrayTO_PRINT)-1:
                sgtElement = getXlsxColor(color="#ffffff")
            else:
                sgtElement = arrayTO_PRINT[i+1]

            if type(element) != type(sgtElement):
                filteredList2.append(element)

        return filteredList2


    arrayTO_PRINT = eliminarElementosNulosYConTypeRepetido(arrayTO_PRINT)

    # print(Fore.GREEN + f'--arrayTO_PRINT: {arrayTO_PRINT}')

    arrayWithformatsAdicToAvoidWarning = [getXlsxColor("#ffffff"), " ", getXlsxColor("#ffffff"), " "]

    arrayTO_PRINT = [*arrayTO_PRINT, *arrayWithformatsAdicToAvoidWarning] #siempre aumentar formatos De Color porque "write_rich_string" siempre requiere más de dos formatos

    #=========================
    global posCMDExcel
    global excelRowBDNacional
    global razon_social
    global enlace_SIRT
    #===================================

    def averiguarTipoDeMensaje(textTO_PRINT):
        # print(Fore.WHITE + f'--textTO_PRINT: {textTO_PRINT}')
        textTO_PRINT = normalize(textTO_PRINT).upper()

        tipoDeMensaje = "MENSAJE"

        def findStringInText(string , text):
            return True if re.search(f'{string}', text) else False


        if findStringInText('FORE_RED',textTO_PRINT):
            tipoDeMensaje = 'MSJ DE ERROR'

            if findStringInText('1RA',textTO_PRINT):
                tipoDeMensaje = '1RA BUSQ FALLIDA'
            if findStringInText('2DA',textTO_PRINT):
                tipoDeMensaje = '2DA BUSQ FALLIDA'
            if findStringInText('3RA',textTO_PRINT):
                tipoDeMensaje = '3RA BUSQ FALLIDA'
            if findStringInText('CORRECCION SIN EXITO.+SIN RELACION',textTO_PRINT):
                tipoDeMensaje = 'CORRECIÓN SIN ÉXITO - UBICACIÓN SIN RELACIÓN'
            if findStringInText('ERROR SUPUESTO.+SIN RELACION',textTO_PRINT):
                tipoDeMensaje = 'ERROR SUPUESTO - UBICACIÓN SIN RELACIÓN'
            return tipoDeMensaje

        if findStringInText('FORE_GREEN',textTO_PRINT):
            tipoDeMensaje = 'BUSQ EXITOSA'

            if findStringInText('1RA',textTO_PRINT):
                tipoDeMensaje = '1RA BUSQ OK'
            if findStringInText('2DA',textTO_PRINT):
                tipoDeMensaje = '2DA BUSQ OK'
            if findStringInText('3RA',textTO_PRINT):
                tipoDeMensaje = '3RA BUSQ OK'
            if findStringInText('SIN RELACION',textTO_PRINT):
                tipoDeMensaje = 'CORRECIÓN EXITOSA - UBICACIÓN SIN RELACIÓN'
            return tipoDeMensaje

        if findStringInText('FORE_BLUE',textTO_PRINT):

            if findStringInText('ALMACENAR INFO|INFOAGUARDAR',textTO_PRINT):
                tipoDeMensaje = 'FIND-SAVE INFO EN BD'


        if findStringInText('FORE_MAGENTA',textTO_PRINT):
            if findStringInText('SIN RELACION',textTO_PRINT):
                tipoDeMensaje = 'PROCESO UBICACIÓN SIN RELACIÓN'

        if findStringInText('---------',textTO_PRINT):
            tipoDeMensaje = 'LINEA'


        if findStringInText('FORE_YELLOW',textTO_PRINT):

            if findStringInText('SIN RELACION',textTO_PRINT):
                tipoDeMensaje = 'PROCESO UBICACIÓN SIN RELACIÓN'
            if findStringInText('---------|EXCELROW:',textTO_PRINT):
                tipoDeMensaje = 'LINEA ROW EXCEL'
            if findStringInText('CANTCOINCIDENCIAS',textTO_PRINT):
                tipoDeMensaje = 'cantCoinciden ExcFormatAlter' 
                
        if findStringInText('NO SE ENCONTRO UBIGEO DE 6 CIFRAS',textTO_PRINT):
            tipoDeMensaje = 'NOT FOUND UBIGEO-6cifras'

        return tipoDeMensaje

    tipoDeMensaje = averiguarTipoDeMensaje(textTO_PRINT)

    enlaceSIRTToSave = re.sub('https?:\/\/','', enlace_SIRT)
    razonSocialToSave = re.sub('( +S\.?A\.?([AC]\.?)?)$|( +E\.?I\.?R\.?[L]\.?)$|( +S\.?R\.?[L]\.?)$','', razon_social)


    CMDMessagesSheet.write(f'A{posCMDExcel}',posCMDExcel - 1)
    CMDMessagesSheet.write_rich_string(f'C{posCMDExcel}',*arrayTO_PRINT)
    CMDMessagesSheet.write(f'D{posCMDExcel}',excelRowBDNacional)
    CMDMessagesSheet.write(f'E{posCMDExcel}',f'  {razonSocialToSave}') #se añade espacios para mejor visualización
    CMDMessagesSheet.write(f'F{posCMDExcel}',f'  {tipoDeMensaje}') #se añade espacios para mejor visualización
    CMDMessagesSheet.write(f'G{posCMDExcel}',f'  {enlaceSIRTToSave}') #se añade espacios para mejor visualización

    posCMDExcel = posCMDExcel + 1

    print(TO_PRINT)


# ===============================================================================================================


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


TEXT_EXCEL_TELEFONICA0 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TELEFÓNICA 2023-02-13.xlsx")
TEXT_EXCEL_TELEFONICA_PLAYA = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TELEFÓNICA 2023-03-22.xlsx")
TEXT_EXCEL_TELEFONICA = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TELEFÓNICA 2023-05-31.xlsx")
TEXT_EXCEL_TELEFONICA_FICHAS = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TELEFÓNICA FICHAS 2023-10-06.xlsx")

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
TEXT_EXCEL_CLARO13 = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER AMÉRICA MÓVIL 2025-02-18.xlsx")
TEXT_EXCEL_HUGHESDEPERU = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER HUGHES DE PERU 2023-05-16.xlsx")
TEXT_EXCEL_ENTELPERU = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER ENTEL PERÚ 2023-05-30.xlsx")
TEXT_EXCEL_VIETTELPERU = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER VIETTEL PERU 2023-11-23.xlsx")

TEXT_EXCEL_TELECOMUNICACIONES_ARGONZA = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TELECOMUNICACIONES ARGONZA SAC 2023-12-28.xlsx")
TEXT_EXCEL_MARAL_TELECOMUNICACIONES = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER MARAL TELECOMUNICACIONES SAC 2023-12-28.xlsx")
TEXT_EXCEL_QITV_TELECOMUNICACIONES = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER QITV TELECOMUNICACIONES SAC 2023-12-28.xlsx")
TEXT_EXCEL_TV_NOR_COMUNICACIONES = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER TV NOR COMUNICACIONES SAC 2023-12-28.xlsx")
TEXT_EXCEL_CABLE_PUCALLPA = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER CABLE PUCALLPA SRL 2023-12-28.xlsx")

TEXT_EXCEL_CORPORACION_GLOBAL = convertirExcelDeFormatoAlternativoEnText("C:/xampp/htdocs/cobertura/DISPO COMER CORPORACION GLOBAL DE TELECOMUNICACIONES SAC 2024-06-20.xlsx")

# def extraerUbigeoYDistDeInfoTarifariaReportadaYAlmacenarEnBase(page_url, razon_social, tecnologia_plan):
def extraerUbigeoYDistDeInfoTarifariaReportadaYAlmacenarEnBase(page_url, razon_social, tecnologia_plan,excelIdlblServicio,excellblDValPlan,excellblDVelMaxInt,excellblTecVelMax):

    arrayUbicacionesEncontradas = []

    codURL = re.search('[0-9]+$', page_url)[0]

    result = requests.get(page_url)
    soup = BeautifulSoup(result.text, 'lxml')

    spanLblCodigo = soup.find('span', id='IdlblCodigo')
    codSIRT = spanLblCodigo.text
    
    # razon_social = soup.find('span', id='IdlblEmpresa').text #Línea agregada para trabajar con la RZ del enlace
    




    #INICIO: aumento de info ==============================
    # excelIdlblServicio,excellblDValPlan,excellblINTValPlan,excellblTecVelMax):

    def determinarAlcanceOModalidad(alcance):
        alcance = normalize(alcance).lower()

        if re.search('^ *empresarial */ *comercial *$',alcance):
            return 'E'
        elif re.search("^ *residencial *$",alcance):
            return 'R'
        else:
            return 'A'
        
    def determinarServicios(servicios):
        servicios = normalize(servicios).lower()
        servicios = servicios.split('\n')
        servUnidosEnText = ''

        for servicio in servicios:
            if re.search('cable', servicio):
                servUnidosEnText = f'{servUnidosEnText}+TV'
            if re.search('internet', servicio):
                servUnidosEnText = f'{servUnidosEnText}+IF'
            if re.search('telefonia fija', servicio):
                servUnidosEnText = f'{servUnidosEnText}+TF'
        
        servUnidosEnText = re.sub('^[+]+','',servUnidosEnText)
        return servUnidosEnText    
            
    
    try:
        idModalidad = soup.find('span', id='idModalidad').text
        idModalidad = determinarAlcanceOModalidad(idModalidad)
    except:
        idModalidad = 'NOT_FOUND'


    try:
        
        IdlblServicio = soup.find('span', id='IdlblServicio').text
        IdlblServicio = determinarServicios(IdlblServicio)

        # idModalidad = soup.find('span', id='idModalidad').text
        # idModalidad = determinarAlcanceOModalidad(idModalidad)

        lblDValPlan = soup.find('span', id='lblDValPlan').text
        # lblDValPlan = re.sub('[/]* +','',lblDValPlan)

        lblDVelMaxInt = soup.find('span', id='lblDVelMaxInt').text
        # lblDVelMaxInt = re.sub('[a-zA-Z]* +','',lblDVelMaxInt)

        lblINTValPlan = soup.find('span', id='lblINTValPlan').text
        # lblINTValPlan = re.sub('[/]* +','',lblINTValPlan)

        lblTecVelMax = soup.find('span', id='lblTecVelMax').text
        lblTecVelMax = normalize(lblTecVelMax)
        # lblTecVelMax = re.sub('[\n\t()]* +','',lblTecVelMax)

    except:

        IdlblServicio = re.sub(' +','',excelIdlblServicio)
        IdlblServicio = 'NOT_FOUND'

        # idModalidad = soup.find('span', id='idModalidad').text
        # idModalidad = determinarAlcanceOModalidad(idModalidad)

        lblDValPlan = f'S/ {excellblDValPlan}'
        lblDValPlan = 'NOT_FOUND'

        lblDVelMaxInt = f'{excellblDVelMaxInt} Mbps'
        lblDVelMaxInt = 'NOT_FOUND'

        lblINTValPlan = 'NOT_FOUND'
        lblINTValPlan = 'NOT_FOUND'

        lblTecVelMax = excellblTecVelMax
        lblTecVelMax = 'NOT_FOUND'
        pass


    #FIN: aumento de info =================================
    
    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::




    infoAGuardar = {

        "codURL":codURL,
        "codSIRT":codSIRT,
        "razon_social":razon_social,
        "tecnologia_plan":tecnologia_plan,
        
        #==============================

        "IdlblServicio":IdlblServicio,
        "idModalidad":idModalidad,
        "lblDValPlan":lblDValPlan,
        "lblDVelMaxInt":lblDVelMaxInt,
        "lblINTValPlan":lblINTValPlan,
        "lblTecVelMax":lblTecVelMax
    }



    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


    # INICIO: BUSCAR UBICACIONES EN REPORTE ALTERNATIVO ========================================

    def buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_FORMATO_ALTERNATIVO):

        spanLblCodigo = soup.find('span', id='IdlblCodigo')

        spanCodigoText = normalize(spanLblCodigo.text).upper()

        ###################################

        coincidencias = re.findall(f'\[.*{spanCodigoText}.+[^\n]*\]', TEXT_EXCEL_FORMATO_ALTERNATIVO)

        # print(Fore.GREEN + f'--coincidencias: {coincidencias}')

        TO_PRINT = f'{Fore.YELLOW} [{spanCodigoText} - cantCoincidencias: {len(coincidencias)}]'
        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        TO_PRINT = f'{Fore.GREEN}--inicio: coincidencias en TEXT_EXCEL_FORMATO_ALTERNATIVO {razon_social} *************'
        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        for coinci in coincidencias:
            elementosCoinci = coinci.split(';')
            depaExcFormatAltern = elementosCoinci[1]
            provExcFormatAltern = elementosCoinci[2]
            distExcFormatAltern = elementosCoinci[3]
            ubigExcFormatAltern = elementosCoinci[4].replace(']','')
            # print(f'[{depaExcFormatAltern}-{provExcFormatAltern}-{distExcFormatAltern}]:: ubig:{ubigExcFormatAltern}')

            # print("[<<<")
            TO_PRINT = f"{Fore.CYAN}CÓDIGO SIRT de base nacional ENCONTRADO en TEXT_EXCEL_FORMATO_ALTERNATIVO:\n{Fore.MAGENTA}distExcAlter: {distExcFormatAltern} ubigExcAlter: {ubigExcFormatAltern} \n{Fore.CYAN}[codSIRT:{spanCodigoText} - infoAGuardar:{infoAGuardar}]"
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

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

    if re.search("TELEFONICA.*DEL.*PERU",normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TELEFONICA0)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TELEFONICA_PLAYA)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TELEFONICA)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TELEFONICA_FICHAS)
        # if len(arrayUbicacionesEncontradas) == 0:
        #     arrayUbicacionesEncontradas.append({
        #             'ubigeo': 'UBIGEO_FAKE',
        #             'textoDeFila': 'DISTRITO_FAKE',
        #             'infoAGuardar': ''
        #         })

    if re.search("AMERICA.*MOVIL",normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO1)  
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO2)  
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO3)  
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO4)  
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO5)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO6)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO7)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO8)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO9)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO10)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO11)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO12)
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CLARO13)
            
    if re.search("HUGHES.*DE.*PERU",normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_HUGHESDEPERU)

    if re.search("ENTEL.*PERU",normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_ENTELPERU)
        
    if re.search("VIETTEL.*PERU",normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_VIETTELPERU)     


    if re.search("TELECOMUNICACIONES.?ARGONZA", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TELECOMUNICACIONES_ARGONZA)

    if re.search("MARAL.?TELECOMUNICACIONES", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_MARAL_TELECOMUNICACIONES)

    if re.search("QITV.?TELECOMUNICACIONES", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_QITV_TELECOMUNICACIONES)

    if re.search("TV.?NOR.?COMUNICACIONES", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_TV_NOR_COMUNICACIONES)

    if re.search("CABLE.?PUCALLPA", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CABLE_PUCALLPA)

    if re.search("CORPORACION.?GLOBAL.?DE.?TELECOMUNICACIONES", normalize(razon_social).upper()):
        buscarDispoComerDelCodSIRTDeFichaInforEnExcelDeFormatoAlternativo(TEXT_EXCEL_CORPORACION_GLOBAL)

    # FIN: BUSCAR UBICACIONES EN REPORTE ALTERNATIVO ========================================


    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::



    # INICIO: BUSCAR UBICACIONES EN TABLES EN RESTRICC =============================================

    def buscarTablesDeDispoQueIncluyanDepaMasProvYDist(tables):
        posiciones = {}
        intento = 'primer intento'
        #print(f'NUMERO DE TABLES {len(tables)}')
        
        
        for table in tables:
            #print(f'CONTADOR DE TABLES------------------------------------\n')

            tableToMayusc = table.text.upper()

            if re.match('(.|\n)*DISTRITO(.|\n)*', tableToMayusc):
                # primer intento para hallar las posiciones de los títulos de la tabla (ubigeo, depa, prov, dist...)
                intento = 'primer intento'

            if re.search('(.|\n)*(DISTRITO|[0-9]{5,10})(.|\n)*', tableToMayusc):
                # print(Fore.MAGENTA + f'-- tableToMayusc: {tableToMayusc}')
                # print(Fore.GREEN +'************ <table> INICIO *************')
                

                rows = table.find_all('tr')
                #print(Fore.BLUE + f'-- rows: {rows}')

                for i in range(len(rows)):
                    #print(f'TAMAÑO FILAS: {len(rows)}')
                    #columns = rows[i].find_all('td')
                    columns = [td for td in rows[i].find_all('td') if td.text.strip()]
                    #print(Fore.MAGENTA + f'-- columns: {columns} \n')
                    #print(Fore.MAGENTA + f'-- columns: {len(columns)} \n')

                    def procesarTextoYExtraerUbigeo(textoAProcesar):
                        textoSinHexCod = re.sub('#[0-9]{6}', '', str(textoAProcesar))

                        ubigeoDist = re.search('[0-9]{5,6}', textoSinHexCod)
                        if ubigeoDist:
                            ubigeoDist = re.search('[0-9]{5,6}', textoSinHexCod)[0]

                            if(len(ubigeoDist) == 5):
                                ubigeoDist = '0'+ ubigeoDist #Debido a que no tomó en consideración el primer cero
                        else:
                            ubigeoDist = "NO SE ENCONTRÓ UBIGEO DE 6 CIFRAS"

                        return ubigeoDist

                    def procesarTextoYExtraerTextoDeCol(textoAProcesar):
                        textoAProcesar = str(textoAProcesar).upper()
                        textoDeColumna = re.sub('(( *\n*)(<[^>]*>)( *\n*))', '', textoAProcesar) #Extraemos solo el texto dentro del elemento html. Esto tiene que ir en el primer reemplazo
                        textoDeColumna = re.sub('\xa0+','',textoDeColumna) #Reemplamos los &nbsp; = Espacio invisible = \xa0  (código char code del " ") el \xc2 es otro char code que no importa y se puede quitar. Esto tmb va segundo o el otro con el for
                        # textoDeColumna = ''.join(char for char in textoDeColumna if (char.isalnum() or char == ' ')) #obtener solo caracteres imprimibles y el espacio también. Esto tambien puede ir segundo y después los otros reemplazos
                        textoDeColumna = re.sub('( +)', ' ', textoDeColumna) #Reemplazamos varios espacios por uno solo
                        textoDeColumna = re.sub('[?]','Ñ',textoDeColumna) #al encontrar signo de admiración, no reconoció el caracter 'Ñ', entonces lo cambiamos
                        textoDeColumna = re.sub('(^(\n|\t| )+)|((\n|\t| )+$)', '', textoDeColumna) #Eliminamos saltos de carreras,tabs,espacios del final e inicio

                        # print(Fore.RED + f'-- textoDeColumna: {textoDeColumna}')
                        return textoDeColumna

                    def encontrarPosicionesDeColumnaDeUbigeoDepaProvDist(columns):
                        arrayTextoDeColumnas = []
                        #print(f'NUMERO COLUMNS: {len(columns)}')
                        for col in columns:
                            textoDeCol = procesarTextoYExtraerTextoDeCol(col)
                            #print(f'TEXO COLUMNA: {col}')
                            arrayTextoDeColumnas.append(textoDeCol)

                        
                        #print(f'FRED INICIO: {arrayTextoDeColumnas} FRED FIN')
                        
                        


                        # def searchElementInAList(array, elemento):
                        #     try:
                        #         pos = array.index(elemento)
                        #     except:
                        #         pos = "NOT FOUND"
                        #     return pos
                        
                        def searchElementInAList(array, elemento):
                            
                            try:
                                # Si no se encuentra el elemento exacto, buscar elementos que contengan el término buscado
                                elemento = normalize(elemento)  
                                matches = []  
                                for i, item in enumerate(array):  # Iterar a través de los elementos de la lista junto con sus índices
                                    item = normalize(item)
                                    #========== Solo la siguiente línea fue agregada (07/09/2023) para #Reemplazar "(UBIGEO|DEPARTAMENTO|PROVINCIA)(S) DE(L) (LOS) DISTRIT(O)(S)" por solo (UBIGEO|DEPARTAMENTO|PROVINCIA), para evitar resultados de búsqueda erróneos
                                    item = re.sub(r'(ubigeo|departamento|provincia).{0,2}de.{0,2}l?o?s?.{0,2}distrito?s?', r'\1', item, flags=re.IGNORECASE) 
                                    #========== Solo la siguiente línea fue agregada (17/10/2023) para #Reemplazar "todo aquello que incluya "CODIGO.*SIRT" POR CODIGOS SIRT
                                    item = re.sub('(.|\n)*(CODIGO(.|\n)*SIRT)(.|\n)*', 'CODIGOS SIRT', item, flags=re.IGNORECASE) 
                                    
                                    if elemento.lower() in item.lower():  # Si el elemento de búsqueda está contenido en el elemento de la lista
                                        matches.append(i)  # Agregar el índice a la lista de coincidencias

                                if matches:
                                    pos = matches[0]
                                else:
                                    pos = "NOT FOUND"
                                    
                            except:
                                pass
                            
                            return pos
                        
                        
                        posiciones = {
                            'posUbigeo': searchElementInAList(arrayTextoDeColumnas, 'UBIGEO'),
                            'posDepa': searchElementInAList(arrayTextoDeColumnas, 'DEPARTAMENTO'),
                            'posProv': searchElementInAList(arrayTextoDeColumnas, 'PROVINCIA'),
                            'posDist': searchElementInAList(arrayTextoDeColumnas, 'DISTRITO'),
                            'posCodSIRT': searchElementInAList(arrayTextoDeColumnas, 'CODIGOS SIRT'),

                        }
                        return posiciones



                    # -------------------------------------------------
                    # MODIFICAMOS PARA LAS DOS PRIMERAS FILAS DE ENCABEZADOS

                    if intento == 'primer intento' and i < 2:
                    #if intento == 'primer intento':
                        posiciones = encontrarPosicionesDeColumnaDeUbigeoDepaProvDist(columns)
                        # print(Fore.MAGENTA + f'1er intento buscando TITLES COLUMNS\n{posiciones}')

                        #print(f'POSICIONES: {posiciones}')

                        # Contar solo valores únicos que son distintos de "NOT FOUND"
                        # contador = sum(1 for pos in posiciones.values() if pos != "NOT FOUND")
                        contador = len(set(pos for pos in posiciones.values() if pos != "NOT FOUND"))

                        #print(f'contador {contador}')

                        # Verificar si al menos dos posiciones fueron encontradas MINIMO DOS COLUMNAS UBIGEO, DISTRITO, DEP, ETC
                        if contador >= 2:
                            intento = 'intento terminado. Las posiciones fueron encontradas'
                            print(Fore.GREEN + 'Posiciones de encabezados encontradas. Continuando con las filas de datos.')

                        """ if (posiciones['posUbigeo'] != "NOT FOUND") | (posiciones['posDepa'] != "NOT FOUND") | (posiciones['posProv'] != "NOT FOUND") | (posiciones['posDist'] != "NOT FOUND"):
                            intento = 'intento terminado. Las posiciones fueron encontradas' """

                    # -------------------------------------------------
                    # encontrarPosicionesDeColumnaDeUbigeoDepaProvDist(columns) #solo para imprimir contenidos de column

                    def extraeColDadaPosDeCol(columns, posicionCol):
                        try:
                            contenidoCol = columns[posicionCol]
                        except:
                            # ERROR. Posición de la columna (posicionCol) no existe en COLUMNS
                            contenidoCol = ''
                        return contenidoCol


                    # print(Fore.MAGENTA + f'-- posiciones:\n {posiciones}')

                    ubigeoDist = procesarTextoYExtraerUbigeo(extraeColDadaPosDeCol(columns, posiciones['posUbigeo']))
                    ubigeoDist = ubigeoDist[:6]

                    nombreDist = procesarTextoYExtraerTextoDeCol(extraeColDadaPosDeCol(columns, posiciones['posDist']))
                    nombreProv = procesarTextoYExtraerTextoDeCol(extraeColDadaPosDeCol(columns, posiciones['posProv']))
                    nombreDepa = procesarTextoYExtraerTextoDeCol(extraeColDadaPosDeCol(columns, posiciones['posDepa']))
                    codigosSIRT = procesarTextoYExtraerTextoDeCol(extraeColDadaPosDeCol(columns, posiciones['posCodSIRT']))

                    # print(f'- ubigeo: {ubigeoDist}\n- [ {nombreDepa} ]::[ {nombreProv} ]::[ {nombreDist} ]') #ayuda en seguimiento del proceso

                    if ubigeoDist == "NO SE ENCONTRÓ UBIGEO DE 6 CIFRAS":
                        #consultar en base de datos solo con nombreDepa-Prov-Dist
                        try:
                            if( (nombreDist != '') & (nombreDist != 'DISTRITO') & ( (posiciones['posCodSIRT'] == 'NOT FOUND') | re.search(codSIRT, codigosSIRT))):

                                # mycursor = mydb.cursor()
                                mycursor = mydb.cursor(buffered=True)
                                mycursor.execute(
                                    "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE departamento like '%{}%' and provincia like '%{}%' and distrito like '%{}%'".format(nombreDepa,nombreProv,nombreDist))

                                #============================
                                RESULTADOS_BD = mycursor.fetchall()

                                if len(RESULTADOS_BD) == 1:
                                    RESULTADO_BD = RESULTADOS_BD[0]
                                    UBIGEO_BD = RESULTADO_BD[0]
                                    DEPA_BD = RESULTADO_BD[1]
                                    PROV_BD = RESULTADO_BD[2]
                                    DIST_BD = RESULTADO_BD[3] 
                                    
                                    
                                    TO_PRINT = f'{Fore.YELLOW}NO SE ENCONTRÓ UBIGEO DE 6 CIFRAS, pero se halló UN ÚNICO RESULTADO en BD con lo reportado={Fore.MAGENTA}{[nombreDepa,nombreProv,nombreDist]}{Fore.YELLOW}, por lo que se agregó UBIGEO_BD({Fore.MAGENTA}{UBIGEO_BD}{Fore.YELLOW})'
                                    # print(TO_PRINT)

                                    arrayUbicacionesEncontradas.append({
                                        'ubigeo': UBIGEO_BD,
                                        'textoDeFila': DIST_BD,
                                        'infoAGuardar': infoAGuardar
                                    })
                            else:
                                # print(Fore.MAGENTA+f'NO SE BUSCÓ LA UBICACIÓN SIN UBIGEO PORQUE {Fore.WHITE}nombreDist="{nombreDist}"')
                                pass
                        except:
                            TO_PRINT = f'{Fore.RED}ERROR en buscarTablesDeDispo: UBICACIÓN [{Fore.MAGENTA}{nombreDepa} :: {nombreProv} :: {nombreDist}{Fore.RED}] SIN UBIGEO [{Fore.MAGENTA}{ubigeoDist}{Fore.RED}] NO ENCONTRADA EN BD'
                            # print(TO_PRINT)
                            
                    else:

                        # print(Fore.MAGENTA +'UBICACIÓN CON UBIGEO AÑADIDA A arrayUbicacionesEncontradas')
                        arrayUbicacionesEncontradas.append({
                            'ubigeo': ubigeoDist,
                            'textoDeFila': nombreDist,
                            'infoAGuardar': infoAGuardar
                        })

                    
                    #print(f'arrayyyyyyyy: {arrayUbicacionesEncontradas}')

                    # imprimirLineaEnCMD(character="-", sizePercent=.4, coloramaStyle=Fore.WHITE )



                # print(Fore.GREEN +'************* <table> FIN **************')
                # print(Fore.MAGENTA + "La TABLE anterior incluía la PALABRA DISTRITO\n")
                # break  # posiblemente la búsqueda termina en la primera tabla, pero pueden haber más tablas
            
            else: {
                print("No se encontró la palabra DISTRITO o una secuencia de 5 y 10 dígitos (UBIGEO) en la Tabla \n\n\n")
            }



    if len(arrayUbicacionesEncontradas) == 0:

        # tablesRestricciones = soup.find('div', id='IdHtmRestricc').find_all('table')
        # buscarTablesDeDispoQueIncluyanDepaMasProvYDist(  tablesRestricciones)


        # ===================================================================================================================
        #INICIO: Codigo agregado para buscar tabla de disponibilidad según tecnología =======================================
        
        tablesRestricciones = soup.find('div', id='IdHtmRestricc').find_all('table')

        textRestricciones = soup.find('div', id='IdHtmRestricc').get_text()
        textRestricciones = normalize(textRestricciones).lower()
        
        
        if re.search("disponib(\n|.)*tecno( *[a-z]+[()\- ,.:;]*){0,5}(hfc|ftt|fibra)", textRestricciones, re.IGNORECASE):
            
            lblTecVelMax = soup.find('span', id='lblTecVelMax').get_text()

            
            def provesarTecVelMax(lblTecVelMax):

                lblTecVelMax = normalize(lblTecVelMax).lower()

                switchVariable = {
                    'fttx': 'ftth',
                    'gpon': 'ftth',
                    'fibra': 'ftth',
                    'fibra optica': 'ftth',
                    'fo': 'ftth'
                }


                if lblTecVelMax in switchVariable:
                    lblTecVelMax = switchVariable[lblTecVelMax]

                return lblTecVelMax

            lblTecVelMax = provesarTecVelMax(lblTecVelMax)
            expReg = "tecno( *[a-z]+[ ,.:;]*){0,5}" + lblTecVelMax
            

            reSearchTecno = re.search(expReg, textRestricciones, re.IGNORECASE)
            
            tablesDeTecnoDeTarifaRestricc = []

            for table in tablesRestricciones:
                
                textTable = table.get_text()
                #######################################
                ############AGREGADO#####YMR###########
                textTable = normalize(textTable).lower()
                #######################################
                #######################################

                
                reSearchTextTable = re.search(textTable, textRestricciones, re.IGNORECASE)
                print(reSearchTextTable)
                def sonTextosSucesivos(reSearchTexto1, reSearchTexto2, textRestricciones):

                    textoIntermedio = textRestricciones[reSearchTexto1.end() : reSearchTexto2.start()] #AGREGUE LO DE ABAJO
 
                    #if reSearchTexto1 and reSearchTexto2:
                    #    textoIntermedio = textRestricciones[reSearchTexto1.end() : reSearchTexto2.start()]
                    #else:
                        # Manejar el caso cuando no se encuentra uno de los patrones
                    #    textoIntermedio = "No se encontró el patrón adecuado en el texto"

                    
                    if len(textoIntermedio) > 0:
                        if re.search("^( *[a-z]*[ ,.:;\n]*){0,5}$",textoIntermedio): # expRegular que verifica si el texto intermedio es un texto no muy largo con algunas palabras, si es así asume que es un texto que asocia textos
                            return "son textos sucesivos"
                        
                    return "no son textos sucesivos"

                condicion = sonTextosSucesivos(reSearchTecno, reSearchTextTable, textRestricciones)
                
                if condicion == "son textos sucesivos":
                    tablesDeTecnoDeTarifaRestricc.append(table)


            buscarTablesDeDispoQueIncluyanDepaMasProvYDist( tablesDeTecnoDeTarifaRestricc)

        else:
            buscarTablesDeDispoQueIncluyanDepaMasProvYDist( tablesRestricciones)

        #FIN: Codigo agregado para buscar tabla de disponibilidad según tecnología ==========================================
        # ===================================================================================================================



    # print(Fore.YELLOW + 'Después de BUSCAR Y PROCESAR TABLES EN RESTRICCIONES: \n-- arrayUbicacionesEncontradas: \n{}'
    #         .format(pprint.pformat(arrayUbicacionesEncontradas)))

    # FIN: BUSCAR UBICACIONES EN TABLES EN RESTRICC =================================================


    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


    # INICIO: BUSCAR UBIGEOS EN EL TEXTO COMPLETO DE RESTRICC =======================================



    def buscarUbicacionesEnTodoElTextoRestricc(campoRestriccText):

        filas = campoRestriccText.split("\n")

        for fil in filas:
            print(f':::::::FRED fil : {fil}')
            ubigeosDeDistDeFila = 'NO HAY UBIGEOS'

            if re.search('[0-9]{6}',fil):
                ubigeosDeDistDeFila = re.findall('[0-9]{6}',fil)#re.search('[0-9]{6}', textoSinHexCod)[0]

            fil = fil.replace("/-* *[0-9]{6,10}/g", "") #eliminamos los ubigeos y caracteres que aparecen a la izq de ellos
            fil = fil.replace("/^(( *)(\u00a0)+( *))+/", "") #eliminamos caracteres especiales invisibles que aparecen al inicio
            fil = fil.replace("/(( *)(\u00a0)+( *)$)+/", "") #eliminamos caracteres especiales invisibles que aparecen al final
            fil = fil.replace("/(( *)(\u00a0)+( *))+/g", "|") #intercambiamos los caracteres especiales con divisores que se usaran después para la partición

            # print('::::::: ubigeosDeDistDeFila :', ubigeosDeDistDeFila);
            # print(f'{fil}')

            if ubigeosDeDistDeFila != 'NO HAY UBIGEOS':
                for ubigeoDist in   ubigeosDeDistDeFila:
                    arrayUbicacionesEncontradas.append({
                        'ubigeo': ubigeoDist,
                        'textoDeFila': fil,
                        'infoAGuardar': infoAGuardar
                    })


    if len(arrayUbicacionesEncontradas) == 0:

        divRestricc = soup.find('div', id='IdHtmRestricc')
        campoRestriccText = normalize(divRestricc.text).upper()

        buscarUbicacionesEnTodoElTextoRestricc( campoRestriccText )

    # print(Fore.GREEN + 'Después de BUSCAR Y PROCESAR CADA FILA CON UBIGEO: \n-- arrayUbicacionesEncontradas: \n{}'
    #         .format(pprint.pformat(arrayUbicacionesEncontradas)))

    # FIN: BUSCAR UBIGEOS EN EL TEXTO COMPLETO DE RESTRICC ===========================================


    # ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


    # INICIO: BUSCAR UBICACIONES EN TABLES EN CARACTERIS =============================================


    if len(arrayUbicacionesEncontradas) == 0:

        tablesCaracteristicas = soup.find('div', id='IdHtmCaracte').find_all('table')
        buscarTablesDeDispoQueIncluyanDepaMasProvYDist( tablesCaracteristicas )

    # print(Fore.MAGENTA + 'Después de BUSCAR Y PROCESAR TABLES EN CARACTERÍSTICAS: \n-- arrayUbicacionesEncontradas: \n{}'
    #         .format(pprint.pformat(arrayUbicacionesEncontradas)))

    # FIN: BUSCAR UBICACIONES EN TABLES EN CARACTERIS =================================================






    # ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::

    # INICIO: CORREGIR UBIGEOS QUE NO GUARDAN RELACIÓN ==============================================

    def corregirUbigeosSinRelacionConLosDemasUbigeos(arrayUbicacionesEncontradas):

        if len(arrayUbicacionesEncontradas)>=4:

            TO_PRINT = f'{Fore.MAGENTA} :::::::: INICIO: CORREGIR UBICACIONES SIN RELACIÓN CON LOS DEMÁS UBIGEOS ::::::::'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

            sqlBusquedaDeDepas = "SELECT ubigeo,departamento FROM disponibilidad_comercial WHERE\n"
            arrayDepasDeUbicacionesEncont=[]

            for dictUbicacion in arrayUbicacionesEncontradas:

                textoDeFila = dictUbicacion["textoDeFila"]
                if len(dictUbicacion["textoDeFila"]) >= 6:
                    sqlBusquedaDeDepas = f'{sqlBusquedaDeDepas} distrito LIKE "%{textoDeFila}%" OR\n'
                else:
                    sqlBusquedaDeDepas = f'{sqlBusquedaDeDepas} distrito LIKE "{textoDeFila}" OR\n'

            # print(Fore.YELLOW + f'--sqlBusquedaDeDepas: {sqlBusquedaDeDepas}')
            try:
                sqlBusquedaDeDepas = re.sub(" OR\n$", ";", sqlBusquedaDeDepas)
                # mycursor = mydb.cursor()
                mycursor = mydb.cursor(buffered=True)
                mycursor.execute(sqlBusquedaDeDepas)
                RESULTADOS_BD = mycursor.fetchall()

                for RESULT_BD in RESULTADOS_BD:
                    ubig = RESULT_BD[0]
                    depa = RESULT_BD[1]
                    arrayDepasDeUbicacionesEncont.append(depa)

            except:
                TO_PRINT = f"{Fore.RED}ERROR INESPERADO: EN corregirUbigeosSinRelacionConLosDemasUbigeos - BUSQ DE LOS DEPAS DE LAS UBICACIONES REPORTADAS"
                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                pass



            arrayRepeticionesDeDepas = Counter(arrayDepasDeUbicacionesEncont)
            TO_PRINT = f'{Fore.WHITE}PROCESO UBICACIÓN SIN RELACIÓN \n{Fore.MAGENTA}arrayRepeticionesDeDepas: {arrayRepeticionesDeDepas}'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)


            for dictUbicacion in arrayUbicacionesEncontradas:
                textoDeFila = dictUbicacion["textoDeFila"]
                codUbigeo = dictUbicacion["ubigeo"]

                imprimirLineaEnCMD(character="-", sizePercent=.2, coloramaStyle=Fore.CYAN )
                TO_PRINT = Fore.YELLOW + f'{Fore.WHITE}codUbigeo:{Fore.YELLOW}{codUbigeo} {Fore.WHITE}textoDeFila: {Fore.YELLOW}{textoDeFila} {Fore.BLUE}-- CORREGIR UBIGEOS SIN RELACIÓN'
                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                dictCounterDepas = dict(arrayRepeticionesDeDepas)
                listTuplasConteoDeRepeticionesDeDepas = sorted(dictCounterDepas.items(), key=operator.itemgetter(1), reverse=True)

                msjDeProcesoCorreccionDeUbicacion = 'CORRECCIÓN SIN ÉXITO'

                for tuplaCantDeRepetDeDepa in listTuplasConteoDeRepeticionesDeDepas:

                    ## Ejemplo de estructura de tuplaCantDeRepetDeDepa : ('LIMA',3) lo cual indica que se trata del depa(LIMA) y se ha contado 3 veces en lo que reportó
                    # print(Fore.GREEN + f'--tuplaCantDeRepetDeDepa (Depa, CantRepetDeDepa): {tuplaCantDeRepetDeDepa}')

                    depa = tuplaCantDeRepetDeDepa[0]
                    repeticionesDeDepa = tuplaCantDeRepetDeDepa[1]

                    if repeticionesDeDepa >= 2:

                        try:
                            mycursor = mydb.cursor(buffered=True)
                            mycursor.execute(
                                f"SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE distrito = '{textoDeFila}' AND departamento LIKE '{depa}' ")

                            RESULTADOS_BD = mycursor.fetchall()
                            
                            RESULTADO_BD = RESULTADOS_BD[0]
                            
                            #==========================================
                            #Si obtenemos varios resultados nos quedamos con la ubicación cuyo ubigeo coincida
                            for resultado in RESULTADOS_BD: 
                                ubigeo = resultado[0] 
                                if ubigeo == dictUbicacion["ubigeo"]: 
                                    RESULTADO_BD = resultado
                            #==========================================


                            
                            UBIGEO_BD = RESULTADO_BD[0]
                            DEPA_BD = RESULTADO_BD[1]
                            PROV_BD = RESULTADO_BD[2]
                            DIST_BD = RESULTADO_BD[3]

                            TO_PRINT = f'UBICACIÓN SIN RELACIÓN CON DEMÁS UBIGEOS: {Fore.RED}{dictUbicacion["ubigeo"]} {Fore.WHITE}textoDeFila:{Fore.RED}{textoDeFila}'
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                            TO_PRINT = f'{Fore.GREEN}UBICACIÓN SIN RELACIÓN CORREGIDA: {Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN} DEPA_BD: {Fore.MAGENTA}{DEPA_BD}{Fore.GREEN} - DIST_BD: {Fore.MAGENTA}{DIST_BD}'
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)


                            dictUbicacion["ubigeo"] = UBIGEO_BD
                            dictUbicacion["textoDeFila"] = DIST_BD
                            msjDeProcesoCorreccionDeUbicacion = 'UBICACIÓN SIN RELACIÓN CORREGIDA'

                            break

                        except:
                            TO_PRINT = f"{Fore.RED}ERROR SUPUESTO{Fore.WHITE} AL TRATAR DE CORREGIR UBICACIÓN SIN RELACIÓN:\n No se encontró [depa: {Fore.RED}{depa} {Fore.WHITE}- textoDeFila:{Fore.RED}{textoDeFila}{Fore.WHITE}]"
                            # PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                            # Lo anterior se estaría comentando, porque no es necesario ver los errores de pruebas de supuestos
                            pass



                if msjDeProcesoCorreccionDeUbicacion == 'CORRECCIÓN SIN ÉXITO':
                    TO_PRINT = f'{Fore.RED}CORRECCIÓN SIN ÉXITO [{Fore.WHITE}codUbigeo:{Fore.MAGENTA}{codUbigeo}  {Fore.WHITE}textFila:{Fore.MAGENTA}{textoDeFila}{Fore.RED}] UBICACIÓN SIN RELACIÓN'
                    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

            TO_PRINT = f'{Fore.MAGENTA} :::::::: FIN: CORREGIR UBICACIONES SIN RELACIÓN CON LOS DEMÁS UBIGEOS ::::::::\n'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)



    corregirUbigeosSinRelacionConLosDemasUbigeos(arrayUbicacionesEncontradas) #descomentar esto 13/09/2022


    # FIN: CORREGIR UBIGEOS QUE NO GUARDAN RELACIÓN =================================================

    # ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    
    
    
    
    
    
    # ********************************************************************************************************
    # ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::

    # INICIO: INCLUIR TODOS LOS DISTRITOS - STAR LINK ==============================================
    
    def incluirDispoComercialDeTarifaDeEmpresaEnTodosLosDistritos():
        
        mycursor = mydb.cursor(buffered=True)
        mycursor.execute(
            "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial")

        try:

            RESULTADOS_BD = mycursor.fetchall()
            for RESULTADO_BD in RESULTADOS_BD:

                UBIGEO_BD = RESULTADO_BD[0]
                DIST_BD = normalize(RESULTADO_BD[3])
                
                arrayUbicacionesEncontradas.append({
                    'ubigeo': UBIGEO_BD,
                    'textoDeFila': DIST_BD,
                    'infoAGuardar': infoAGuardar
                })
                
            TO_PRINT = f"{Fore.BLUE}Tarifa (codURL:{Fore.YELLOW}{codURL}{Fore.BLUE})agregada para TODOS LOS DISTRITOS"
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

        except:
            TO_PRINT = Fore.RED + 'ERROR: AL CARGAR AGREGAR LA TARIFA EN TODOS LOS DISTRITOS'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT) 
            

        
        return 0

    if re.search("STAR.?LINK",normalize(razon_social).upper()):
        incluirDispoComercialDeTarifaDeEmpresaEnTodosLosDistritos()


    # FIN: INCLUIR TODOS LOS DISTRITOS - STAR LINK =================================================

    # ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
    # ********************************************************************************************************
    
    
        
    
    
    
    
    

    # INICIO: BUSCAR CADA UBICACIÓN HALLADA Y GUARDARLA EN BD =========================================

    TO_PRINT = f'{Fore.BLUE}********* BUSQ UBICACIONES Y ALMACENAR INFO TARIFARIA (codURL:{Fore.YELLOW}{codURL}{Fore.BLUE}) EN BD - INICIO ********'
    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)



    def procesarCadaUbicacionEncontrada(arrayUbicacionesEncontradas):

        for ubicacionEncontrada in arrayUbicacionesEncontradas:

            def encontrarUbigeoYGuardarCodigoURL(ubicacionEncontrada):
                ubigeoDist = ubicacionEncontrada['ubigeo']
                textoFila = normalize(ubicacionEncontrada['textoDeFila']).upper()
                infoAGuardar = ubicacionEncontrada['infoAGuardar']

                imprimirLineaEnCMD(character="-", sizePercent=.3, coloramaStyle=Fore.CYAN )

                TO_PRINT = f'{Fore.WHITE}ubigeoDist: {Fore.MAGENTA}{ubigeoDist} {Fore.WHITE}:: textoFila: {Fore.MAGENTA}{textoFila}{Fore.BLUE} - ALMACENAR INFO'
                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                ubicacionEncontrada = 'no se encontró ubicación'


                def buscarUbicacionEnFila(RESULTADO_BD, textoFila, N_BUSQ):

                    UBIGEO_BD = RESULTADO_BD[0]
                    DEPA_BD = normalize(RESULTADO_BD[1])
                    PROV_BD = normalize(RESULTADO_BD[2])
                    DIST_BD = normalize(RESULTADO_BD[3])


                    DEPA_BD_noEspacios = DEPA_BD.replace(' ','')
                    PROV_BD_noEspacios = PROV_BD.replace(' ','')
                    # DIST_BD_noEspacios = DIST_BD.replace(' ','')
                    DIST_BD_noEspacios = re.sub('[-_ ]','',DIST_BD)
                    #Por el momento solo estamos usando la variable DIST_BD_noEspacios

                    # textoCopiaNoEspacios = textoFila.replace(' ','')
                    textoCopiaNoEspacios = re.sub('[-_ ]','',textoFila)

                    def buscarZSCAproximacionEntreDIST_BDYTextoFila( DIST_BD, textoFila):

                        textoCopia = normalize(textoFila).upper()
                        print(f'TEXTO COPIA {textoCopia}')
                        DIST_BD = normalize(DIST_BD).upper()
                        print(f'DIST_BD {DIST_BD}')

                        ZSC = re.findall("[SZC]",textoCopia)
                        posAux = 0
                        arrayDePosSyZ = []

                        for pos in range(len(ZSC)):

                            letra = ZSC[pos]
                            posLetra = textoFila.find(letra, posAux)
                            posAux = posLetra+1
                            elemento = {"letra": letra ,"pos": posLetra}
                            arrayDePosSyZ.append(elemento)
                            # print(Fore.BLUE + f"arrayDePosSyZ[{pos}]:{arrayDePosSyZ[pos]}")

                            if ((posLetra == 0) & (letra == 'C')):
                                # print('El primer caracter es "C" y por eso no se cambia - buscandoZSCAproximacion')
                                pass
                            else:
                                textoCopiaArray = list(textoCopia)
                                textoCopiaArray[posLetra] = ";"
                                # print(Fore.CYAN + f'--textoCopiaArray: {textoCopiaArray}')
                                textoCopia = "".join(textoCopiaArray)

                        expRegTextoFila = textoCopia.replace(';', "[ZSC]")
                        resultBusqueda = re.search(f"^{expRegTextoFila}$", DIST_BD)
                        # print(Fore.YELLOW + f'\ntextoCopia: {textoCopia}\nexpRegTextoFila: {expRegTextoFila}')

                        if resultBusqueda :
                            resultBusqueda = 'Se encontró similitud DIST_BD ≈ textoFila'
                            # print(Fore.GREEN + f"Se encontró similitud DIST_BD ≈ textoFila después de omitir [ZSC]")
                        else:
                            resultBusqueda = 'NO SE ENCONTRÓ similitud DIST_BD != textoFila'
                            # print(Fore.RED + f"NO SE ENCONTRÓ similitud DIST_BD != textoFila")

                        return resultBusqueda


                    # print(Fore.BLUE + '-- textoCopiaNoEspacios: {textoCopiaNoEspacios}')
                    # print(Fore.BLUE + '-- DIST_BD_noEspacios: {DIST_BD_noEspacios}')
                    resultBusqZSCaprox = buscarZSCAproximacionEntreDIST_BDYTextoFila(DIST_BD, textoFila)

                    def imprimirTipoDeBusqExitoso():
                        if textoCopiaNoEspacios.find(DIST_BD_noEspacios) != -1:
                            TO_PRINT = f"{Fore.GREEN}[{N_BUSQ}][1] {Fore.WHITE}DIST_BD_noEspacios ({DIST_BD_noEspacios}) encontrado dentro de textoFila ({textoFila})"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                        elif (DIST_BD_noEspacios.find(textoCopiaNoEspacios) != -1):
                            TO_PRINT = f"{Fore.GREEN}[{N_BUSQ}][2] {Fore.WHITE}textoFila ({textoFila}) encontrado dentro de DIST_BD_noEspacios ({DIST_BD_noEspacios})"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                        elif resultBusqZSCaprox == 'Se encontró similitud DIST_BD ≈ textoFila':
                            TO_PRINT = f"{Fore.GREEN}[{N_BUSQ}][3] {Fore.WHITE}se encontró SIMILITUD ZSC entre DIST_BD({textoFila}) ≈ textoFila({textoFila})"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                    imprimirTipoDeBusqExitoso()

                    if(
                        (textoCopiaNoEspacios.find(DIST_BD_noEspacios) != -1)
                        |(DIST_BD_noEspacios.find(textoCopiaNoEspacios) != -1)
                        |(resultBusqZSCaprox == 'Se encontró similitud DIST_BD ≈ textoFila')
                        ):

                        if len(DIST_BD_noEspacios) <= 4:
                            # print(Fore.BLUE + f'-- textoCopiaNoEspacios: {textoCopiaNoEspacios}')

                            resultDeBusqExactaDeTextoCorto = re.search('((\W){varX}(\W))|((\W){varX}$)|(^{varX}(\W))|(^{varX}$)'.format(varX=DIST_BD_noEspacios), textoFila)


                            if resultDeBusqExactaDeTextoCorto != None:
                                TO_PRINT = Fore.BLUE + f'BUSQ EXACTA EXITOSA de texto Corto (DIST_BD_noEspacios: {DIST_BD_noEspacios}) en textoFila ({textoFila})'
                                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                                return 'se encontró ubicación'
                            else:
                                TO_PRINT = Fore.RED + f'BUSQ EXACTA FALLIDA de texto Corto (DIST_BD_noEspacios: {DIST_BD_noEspacios}) en textoFila ({textoFila})'
                                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                                return 'no se encontró ubicación'
                        else:
                            return 'se encontró ubicación'
                    else:
                        return 'no se encontró ubicación'


                # mycursor = mydb.cursor()
                mycursor = mydb.cursor(buffered=True)
                mycursor.execute(
                    "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE ubigeo = '{}'".format(ubigeoDist))


                try:

                    RESULTADO_BD = mycursor.fetchone()
                    UBIGEO_BD = RESULTADO_BD[0]
                    DIST_BD = normalize(RESULTADO_BD[3])
                    ubicacionEncontrada = buscarUbicacionEnFila(RESULTADO_BD, textoFila, N_BUSQ='1ra BUSQ')
                    # print(Fore.BLUE + f'-- 1ra BUSQ: {ubicacionEncontrada}')

                    if(ubicacionEncontrada == 'se encontró ubicación'):
                        TO_PRINT = f"{Fore.GREEN}1ra BUSQ: se encontró UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}] y su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.WHITE}] coincide con textoFila [{Fore.MAGENTA}{textoFila}{Fore.WHITE}] reportado"
                        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                        consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)

                    elif (ubicacionEncontrada == 'no se encontró ubicación'):
                        TO_PRINT = f"{'-'*5}\n{Fore.RED}1ra BUSQ:{Fore.GREEN} se encontró UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}] {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.WHITE}con textoFila [{Fore.MAGENTA}{textoFila}{Fore.WHITE}] reportado"
                        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                        pass


                except:
                    TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO EN BD - 1ra BÚSQUEDA'
                    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)


                # print('::::::: ubicacionEncontrada :', ubicacionEncontrada);
                # El siguiente condicional consultará en BD y corregirá de ser el caso si la empresa cometió el error de tomar las 6 últimas cifras del ubigeo
                if(ubicacionEncontrada == 'no se encontró ubicación'):
                    dosPrimerosDigitos = ubigeoDist[0:2]

                    mycursor.execute(
                        "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE ubigeo like '%{}'".format(dosPrimerosDigitos))

                    try:

                        RESULTADOS_BD = mycursor.fetchall()
                        cantResultConSimilitud = 0
                        for RESULTADO_BD in RESULTADOS_BD:

                            ubicacionEncontrada = buscarUbicacionEnFila(RESULTADO_BD,textoFila, N_BUSQ='2da BUSQ')
                            UBIGEO_BD = RESULTADO_BD[0]
                            DIST_BD = normalize(RESULTADO_BD[3])

                            if(ubicacionEncontrada == 'se encontró ubicación' and DIST_BD == textoFila):
                                cantResultConSimilitud = cantResultConSimilitud+1
                                TO_PRINT = f"{Fore.BLACK}{Back.YELLOW}2da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) y su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.GREEN}] coincide con fila Y distrito reportado"
                                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                                consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)
                                break

                            elif (ubicacionEncontrada == 'no se encontró ubicación'):
                                # print(f"{Fore.BLACK}{Back.YELLOW}2da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.GREEN}con fila o distrito reportado")
                                pass

                        if cantResultConSimilitud == 0:
                            TO_PRINT = Fore.RED +"2da BUSQ: NINGÚN RESULTADO con ubigeoCorregido"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO CORREGIDO EN BD - 2da BÚSQUEDA'
                        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                # El siguiente condicional consultará en BD y corregirá de ser el caso si la empresa cometió el error
                # de colocar un ubigeo anterior o distinto que se obtiene dentro de la página de la RENIEC
                if(ubicacionEncontrada == 'no se encontró ubicación'):
                    cuatroPrimerosDigi = ubigeoDist[0:2]

                    mycursor.execute(
                        "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE ubigeo like '{}%'".format(cuatroPrimerosDigi))

                    try:

                        RESULTADOS_BD = mycursor.fetchall()
                        cantResultConSimilitud = 0
                        for RESULTADO_BD in RESULTADOS_BD:

                            ubicacionEncontrada = buscarUbicacionEnFila(RESULTADO_BD,textoFila, N_BUSQ='3ra BUSQ')
                            UBIGEO_BD = RESULTADO_BD[0]
                            DIST_BD = normalize(RESULTADO_BD[3])

                            if(ubicacionEncontrada == 'se encontró ubicación'):
                                cantResultConSimilitud = cantResultConSimilitud+1
                                TO_PRINT = f"{Fore.BLACK}{Back.GREEN}3ra BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) y su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.GREEN}] coincide con fila o distrito reportado"
                                PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                                consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)
                                break

                            elif (ubicacionEncontrada == 'no se encontró ubicación'):
                                # print(f"{Fore.BLACK}{Back.YELLOW}3da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.GREEN}con fila o distrito reportado")
                                pass


                        if cantResultConSimilitud == 0:
                            TO_PRINT = Fore.RED +"3ra BUSQ: NINGÚN RESULTADO con ubigeoCorregido"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO CORREGIDO EN BD - 3ra BÚSQUEDA'
                        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                # inicio: código aumentado 4/05/2023 =====================
                # El siguiente condicional consultará en BD y corregirá de ser el caso si la empresa cometió el error
                # de no reportar el ubigeo y solo el nomrbe de distrito, lo que podría resultar en obtener varios ubigeos con ese nombre de distrito
                if(ubicacionEncontrada == 'no se encontró ubicación'):
                    # dosPrimerosDigitos = ubigeoDist

                    mycursor.execute(
                        "SELECT ubigeo,departamento,provincia,distrito FROM disponibilidad_comercial WHERE distrito like '{}'".format(textoFila))

                    try:

                        RESULTADOS_BD = mycursor.fetchall()

                        if len(RESULTADOS_BD) == 1: #solo buscamos un único resultado
                        
                            RESULTADO_BD = RESULTADOS_BD[0]
                            UBIGEO_BD = RESULTADO_BD[0] #obtenemos el ubigeo del primer elemento
                            DIST_BD = normalize(RESULTADO_BD[3]) #obtenemos el distrito de la tercera posicicón
                        
                            TO_PRINT = f"{Fore.BLACK}{Back.YELLOW}4ta BUSQ: {Back.BLACK}{Fore.GREEN}se encontró fila o distrito reportado en BD (DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.GREEN}]) y se agregó el ubigeo encontrado (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}])"
                            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
                            ubicacionEncontrada == 'se encontró ubicación'
                            consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)

                        else:
                            ubicacionEncontrada == 'no se encontró ubicación'
                            # TO_PRINT = f"{Fore.BLACK}{Back.YELLOW}4ta BUSQ: {Back.BLACK}{Fore.WHITE}no se encontró fila o distrito reportado ({Fore.MAGENTA}{textoFila}{Fore.WHITE}))"
                            pass
                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ EL DISTRITO EN BD - 4ta BÚSQUEDA'
                        PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)

                # fin: código aumentado 4/05/2023 =====================



            if ubicacionEncontrada['ubigeo'] != 'NO SE ENCONTRÓ UBIGEO DE 6 CIFRAS':

                encontrarUbigeoYGuardarCodigoURL(ubicacionEncontrada)

    procesarCadaUbicacionEncontrada(arrayUbicacionesEncontradas) #DESCOMENTAR

    TO_PRINT = f'{Fore.BLUE}********* BUSQ UBICACIONES Y ALMACENAR INFO TARIFARIA (codURL:{Fore.YELLOW}{codURL}{Fore.BLUE}) EN BD - FIN ********\n'
    PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
    
    
    # FIN: BUSCAR CADA UBICACIÓN HALLADA Y GUARDARLA EN BD ============================================





# ===============================================================================================================


def iterarRegistrosDeBaseNacional():

    global razon_social
    global excelRowBDNacional
    global enlace_SIRT
    global EXCEL_BD_NACIONAL

    excel = openpyxl.load_workbook(f"C:/xampp/htdocs/data/fijo-nacional/{EXCEL_BD_NACIONAL}")
    registrosBaseNacional = excel.active
    registrosLength = registrosBaseNacional.max_row

    for row in range(registrosLength-1):
    # for row in range(2,10):
    # for row in range(230, registrosLength-1): #Obviamos telef y claro
    # for row in range(209, 211):
    # for row in range(376, 379):
    # for row in range(1110, registrosLength-1):
        excelRowBDNacional = row+2
        enlace_SIRT = registrosBaseNacional.cell(row=excelRowBDNacional, column=18).value

        razon_social = registrosBaseNacional.cell(row=excelRowBDNacional, column=1).value
        razon_social = re.sub('(^(\n|\t| )+)|((\n|\t| )+$)','',f"{razon_social}")
        razon_social = re.sub('\n+','',f"{razon_social}")
        razon_social = re.sub('[-\n\t&.()]* *','',razon_social)
        razon_social = normalize(razon_social)

        tecnologia_plan = registrosBaseNacional.cell(row=excelRowBDNacional, column=3).value #la columna 3 almacena tecnologia del plan
        tecnologia_plan = normalize(tecnologia_plan)

        #===================================

        excelIdlblServicio = registrosBaseNacional.cell(row=excelRowBDNacional, column= 17).value
        excelIdlblServicio = normalize(excelIdlblServicio)

        excellblDValPlan = registrosBaseNacional.cell(row=excelRowBDNacional, column= 6).value
        excellblDValPlan = normalize(excellblDValPlan)
        excellblDVelMaxInt = registrosBaseNacional.cell(row=excelRowBDNacional, column= 7).value
        excellblDVelMaxInt = normalize(excellblDVelMaxInt)
        excellblTecVelMax = registrosBaseNacional.cell(row=excelRowBDNacional, column= 3).value
        excellblTecVelMax = normalize(excellblTecVelMax)

        #===================================


        if(enlace_SIRT):
            codURL = re.search("[0-9]+$",enlace_SIRT)[0]
            baseURL = re.sub(codURL,"",enlace_SIRT)
            imprimirLineaEnCMD(character="-", sizePercent=.95, coloramaStyle=Fore.YELLOW )
            TO_PRINT = f'{Fore.WHITE}[ExcelRow: {Fore.YELLOW}{excelRowBDNacional}{Fore.WHITE}] emp_RSocial: {Fore.YELLOW}{razon_social}\n{Fore.WHITE}{baseURL}{Fore.YELLOW}{codURL}'
            PRINT_AND_SAVE_MESSAGES_IN_EXCEL(TO_PRINT)
            imprimirLineaEnCMD(character="-", sizePercent=.95, coloramaStyle=Fore.YELLOW )



            extraerUbigeoYDistDeInfoTarifariaReportadaYAlmacenarEnBase(
                # enlace_SIRT, razon_social, str(tecnologia_plan),excelIdlblServicio,excelidModalidad,excellblDValPlan,excellblDVelMaxInt,excellblTecVelMax
                enlace_SIRT, razon_social, str(tecnologia_plan),
                excelIdlblServicio,
                
                excellblDValPlan,
                excellblDVelMaxInt,
                
                excellblTecVelMax
            )

    excel.close()

iterarRegistrosDeBaseNacional()

CMDMessagesExcel.close()


# # FIN: ============================ DISPONIBILIDAD COMERCIAL ================================
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


from create_excel_from_db import crearExcelAPartirDeTablaMySQL

crearExcelAPartirDeTablaMySQL(
    dataBaseName='python_checa_nacional',
    tableName='disponibilidad_comercial',
    excelName='DISPO COMERCIAL DISTRITAL'
    )


from dispo_comercial_depa_prov_dist import armarExcelDeDispoComercial

armarExcelDeDispoComercial()

# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::



# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
#INICIO: crear Excel para todos los distritos con todos los atributos a partir de la tabla disponibilidad_mas_atributos

def completar_distritos_sin_dispo():

    excel = openpyxl.load_workbook(RUTA_EXCEL_DISTRITOS)
    distritosSheet = excel.active
    registrosLength = distritosSheet.max_row
    
    mycursor = mydb.cursor(buffered=True)

    #========================================
    valuesText = ''

    for row in range(registrosLength-1):
        ubigExcel = distritosSheet.cell(row=row+2, column=4).value
        mycursor.execute(f"SELECT * FROM disponibilidad_mas_atributos WHERE ubigeo = {ubigExcel}")
        RESULTADO_BD = mycursor.fetchone()

        if RESULTADO_BD:
            pass
        else:
            valuesText = valuesText + "('{}','{}','{}','{}','{}','{}','{}','{}','{}','{}','{}','{}','{}'),".format(
                distritosSheet.cell(row=row+2, column=1).value,
                distritosSheet.cell(row=row+2, column=2).value,
                distritosSheet.cell(row=row+2, column=3).value,
                ubigExcel,
                '',
                '',
                '',
                '',

                '',
                '',
                '',
                '',
                ''
            )
    
    #========================================

    try:
        mycursor.execute(
            '''
                INSERT INTO disponibilidad_mas_atributos 
                (
                    departamento, provincia, distrito, ubigeo, 
                    codURL, codSIRT, 
                    razon_social, idModalidad, IdlblServicio, 
                    lblDValPlan, lblDVelMaxInt, lblINTValPlan, lblTecVelMax
                )        
                VALUES {}
            '''.format(valuesText[0:-1]) #Tomamos todo el texto, mas no la última coma (,)
        )
        mydb.commit()
    except:
        print("Supuesto Error al aumentar distritos sin disponibilidad \nPosiblemente todos los distritos tenían disponibilidad")    

    excel.close()

# completar_distritos_sin_dispo()


# fechaExcelBDNacional = re.sub("[^0-9-]","",EXCEL_BD_NACIONAL)

# crearExcelAPartirDeTablaMySQL(
#     dataBaseName='python_checa_nacional',
#     tableName='disponibilidad_mas_atributos',
#     excelName=f'Z-DISP COMER DISTRITAL + ATRIBUTOS/DISP COMER + atributos {fechaExcelBDNacional}'
#     )

#FIN: crear Excel para todos los distritos con todos los atributos a partir de la tabla disponibilidad_mas_atributos
# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::






# ::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = f"TIEMPO DE EJECUCIÓN:\n \t{cantSegundos} segundos\n \t{cantMinutos} minutos"
print(Fore.CYAN + mensaje)

imprimirTextoNotorioEnCMD(" FIN DEL PROGRAMA ")
