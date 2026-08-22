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

# INICIO: ========================= DISPONIBILIDAD COMERCIAL ================================

init(autoreset=True)

def imprimirLineaEnCMD(character, sizePercent, coloramaStyle):
    sizeColumsCMD = os.get_terminal_size().columns
    TO_PRINT = f"{coloramaStyle}{character*round(sizePercent*sizeColumsCMD)}"
    # print(TO_PRINT)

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



def reiniciarValoresDeDisponibilidad():

    mycursor = mydb.cursor(buffered=True)
    mycursor.execute(
        "DELETE FROM disponibilidad_comercial WHERE TRUE"
    )
    mydb.commit()

    excel = openpyxl.load_workbook("C:/xampp/htdocs/cobertura/DISTRITOS.xlsx")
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
            tecnologias
        FROM disponibilidad_comercial 
        
        WHERE ubigeo = {}
        """.format(ubigeoDist)
        )

    RESULTADO_BD = mycursor.fetchone()

    if(RESULTADO_BD):

        onlyCodigoURL = infoAGuardar["codURL"]
        TO_PRINT = f'BUSQ EN BD OK: [ubigeoDist: {Fore.MAGENTA}{ubigeoDist} :: {nombreDist}{Fore.WHITE}] - {Fore.BLUE}infoAGuardar: RazSocial|Tecno|{onlyCodigoURL}'
        # print(TO_PRINT)

        
        codigos_url_de_registros_sirt = RESULTADO_BD[0]
        codigos_de_tarifa_sirt = RESULTADO_BD[1]
        empresas_rz = RESULTADO_BD[2]
        cantidad_de_empresas = RESULTADO_BD[3]
        tecnologias = RESULTADO_BD[4]
        
        def agregarInfoYObtenerTextoNoRepetido(RESULT_BD,infoAGuardar):

            textoParaGuardarEnBD = f"{RESULT_BD}\n{infoAGuardar}"
            textoParaGuardarEnBD = re.sub("^ *\n* *", "", textoParaGuardarEnBD)
            textoParaGuardarEnBD = re.sub(" *\n* *$", "", textoParaGuardarEnBD)
            textoParaGuardarEnBD = re.sub("\n+", "\n", textoParaGuardarEnBD)
            
            listInfoNoRepetParaGuardarEnBD = list(set(textoParaGuardarEnBD.split("\n")))
            listInfoNoRepetParaGuardarEnBD.sort() #genera eliminación de caracteres si se elimina
            TextInfoNoRepetParaGuardarEnBD = "\n".join(listInfoNoRepetParaGuardarEnBD) 
            
            return TextInfoNoRepetParaGuardarEnBD
        
        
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
        print("No existe ubigeo en la lista oficial")










# ===============================================================================================================
# ===============================================================================================================


EXCEL_BD_NACIONAL = "CHECATUPLAN FIJO NACIONAL 2023-10-13.xlsx"



# ===============================================================================================================



def extraerUbigeoYDistDeInfoTarifariaReportadaYAlmacenarEnBase(page_url, razon_social, tecnologia_plan):

    arrayUbicacionesEncontradas = []

    codURL = re.search('[0-9]+$', page_url)[0]

    result = requests.get(page_url)
    soup = BeautifulSoup(result.text, 'lxml')

    spanLblCodigo = soup.find('span', id='IdlblCodigo')
    codSIRT = spanLblCodigo.text
    # razon_social = soup.find('span', id='IdlblEmpresa').text #Línea agregada para trabajar con la RZ del enlace
    razon_social = normalize(razon_social)
    infoAGuardar = {"codSIRT":codSIRT, "razon_social":razon_social, "tecnologia_plan":tecnologia_plan, "codURL":codURL}




    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::



    # INICIO: BUSCAR UBICACIONES EN TABLES EN RESTRICC =============================================

    def buscarTablesDeDispoQueIncluyanDepaMasProvYDist(tables):
        posiciones = {}
        intento = 'primer intento'
        for table in tables:

            tableToMayusc = table.text.upper()

            if re.match('(.|\n)*DISTRITO(.|\n)*', tableToMayusc):
                # primer intento para hallar las posiciones de los títulos de la tabla (ubigeo, depa, prov, dist...)
                intento = 'primer intento'

            if re.search('(.|\n)*(DISTRITO|[0-9]{5,10})(.|\n)*', tableToMayusc) :
                # print(Fore.MAGENTA + f'-- tableToMayusc: {tableToMayusc}')
                # print(Fore.GREEN +'************ <table> INICIO *************')

                rows = table.find_all('tr')
                # print(Fore.BLUE + f'-- rows: {rows}')

                for i in range(len(rows)):

                    columns = rows[i].find_all('td')
                    # print(Fore.MAGENTA + f'-- columns: {columns}')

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
                        for col in columns:
                            textoDeCol = procesarTextoYExtraerTextoDeCol(col)
                            arrayTextoDeColumnas.append(textoDeCol)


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

                    if intento == 'primer intento':
                        posiciones = encontrarPosicionesDeColumnaDeUbigeoDepaProvDist(columns)
                        # print(Fore.MAGENTA + f'1er intento buscando TITLES COLUMNS\n{posiciones}')

                        if (posiciones['posUbigeo'] != "NOT FOUND") | (posiciones['posDepa'] != "NOT FOUND") | (posiciones['posProv'] != "NOT FOUND") | (posiciones['posDist'] != "NOT FOUND"):
                            intento = 'intento terminado. Las posiciones fueron encontradas'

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

                    # imprimirLineaEnCMD(character="-", sizePercent=.4, coloramaStyle=Fore.WHITE )



                # print(Fore.GREEN +'************* <table> FIN **************')
                # print(Fore.MAGENTA + "La TABLE anterior incluía la PALABRA DISTRITO\n")
                # break  # posiblemente la búsqueda termina en la primera tabla, pero pueden haber más tablas



    if len(arrayUbicacionesEncontradas) == 0:
        # tablesRestricciones = soup.find('div', id='IdHtmRestricc').find_all('table')
        # buscarTablesDeDispoQueIncluyanDepaMasProvYDist( tablesRestricciones)




        #============================================================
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
                reSearchTextTable = re.search(textTable, textRestricciones, re.IGNORECASE)

                def sonTextosSucesivos(reSearchTexto1, reSearchTexto2, textRestricciones):

                    textoIntermedio = textRestricciones[reSearchTexto1.end() : reSearchTexto2.start()]
                    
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
            
        #============================================================




    # print(Fore.YELLOW + 'Después de BUSCAR Y PROCESAR TABLES EN RESTRICCIONES: \n-- arrayUbicacionesEncontradas: \n{}'
    #         .format(pprint.pformat(arrayUbicacionesEncontradas)))

    # FIN: BUSCAR UBICACIONES EN TABLES EN RESTRICC =================================================


    # :::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::


    

    # INICIO: BUSCAR CADA UBICACIÓN HALLADA Y GUARDARLA EN BD =========================================

    TO_PRINT = f'{Fore.BLUE}********* BUSQ UBICACIONES Y ALMACENAR INFO TARIFARIA (codURL:{Fore.YELLOW}{codURL}{Fore.BLUE}) EN BD - INICIO ********'
    # print(TO_PRINT)



    def procesarCadaUbicacionEncontrada(arrayUbicacionesEncontradas):

        for ubicacionEncontrada in arrayUbicacionesEncontradas:

            def encontrarUbigeoYGuardarCodigoURL(ubicacionEncontrada):
                ubigeoDist = ubicacionEncontrada['ubigeo']
                textoFila = normalize(ubicacionEncontrada['textoDeFila']).upper()
                infoAGuardar = ubicacionEncontrada['infoAGuardar']

                imprimirLineaEnCMD(character="-", sizePercent=.3, coloramaStyle=Fore.CYAN )

                TO_PRINT = f'{Fore.WHITE}ubigeoDist: {Fore.MAGENTA}{ubigeoDist} {Fore.WHITE}:: textoFila: {Fore.MAGENTA}{textoFila}{Fore.BLUE} - ALMACENAR INFO'
                # print(TO_PRINT)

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
                        DIST_BD = normalize(DIST_BD).upper()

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
                            # print(TO_PRINT)

                        elif (DIST_BD_noEspacios.find(textoCopiaNoEspacios) != -1):
                            TO_PRINT = f"{Fore.GREEN}[{N_BUSQ}][2] {Fore.WHITE}textoFila ({textoFila}) encontrado dentro de DIST_BD_noEspacios ({DIST_BD_noEspacios})"
                            # print(TO_PRINT)

                        elif resultBusqZSCaprox == 'Se encontró similitud DIST_BD ≈ textoFila':
                            TO_PRINT = f"{Fore.GREEN}[{N_BUSQ}][3] {Fore.WHITE}se encontró SIMILITUD ZSC entre DIST_BD({textoFila}) ≈ textoFila({textoFila})"
                            # print(TO_PRINT)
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
                                # print(TO_PRINT)
                                return 'se encontró ubicación'
                            else:
                                TO_PRINT = Fore.RED + f'BUSQ EXACTA FALLIDA de texto Corto (DIST_BD_noEspacios: {DIST_BD_noEspacios}) en textoFila ({textoFila})'
                                # print(TO_PRINT)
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
                        # print(TO_PRINT)
                        consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)

                    elif (ubicacionEncontrada == 'no se encontró ubicación'):
                        TO_PRINT = f"{'-'*5}\n{Fore.RED}1ra BUSQ:{Fore.GREEN} se encontró UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}] {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.WHITE}con textoFila [{Fore.MAGENTA}{textoFila}{Fore.WHITE}] reportado"
                        # print(TO_PRINT)
                        pass


                except:
                    TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO EN BD - 1ra BÚSQUEDA'
                    # print(TO_PRINT)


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

                            if(ubicacionEncontrada == 'se encontró ubicación'):
                                cantResultConSimilitud = cantResultConSimilitud+1
                                TO_PRINT = f"{Fore.BLACK}{Back.YELLOW}2da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) y su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.GREEN}] coincide con fila o distrito reportado"
                                # print(TO_PRINT)
                                consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)
                                break

                            elif (ubicacionEncontrada == 'no se encontró ubicación'):
                                # print(f"{Fore.BLACK}{Back.YELLOW}2da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.GREEN}con fila o distrito reportado")
                                pass

                        if cantResultConSimilitud == 0:
                            TO_PRINT = Fore.RED +"2da BUSQ: NINGÚN RESULTADO con ubigeoCorregido"
                            # print(TO_PRINT)

                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO CORREGIDO EN BD - 2da BÚSQUEDA'
                        # print(TO_PRINT)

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
                                # print(TO_PRINT)
                                consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)
                                break

                            elif (ubicacionEncontrada == 'no se encontró ubicación'):
                                # print(f"{Fore.BLACK}{Back.YELLOW}3da BUSQ: {Back.BLACK}{Fore.GREEN}se encontró ubigeoCorregido (UBIGEO_BD[{Fore.MAGENTA}{UBIGEO_BD}{Fore.GREEN}]) {Fore.RED}PERO su DIST_BD[{Fore.MAGENTA}{DIST_BD}{Fore.RED}] NO COINCIDE {Fore.GREEN}con fila o distrito reportado")
                                pass


                        if cantResultConSimilitud == 0:
                            TO_PRINT = Fore.RED +"3ra BUSQ: NINGÚN RESULTADO con ubigeoCorregido"
                            # print(TO_PRINT)

                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ UBIGEO CORREGIDO EN BD - 3ra BÚSQUEDA'
                        # print(TO_PRINT)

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
                            # print(TO_PRINT)
                            ubicacionEncontrada == 'se encontró ubicación'
                            consultarUbigeoEnBDyGuardarInfoDeRegSIRT(UBIGEO_BD, DIST_BD, infoAGuardar)

                        else:
                            ubicacionEncontrada == 'no se encontró ubicación'
                            # TO_PRINT = f"{Fore.BLACK}{Back.YELLOW}4ta BUSQ: {Back.BLACK}{Fore.WHITE}no se encontró fila o distrito reportado ({Fore.MAGENTA}{textoFila}{Fore.WHITE}))"
                            pass
                    except:
                        TO_PRINT = Fore.RED + 'ERROR: NO SE ENCONTRÓ EL DISTRITO EN BD - 4ta BÚSQUEDA'
                        # print(TO_PRINT)

                # fin: código aumentado 4/05/2023 =====================



            if ubicacionEncontrada['ubigeo'] != 'NO SE ENCONTRÓ UBIGEO DE 6 CIFRAS':

                encontrarUbigeoYGuardarCodigoURL(ubicacionEncontrada)

    procesarCadaUbicacionEncontrada(arrayUbicacionesEncontradas) #DESCOMENTAR

    TO_PRINT = f'{Fore.BLUE}********* BUSQ UBICACIONES Y ALMACENAR INFO TARIFARIA (codURL:{Fore.YELLOW}{codURL}{Fore.BLUE}) EN BD - FIN ********\n'
    # print(TO_PRINT)
    
    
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

    # for row in range(registrosLength-1):
    for row in range(0,7):
    # for row in range(230, registrosLength-1): #Obviamos telef y claro
    # for row in range(209, 211):
    # for row in range(376, 379):
    # for row in range(1110, registrosLength-1):
        excelRowBDNacional = row+2
        enlace_SIRT = registrosBaseNacional.cell(row=excelRowBDNacional, column=18).value

        razon_social = registrosBaseNacional.cell(row=excelRowBDNacional, column=1).value
        razon_social = re.sub('(^(\n|\t| )+)|((\n|\t| )+$)','',f"{razon_social}")
        razon_social = re.sub('\n+','',f"{razon_social}")
        tecnologia_plan = registrosBaseNacional.cell(row=excelRowBDNacional, column=3).value #la columna 3 almacena tecnologia del plan

        if(enlace_SIRT):
            codURL = re.search("[0-9]+$",enlace_SIRT)[0]
            baseURL = re.sub(codURL,"",enlace_SIRT)
            imprimirLineaEnCMD(character="-", sizePercent=.95, coloramaStyle=Fore.YELLOW )
            TO_PRINT = f'{Fore.WHITE}[ExcelRow: {Fore.YELLOW}{excelRowBDNacional}{Fore.WHITE}] emp_RSocial: {Fore.YELLOW}{razon_social}\n{Fore.WHITE}{baseURL}{Fore.YELLOW}{codURL}'
            # print(TO_PRINT)

            imprimirLineaEnCMD(character="-", sizePercent=.95, coloramaStyle=Fore.YELLOW )


            extraerUbigeoYDistDeInfoTarifariaReportadaYAlmacenarEnBase(enlace_SIRT, razon_social, str(tecnologia_plan))

    excel.close()

iterarRegistrosDeBaseNacional()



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
END_TIME = default_timer()
cantSegundos = str(round(END_TIME - START_TIME, 1))
cantMinutos = str(round((END_TIME - START_TIME)/60, 2))
mensaje = f"TIEMPO DE EJECUCIÓN:\n \t{cantSegundos} segundos\n \t{cantMinutos} minutos"
print(Fore.CYAN + mensaje)

imprimirTextoNotorioEnCMD(" FIN DEL PROGRAMA ")
