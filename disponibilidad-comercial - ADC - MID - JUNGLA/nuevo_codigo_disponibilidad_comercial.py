import mysql.connector
import pandas as pd
import requests
import time
from bs4 import BeautifulSoup
import re
import sys
import os
from timeit import default_timer
from colorama import init, Fore, Style

# Inicializar colores en consola
init(autoreset=True)

# =============================================================================
# 1. CLASE PARA LOGS (DUAL OUTPUT: Consola + Archivo)
# =============================================================================
class DualOutput:
    def __init__(self, filename):
        self.terminal = sys.stdout
        self.log = open(filename, "a", encoding="utf-8")

    def write(self, message):
        self.terminal.write(message)
        self.log.write(message)

    def flush(self):
        self.terminal.flush()
        self.log.flush()

# Redirigir la salida
sys.stdout = DualOutput("salida_limpia_sirt.log")

# =============================================================================
# 2. CONFIGURACIÓN Y CONEXIÓN A BASE DE DATOS
# =============================================================================
DB_NAME = "PYTHON_CHECA_NACIONAL"
RUTA_EXCEL_DISTRITOS = "C:/xampp/htdocs/cobertura/DISTRITOS.xlsx"
EXCEL_BD_NACIONAL = "C:/xampp/htdocs/data/fijo-nacional/CHECATUPLAN FIJO NACIONAL 2026-08-19.xlsx" # Ajusta el nombre real

def obtener_conexion():
    """Crea la BD si no existe y retorna la conexión."""
    conexion_base = mysql.connector.connect(
        host="localhost",
        user="root",
        password=""
    )
    cursor = conexion_base.cursor()
    cursor.execute(f'CREATE DATABASE IF NOT EXISTS {DB_NAME}')
    cursor.close()
    conexion_base.close()

    return mysql.connector.connect(
        host="localhost",
        user="root",
        password="",
        database=DB_NAME
    )

def preparar_tablas(conexion):
    """Crea la tabla principal con la estructura limpia."""
    cursor = conexion.cursor()
    # Aquí puedes ajustar las columnas según tu modelo final
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS disponibilidad_comercial_v2 (
            id INT AUTO_INCREMENT PRIMARY KEY,
            departamento VARCHAR(100),
            provincia VARCHAR(125),
            distrito VARCHAR(255),
            ubigeo VARCHAR(10),
            codURL VARCHAR(15),
            codSIRT VARCHAR(50),
            razon_social VARCHAR(500),
            tecnologia VARCHAR(100),
            idModalidad VARCHAR(10),
            IdlblServicio VARCHAR(100)
        );
    ''')
    conexion.commit()
    cursor.close()

# =============================================================================
# 3. CARGA DEL MAESTRO DE UBIGEOS (LA FUENTE DE LA VERDAD)
# =============================================================================
def cargar_maestro_ubigeos(ruta_excel):
    """
    Carga el excel de distritos oficiales en un DataFrame de Pandas.
    Nos servirá para validar las reglas A, B, C y D al instante.
    """
    print(Fore.CYAN + "Cargando Maestro de Ubigeos oficial...")
    try:
        df_maestro = pd.read_excel(ruta_excel)
        
        # ¡EL TRUCO MÁGICO!: Renombramos las primeras 4 columnas a la fuerza
        # basándonos en su posición (0, 1, 2, 3) igual que en tu código antiguo.
        # Así no importa si en el Excel dice "Ubigeo", "ubigeo" o "UBIGEO  ".
        df_maestro.rename(columns={
            df_maestro.columns[0]: 'DEPARTAMENTO',
            df_maestro.columns[1]: 'PROVINCIA',
            df_maestro.columns[2]: 'DISTRITO',
            df_maestro.columns[3]: 'UBIGEO'
        }, inplace=True)

        # Asegurarnos de que el ubigeo sea string de 6 dígitos
        df_maestro['UBIGEO'] = df_maestro['UBIGEO'].astype(str).str.zfill(6) 
        
        # Estandarizamos los textos para cruzar sin errores (mayúsculas, sin espacios extra)
        df_maestro['DEPARTAMENTO'] = df_maestro['DEPARTAMENTO'].str.upper().str.strip()
        df_maestro['PROVINCIA'] = df_maestro['PROVINCIA'].str.upper().str.strip()
        df_maestro['DISTRITO'] = df_maestro['DISTRITO'].str.upper().str.strip()
        
        print(Fore.GREEN + "Maestro de Ubigeos cargado correctamente.")
        return df_maestro
    except Exception as e:
        print(Fore.RED + f"Error al cargar el Excel de distritos: {e}")
        sys.exit()

# Variables Globales inicializadas
conexion_db = obtener_conexion()
preparar_tablas(conexion_db)
MAESTRO_UBIGEOS = cargar_maestro_ubigeos(RUTA_EXCEL_DISTRITOS)

def normalizar_texto(texto):
    """Función rápida para quitar tildes, limpiar strings y espacios dobles."""
    if not isinstance(texto, str):
        return ""
    texto = str(texto).upper().strip()
    
    # ¡NUEVO!: Eliminar múltiples espacios en blanco seguidos (ej: "LIMA    LIMA" -> "LIMA LIMA")
    texto = re.sub(r'\s+', ' ', texto)
    
    reemplazos = (("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"))
    for a, b in reemplazos:
        texto = texto.replace(a, b)
    return texto

# =============================================================================
# 4. MOTOR DE VALIDACIÓN ESTRICTA (REGLAS A, B, C y D)
# =============================================================================

def validar_ubicacion(dep, prov, dist, ubigeo):
    """
    Evalúa la ubicación extraída de las tablas HTML según las reglas estrictas de negocio.
    Retorna un diccionario con el estado de validación y los datos oficiales listos para BD.
    """
    # 1. Normalizar parámetros de entrada
    dep = normalizar_texto(dep) if dep else None
    prov = normalizar_texto(prov) if prov else None
    dist = normalizar_texto(dist) if dist else None
    
    # Asegurar que el ubigeo sea texto y tenga 6 dígitos si existe
    if ubigeo and str(ubigeo).strip() != "" and str(ubigeo).lower() != "nan":
        # Extraemos solo números en caso de que venga sucio
        solo_numeros = re.sub(r'[^0-9]', '', str(ubigeo))
        ubigeo = solo_numeros.zfill(6) if len(solo_numeros) >= 5 else None
    else:
        ubigeo = None

    global MAESTRO_UBIGEOS
    
    # --- REGLA A: Todo está presente. Validar que la combinación sea exacta. ---
    if dep and prov and dist and ubigeo:
        match = MAESTRO_UBIGEOS[
            (MAESTRO_UBIGEOS['UBIGEO'] == ubigeo) & 
            (MAESTRO_UBIGEOS['DEPARTAMENTO'] == dep) & 
            (MAESTRO_UBIGEOS['PROVINCIA'] == prov) & 
            (MAESTRO_UBIGEOS['DISTRITO'] == dist)
        ]
        if not match.empty:
            return {"valido": True, "regla": "A", "ubigeo": ubigeo, "dep": dep, "prov": prov, "dist": dist}
        else:
            return {"valido": False, "regla": "A", "motivo": f"La combinación reportada no cuadra con el Ubigeo {ubigeo}."}

    # --- REGLA B: Solo tenemos UBIGEO. ---
    if ubigeo and not dep and not prov and not dist:
        match = MAESTRO_UBIGEOS[MAESTRO_UBIGEOS['UBIGEO'] == ubigeo]
        if not match.empty:
            return {
                "valido": True, 
                "regla": "B", 
                "ubigeo": ubigeo, 
                "dep": match.iloc[0]['DEPARTAMENTO'], 
                "prov": match.iloc[0]['PROVINCIA'], 
                "dist": match.iloc[0]['DISTRITO']
            }
        else:
            return {"valido": False, "regla": "B", "motivo": f"El Ubigeo {ubigeo} no existe en la base oficial."}

    # --- REGLA C: Tenemos DEP, PROV, DIST, pero NO UBIGEO. ---
    if dep and prov and dist and not ubigeo:
        match = MAESTRO_UBIGEOS[
            (MAESTRO_UBIGEOS['DEPARTAMENTO'] == dep) & 
            (MAESTRO_UBIGEOS['PROVINCIA'] == prov) & 
            (MAESTRO_UBIGEOS['DISTRITO'] == dist)
        ]
        if not match.empty:
            return {
                "valido": True, 
                "regla": "C", 
                "ubigeo": match.iloc[0]['UBIGEO'], 
                "dep": dep, 
                "prov": prov, 
                "dist": dist
            }
        else:
            return {"valido": False, "regla": "C", "motivo": f"El lugar {dep}-{prov}-{dist} no existe o está mal escrito."}

    # --- REGLA D: Casos incompletos con UBIGEO ---
    if ubigeo:
        # D.1: Tenemos DISTRITO y UBIGEO (SI VA)
        if dist and not dep and not prov:
            match = MAESTRO_UBIGEOS[
                (MAESTRO_UBIGEOS['UBIGEO'] == ubigeo) & 
                (MAESTRO_UBIGEOS['DISTRITO'] == dist)
            ]
            if not match.empty:
                return {
                    "valido": True, 
                    "regla": "D_DIST", 
                    "ubigeo": ubigeo, 
                    "dep": match.iloc[0]['DEPARTAMENTO'], 
                    "prov": match.iloc[0]['PROVINCIA'], 
                    "dist": dist
                }
            else:
                return {"valido": False, "regla": "D_DIST", "motivo": f"El Ubigeo {ubigeo} no pertenece al distrito {dist}."}
        
        # D.2 y D.3: Tenemos DEP y UBIGEO / PROV y UBIGEO (NO VA)
        if dep or prov:
            return {"valido": False, "regla": "D_RECHAZO", "motivo": "REGLA D: Reportar Ubigeo junto con solo Dep o Prov es inválido."}

    # Si cae aquí, es un escenario donde no mandaron nada útil
    return {"valido": False, "regla": "DESCONOCIDA", "motivo": "Datos insuficientes (Falta ubigeo y faltan datos de lugar)."}

# =============================================================================
# 5. FUNCIONES DE WEB SCRAPING (EXTRACCIÓN DE SIRT Y TABLAS)
# =============================================================================

def procesar_tablas_html(soup):
    """
    Busca todas las tablas en las restricciones y características de la ficha, 
    identifica las columnas dinámicamente y evalúa fila por fila.
    """
    ubicaciones_validas = []
    
    # OSIPTEL a veces pone la dispo en Restricciones y a veces en Características
    divs_a_buscar = [soup.find('div', id='IdHtmRestricc'), soup.find('div', id='IdHtmCaracte')]
    
    for div in divs_a_buscar:
        if not div: 
            continue
            
        tablas = div.find_all('table')
        
        for tabla in tablas:
            filas = tabla.find_all('tr')
            if not filas:
                continue
                
            idx_dep, idx_prov, idx_dist, idx_ubi = -1, -1, -1, -1
            fila_datos_inicio = 1
            
            # Buscar encabezados en las primeras 3 filas (por si hay títulos combinados)
            for row_idx in range(min(3, len(filas))):
                celdas = filas[row_idx].find_all(['th', 'td'])
                textos = [normalizar_texto(c.get_text()) for c in celdas]
                
                for i, header in enumerate(textos):
                    if 'DEPARTAMENTO' in header: idx_dep = i
                    elif 'PROVINCIA' in header: idx_prov = i
                    elif 'DISTRITO' in header: idx_dist = i
                    elif 'UBIGEO' in header: idx_ubi = i
                    
                # Si encontró al menos una columna clave, dejamos de buscar encabezados
                if max(idx_dep, idx_prov, idx_dist, idx_ubi) != -1:
                    fila_datos_inicio = row_idx + 1
                    break
                    
            # Si la tabla definitivamente no tiene estas columnas, pasamos a la siguiente
            if max(idx_dep, idx_prov, idx_dist, idx_ubi) == -1:
                continue
                
            # Iterar sobre las filas de datos reales
            for fila in filas[fila_datos_inicio:]:
                celdas = fila.find_all('td')
                if not celdas: 
                    continue
                
                # Extraer valores según las posiciones encontradas
                dep_val = normalizar_texto(celdas[idx_dep].get_text()) if idx_dep != -1 and idx_dep < len(celdas) else None
                prov_val = normalizar_texto(celdas[idx_prov].get_text()) if idx_prov != -1 and idx_prov < len(celdas) else None
                dist_val = normalizar_texto(celdas[idx_dist].get_text()) if idx_dist != -1 and idx_dist < len(celdas) else None
                
                ubi_val = None
                if idx_ubi != -1 and idx_ubi < len(celdas):
                    ubi_val = celdas[idx_ubi].get_text().strip()
                else:
                    # Truco: Si no hay columna de ubigeo, intentamos pescarlo con Regex en toda la fila
                    match_ubi = re.search(r'\b[0-9]{5,6}\b', fila.get_text())
                    if match_ubi:
                        ubi_val = match_ubi.group(0)
                
                # Pasar por la ADUANA (Motor de validación de la PARTE 2)
                resultado = validar_ubicacion(dep_val, prov_val, dist_val, ubi_val)
                
                if resultado['valido']:
                    # Evitar duplicados exactos en la misma ficha
                    if resultado not in ubicaciones_validas:
                        ubicaciones_validas.append(resultado)
                else:
                    # Descomenta la siguiente línea si quieres ver en consola POR QUÉ se rechaza un distrito
                    # print(Fore.RED + f"   [X] Rechazado ({resultado['regla']}): {resultado['motivo']}")
                    pass

        # Si ya encontramos datos válidos en un DIV, no necesitamos rebuscar en el otro
        if len(ubicaciones_validas) > 0:
            break
            
    return ubicaciones_validas


def extraer_datos_ficha_sirt(page_url, datos_excel):
    """
    Ingresa a la URL, extrae la cabecera y ejecuta la lectura de tablas.
    Incluye REINTENTOS por si el servidor de OSIPTEL se pone lento.
    """
    for intento in range(3): # Intentará hasta 3 veces antes de rendirse
        try:
            # Subimos el timeout a 20 segundos para darle respiro a OSIPTEL
            resultado = requests.get(page_url, timeout=20) 
            soup = BeautifulSoup(resultado.text, 'lxml')
            
            # 1. Extracción de Modalidad
            try:
                idModalidad = normalizar_texto(soup.find('span', id='idModalidad').text)
                if 'EMPRESARIAL' in idModalidad or 'COMERCIAL' in idModalidad: 
                    idModalidad = 'E'
                elif 'RESIDENCIAL' in idModalidad: 
                    idModalidad = 'R'
                else: 
                    idModalidad = 'A'
            except:
                idModalidad = 'NOT_FOUND'

            # 2. Extracción de Servicio
            try:
                servicios_raw = normalizar_texto(soup.find('span', id='IdlblServicio').text)
                servicios = []
                if 'CABLE' in servicios_raw: servicios.append('TV')
                if 'INTERNET' in servicios_raw: servicios.append('IF')
                if 'TELEFONIA FIJA' in servicios_raw: servicios.append('TF')
                IdlblServicio = "+".join(servicios) if servicios else 'NOT_FOUND'
            except:
                IdlblServicio = datos_excel.get('excelIdlblServicio', 'NOT_FOUND')

            # 3. Código SIRT
            try:
                codSIRT = soup.find('span', id='IdlblCodigo').text.strip()
            except:
                codSIRT = "NOT_FOUND"

            # Armar diccionario principal de la tarifa
            datos_ficha = {
                "codURL": re.search(r'[0-9]+$', page_url).group(0) if re.search(r'[0-9]+$', page_url) else "",
                "codSIRT": codSIRT,
                "idModalidad": idModalidad,
                "IdlblServicio": IdlblServicio
            }
            
            # 4. ¡TRUCO STARLINK!
            rz_social = datos_excel.get('razon_social', '')
            if re.search(r"STAR.?LINK", rz_social):
                ubicaciones_procesadas = [
                    {"valido": True, "regla": "STARLINK_ALL", "ubigeo": u, "dep": dp, "prov": pv, "dist": di}
                    for u, dp, pv, di in zip(MAESTRO_UBIGEOS['UBIGEO'], MAESTRO_UBIGEOS['DEPARTAMENTO'], MAESTRO_UBIGEOS['PROVINCIA'], MAESTRO_UBIGEOS['DISTRITO'])
                ]
            else:
                ubicaciones_procesadas = procesar_tablas_html(soup)
            
            return datos_ficha, ubicaciones_procesadas
            
        except requests.exceptions.ReadTimeout:
            print(Fore.YELLOW + f" [~] OSIPTEL lento. Reintentando ({intento+1}/3): {page_url}")
            time.sleep(3) # Pausamos 3 segundos para dejar que el servidor respire
            
        except Exception as e:
            print(Fore.RED + f"Error al raspar la URL {page_url} -> Detalle: {e}")
            return None, []
            
    # Si llegó hasta aquí, falló las 3 veces
    print(Fore.RED + f" [X] Servidor caído definitivamente después de 3 intentos para: {page_url}")
    return None, []
    
    # =============================================================================
# 6. INSERCIÓN EN BASE DE DATOS
# =============================================================================

def guardar_ubicaciones_en_bd(conexion, datos_excel, datos_ficha, ubicaciones_validas):
    """
    Recibe la información general (del Excel y la cabecera de la ficha) y la lista
    de ubicaciones previamente validadas por el motor, y las inserta en la tabla final.
    """
    if not ubicaciones_validas:
        # print(Fore.YELLOW + f" [!] No se encontraron ubicaciones válidas para URL: {datos_ficha.get('codURL', 'N/A')}")
        return 0

    cursor = conexion.cursor()
    
    # Preparamos el query para insertar en nuestra nueva tabla
    consulta_sql = """
        INSERT INTO disponibilidad_comercial_v2 (
            departamento, provincia, distrito, ubigeo, 
            codURL, codSIRT, razon_social, tecnologia, 
            idModalidad, IdlblServicio
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """
    
    valores_a_insertar = []
    
    for ubi in ubicaciones_validas:
        valores_a_insertar.append((
            ubi['dep'],
            ubi['prov'],
            ubi['dist'],
            ubi['ubigeo'],
            datos_ficha['codURL'],
            datos_ficha['codSIRT'],
            datos_excel['razon_social'],
            datos_excel['tecnologia'],
            datos_ficha['idModalidad'],
            datos_ficha['IdlblServicio']
        ))
    
    try:
        # Usamos executemany para hacer la inserción en bloque (mucho más rápido)
        cursor.executemany(consulta_sql, valores_a_insertar)
        conexion.commit()
        
        # Opcional: Mostrar un resumen de éxito en la consola
        print(Fore.GREEN + f" [✓] {len(valores_a_insertar)} ubicaciones validadas y guardadas para codURL {datos_ficha['codURL']}")
        return len(valores_a_insertar)
        
    except Exception as e:
        conexion.rollback()
        print(Fore.RED + f" [X] Error al insertar en BD para codURL {datos_ficha.get('codURL', 'N/A')} -> {e}")
        return 0
    finally:
        cursor.close()
        
# =============================================================================
# 7. BUCLE PRINCIPAL Y MULTITHREADING (PARALELISMO SEGURO)
# =============================================================================
import openpyxl
import concurrent.futures

def worker_scraping(tarea):
    """
    Función que ejecutan los hilos (workers) en paralelo.
    SOLO raspa la web y valida datos. NO toca la base de datos para evitar choques.
    """
    row, enlace_SIRT, datos_excel = tarea
    datos_ficha, ubicaciones_validadas = extraer_datos_ficha_sirt(enlace_SIRT, datos_excel)
    
    return {
        "row": row,
        "enlace_SIRT": enlace_SIRT,
        "datos_excel": datos_excel,
        "datos_ficha": datos_ficha,
        "ubicaciones_validadas": ubicaciones_validadas
    }

def procesar_base_nacional():
    print(Fore.CYAN + "\n" + "="*50)
    print(Fore.CYAN + " INICIANDO PROCESO MASIVO PARALELO V2 ")
    print(Fore.CYAN + "="*50 + "\n")
    
    START_TIME = default_timer()
    tarifas_rechazadas = []
    tareas = []
    
    try:
        excel = openpyxl.load_workbook(EXCEL_BD_NACIONAL, read_only=True)
        registrosBaseNacional = excel.active
    except Exception as e:
        print(Fore.RED + f"Error al abrir el Excel Nacional: {e}")
        return

    print(Fore.CYAN + "Leyendo el Excel y preparando las tareas (Modo Turbo)...")
    
    # 1. Recolectar todas las tareas usando iter_rows (Lee las 6000 filas en 1 segundo)
    row_num = 2
    for fila in registrosBaseNacional.iter_rows(min_row=2, values_only=True):
        # Los índices en programación empiezan en 0.
        # Col 1 (Razón Social) -> fila[0]
        # Col 3 (Tecnología) -> fila[2]
        # Col 17 (Servicio) -> fila[16]
        # Col 18 (URL) -> fila[17]
        
        try:
            enlace_SIRT = fila[17]
        except IndexError:
            enlace_SIRT = None
            
        if not enlace_SIRT or not str(enlace_SIRT).startswith('http'):
            row_num += 1
            continue 
            
        datos_excel = {
            "razon_social": normalizar_texto(str(fila[0]) if len(fila) > 0 else ""),
            "tecnologia": normalizar_texto(str(fila[2]) if len(fila) > 2 else ""),
            "excelIdlblServicio": normalizar_texto(str(fila[16]) if len(fila) > 16 else "")
        }
        
        tareas.append((row_num, enlace_SIRT, datos_excel))
        row_num += 1
        
    excel.close()

    print(Fore.GREEN + f"¡Se prepararon {len(tareas)} enlaces al instante!\n")

    # 2. ¡MAGIA EN PARALELO!
    MAX_HILOS = 5
    
    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_HILOS) as executor:
        futuros = [executor.submit(worker_scraping, t) for t in tareas]
        
        for futuro in concurrent.futures.as_completed(futuros):
            resultado = futuro.result()
            
            row = resultado["row"]
            datos_excel = resultado["datos_excel"]
            enlace_SIRT = resultado["enlace_SIRT"]
            datos_ficha = resultado["datos_ficha"]
            ubicaciones_validadas = resultado["ubicaciones_validadas"]
            
            print(Fore.YELLOW + "-"*60)
            print(Fore.WHITE + f"[Fila Excel: {row}] Procesando: {datos_excel['razon_social']}")
            print(Fore.CYAN + f"URL: {enlace_SIRT}")
            
            # El Hilo Principal (Jefe) guarda en BD de forma segura
            if datos_ficha and ubicaciones_validadas:
                guardar_ubicaciones_en_bd(conexion_db, datos_excel, datos_ficha, ubicaciones_validadas)
            else:
                print(Fore.RED + f" [!] Cero ubicaciones válidas extraídas (Se enviará al reporte de rechazados)")
                cod_sirt = datos_ficha.get('codSIRT', 'ERROR_LECTURA_HTML') if datos_ficha else 'ERROR_LECTURA_HTML'
                tarifas_rechazadas.append({
                    "Empresa Operadora": datos_excel['razon_social'],
                    "Codigo Tarifa (SIRT)": cod_sirt,
                    "Enlace": enlace_SIRT
                })

    if conexion_db.is_connected():
        conexion_db.close()
        
    # =====================================================================
    # EXPORTACIÓN 1: Generar el Excel de Rechazados si hubo fallas
    # =====================================================================
    if len(tarifas_rechazadas) > 0:
        print(Fore.YELLOW + f"\nGenerando reporte de {len(tarifas_rechazadas)} tarifas sin ubicaciones...")
        try:
            df_rechazados = pd.DataFrame(tarifas_rechazadas)
            nombre_excel_rechazados = "TARIFAS_RECHAZADAS_LOG.xlsx"
            df_rechazados.to_excel(nombre_excel_rechazados, index=False)
            print(Fore.GREEN + f" [✓] Excel de auditoría guardado como: {nombre_excel_rechazados}")
        except Exception as e:
            print(Fore.RED + f"Error al guardar el Excel de rechazados: {e}")

    # =====================================================================
    # EXPORTACIÓN 2: Generar el Excel EXACTO con el formato antiguo + TODOS
    # =====================================================================
    print(Fore.YELLOW + f"\nGenerando reporte final de disponibilidad agrupada (incluyendo niveles TODOS)...")
    try:
        conexion_pandas = obtener_conexion()
        query_exitosos = "SELECT departamento, provincia, distrito, ubigeo, razon_social, codURL FROM disponibilidad_comercial_v2"
        df_exitosos = pd.read_sql(query_exitosos, conexion_pandas)

        if not df_exitosos.empty:
            df_exitosos.rename(columns={'departamento': 'DEPARTAMENTO', 'provincia': 'PROVINCIA', 'distrito': 'DISTRITO', 'ubigeo': 'UBIGEO'}, inplace=True)
            df_exitosos['rz_limpia'] = df_exitosos['razon_social'].astype(str).str.replace(r'[\s\.]', '', regex=True)
            df_exitosos['INFO_SIRT'] = df_exitosos['rz_limpia'] + "|" + df_exitosos['codURL'].astype(str)

            # NIVEL 1: Distrital
            df_distrital = df_exitosos.groupby(['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'UBIGEO'])['INFO_SIRT'].apply(lambda x: '\n'.join(sorted(set(x)))).reset_index()

            # NIVEL 2: Provincial
            df_prov_temp = df_exitosos.copy()
            df_prov_temp['DISTRITO'] = 'TODOS'
            df_prov_temp['UBIGEO'] = df_prov_temp['UBIGEO'].str[:4] + 'XX'
            df_provincial = df_prov_temp.groupby(['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'UBIGEO'])['INFO_SIRT'].apply(lambda x: '\n'.join(sorted(set(x)))).reset_index()

            # NIVEL 3: Departamental
            df_dep_temp = df_exitosos.copy()
            df_dep_temp['PROVINCIA'] = 'TODOS'
            df_dep_temp['DISTRITO'] = 'TODOS'
            df_dep_temp['UBIGEO'] = df_dep_temp['UBIGEO'].str[:2] + 'XXXX'
            df_departamental = df_dep_temp.groupby(['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'UBIGEO'])['INFO_SIRT'].apply(lambda x: '\n'.join(sorted(set(x)))).reset_index()

            # NIVEL 4: Nacional
            df_nac_temp = df_exitosos.copy()
            df_nac_temp['DEPARTAMENTO'] = 'TODOS'
            df_nac_temp['PROVINCIA'] = 'TODOS'
            df_nac_temp['DISTRITO'] = 'TODOS'
            df_nac_temp['UBIGEO'] = 'XXXXXX'
            df_nacional = df_nac_temp.groupby(['DEPARTAMENTO', 'PROVINCIA', 'DISTRITO', 'UBIGEO'])['INFO_SIRT'].apply(lambda x: '\n'.join(sorted(set(x)))).reset_index()

            # Unir y Ordenar
            df_final = pd.concat([df_distrital, df_provincial, df_departamental, df_nacional], ignore_index=True)
            df_final.sort_values(by=['UBIGEO'], inplace=True)
            df_final.rename(columns={'INFO_SIRT': 'CODIGOS URL DE REGISTROS SIRT'}, inplace=True)

            nombre_excel_exitosos = "DISPO COMERCIAL -- RECOPILACION COMPLETA V2.xlsx"
            df_final.to_excel(nombre_excel_exitosos, index=False)
            print(Fore.GREEN + f" [✓] Excel principal (con filas TODOS) generado: {nombre_excel_exitosos}")
        else:
            print(Fore.YELLOW + " [!] No hay datos en la BD para generar el Excel de disponibilidad.")

        conexion_pandas.close()
    except Exception as e:
        import traceback
        traceback.print_exc()
        print(Fore.RED + f"Error al generar el Excel principal: {e}")
    # =====================================================================

# =============================================================================
# 8. EJECUCIÓN DEL SCRIPT
# =============================================================================
if __name__ == '__main__':
    procesar_base_nacional()