from create_excel_from_db import crearExcelAPartirDeTablaMySQL
import re

EXCEL_BD_NACIONAL = "CHECATUPLAN FIJO NACIONAL 2024-01-05.xlsx"


fechaExcelBDNacional = re.sub("[^0-9-]","",EXCEL_BD_NACIONAL)

crearExcelAPartirDeTablaMySQL(
    dataBaseName='python_checa_nacional',
    tableName='disponibilidad_mas_atributos',
    excelName=f'Z-DISP COMER DISTRITAL + ATRIBUTOS/DISP COMER + atributos {fechaExcelBDNacional}'
    )