import pandas as pd
import unicodedata

# Función para quitar tildes
def quitar_tildes(texto):
    if pd.isna(texto):
        return texto
    texto = str(texto).strip().upper()
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )

# Leer archivo
df = pd.read_excel("DISTRITOS.xlsx")

# Limpiar nombres de distrito
df["DISTRITO_LIMPIO"] = df["DISTRITO"].apply(quitar_tildes)

# Contar y ordenar
resultado = (
    df["DISTRITO_LIMPIO"]
    .value_counts()
    .reset_index()
)

resultado.columns = ["DISTRITO", "CANTIDAD"]

# Ordenar de mayor a menor
resultado = resultado.sort_values("CANTIDAD", ascending=False)

# Guardar resultado
resultado.to_excel("Conteo_Distritos.xlsx", index=False)

print(resultado)
print("\nArchivo generado: Conteo_Distritos.xlsx")