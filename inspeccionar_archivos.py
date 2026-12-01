import pandas as pd

archivos = ["Inventario_Farmacia.xlsx", "Ventas_Farmacia.xlsx"]

for nombre_archivo in archivos:
    print("=" * 60)
    print(f"ARCHIVO: {nombre_archivo}")
    xls = pd.ExcelFile(nombre_archivo)
    print("Hojas:", xls.sheet_names)

    for hoja in xls.sheet_names:
        df = pd.read_excel(nombre_archivo, sheet_name=hoja)
        print(f"\n--- Hoja: '{hoja}' | Filas: {len(df)} | Columnas: {len(df.columns)} ---")
        print("Nombres de columnas:", list(df.columns))
        print(df.head(3))