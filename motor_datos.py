import numpy as np
import pandas as pd


MESES_ES = {
    1: "Ene",
    2: "Feb",
    3: "Mar",
    4: "Abr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Ago",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dic",
}

MESES_LARGO_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}


def cargar_hojas_excel(archivo):
    nombre = archivo.name.lower() if hasattr(archivo, "name") else str(archivo).lower()
    if nombre.endswith(".csv"):
        return {"Principal": pd.read_csv(archivo)}
    elif nombre.endswith((".xlsx", ".xls")):
        xls = pd.ExcelFile(archivo)
        return {hoja: pd.read_excel(archivo, sheet_name=hoja) for hoja in xls.sheet_names}
    else:
        raise ValueError("Formato no soportado. Usa .xlsx, .xls o .csv")


def calcular_dias_ventana_ventas(df_ventas: pd.DataFrame | None) -> int:
    """Calcula los días reales cubiertos por el histórico de ventas según los meses/fechas presentes."""
    if df_ventas is None or df_ventas.empty:
        return 30
    v = df_ventas.copy()
    v.columns = [str(c).strip() for c in v.columns]
    if "Fecha" not in v.columns:
        return 30
    fechas = pd.to_datetime(v["Fecha"], errors="coerce").dropna()
    if fechas.empty:
        return 30
    dias_span = int((fechas.max() - fechas.min()).days) + 1
    n_meses = int(fechas.dt.to_period("M").nunique())
    return max(dias_span, n_meses * 30, 1)


def resumir_ventas(df_ventas: pd.DataFrame) -> pd.DataFrame:
    v = df_ventas.copy()
    v.columns = [str(c).strip() for c in v.columns]
    col_cant = "Cantidad" if "Cantidad" in v.columns else None
    if col_cant is None:
        return pd.DataFrame(columns=["ID_Producto", "Unidades_Vendidas"])

    v[col_cant] = pd.to_numeric(v[col_cant], errors="coerce").fillna(0)
    if "ID_Producto" in v.columns:
        out = v.groupby("ID_Producto", as_index=False)[col_cant].sum()
        out.rename(columns={col_cant: "Unidades_Vendidas"}, inplace=True)
        return out
    elif "Producto" in v.columns:
        out = v.groupby("Producto", as_index=False)[col_cant].sum()
        out.rename(columns={col_cant: "Unidades_Vendidas"}, inplace=True)
        return out
    return pd.DataFrame(columns=["ID_Producto", "Unidades_Vendidas"])


def ventas_mensuales(df_ventas: pd.DataFrame | None, max_meses: int | None = None) -> pd.DataFrame:
    """Agrupa las ventas únicamente por los meses existentes en la columna Fecha."""
    cols_salida = ["Mes_Corto", "Mes_Clave", "Mes_Titulo", "Total_COP", "Unidades"]
    if df_ventas is None or df_ventas.empty:
        return pd.DataFrame(columns=cols_salida)

    v = df_ventas.copy()
    v.columns = [str(c).strip() for c in v.columns]
    if "Fecha" not in v.columns:
        return pd.DataFrame(columns=cols_salida)

    v["Fecha"] = pd.to_datetime(v["Fecha"], errors="coerce")
    v = v.dropna(subset=["Fecha"])
    if v.empty:
        return pd.DataFrame(columns=cols_salida)

    v["Periodo"] = v["Fecha"].dt.to_period("M")

    if "Total_Venta_COP" in v.columns:
        v["Total_Venta_COP"] = pd.to_numeric(v["Total_Venta_COP"], errors="coerce").fillna(0.0)
    elif "Cantidad" in v.columns and "Precio_Unitario_COP" in v.columns:
        cant = pd.to_numeric(v["Cantidad"], errors="coerce").fillna(0.0)
        precio = pd.to_numeric(v["Precio_Unitario_COP"], errors="coerce").fillna(0.0)
        desc = pd.to_numeric(v["Descuento_COP"], errors="coerce").fillna(0.0) if "Descuento_COP" in v.columns else 0.0
        v["Total_Venta_COP"] = np.maximum(0.0, (cant * precio) - desc)
    else:
        v["Total_Venta_COP"] = 0.0

    v["Cantidad"] = pd.to_numeric(v.get("Cantidad", 0), errors="coerce").fillna(0)

    res = (
        v.groupby("Periodo", as_index=False)
        .agg(
            Total_COP=("Total_Venta_COP", "sum"),
            Unidades=("Cantidad", "sum"),
        )
        .sort_values("Periodo")
    )

    if max_meses is not None and max_meses > 0:
        res = res.tail(int(max_meses))

    res["Mes_Corto"] = res["Periodo"].dt.month.map(MESES_ES) + " " + res["Periodo"].dt.strftime("%y")
    res["Mes_Clave"] = res["Periodo"].dt.month.map(MESES_ES) + " " + res["Periodo"].dt.year.astype(str)
    res["Mes_Titulo"] = res["Periodo"].dt.month.map(MESES_LARGO_ES) + " " + res["Periodo"].dt.year.astype(str)
    return res[cols_salida].reset_index(drop=True)


def procesar_datos_farmacia(
    df_inventario: pd.DataFrame,
    df_ventas: pd.DataFrame | None = None,
    dias_cobertura: int = 30,
    dias_ventana_ventas: int | None = None,
) -> pd.DataFrame:
    df = df_inventario.copy()
    df.columns = [str(c).strip() for c in df.columns]

    if df_ventas is not None and not df_ventas.empty:
        res_v = resumir_ventas(df_ventas)
        if "ID_Producto" in df.columns and "ID_Producto" in res_v.columns:
            df = df.merge(res_v, on="ID_Producto", how="left")
        elif "Producto" in df.columns and "Producto" in res_v.columns:
            df = df.merge(res_v, on="Producto", how="left")

    if "Unidades_Vendidas" not in df.columns:
        df["Unidades_Vendidas"] = 0

    df["Unidades_Vendidas"] = pd.to_numeric(df["Unidades_Vendidas"], errors="coerce").fillna(0)
    df["Stock_Actual"] = pd.to_numeric(df.get("Stock_Actual", 0), errors="coerce").fillna(0).astype(int)
    df["Stock_Mínimo"] = pd.to_numeric(df.get("Stock_Mínimo", 0), errors="coerce").fillna(0).astype(int)
    df["Costo_Unitario_COP"] = pd.to_numeric(df.get("Costo_Unitario_COP", 0), errors="coerce").fillna(0.0)
    df["Precio_Venta_COP"] = pd.to_numeric(df.get("Precio_Venta_COP", 0), errors="coerce").fillna(0.0)

    hoy = pd.Timestamp.today().normalize()
    if "Fecha_Vencimiento" in df.columns:
        fechas_venc = pd.to_datetime(df["Fecha_Vencimiento"], errors="coerce")
        df["Fecha_Vencimiento_Fmt"] = fechas_venc.dt.strftime("%Y-%m-%d").fillna("Sin fecha")
        df["Días_Vencer"] = (fechas_venc - hoy).dt.days
    else:
        df["Fecha_Vencimiento_Fmt"] = "Sin fecha"
        df["Días_Vencer"] = np.nan

    def estado_vencimiento(dias):
        if pd.isna(dias):
            return "Sin fecha"
        if dias <= 30:
            return "Crítico"
        elif dias <= 90:
            return "Preventivo"
        else:
            return "Saludable"

    df["Estado_Vencimiento"] = df["Días_Vencer"].apply(estado_vencimiento)

    if dias_ventana_ventas is None:
        ventana = calcular_dias_ventana_ventas(df_ventas)
    else:
        ventana = max(1, int(dias_ventana_ventas))

    df["Venta_Diaria"] = df["Unidades_Vendidas"] / ventana
    df["Venta_Proyectada_Mes"] = np.ceil(df["Venta_Diaria"] * 30).astype(int)
    df["Venta_Proyectada"] = np.ceil(df["Venta_Diaria"] * dias_cobertura).astype(int)
    df["Demanda_Proyectada_Mes"] = df["Venta_Proyectada"]

    df["Días_Cobertura"] = np.where(
        df["Venta_Diaria"] > 0,
        np.floor(df["Stock_Actual"] / df["Venta_Diaria"]),
        np.where(df["Stock_Actual"] <= 0, 0, 999),
    )

    # Stock útil: si el lote vence en <= 30 días, se considera no disponible para cubrir el próximo ciclo y debe reponerse
    stock_util = np.where(df["Estado_Vencimiento"] == "Crítico", 0, df["Stock_Actual"])
    umbral_reposicion = np.maximum(df["Venta_Proyectada"], df["Stock_Mínimo"])
    df["Sugerido_Pedido"] = np.maximum(0, umbral_reposicion - stock_util).astype(int)

    def estado_abastecimiento(row):
        if (
            row["Stock_Actual"] <= 0
            or row["Estado_Vencimiento"] == "Crítico"
            or row["Stock_Actual"] <= row["Stock_Mínimo"]
        ):
            return "Crítico"
        elif row["Sugerido_Pedido"] > 0:
            return "Bajo"
        else:
            return "Estable"

    df["Estado_Stock_Calc"] = df.apply(estado_abastecimiento, axis=1)

    df["Valor_Riesgo_COP"] = np.where(
        df["Estado_Vencimiento"] == "Crítico",
        df["Stock_Actual"] * df["Costo_Unitario_COP"],
        0.0,
    )
    df["Inversión_Sugerida_COP"] = df["Sugerido_Pedido"] * df["Costo_Unitario_COP"]
    df["Costo_Compra_Sugerido_COP"] = df["Inversión_Sugerida_COP"]

    return df