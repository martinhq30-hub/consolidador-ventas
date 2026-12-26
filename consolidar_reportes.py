"""Consolida varios archivos de ventas (Excel o CSV) en un solo reporte limpio.

Qué hace:
  1. Lee todos los .xlsx y .csv de la carpeta de entrada.
  2. Unifica los nombres de columna aunque cada archivo los escriba distinto.
  3. Limpia los datos: espacios, mayúsculas, fechas en distintos formatos, filas vacías.
  4. Separa las filas con problemas (fecha inválida, cantidad no numérica o negativa, fila repetida)
     y explica el motivo de cada una.
  5. Crea un Excel con: Resumen por sucursal y mes, Datos limpios, Problemas encontrados y un gráfico.

Uso:
    python consolidar_reportes.py                      # usa las carpetas entrada/ y salida/
    python consolidar_reportes.py --entrada C:\\datos --salida C:\\reportes
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment

# Nombres posibles de cada columna -> nombre estándar
SINONIMOS = {
    "n° boleta": "boleta", "boleta": "boleta", "nro_comprobante": "boleta", "comprobante": "boleta",
    "fecha": "fecha", "fecha_venta": "fecha", "fecha de venta": "fecha",
    "producto": "producto", "item": "producto",
    "cantidad": "cantidad", "cant.": "cantidad", "cant": "cantidad", "unidades": "cantidad",
    "precio": "precio", "precio unit": "precio", "precio (s/)": "precio", "precio unitario": "precio",
}
COLUMNAS = ["boleta", "fecha", "producto", "cantidad", "precio"]


def leer_csv(ruta: Path) -> pd.DataFrame:
    """Lee un CSV en UTF-8 o, si no se puede, en la codificación de Excel en Windows."""
    opciones = dict(sep=None, engine="python", dtype=str, skip_blank_lines=False)
    try:
        return pd.read_csv(ruta, encoding="utf-8-sig", **opciones)
    except UnicodeDecodeError:
        return pd.read_csv(ruta, encoding="cp1252", **opciones)


def leer_archivo(ruta: Path) -> pd.DataFrame:
    if ruta.suffix.lower() == ".csv":
        df = leer_csv(ruta)
    else:
        df = pd.read_excel(ruta, dtype=str)
    df.columns = [SINONIMOS.get(str(c).strip().lower(), str(c).strip().lower()) for c in df.columns]
    faltan = [c for c in COLUMNAS if c not in df.columns]
    if faltan:
        raise ValueError(f"{ruta.name}: no se encontraron las columnas {faltan}")
    df = df[COLUMNAS].copy()
    df["sucursal"] = nombre_sucursal(ruta)
    df["archivo"] = ruta.name
    df["fila_original"] = df.index + 2  # +2: encabezado y conteo desde 1
    return df


def nombre_sucursal(ruta: Path) -> str:
    base = ruta.stem.replace("_", " ").replace("-", " ").lower()
    base = base.replace("ventas", "").strip()
    return nombre_propio(base)


MINUSCULAS = {"de", "del", "la", "las", "el", "los", "y", "en"}


def nombre_propio(texto: str) -> str:
    """'plaza de armas' -> 'Plaza de Armas' (conectores en minúscula)."""
    palabras = texto.split()
    return " ".join(p if (i > 0 and p in MINUSCULAS) else p.capitalize()
                    for i, p in enumerate(palabras))


def unificar_productos(serie: pd.Series) -> pd.Series:
    """Unifica variantes como 'CHALINA', '  Chalina ' y 'chalina' en una sola forma.
    Usa la variante escrita con mayúsculas y minúsculas más frecuente."""
    limpia = serie.str.strip().str.replace(r"\s+", " ", regex=True)
    clave = limpia.str.casefold()
    canon = {}
    for k, grupo in limpia.groupby(clave):
        mixtas = grupo[grupo != grupo.str.upper()]
        canon[k] = mixtas.mode().iat[0] if not mixtas.empty else nombre_propio(k)
    return clave.map(canon)


def convertir_fecha(valor):
    if pd.isna(valor):
        return pd.NaT
    texto = str(valor).strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return pd.to_datetime(texto, format=formato)
        except ValueError:
            continue
    return pd.NaT


def limpiar(df: pd.DataFrame):
    df = df.dropna(subset=COLUMNAS, how="all").copy()  # filas totalmente vacías
    df["boleta"] = df["boleta"].str.strip()
    df["producto"] = unificar_productos(df["producto"])
    # Se guardan los valores tal como venían, para mostrarlos en "Problemas encontrados"
    df["fecha_original"] = df["fecha"].str.strip()
    df["cantidad_original"] = df["cantidad"].str.strip()
    df["precio_original"] = df["precio"].str.strip()
    df["fecha"] = df["fecha"].apply(convertir_fecha)
    df["cantidad"] = pd.to_numeric(df["cantidad"], errors="coerce")
    df["precio"] = pd.to_numeric(df["precio"], errors="coerce")

    motivo = pd.Series("", index=df.index)
    motivo[df["boleta"].isna()] += "Falta la boleta. "
    motivo[df["producto"].isna()] += "Falta el producto. "
    motivo[df["fecha"].isna()] += "Fecha inválida. "
    motivo[df["cantidad"].isna()] += "Cantidad no numérica. "
    motivo[df["cantidad"] <= 0] += "Cantidad cero o negativa. "
    motivo[df["precio"].isna() | (df["precio"] <= 0)] += "Precio inválido. "
    # Una boleta puede tener varios productos, así que solo es repetida la fila
    # que coincide en todo con otra de la misma sucursal
    clave = ["sucursal", *COLUMNAS]
    duplicado = df.duplicated(subset=clave, keep="first") & (motivo == "")
    motivo[duplicado] += "Fila duplicada. "

    problemas = df[motivo != ""].copy()
    problemas["motivo"] = motivo[motivo != ""].str.strip()
    limpios = df[motivo == ""].drop(columns=["fecha_original", "cantidad_original", "precio_original"]).copy()
    if (limpios["cantidad"] % 1 == 0).all():  # con ventas por kilo se dejan los decimales
        limpios["cantidad"] = limpios["cantidad"].astype(int)
    limpios["total"] = limpios["cantidad"] * limpios["precio"]
    limpios["mes"] = limpios["fecha"].dt.to_period("M").astype(str)
    return limpios, problemas


def escribir_reporte(limpios, problemas, salida: Path) -> Path:
    salida.mkdir(parents=True, exist_ok=True)
    ruta = salida / "Reporte_consolidado.xlsx"
    resumen = limpios.pivot_table(index="mes", columns="sucursal", values="total",
                                  aggfunc="sum", fill_value=0).round(2)
    resumen["Total"] = resumen.sum(axis=1)
    resumen.index.name = "Mes"

    with pd.ExcelWriter(ruta, engine="openpyxl") as xw:
        resumen.to_excel(xw, sheet_name="Resumen")
        (limpios.drop(columns=["fila_original"])
                .sort_values(["fecha", "sucursal"])
                .rename(columns=str.capitalize)
                .to_excel(xw, sheet_name="Datos limpios", index=False))
        (problemas[["archivo", "fila_original", "boleta", "fecha_original", "producto",
                    "cantidad_original", "precio_original", "motivo"]]
                .rename(columns={"archivo": "Archivo", "fila_original": "Fila en el archivo", "boleta": "Boleta",
                                 "fecha_original": "Fecha (como venía)", "producto": "Producto",
                                 "cantidad_original": "Cantidad (como venía)",
                                 "precio_original": "Precio (como venía)", "motivo": "Motivo"})
                .to_excel(xw, sheet_name="Problemas encontrados", index=False))

    # Formato y gráfico
    wb = load_workbook(ruta)
    cabecera = PatternFill("solid", fgColor="1F3A4D")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(name="Arial", bold=True, color="FFFFFF")
            c.fill = cabecera
            c.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(ancho + 2, 10), 45)
        ws.freeze_panes = "A2"
    ws = wb["Resumen"]
    for row in ws.iter_rows(min_row=2, min_col=2):
        for c in row:
            c.number_format = '"S/" #,##0'
    ws_d = wb["Datos limpios"]
    for c in ws_d["A"][1:]:
        c.number_format = "dd/mm/yyyy"

    n_suc = ws.max_column - 2
    graf = BarChart()
    graf.type = "col"
    graf.grouping = "stacked"
    graf.overlap = 100
    graf.title = "Ventas por mes y sucursal (S/)"
    graf.roundedCorners = False
    graf.add_data(Reference(ws, min_col=2, max_col=1 + n_suc, min_row=1, max_row=ws.max_row), titles_from_data=True)
    graf.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    graf.x_axis.delete = False
    graf.y_axis.delete = False
    graf.legend.overlay = False
    graf.title.overlay = False
    graf.height, graf.width = 9, 18
    ws.add_chart(graf, f"A{ws.max_row + 3}")
    wb.save(ruta)
    return ruta


def main():
    aqui = Path(__file__).parent
    ap = argparse.ArgumentParser(description="Consolida reportes de ventas en un solo Excel limpio.")
    ap.add_argument("--entrada", type=Path, default=aqui / "entrada")
    ap.add_argument("--salida", type=Path, default=aqui / "salida")
    args = ap.parse_args()

    if not args.entrada.is_dir():
        raise SystemExit(f"No existe la carpeta {args.entrada}")
    # "~$" son los temporales que deja Excel cuando un archivo está abierto
    archivos = sorted(p for p in args.entrada.iterdir()
                      if p.suffix.lower() in (".xlsx", ".csv") and not p.name.startswith("~$"))
    if not archivos:
        raise SystemExit(f"No hay archivos .xlsx o .csv en {args.entrada}")

    datos = pd.concat([leer_archivo(a) for a in archivos], ignore_index=True)
    limpios, problemas = limpiar(datos)
    if limpios.empty:
        raise SystemExit("Ninguna fila quedó limpia: revisa las fechas, cantidades y precios.")
    ruta = escribir_reporte(limpios, problemas, args.salida)

    print(f"Archivos leídos: {len(archivos)}")
    print(f"Filas totales:   {len(datos)}")
    print(f"Filas limpias:   {len(limpios)}")
    print(f"Con problemas:   {len(problemas)}")
    for motivo, n in problemas["motivo"].value_counts().items():
        print(f"   - {motivo}: {n}")
    print(f"Venta total:     S/ {limpios['total'].sum():,.2f}")
    print(f"Reporte:         {ruta}")


if __name__ == "__main__":
    main()
