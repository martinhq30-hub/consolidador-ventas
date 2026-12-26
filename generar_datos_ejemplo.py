"""Crea archivos de ventas DESORDENADOS de ejemplo (datos ficticios) en la carpeta entrada/.

Simula lo que suele mandar un cliente: un archivo por sucursal, con columnas escritas
de forma distinta, espacios de más, fechas como texto, filas vacías y duplicados.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(7)
ENTRADA = Path(__file__).parent / "entrada"
ENTRADA.mkdir(exist_ok=True)

productos = [("Chompa de alpaca", 180), ("Chalina", 75), ("Manta tejida", 130),
             ("Toro de Pucará", 45), ("Aretes de plata", 70)]

# Cada sucursal usa nombres de columna distintos (como pasa en la vida real)
formatos = {
    "ventas_san_blas.xlsx": ["N° boleta", "Fecha", "Producto", "Cantidad", "Precio"],
    "Ventas Plaza de Armas.xlsx": ["Boleta", "FECHA ", "producto", "cant.", "precio unit"],
    "ventas-aeropuerto.csv": ["nro_comprobante", "fecha_venta", "Producto ", "Cantidad", "Precio (S/)"],
}

for serie, (archivo, cols) in enumerate(formatos.items(), start=1):
    filas = []
    num = 1
    d = date(2026, 1, 1)
    while d <= date(2026, 6, 30):
        for _ in range(random.randint(0, 3)):
            prod, precio = random.choice(productos)
            fecha = d.strftime("%d/%m/%Y") if random.random() < 0.5 else d.isoformat()
            nombre = random.choice([prod, prod.upper(), f"  {prod} "])
            filas.append([f"B00{serie}-{num:05d}", fecha, nombre, random.choice([1, 1, 1, 2, 3]), precio])
            num += 1
        d += timedelta(days=1)
    # Errores típicos
    filas += random.sample(filas, 6)                       # duplicados (misma boleta)
    filas.insert(10, [None, None, None, None, None])             # fila vacía
    filas.insert(25, ["B00X-90001", "15/03/2026", "Chalina", "dos", 75])  # cantidad escrita en texto
    filas.insert(40, ["B00X-90002", "2026-04-31", "Manta tejida", 1, 130])  # fecha imposible
    filas.insert(55, ["B00X-90003", "2026-05-10", "Chompa de alpaca", -2, 180])  # cantidad negativa
    df = pd.DataFrame(filas, columns=cols)
    ruta = ENTRADA / archivo
    if ruta.suffix == ".csv":
        df.to_csv(ruta, index=False, sep=";", encoding="utf-8-sig")
    else:
        df.to_excel(ruta, index=False)
    print(f"creado {ruta.name}: {len(df)} filas")
