import pandas as pd
import pytest
from openpyxl import load_workbook

import consolidar_reportes as cr

ENCABEZADO = "Boleta;Fecha;Producto;Cantidad;Precio\n"


def procesar(tmp_path, filas, encoding="utf-8", nombre="ventas_san_blas.csv"):
    ruta = tmp_path / nombre
    ruta.write_text(ENCABEZADO + filas, encoding=encoding)
    return cr.limpiar(cr.leer_archivo(ruta))


def test_boleta_con_varios_productos_no_es_duplicada(tmp_path):
    limpios, problemas = procesar(
        tmp_path, "B1;01/02/2026;Chalina;1;75\nB1;01/02/2026;Manta;1;130\n")
    assert len(limpios) == 2
    assert problemas.empty


def test_fila_repetida_aunque_cambie_el_formato(tmp_path):
    limpios, problemas = procesar(
        tmp_path, "B1;01/02/2026;Chalina;1;75\nB1;2026-02-01; CHALINA ;1;75\n")
    assert len(limpios) == 1
    assert problemas["motivo"].tolist() == ["Fila duplicada."]
    assert problemas["fila_original"].tolist() == [3]


@pytest.mark.parametrize("fila, motivo", [
    ("B1;31/04/2026;Chalina;1;75", "Fecha inválida."),
    ("B1;01/02/2026;Chalina;dos;75", "Cantidad no numérica."),
    ("B1;01/02/2026;Chalina;-2;75", "Cantidad cero o negativa."),
    ("B1;01/02/2026;Chalina;1;gratis", "Precio inválido."),
    (";01/02/2026;Chalina;1;75", "Falta la boleta."),
    ("B1;01/02/2026;;1;75", "Falta el producto."),
])
def test_motivos(tmp_path, fila, motivo):
    limpios, problemas = procesar(tmp_path, "B0;01/02/2026;Manta;1;130\n" + fila + "\n")
    assert len(limpios) == 1
    assert problemas["motivo"].tolist() == [motivo]


def test_conserva_cantidades_con_decimales(tmp_path):
    limpios, _ = procesar(tmp_path, "B1;01/02/2026;Papa;1.5;4\n")
    assert limpios["total"].tolist() == [6.0]


def test_csv_guardado_por_excel_en_windows(tmp_path):
    limpios, _ = procesar(tmp_path, "B1;01/02/2026;Toro de Pucará;1;45\n", encoding="cp1252")
    assert limpios["producto"].tolist() == ["Toro de Pucará"]


def test_numero_de_fila_con_lineas_vacias(tmp_path):
    _, problemas = procesar(tmp_path, "B1;01/02/2026;Manta;1;130\n\nB2;nada;Manta;1;130\n")
    assert problemas["fila_original"].tolist() == [4]


def test_columna_faltante(tmp_path):
    ruta = tmp_path / "ventas.csv"
    ruta.write_text("Boleta;Fecha\nB1;01/02/2026\n", encoding="utf-8")
    with pytest.raises(ValueError, match="producto"):
        cr.leer_archivo(ruta)


def test_reporte_cuadra_con_los_datos_limpios(tmp_path):
    limpios, problemas = procesar(
        tmp_path, "B1;01/02/2026;Chalina;2;75\nB2;01/03/2026;Manta;1;130\nB3;x;Manta;1;130\n")
    wb = load_workbook(cr.escribir_reporte(limpios, problemas, tmp_path / "salida"))
    assert wb.sheetnames == ["Resumen", "Datos limpios", "Problemas encontrados"]
    totales = [f[-1] for f in wb["Resumen"].iter_rows(min_row=2, values_only=True)
               if isinstance(f[0], str) and f[0].startswith("2026")]
    assert totales == [150, 130]


def test_nombre_de_sucursal():
    from pathlib import Path
    assert cr.nombre_sucursal(Path("Ventas Plaza de Armas.xlsx")) == "Plaza de Armas"


def test_fechas():
    assert cr.convertir_fecha("05/03/2026") == pd.Timestamp(2026, 3, 5)
    assert pd.isna(cr.convertir_fecha("2026-04-31"))
