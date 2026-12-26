# Consolidador de ventas

Script en Python que junta los archivos de ventas de varias sucursales (Excel o CSV) en un solo reporte. Funciona aunque cada sucursal escriba las columnas a su manera, mezcle formatos de fecha o repita filas.

Las filas con errores no se borran en silencio: van a una hoja aparte con el archivo, el número de fila y el motivo.

![Filas con problemas y su motivo](docs/problemas.png)

Los datos de `entrada/` son ficticios.

## Cómo usarlo

Necesitas Python 3.10 o superior.

```
pip install -r requirements.txt
python consolidar_reportes.py
```

Lee la carpeta `entrada/` y crea `salida/Reporte_consolidado.xlsx`. Para usar otras carpetas:

```
python consolidar_reportes.py --entrada "C:\mis datos" --salida "C:\reportes"
```

Si solo quieres ver el resultado, abre [ejemplo/Reporte_consolidado.xlsx](ejemplo/Reporte_consolidado.xlsx).

## Qué hace con los datos

- Reconoce columnas con distinto nombre: `Cantidad`, `cant.` y `unidades` son lo mismo. La lista está en `SINONIMOS`, al inicio del script.
- Saca el nombre de la sucursal del nombre del archivo: `ventas_san_blas.xlsx` es San Blas.
- Une las variantes de un producto: `CHALINA` y `  Chalina ` quedan como `Chalina`.
- Acepta fechas `dd/mm/aaaa` y `aaaa-mm-dd`.
- Separa las filas sin boleta o sin producto, con fecha imposible, o con cantidad o precio inválidos.
- Marca como duplicada solo la fila que coincide en todo con otra. Una boleta con varios productos se conserva completa.

Con los datos de ejemplo:

| | Filas |
|---|---|
| Leídas de 3 archivos | 838 |
| Limpias | 808 |
| Con problemas | 27 |
| Vacías, descartadas | 3 |

![Resumen por mes y sucursal](docs/resumen.png)

## Límites

- Los precios tienen que venir como número. `S/ 75` o `75,50` salen en la hoja de problemas.
- Si una boleta trae dos líneas idénticas a propósito, la segunda se marca como duplicada.

## Pruebas

```
pip install pytest
pytest
```

## Autor

Rodrigo Hurtado Quispe, estudiante de Ingeniería Informática y de Sistemas en la UNSAAC, Cusco. Licencia MIT.
