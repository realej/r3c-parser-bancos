# Parsers bancarios

Este repositorio guarda parsers por banco para extraer movimientos desde PDFs y
generar un Excel de control. La idea es conservar los scripts validados y poder
actualizarlos sin depender de carpetas de trabajo puntuales.

## Convenciones generales

- Ejecutar cada script en una carpeta que contenga los PDFs del banco.
- Incluir el periodo en el nombre del PDF con formato `MM-AAAA`.
- No subir PDFs, Excel generados ni archivos con datos bancarios al repo.
- Validar siempre la hoja `Validacion` antes de usar el resultado contable.
- Si `OK` da `False`, revisar primero las diferencias de saldo y despues el PDF
  correspondiente.

## Dependencias

Los parsers usan:

- `PyMuPDF` (`fitz`) para leer texto y coordenadas del PDF.
- `pandas` para armar las tablas.
- `openpyxl` para escribir y formatear el Excel.

Instalacion:

```powershell
pip install -r requirements.txt
```

## Galicia

Ruta: `galicia/process_galicia.py`

Salida: `Resumenes_Galicia_Procesados.xlsx`

Layout esperado:

- Tabla con columnas por coordenada: fecha, descripcion, origen, credito,
  debito y saldo.
- Saldos inicial y final en la caja de saldos de la primera pagina.
- Importes argentinos con punto de miles y coma decimal.
- Importes negativos posibles con signo al final.

Validacion:

- El saldo inicial Excel se infiere desde el primer movimiento.
- El saldo final Excel se toma del ultimo movimiento extraido.
- La hoja `Validacion` compara ambos contra los saldos del PDF.

## Santander Rio

Ruta: `rio/process_rio.py`

Salida: `Resumenes_Rio_Procesados.xlsx`

Layout esperado:

- Tabla de movimientos con fecha, comprobante, movimiento, debito, credito y
  saldo.
- Algunos movimientos pueden continuar en la pagina siguiente.
- El saldo final se toma del bloque `Saldo total en cuentas`.
- El saldo inicial se toma del bloque `Saldo Inicial`.

Validacion:

- El saldo inicial Excel se infiere desde el primer movimiento.
- El saldo final Excel se toma del ultimo movimiento extraido.
- La hoja `Validacion` compara ambos contra los saldos del PDF.

## Supervielle

Ruta: `supervielle/process_supervielle.py`

Salida: `Resumenes_Supervielle.xlsx`

Layout esperado:

- Listado continuo, no una tabla limpia.
- Saldos ancla: `Saldo del periodo anterior` y `SALDO PERIODO ACTUAL`.
- Movimientos donde la descripcion puede ocupar varias lineas.
- Importes que pueden quedar cerca del borde entre debito y credito.

Regla importante:

Supervielle no clasifica debito/credito solo por coordenadas. Primero identifica
el importe del movimiento y el saldo de la fila; despues compara contra el saldo
anterior:

```text
saldo anterior - debito + credito = saldo actual
```

Esto evita que un credito con descripcion larga quede mal cargado como debito.

Validacion:

- Compara saldo inicial y final contra el PDF.
- Agrega `Filas con diferencia`, que debe ser `0`.
- Una fila con diferencia indica que la secuencia de saldos internos no cierra,
  aunque el primer y ultimo saldo parezcan coincidir.

## Flujo recomendado para modificar un parser

1. Copiar el parser a una carpeta de prueba con PDFs reales.
2. Ejecutar el script.
3. Revisar `Validacion`.
4. Comprobar un movimiento representativo de debito y uno de credito.
5. Compilar el script:

```powershell
python -m py_compile process_supervielle.py
```

6. Subir al repo solo el `.py` y la documentacion, nunca PDFs ni Excel.
