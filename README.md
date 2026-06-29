# r3c-parser-bancos

Parsers reutilizables para convertir resumenes bancarios en PDF a Excel.

Cada banco tiene su propia carpeta porque los PDFs no comparten layout. Los
scripts generan un `.xlsx` con dos hojas:

- `Movimientos`: movimientos extraidos del PDF.
- `Validacion`: control de saldo inicial y final contra el PDF.

## Parsers disponibles

| Banco | Carpeta | Script | Estado |
| --- | --- | --- | --- |
| Galicia | `galicia/` | `process_galicia.py` | Validado con resumenes ICED 2025 |
| Santander Rio | `rio/` | `process_rio.py` | Validado con resumenes ICED 2025 |
| Supervielle | `supervielle/` | `process_supervielle.py` | Validado con resumenes ICED 2025, incluye control fila a fila |

## Instalacion

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Uso rapido

Copiar el script del banco a la carpeta donde estan los PDFs y ejecutarlo desde
esa carpeta:

```powershell
python process_supervielle.py
```

Los PDFs deben tener el periodo en el nombre con formato `MM-AAAA`, por ejemplo:

```text
01-2025 Supervielle.pdf
02-2025 Galicia.pdf
03-2025 Rio.pdf
```

Al terminar, revisar la hoja `Validacion`. El parser se considera correcto si
todos los archivos tienen `OK = True` y diferencias de saldo en cero.

Mas detalle: [docs/parsers.md](docs/parsers.md).
