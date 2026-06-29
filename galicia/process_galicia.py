import glob
import os
import re
from decimal import Decimal, InvalidOperation

import fitz
import pandas as pd


DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{2}$")
AMOUNT_RE = re.compile(r"^-?\$?\d{1,3}(?:\.\d{3})*,\d{2}-?$|^-?\$?\d+,\d{2}-?$")
OUTPUT_PATH = "Resumenes_Galicia_Procesados.xlsx"


def extract_period(filename):
    """Extract (year, month) tuple from filenames like '01-2025 Galicia.pdf'."""
    base = os.path.basename(filename).lower()
    match = re.search(r"(\d{2})-(\d{4})", base)
    if match:
        month, year = int(match.group(1)), int(match.group(2))
        return (year, month)
    return (9999, 99)


def parse_amount(value):
    """Parse Argentine bank amounts, including Galicia negative balances ending in '-'."""
    if value is None or pd.isna(value):
        return Decimal("0.00")

    text = str(value).strip().replace("$", "").replace(" ", "")
    if not text:
        return Decimal("0.00")

    is_negative = text.startswith("-") or text.endswith("-")
    text = text.replace("-", "").replace(".", "").replace(",", ".")

    try:
        amount = Decimal(text)
    except InvalidOperation:
        return Decimal("0.00")

    return -amount if is_negative else amount


def decimal_to_float(value):
    return float(value.quantize(Decimal("0.01")))


def extract_header_balances(doc):
    """Return (initial_balance, final_balance) from Galicia's first-page Saldos box."""
    amounts = []
    for x0, y0, _x1, _y1, text, *_rest in doc[0].get_text("words"):
        if x0 > 500 and 200 < y0 < 290 and AMOUNT_RE.match(text):
            amounts.append((y0, text))

    amounts.sort()
    if len(amounts) < 2:
        raise ValueError(f"No pude leer los dos saldos de cabecera: {amounts}")

    # Galicia prints initial balance in the upper amount and final balance below it.
    return parse_amount(amounts[0][1]), parse_amount(amounts[-1][1])


def find_table_bounds(words):
    """Find the Galicia movements table on a page and where it ends."""
    header_ys = []
    for word in words:
        x0, y0, _x1, _y1, text, *_rest = word
        if text != "Fecha" or x0 >= 60:
            continue

        has_description = any(
            w[4].startswith("Descripción") and abs(w[1] - y0) < 5 for w in words
        )
        has_balance = any(w[4] == "Saldo" and abs(w[1] - y0) < 5 and w[0] > 520 for w in words)
        if has_description and has_balance:
            header_ys.append(y0)

    if not header_ys:
        return None

    header_y = min(header_ys)
    end_y = 755
    stop_markers = [
        y0
        for _x0, y0, _x1, _y1, text, *_rest in words
        if y0 > header_y + 10 and text in {"Total", "Consolidado", "Canales"}
    ]
    if stop_markers:
        end_y = min(stop_markers)

    return header_y, end_y


def group_table_lines(words, header_y, end_y):
    lines = {}
    for x0, y0, x1, y1, text, *_rest in words:
        y_mid = (y0 + y1) / 2
        if y_mid <= header_y + 10 or y_mid >= end_y or y_mid > 755:
            continue

        y_bucket = round(y_mid / 2) * 2
        lines.setdefault(y_bucket, []).append((x0, x1, text, y0))

    return [(y, sorted(line_words)) for y, line_words in sorted(lines.items())]


def parse_line(line_words):
    parsed = {
        "Fecha": None,
        "Descripcion": [],
        "Origen": [],
        "Credito": [],
        "Debito": [],
        "Saldo": [],
    }

    for x0, _x1, text, _y0 in line_words:
        if DATE_RE.match(text) and x0 < 75:
            parsed["Fecha"] = f"{text[:6]}20{text[6:]}"
        elif 75 <= x0 < 220:
            parsed["Descripcion"].append(text)
        elif 220 <= x0 < 300:
            parsed["Origen"].append(text)
        elif 300 <= x0 < 395:
            parsed["Credito"].append(text)
        elif 395 <= x0 < 500:
            parsed["Debito"].append(text)
        elif x0 >= 500:
            parsed["Saldo"].append(text)

    return {key: " ".join(value) if isinstance(value, list) else value for key, value in parsed.items()}


def append_continuation(current_row, parsed):
    for column in ("Descripcion", "Origen"):
        if parsed[column]:
            current_row[column] = f"{current_row[column]} {parsed[column]}".strip()

    for column in ("Credito", "Debito", "Saldo"):
        if parsed[column]:
            current_row[column] = parsed[column]


def parse_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    initial_pdf, final_pdf = extract_header_balances(doc)
    rows = []
    current_row = None

    for page in doc:
        words = page.get_text("words")
        bounds = find_table_bounds(words)
        if not bounds:
            continue

        header_y, end_y = bounds
        for _y, line_words in group_table_lines(words, header_y, end_y):
            parsed = parse_line(line_words)
            has_amount = any(
                AMOUNT_RE.match(text)
                for column in ("Credito", "Debito", "Saldo")
                for text in parsed[column].split()
            )

            if parsed["Fecha"] and has_amount:
                if current_row:
                    rows.append(current_row)
                current_row = {
                    "Fecha": parsed["Fecha"],
                    "Descripcion": parsed["Descripcion"],
                    "Origen": parsed["Origen"],
                    "Credito": parsed["Credito"],
                    "Debito": parsed["Debito"],
                    "Saldo": parsed["Saldo"],
                    "Archivo": os.path.basename(pdf_path),
                }
            elif current_row and not parsed["Fecha"]:
                append_continuation(current_row, parsed)

    if current_row:
        rows.append(current_row)

    return rows, initial_pdf, final_pdf


def build_validation(pdf_path, rows, initial_pdf, final_pdf):
    if not rows:
        return {
            "Archivo": os.path.basename(pdf_path),
            "Filas": 0,
            "Saldo inicial PDF": decimal_to_float(initial_pdf),
            "Saldo inicial Excel": None,
            "Diferencia inicial": None,
            "Saldo final PDF": decimal_to_float(final_pdf),
            "Saldo final Excel": None,
            "Diferencia final": None,
            "OK": False,
        }

    first = rows[0]
    last = rows[-1]
    first_movement = parse_amount(first["Credito"]) + parse_amount(first["Debito"])
    initial_excel = parse_amount(first["Saldo"]) - first_movement
    final_excel = parse_amount(last["Saldo"])

    return {
        "Archivo": os.path.basename(pdf_path),
        "Filas": len(rows),
        "Saldo inicial PDF": decimal_to_float(initial_pdf),
        "Saldo inicial Excel": decimal_to_float(initial_excel),
        "Diferencia inicial": decimal_to_float(initial_excel - initial_pdf),
        "Saldo final PDF": decimal_to_float(final_pdf),
        "Saldo final Excel": decimal_to_float(final_excel),
        "Diferencia final": decimal_to_float(final_excel - final_pdf),
        "OK": initial_excel == initial_pdf and final_excel == final_pdf,
    }


def write_excel(movements_df, validation_df):
    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        movements_df.to_excel(writer, sheet_name="Movimientos", index=False)
        validation_df.to_excel(writer, sheet_name="Validacion", index=False)

        workbook = writer.book
        for sheet_name in ("Movimientos", "Validacion"):
            worksheet = workbook[sheet_name]
            worksheet.freeze_panes = "A2"
            for column_cells in worksheet.columns:
                max_length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
                worksheet.column_dimensions[column_cells[0].column_letter].width = min(max_length + 2, 60)

        for worksheet, columns in (
            (workbook["Movimientos"], {"Credito", "Debito", "Saldo"}),
            (
                workbook["Validacion"],
                {
                    "Saldo inicial PDF",
                    "Saldo inicial Excel",
                    "Diferencia inicial",
                    "Saldo final PDF",
                    "Saldo final Excel",
                    "Diferencia final",
                },
            ),
        ):
            headers = {cell.value: cell.column for cell in worksheet[1]}
            for column_name in columns:
                column_idx = headers.get(column_name)
                if not column_idx:
                    continue
                for row in worksheet.iter_rows(min_row=2, min_col=column_idx, max_col=column_idx):
                    row[0].number_format = '#,##0.00;[Red]-#,##0.00'


def main():
    pdf_files = [path for path in glob.glob("*.pdf") if extract_period(path) != (9999, 99)]
    pdf_files.sort(key=extract_period)

    if not pdf_files:
        print("No se encontraron PDFs con periodo MM-AAAA en el nombre.")
        return 1

    all_rows = []
    validations = []

    for pdf_path in pdf_files:
        try:
            rows, initial_pdf, final_pdf = parse_pdf(pdf_path)
            all_rows.extend(rows)
            validations.append(build_validation(pdf_path, rows, initial_pdf, final_pdf))
        except Exception as exc:
            validations.append(
                {
                    "Archivo": os.path.basename(pdf_path),
                    "Filas": 0,
                    "Saldo inicial PDF": None,
                    "Saldo inicial Excel": None,
                    "Diferencia inicial": None,
                    "Saldo final PDF": None,
                    "Saldo final Excel": None,
                    "Diferencia final": None,
                    "OK": False,
                    "Error": str(exc),
                }
            )
            print(f"Error procesando {os.path.basename(pdf_path)}: {exc}")

    if not all_rows:
        print("No se extrajeron movimientos de los PDFs.")
        return 1

    movements_df = pd.DataFrame(all_rows)
    movements_df["Credito"] = movements_df["Credito"].apply(lambda value: decimal_to_float(parse_amount(value)))
    movements_df["Debito"] = movements_df["Debito"].apply(lambda value: decimal_to_float(parse_amount(value)))
    movements_df["Saldo"] = movements_df["Saldo"].apply(lambda value: decimal_to_float(parse_amount(value)))

    validation_df = pd.DataFrame(validations)
    write_excel(movements_df, validation_df)

    ok_count = int(validation_df["OK"].sum())
    print(f"Proceso completado. Se procesaron {len(movements_df)} movimientos en {len(pdf_files)} PDFs.")
    print(f"Validaciones OK: {ok_count}/{len(validation_df)}")
    print(f"Archivo guardado en: {os.path.abspath(OUTPUT_PATH)}")

    if not validation_df["OK"].all():
        print("Hay PDFs con diferencias de saldo. Revisar la hoja 'Validacion'.")
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
