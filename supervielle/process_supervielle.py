import glob
import os
import re
from decimal import Decimal, InvalidOperation

import fitz
import pandas as pd


DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{2}$")
AMOUNT_RE = re.compile(r"^-?\$?\d{1,3}(?:\.\d{3})*,\d{2}-?$|^-?\$?\d+,\d{2}-?$")
OUTPUT_PATH = "Resumenes_Supervielle.xlsx"


def extract_period(filename):
    base = os.path.basename(filename).lower()
    match = re.search(r"(\d{2})-(\d{4})", base)
    if match:
        month, year = int(match.group(1)), int(match.group(2))
        return (year, month)
    return (9999, 99)


def parse_amount(value):
    if value is None or pd.isna(value):
        return Decimal("0.00")
    if isinstance(value, Decimal):
        return value.quantize(Decimal("0.01"))
    if isinstance(value, (int, float)):
        return Decimal(str(value)).quantize(Decimal("0.01"))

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


def iter_lines(page):
    lines = {}
    for x0, y0, x1, y1, text, *_rest in page.get_text("words"):
        y_mid = (y0 + y1) / 2
        y_bucket = round(y_mid / 3) * 3
        lines.setdefault(y_bucket, []).append((x0, x1, text, y0))

    for y_bucket in sorted(lines):
        yield y_bucket, sorted(lines[y_bucket])


def amount_words(line_words):
    return [(x0, x1, text) for x0, x1, text, _y0 in line_words if AMOUNT_RE.match(text)]


def last_non_amount_x(line_words, limit_x):
    positions = [x1 for _x0, x1, text, _y0 in line_words if x1 < limit_x and not AMOUNT_RE.match(text)]
    return max(positions) if positions else 245


def extract_pdf_balances(doc):
    initial_balance = None
    final_balance = None

    for page in doc:
        for _y, line_words in iter_lines(page):
            raw_line = " ".join(text for _x0, _x1, text, _y0 in line_words)
            amounts = amount_words(line_words)

            if "Saldo del período anterior" in raw_line or "Saldo del periodo anterior" in raw_line:
                if amounts:
                    initial_balance = parse_amount(amounts[-1][2])

            if "SALDO PERIODO ACTUAL" in raw_line:
                if amounts:
                    final_balance = parse_amount(amounts[-1][2])

    if initial_balance is None:
        raise ValueError("No pude leer el Saldo del período anterior.")
    if final_balance is None:
        raise ValueError("No pude leer el SALDO PERIODO ACTUAL.")

    return initial_balance, final_balance


def parse_line(line_words):
    parsed = {
        "Fecha": None,
        "Concepto": [],
        "Identificador": [],
        "Movimiento": [],
        "Saldo": None,
    }

    amounts = amount_words(line_words)
    saldo_word = amounts[-1] if amounts else None
    movement_words = amounts[:-1] if len(amounts) >= 2 else []
    first_amount_x = movement_words[0][0] if movement_words else (saldo_word[0] if saldo_word else 315)
    identifier_start_x = last_non_amount_x(line_words, first_amount_x) + 1

    for x0, _x1, text, _y0 in line_words:
        if DATE_RE.match(text) and x0 < 85:
            parsed["Fecha"] = f"{text[:6]}20{text[6:]}"
        elif AMOUNT_RE.match(text):
            continue
        elif x0 < 245:
            parsed["Concepto"].append(text)
        elif 245 <= x0 < identifier_start_x:
            parsed["Identificador"].append(text)

    parsed["Movimiento"] = " ".join(text for _x0, _x1, text in movement_words)
    parsed["Saldo"] = saldo_word[2] if saldo_word else ""

    return {key: " ".join(value) if isinstance(value, list) else value for key, value in parsed.items()}


def is_continuation(line_words):
    if not line_words:
        return False

    raw_line = " ".join(text for _x0, _x1, text, _y0 in line_words)
    stop_words = (
        "SUBTOTAL",
        "SALDO PERIODO ACTUAL",
        "REG DE RECAUDACION",
        "Imp Ley",
        "Los depósitos",
        "RESUMEN DE CUENTA",
        "Monotributistas",
    )
    if any(stop_word in raw_line for stop_word in stop_words):
        return False

    return min(x0 for x0, _x1, _text, _y0 in line_words) >= 90 and max(
        x1 for _x0, x1, _text, _y0 in line_words
    ) <= 330


def parse_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    initial_pdf, final_pdf = extract_pdf_balances(doc)
    rows = []
    current_row = None
    previous_balance = initial_pdf

    for page in doc:
        for _y, line_words in iter_lines(page):
            parsed = parse_line(line_words)
            has_amount = bool(parsed["Movimiento"] and parsed["Saldo"])

            if parsed["Fecha"] and has_amount:
                if current_row:
                    rows.append(current_row)
                    previous_balance = parse_amount(current_row["Saldo"])

                movement_amount = parse_amount(parsed["Movimiento"])
                row_balance = parse_amount(parsed["Saldo"])
                balance_delta = row_balance - previous_balance
                debit = Decimal("0.00")
                credit = Decimal("0.00")

                if movement_amount == abs(balance_delta):
                    if balance_delta < 0:
                        debit = movement_amount
                    else:
                        credit = movement_amount
                elif previous_balance - movement_amount == row_balance:
                    debit = movement_amount
                elif previous_balance + movement_amount == row_balance:
                    credit = movement_amount
                else:
                    # Keep the value visible in Debito if the PDF row does not reconcile;
                    # the row-level validation will flag the statement for review.
                    debit = movement_amount

                current_row = {
                    "Fecha": parsed["Fecha"],
                    "Concepto": parsed["Concepto"],
                    "Identificador": parsed["Identificador"],
                    "Debito": debit if debit else "",
                    "Credito": credit if credit else "",
                    "Saldo": parsed["Saldo"],
                    "Archivo": os.path.basename(pdf_path),
                }
            elif current_row and is_continuation(line_words):
                extra = " ".join(text for _x0, _x1, text, _y0 in line_words)
                current_row["Concepto"] = f"{current_row['Concepto']} {extra}".strip()

    if current_row:
        rows.append(current_row)

    return rows, initial_pdf, final_pdf


def build_validation(pdf_path, rows, initial_pdf, final_pdf):
    bad_rows = 0
    previous_balance = initial_pdf
    for row in rows:
        debit = parse_amount(row["Debito"])
        credit = parse_amount(row["Credito"])
        balance = parse_amount(row["Saldo"])
        if previous_balance - debit + credit != balance:
            bad_rows += 1
        previous_balance = balance

    if rows:
        first = rows[0]
        last = rows[-1]
        initial_excel = parse_amount(first["Saldo"]) - parse_amount(first["Credito"]) + parse_amount(first["Debito"])
        final_excel = parse_amount(last["Saldo"])
    else:
        initial_excel = initial_pdf
        final_excel = final_pdf

    return {
        "Archivo": os.path.basename(pdf_path),
        "Filas": len(rows),
        "Saldo inicial PDF": decimal_to_float(initial_pdf),
        "Saldo inicial Excel": decimal_to_float(initial_excel),
        "Diferencia inicial": decimal_to_float(initial_excel - initial_pdf),
        "Saldo final PDF": decimal_to_float(final_pdf),
        "Saldo final Excel": decimal_to_float(final_excel),
        "Diferencia final": decimal_to_float(final_excel - final_pdf),
        "Filas con diferencia": bad_rows,
        "OK": initial_excel == initial_pdf and final_excel == final_pdf and bad_rows == 0,
    }


def write_excel(movements_df, validation_df, output_path):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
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
            (workbook["Movimientos"], {"Debito", "Credito", "Saldo"}),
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
    folder_path = os.path.dirname(os.path.abspath(__file__))
    pdf_files = [path for path in glob.glob(os.path.join(folder_path, "*.pdf")) if extract_period(path) != (9999, 99)]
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
            validations.append({"Archivo": os.path.basename(pdf_path), "Filas": 0, "OK": False, "Error": str(exc)})
            print(f"Error procesando {os.path.basename(pdf_path)}: {exc}")

    movements_df = pd.DataFrame(
        all_rows,
        columns=["Fecha", "Concepto", "Identificador", "Debito", "Credito", "Saldo", "Archivo"],
    )
    for column in ("Debito", "Credito", "Saldo"):
        movements_df[column] = movements_df[column].apply(lambda value: decimal_to_float(parse_amount(value)))

    validation_df = pd.DataFrame(validations)
    output_path = os.path.join(folder_path, OUTPUT_PATH)
    write_excel(movements_df, validation_df, output_path)

    ok_count = int(validation_df["OK"].sum())
    print(f"Proceso completado. Se procesaron {len(movements_df)} movimientos en {len(pdf_files)} PDFs.")
    print(f"Validaciones OK: {ok_count}/{len(validation_df)}")
    print(f"Archivo guardado en: {output_path}")

    if not validation_df["OK"].all():
        print("Hay PDFs con diferencias de saldo. Revisar la hoja 'Validacion'.")
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
