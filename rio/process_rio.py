import glob
import os
import re
from decimal import Decimal, InvalidOperation

import fitz
import pandas as pd


DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{2}$")
AMOUNT_RE = re.compile(r"^-?\$?\d{1,3}(?:\.\d{3})*,\d{2}-?$|^-?\$?\d+,\d{2}-?$")
TEXT_AMOUNT_RE = re.compile(r"-?\$?\d{1,3}(?:\.\d{3})*,\d{2}-?|-?\$?\d+,\d{2}-?")
OUTPUT_PATH = "Resumenes_Rio_Procesados.xlsx"
SKIP_WORDS = {"pesos", "$", "dólares", "dolares"}
SKIP_MOV_LINES = {"movimientos en"}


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
    if isinstance(value, (int, float)):
        return Decimal(str(value)).quantize(Decimal("0.01"))

    text = str(value).strip().replace("$", "").replace("pesos", "").replace(" ", "")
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


def iter_page_lines(page, bucket_size=2):
    lines = {}
    for x0, y0, x1, y1, text, *_rest in page.get_text("words"):
        y_mid = (y0 + y1) / 2
        y_bucket = round(y_mid / bucket_size) * bucket_size
        lines.setdefault(y_bucket, []).append((x0, x1, text, y0))
    for y_bucket in sorted(lines):
        yield y_bucket, sorted(lines[y_bucket])


def first_amount_in_words(words):
    for _x0, _x1, text, _y0 in words:
        if AMOUNT_RE.match(text):
            return parse_amount(text)
    return None


def extract_pdf_balances(doc):
    initial_balance = None
    final_balance = None

    # Page 2 usually has the clean "Total en <amount> pesos" line. Page 1 can split large values.
    page_order = [1, 0] if len(doc) > 1 else [0]
    for page_index in page_order:
        lines = doc[page_index].get_text("text").splitlines()
        for index, line in enumerate(lines):
            if "Saldo total en cuentas al" not in line:
                continue
            for next_line in lines[index + 1 : index + 8]:
                amounts = TEXT_AMOUNT_RE.findall(next_line)
                if amounts:
                    final_balance = parse_amount(amounts[0])
                    break
            if final_balance is not None:
                break
        if final_balance is not None:
            break

    for page in doc:
        page_lines = list(iter_page_lines(page))
        for index, (_y, line_words) in enumerate(page_lines):
            raw_line = " ".join(text for _x0, _x1, text, _y0 in line_words)
            if "Saldo Inicial" not in raw_line:
                continue
            for _next_y, next_words in page_lines[index : index + 6]:
                amount = first_amount_in_words(next_words)
                if amount is not None:
                    initial_balance = amount
                    break
            if initial_balance is not None:
                break
        if initial_balance is not None:
            break

    if initial_balance is None:
        raise ValueError("No pude leer el Saldo Inicial del PDF.")
    if final_balance is None:
        raise ValueError("No pude leer el Saldo total en cuentas del PDF.")

    return initial_balance, final_balance


def find_table_zones(page, continued=False):
    words = page.get_text("words")
    header_ys = []
    for word in words:
        x0, y0, _x1, _y1, text, *_rest = word
        if text == "Fecha" and x0 < 50:
            has_comp = any(w[4] == "Comprobante" and abs(w[1] - y0) < 5 for w in words)
            if has_comp:
                header_ys.append(y0)

    saldo_total_ys = []
    for word in words:
        x0, y0, _x1, _y1, text, *_rest = word
        if text == "Saldo" and x0 > 350:
            has_total = any(w[4] == "total" and abs(w[1] - y0) < 5 and w[0] > 350 for w in words)
            if has_total:
                saldo_total_ys.append(y0)

    zones = []
    for header_y in header_ys:
        end_y = 900
        for saldo_y in sorted(saldo_total_ys):
            if saldo_y > header_y + 10:
                end_y = saldo_y
                break
        zones.append((header_y, end_y))

    if not zones and continued:
        end_y = min(saldo_total_ys) if saldo_total_ys else 900
        zones = [(0, end_y)]

    return zones


def is_in_any_zone(y, zones):
    return any(y_start + 15 < y < y_end for y_start, y_end in zones)


def page_has_saldo_total(page):
    words = page.get_text("words")
    for word in words:
        x0, y0, _x1, _y1, text, *_rest = word
        if text == "Saldo" and x0 > 350:
            if any(w[4] == "total" and abs(w[1] - y0) < 5 and w[0] > 350 for w in words):
                return True
    return False


def parse_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    initial_pdf, final_pdf = extract_pdf_balances(doc)
    rows = []
    current_row = None
    last_date = None
    in_table = False

    for page in doc:
        words = page.get_text("words")
        if not words:
            continue

        negative_ys = []
        for block in page.get_text("dict").get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    span_text = span.get("text", "")
                    if "menos" in span_text.lower() or "-$" in span_text:
                        negative_ys.append(span["bbox"][1])

        zones = find_table_zones(page, continued=in_table)
        if not zones:
            continue

        lines = {}
        for x0, y0, x1, y1, text, *_rest in words:
            y_mid = (y0 + y1) / 2
            if not is_in_any_zone(y_mid, zones) or y0 > 780:
                continue
            y_bucket = round(y_mid / 2) * 2
            lines.setdefault(y_bucket, []).append((x0, x1, text, y0))

        for y_bucket in sorted(lines):
            line_words = sorted(lines[y_bucket], key=lambda item: item[0])
            raw_line = " ".join(word[2] for word in line_words).lower()

            if "inicial" in raw_line:
                continue
            if raw_line.strip() in {"transporte", "subtotal"}:
                continue
            if any(skip in raw_line for skip in SKIP_MOV_LINES):
                continue

            fecha = None
            comprobante = ""
            movimiento = ""
            debito = ""
            credito = ""
            saldo = ""
            has_transaction_markers = False

            for x0, _x1, text, y0 in line_words:
                if text.lower() in SKIP_WORDS:
                    continue

                if DATE_RE.match(text) and x0 < 65:
                    fecha = f"{text[:6]}20{text[6:]}"
                    continue

                if 60 < x0 < 115:
                    comprobante += f"{text} "
                    if text.strip().isdigit() and len(text.strip()) > 3:
                        has_transaction_markers = True
                elif 115 <= x0 < 340:
                    movimiento += f"{text} "
                elif 340 <= x0 < 420:
                    debito += text
                    if any(char.isdigit() for char in text):
                        has_transaction_markers = True
                elif 420 <= x0 < 510:
                    credito += text
                    if any(char.isdigit() for char in text):
                        has_transaction_markers = True
                elif x0 >= 510:
                    if any(abs(negative_y - y0) < 5 for negative_y in negative_ys) and "-" not in saldo:
                        saldo += "-"
                    saldo += f"{text} "

            if has_transaction_markers:
                if current_row:
                    rows.append(current_row)
                current_row = {
                    "Fecha": last_date,
                    "Comprobante": comprobante.strip(),
                    "Movimiento": movimiento.strip(),
                    "Debito": debito,
                    "Credito": credito,
                    "Saldo": saldo,
                    "Archivo": os.path.basename(pdf_path),
                }
            elif current_row and movimiento.strip():
                current_row["Movimiento"] = f"{current_row['Movimiento']} {movimiento.strip()}".strip()
                if debito:
                    current_row["Debito"] = debito
                if credito:
                    current_row["Credito"] = credito
                if saldo:
                    current_row["Saldo"] = saldo
                if comprobante.strip():
                    current_row["Comprobante"] = comprobante.strip()

            if fecha:
                last_date = fecha
                if current_row:
                    current_row["Fecha"] = fecha

        in_table = bool(zones and not page_has_saldo_total(page))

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
    initial_excel = parse_amount(first["Saldo"]) + parse_amount(first["Debito"]) - parse_amount(first["Credito"])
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
            validations.append({"Archivo": os.path.basename(pdf_path), "Filas": 0, "OK": False, "Error": str(exc)})
            print(f"Error procesando {os.path.basename(pdf_path)}: {exc}")

    if not all_rows:
        print("No se extrajeron datos de los PDFs.")
        return 1

    movements_df = pd.DataFrame(all_rows)
    movements_df = movements_df.dropna(subset=["Fecha"])
    movements_df = movements_df[
        ~((movements_df["Movimiento"] == "") & (movements_df["Debito"] == "") & (movements_df["Credito"] == ""))
    ]
    for column in ("Debito", "Credito", "Saldo"):
        movements_df[column] = movements_df[column].apply(lambda value: decimal_to_float(parse_amount(value)))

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
