"""
Bot de Telegram para buscar un teléfono en los ficheros de leads:
  - c:\\Users\\nosoy\\Downloads\\unica 10k.xlsx           (sin cabeceras)
  - c:\\Users\\nosoy\\Downloads\\TESTTTT11111.xlsx        (sin cabeceras)
  - c:\\Users\\nosoy\\Downloads\\2103-8k_part1.xlsx       (con cabeceras Salesforce)
  - c:\\Users\\nosoy\\Downloads\\2k_2103.csv              (CSV, cabeceras ES)

Uso:
  1. Define tu token del bot (de @BotFather) en la variable de entorno
     TELEGRAM_BOT_TOKEN  o editando la constante TOKEN abajo.
  2. Ejecuta:  python bot_telefonos.py
  3. En Telegram envía al bot un número de teléfono (con o sin 34/+34).
     El bot contestará con TODAS las filas que contengan ese número
     en cualquiera de los ficheros.
"""

from __future__ import annotations

import csv
import logging
import os
import re
from pathlib import Path

import openpyxl
from telegram import Update
from telegram.constants import ParseMode
from telegram.ext import (
    Application,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ---------------------------------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------------------------------

TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN") or "8658543489:AAHPcrlyNPyVplf4Nhy03Pi2aHodioMPNss"

FILES = [
    {
        "path": r"/workspace/bot_abanca_work/extracted/Abanca_2080.csv",
        "label": "abanca_2080",
        "has_headers": True,
        "phone_search_columns": [6],
    },
    {
        "path": r"/workspace/bot_abanca_work/extracted/abanca 500 lineas para mi amor.csv",
        "label": "abanca_500",
        "has_headers": False,
        "phone_search_columns": [6],
        "plain_columns": [
            "Banco",
            "NIF",
            "IBAN",
            "Nombre",
            "Apellido 1",
            "Apellido 2",
            "Telefono",
            "Origen archivo",
            "Origen dir",
        ],
    },
    {
        "path": r"/workspace/bot_abanca_work/Libro (2) smurf 200.xlsx",
        "label": "smurf_200",
        "has_headers": False,
        "phone_search_columns": [2],
        "plain_columns": [
            "Nombre",
            "NIF",
            "Telefono",
            "IBAN",
            "BIC",
        ],
    },
]

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# Renombres para que la salida sea legible. Si una columna no está aquí
# se muestra con su nombre original (sin ocultar nada).
RENAME = {
    "Id": "ID",
    "Name": "Nombre",
    "FII_ACC_FOR_DNI__c": "Documento",
    "FII_ACC_FOR_EmailContact__c": "Email",
    "FII_ACC_FOR_Email_Val__c": "Email validado (val)",
    "FII_ACC_FOR_TelefonoContact__c": "Teléfono",
    "FII_ACC_FOR_TelefonoMovil2Contact__c": "Móvil 2",
    "FII_ACC_FOR_TelefonoiContact__c": "Teléfono (i)",
    "FII_ACC_FOR_Validate_Email__c": "Email validado",
    "MobilePhone1__c": "Móvil 1",
    "MobilePhone2__c": "Móvil 2b",
    "IBAN__c": "IBAN",
    "CUPS": "CUPS",
    "Identifier_Number__c": "Id. Num.",
    "LicensedFullName__c": "Titular licencia",
    "LicensedFirstName__c": "Nombre licencia",
    "LicensedEmail__c": "Email licencia",
    "LicensedPhone1__c": "Tel. licencia 1",
    "LicensedPhone2__c": "Tel. licencia 2",
    "Licensed_Phone__c": "Tel. licencia",
    "NE__Name__c": "Nombre (NE)",
    "NE__BillingAddressComplete__c": "Dir. facturación completa",
    "NE__ShippingAddressComplete__c": "Dir. envío completa",
    "Address__c": "Dirección",
    "City__c": "Ciudad",
    "Customer_class_cd__c": "Cód. cliente",
    "Phone": "Teléfono (Phone)",
    "BillingStreet": "Dir. facturación",
    "BillingCity": "Ciudad facturación",
    "Email_con__c": "Email (c)",
    "Email_validated__c": "Email validado (c)",
    "ShippingLongitude": "Long. envío",
    "ShippingLatitude": "Lat. envío",
    # CSV español (2k_2103.csv)
    "Tipo": "Tipo",
    "Nombre / Razón Social": "Nombre / Razón Social",
    "Tipo Doc.": "Tipo Doc.",
    "DNI / CIF": "DNI / CIF",
    "Representante": "Representante",
    "Teléfono Fijo": "Tel. Fijo",
    "Teléfono Móvil": "Móvil",
    "Email": "Email",
    "Dirección": "Dirección",
    "CP": "CP",
    "Ciudad": "Ciudad",
    "Provincia": "Provincia",
    "IBAN": "IBAN",
    "Saldo": "Saldo",
    "Producto": "Producto",
    "Fecha Alta": "Fecha Alta",
    "Estado": "Estado",
    # TXT leads_caixabank.txt
    "id": "ID",
    "nombre": "Nombre",
    "identificacion": "Identificación",
    "nacimiento": "Nacimiento",
    "telefono": "Teléfono",
    "email": "Email",
    "provincia": "Provincia",
    "poblacion": "Población",
    "direccion": "Dirección",
    "iban": "IBAN",
    # CSV 2103.csv / 2085.csv
    "banco": "Banco",
    "nif": "NIF",
    "apellido1": "Apellido 1",
    "apellido2": "Apellido 2",
    "origen_archivo": "Origen archivo",
    "origen_dir": "Origen dir",
    # CSV recuperado de SQL roto
    "source_line": "Línea origen",
    "parse_status": "Estado parseo",
    "detected_phones": "Teléfonos detectados",
    "raw_fragment": "Fragmento bruto",
}

# ---------------------------------------------------------------------------
# CARGA DE LOS EXCEL EN MEMORIA
# ---------------------------------------------------------------------------

DATASETS: list[dict] = []


def _cell_to_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        if v.is_integer():
            v = int(v)
        else:
            s_val = f"{v:.0f}"
            try:
                if abs(float(s_val) - v) < 1e-6:
                    v = int(s_val)
            except ValueError:
                pass
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d\.\d+[eE]\+?\d+", s):
        try:
            s = str(int(float(s)))
        except ValueError:
            pass
    if s.lower() in ("nan", "none", "null"):
        return ""
    return s


def _phones_from_search_cell(value: str) -> list[str]:
    """Extract complete Spanish phone tokens from one cell for indexing.
    This avoids indexing IBAN/CUPS fragments when a column is mixed.
    """
    if not value:
        return []
    phones: list[str] = []
    raw = str(value).strip()
    digits = re.sub(r"\D", "", raw)
    candidates: list[str] = []
    if digits.startswith("0034") and len(digits) == 13:
        candidates.append(digits[4:])
    elif digits.startswith("34") and len(digits) == 11:
        candidates.append(digits[2:])
    elif len(digits) == 9:
        candidates.append(digits)
    for match in re.findall(
        r"(?<!\d)(?:\+?34|0034)?[\s\-.]*([67]\d{2}[\s\-.]*\d{3}[\s\-.]*\d{3})(?!\d)",
        raw,
    ):
        candidates.append(re.sub(r"\D", "", match))
    for candidate in candidates:
        if re.fullmatch(r"[67]\d{8}", candidate) and candidate not in phones:
            phones.append(candidate)
    return phones


def _iter_rows_excel(path: Path):
    """Devuelve (rows_iter, close_callable). Funciona para .xlsx y .xls."""
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        return ws.iter_rows(values_only=True), wb.close
    if suffix == ".xls":
        import xlrd  # lazy import
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_index(0)

        def gen():
            for r in range(sheet.nrows):
                yield tuple(sheet.cell_value(r, c) for c in range(sheet.ncols))

        return gen(), lambda: None
    raise ValueError(f"Extensión Excel no soportada: {suffix}")


def _iter_rows_sql(path: Path):
    """Parsea INSERT INTO tabla (col1, col2, ...) VALUES (v1, v2, ...);
    Devuelve cabeceras como primer tuple y después las filas de valores.
    Soporta NULL, cadenas entre comillas simples (con '' como escape),
    números con signo y notación científica.
    """
    account_headers_33 = [
        "Id", "Name", "BillingStreet", "BillingCity", "Phone",
        "LicensedPhone1__c", "LicensedPhone2__c", "FII_ACC_FOR_DNI__c",
        "FII_ACC_FOR_EmailContact__c", "FII_ACC_FOR_Email_Val__c",
        "FII_ACC_FOR_TelefonoContact__c", "FII_ACC_FOR_TelefonoMovil2Contact__c",
        "FII_ACC_FOR_TelefonoiContact__c", "FII_ACC_FOR_Validate_Email__c",
        "LicensedFullName__c", "LicensedFirstName__c", "LicensedEmail__c",
        "NE__Name__c", "NE__BillingAddressComplete__c", "Identifier_Number__c",
        "Email_con__c", "Email_validated__c", "ShippingLongitude",
        "ShippingLatitude", "NE__ShippingAddressComplete__c", "Address__c",
        "MobilePhone2__c", "MobilePhone1__c", "Licensed_Phone__c", "City__c",
        "Customer_class_cd__c", "IBAN__c", "CUPS",
    ]
    account_headers_34 = account_headers_33 + ["PostalCode"]

    insert_re = re.compile(
        r"INSERT\s+INTO\s+[`\"\[]?\w+[`\"\]]?\s*\(([^)]+)\)\s*VALUES\s*\((.*)\)\s*;\s*$",
        re.IGNORECASE,
    )
    values_re = re.compile(r"VALUES\s*\((.*)\)\s*;?\s*$", re.IGNORECASE)

    def parse_values(payload: str) -> list[str]:
        vals: list[str] = []
        i = 0
        n = len(payload)
        while i < n:
            while i < n and payload[i] in " \t":
                i += 1
            if i >= n:
                break
            ch = payload[i]
            if ch == "'":
                j = i + 1
                buf = []
                while j < n:
                    if payload[j] == "'" and j + 1 < n and payload[j + 1] == "'":
                        buf.append("'")
                        j += 2
                        continue
                    if payload[j] == "'":
                        break
                    buf.append(payload[j])
                    j += 1
                vals.append("".join(buf))
                i = j + 1
            else:
                j = i
                depth = 0
                while j < n:
                    c = payload[j]
                    if c == "(":
                        depth += 1
                    elif c == ")":
                        if depth == 0:
                            break
                        depth -= 1
                    elif c == "," and depth == 0:
                        break
                    j += 1
                tok = payload[i:j].strip()
                if tok.upper() == "NULL":
                    tok = ""
                vals.append(tok)
                i = j
            while i < n and payload[i] in " \t":
                i += 1
            if i < n and payload[i] == ",":
                i += 1
        return vals

    headers: list[str] | None = None
    rows: list[list[str]] = []

    with open(path, "r", encoding="utf-8", errors="replace") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            m = insert_re.match(line)
            if m:
                vals = parse_values(m.group(2))
                if headers is None:
                    headers = [h.strip().strip("`\"[]") for h in m.group(1).split(",")]
                rows.append(vals)
                continue

            # Algunos dumps vienen rotos y cada línea empieza a mitad de la
            # sentencia, pero conservan el bloque VALUES completo.
            vm = values_re.search(line)
            if not vm:
                continue
            vals = parse_values(vm.group(1))
            if headers is None:
                headers = account_headers_34 if len(vals) == 34 else account_headers_33
            rows.append(vals)

    def gen():
        if headers is not None:
            yield tuple(headers)
        for r in rows:
            yield tuple(r)

    return gen(), lambda: None


def _iter_rows_csv(path: Path):
    """Detecta encoding y delimitador y devuelve generador de tuplas + close noop."""
    encodings = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
    text = None
    used_enc = None
    for enc in encodings:
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                text = fh.read()
            used_enc = enc
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise UnicodeDecodeError("csv", b"", 0, 1, f"no encoding válido para {path}")

    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;:|\t")
    except csv.Error:
        class _D(csv.Dialect):
            delimiter = ","
            quotechar = '"'
            escapechar = None
            doublequote = True
            skipinitialspace = False
            lineterminator = "\r\n"
            quoting = csv.QUOTE_MINIMAL
        dialect = _D
    reader = csv.reader(text.splitlines(), dialect=dialect)
    logger.info("  csv encoding=%s delimiter=%r", used_enc, getattr(dialect, "delimiter", ","))
    return reader, lambda: None


def _expand_row_cells(raw, split_single_cell_csv: bool = False, csv_delimiter: str = ",") -> list[str]:
    cells = [_cell_to_str(c) for c in raw]
    if split_single_cell_csv and len(cells) == 1 and cells[0]:
        cells = [_cell_to_str(c) for c in next(csv.reader([cells[0]], delimiter=csv_delimiter))]
    return cells


def load_files():
    for f in FILES:
        path = Path(f["path"])
        if not path.exists():
            logger.warning("Fichero no encontrado, se omite: %s", path)
            continue

        suffix = path.suffix.lower()
        logger.info("Cargando %s ...", path)
        try:
            if suffix in (".xlsx", ".xls"):
                rows_iter, close = _iter_rows_excel(path)
            elif suffix in (".csv", ".tsv", ".txt"):
                rows_iter, close = _iter_rows_csv(path)
            elif suffix == ".sql":
                rows_iter, close = _iter_rows_sql(path)
            else:
                logger.warning("  extensión no soportada (%s), se omite.", suffix)
                continue
        except Exception as e:
            logger.error("  fallo cargando %s: %s", path, e)
            continue

        skip_rows = int(f.get("skip_rows", 0) or 0)
        for _ in range(skip_rows):
            try:
                next(rows_iter)
            except StopIteration:
                break

        if f["has_headers"]:
            try:
                first = next(rows_iter)
            except StopIteration:
                logger.warning("  fichero vacío, se omite.")
                close()
                continue
            headers = [str(h) if h is not None else f"col_{i}" for i, h in enumerate(first, 1)]
            start_row = 2
        else:
            headers = f.get("plain_columns") or []
            start_row = 1

        search_columns = f.get("search_columns")
        phone_search_columns = f.get("phone_search_columns")
        split_single_cell_csv = bool(f.get("split_single_cell_csv"))
        csv_delimiter = str(f.get("split_csv_delimiter") or ",")
        rows: list[tuple[int, list[str], str]] = []
        for idx, raw in enumerate(rows_iter, start=start_row):
            cells = _expand_row_cells(raw, split_single_cell_csv=split_single_cell_csv, csv_delimiter=csv_delimiter)
            if not any(cells):
                continue
            if phone_search_columns is not None:
                searchable = []
                for i in phone_search_columns:
                    if isinstance(i, int) and 0 <= i < len(cells):
                        searchable.extend(_phones_from_search_cell(cells[i]))
            elif search_columns is not None:
                searchable = [
                    cells[i]
                    for i in search_columns
                    if isinstance(i, int) and 0 <= i < len(cells)
                ]
            else:
                searchable = cells
            digits = re.sub(r"\D", "", " ".join(searchable))
            rows.append((idx, cells, digits))
        close()

        DATASETS.append(
            {
                "label": f["label"],
                "path": str(path),
                "headers": headers,
                "has_headers": f["has_headers"],
                "rows": rows,
            }
        )
        logger.info("  %s filas cargadas (%s)", len(rows), f["label"])


# ---------------------------------------------------------------------------
# BUSQUEDA
# ---------------------------------------------------------------------------


PHONE_PATTERN = re.compile(r"(?<!\d)(?:\+?34|0034)?[\s\-.]*([67]\d{2}[\s\-.]*\d{3}[\s\-.]*\d{3})(?!\d)")


def extract_phone(text: str) -> str | None:
    """Devuelve 9 dígitos de móvil ES (6/7) si el texto contiene
    algo que encaje claramente con un teléfono español. En otro caso None."""
    if not text:
        return None
    m = PHONE_PATTERN.search(text)
    if not m:
        return None
    digits = re.sub(r"\D", "", m.group(1))
    if len(digits) == 9 and digits[0] in "67":
        return digits
    return None


def search_number(number9: str) -> list[dict]:
    hits = []
    for ds in DATASETS:
        for idx, cells, digits in ds["rows"]:
            if number9 in digits:
                hits.append(
                    {
                        "file": ds["label"],
                        "row": idx,
                        "headers": ds["headers"],
                        "cells": cells,
                        "has_headers": ds["has_headers"],
                    }
                )
    return hits


# ---------------------------------------------------------------------------
# FORMATEO DE SALIDA
# ---------------------------------------------------------------------------


def _clean_value(field: str, value: str) -> str:
    v = value
    # Limpia HTML pequeño y textos típicos
    v = v.replace("<br>", " · ").replace("<BR>", " · ")
    # Normaliza notación científica rara de identifier number
    if field in ("Identifier_Number__c", "Id. Num.") and re.fullmatch(r"\d+(\.\d+)?[eE]\d+", v):
        try:
            v = str(int(float(v)))
        except Exception:
            pass
    # Notacion 4561161.0 -> 4561161
    if re.fullmatch(r"\d+\.0", v):
        v = v[:-2]
    return v


def format_hit(hit: dict) -> str:
    lines = [f"🗂 <b>{hit['file']}</b> · fila {hit['row']}"]

    headers = hit["headers"]
    if not headers:
        values = [
            _clean_value("", v)
            for v in hit["cells"]
            if v
        ]
        if values:
            lines.append("• <b>Datos</b>: " + " | ".join(values))
        return "\n".join(lines)

    for h, v in zip(headers, hit["cells"]):
        if not v:
            continue
        label = RENAME.get(h, h)
        v = _clean_value(h, v)
        lines.append(f"• <b>{label}</b>: {v}")

    return "\n".join(lines)


def build_search_response(number: str, hits: list[dict]) -> str:
    if not hits:
        return f"🔍 <b>{number}</b>\n\n❌ No encontrado en ningún fichero."

    blocks = [f"🔍 <b>{number}</b> · {len(hits)} coincidencia(s)"]
    blocks.extend(format_hit(hit) for hit in hits)
    msg = "\n\n".join(blocks)

    # Telegram limita cada mensaje a 4096 caracteres. Se envía SIEMPRE un solo
    # mensaje; si hay demasiadas coincidencias, se recorta en vez de mandar varios.
    if len(msg) > 3900:
        msg = msg[:3850].rstrip() + "\n\n… mensaje recortado por límite de Telegram"
    return msg


# ---------------------------------------------------------------------------
# HANDLERS DE TELEGRAM
# ---------------------------------------------------------------------------


async def cmd_start(update: Update, _: ContextTypes.DEFAULT_TYPE):
    total = sum(len(d["rows"]) for d in DATASETS)
    txt = (
        "🔎 <b>Bot de búsqueda de teléfonos</b>\n\n"
        f"Datasets cargados: <b>{len(DATASETS)}</b>\n"
        f"Filas totales: <b>{total}</b>\n\n"
        "Envíame un número (ej.: <code>623917308</code>, <code>+34623917308</code>, "
        "<code>34623917308</code>) y te doy toda la ficha."
    )
    await update.message.reply_html(txt)


async def cmd_stats(update: Update, _: ContextTypes.DEFAULT_TYPE):
    parts = [f"• <b>{d['label']}</b>: {len(d['rows'])} filas" for d in DATASETS]
    await update.message.reply_html("\n".join(parts) if parts else "Sin datasets cargados.")


async def _send(update: Update, context: ContextTypes.DEFAULT_TYPE, html: str):
    chat = update.effective_chat
    if chat is None:
        return
    await context.bot.send_message(
        chat_id=chat.id,
        text=html,
        parse_mode=ParseMode.HTML,
        disable_web_page_preview=True,
    )


async def on_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message or not update.message.text:
        return
    text = update.message.text.strip()
    number = extract_phone(text)
    if not number:
        # Silencioso: no contestamos nada si el texto no contiene un número
        # válido. Así no molestamos en grupos con mensajes normales.
        return

    hits = search_number(number)
    await _send(update, context, build_search_response(number, hits))


async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE):
    logger.warning("Update error: %s", context.error)


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------


def main():
    if TOKEN in ("",):
        raise SystemExit(
            "ERROR: define el token del bot en la variable de entorno "
            "TELEGRAM_BOT_TOKEN o editando TOKEN en este fichero."
        )

    load_files()
    if not DATASETS:
        raise SystemExit("ERROR: no se ha podido cargar ningún Excel.")

    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_start))
    app.add_handler(CommandHandler("stats", cmd_stats))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_text))
    app.add_error_handler(on_error)

    logger.info("Bot listo. Envía un número por Telegram para probar.")
    app.run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)


if __name__ == "__main__":
    main()
