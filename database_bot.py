"""Importiert einen vollständigen C8ERP-Lagerexport nach Cloudflare D1.

Die bestehende products-Tabelle wird erst nach vollständig übertragenem
Staging in einem transaktionalen D1-Batch aktualisiert. Nicht direkt aus
Webanfragen aufrufen; Zugangstoken ausschließlich serverseitig verwenden.
"""

import hashlib
import math
import os
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests
from dotenv import load_dotenv

from bots.logger_bot import log_info

load_dotenv()

FIELDS = {
    "商品名称": "name",
    "货品备注": "remarks",
    "产品码": "product_code",
    "内部编码": "internal_code",
    "商品id": "product_id",
    "库存数量减在途": "stock_minus_incoming",
    "库存数量": "stock_quantity",
    "在途数量": "incoming_quantity",
    "待入": "pending_in",
    "待出": "pending_out",
    "可卖数量": "available_quantity",
    "成本": "cost",
    "金额": "amount",
    "考核成本": "assessment_cost",
    "含税成本": "tax_included_cost",
    "含税金额": "tax_included_amount",
}
COLUMNS = list(FIELDS.values())
TEXT_COLUMNS = {"product_id", "name", "remarks", "product_code", "internal_code"}
NUMERIC_COLUMNS = set(COLUMNS) - TEXT_COLUMNS
STAGE_TABLE = "product_import_staging"


def _text(value):
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _number(value, column, row_number):
    if value is None or pd.isna(value) or str(value).strip() == "":
        return None
    if isinstance(value, bool):
        raise ValueError(f"Zeile {row_number}, {column}: ungültiger Wahrheitswert")
    if isinstance(value, str):
        value = value.strip().replace(" ", "").replace("，", ",")
        if "," in value and "." not in value:
            value = value.replace(",", ".")
    try:
        result = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Zeile {row_number}, {column}: ungültiger Zahlenwert") from None
    if not math.isfinite(result):
        raise ValueError(f"Zeile {row_number}, {column}: keine endliche Zahl")
    return result


def read_inventory(file_path):
    """Liest das Blatt mit allen 16 Headern; bricht bei zweifelhaften Daten ab."""
    file_path = Path(file_path)
    if file_path.suffix.lower() not in {".xls", ".xlsx"}:
        raise ValueError("Nur .xls und .xlsx werden unterstützt")
    if not file_path.is_file():
        raise FileNotFoundError(file_path)
    selected = None
    with pd.ExcelFile(file_path) as workbook:
        for sheet in workbook.sheet_names:
            df = pd.read_excel(workbook, sheet_name=sheet, header=None, dtype=object)
            for i in range(min(len(df), 100)):
                headings = [_text(x).replace("\n", "").strip() for x in df.iloc[i].tolist()]
                if all(key in headings for key in FIELDS):
                    if selected is not None:
                        raise ValueError("Mehrere Tabellenblätter enthalten den vollständigen Produktheader")
                    selected = (df, i, {key: headings.index(key) for key in FIELDS})
    if selected is None:
        raise ValueError("Die 16 erwarteten C8ERP-Spalten wurden nicht gefunden")

    df, header_row, indices = selected
    products = []
    seen_ids = set()
    for i in range(header_row + 1, len(df)):
        row = df.iloc[i]
        name = _text(row.iloc[indices["商品名称"]])
        if not name or name.lower() in {"合计", "总计", "合計", "gesamt", "total", "summe"}:
            continue
        product_id = _text(row.iloc[indices["商品id"]])
        if not product_id:
            raise ValueError(f"Zeile {i+1}: 商品id fehlt; Import zur Vermeidung von Duplikaten gestoppt")
        if product_id in seen_ids:
            raise ValueError(f"Zeile {i+1}: doppelte 商品id")
        seen_ids.add(product_id)
        item = {}
        for chinese, english in FIELDS.items():
            value = row.iloc[indices[chinese]]
            item[english] = _text(value) if english in TEXT_COLUMNS else _number(value, chinese, i+1)
        products.append(item)

    min_rows = int(os.getenv("MIN_PRODUCT_ROWS", "100"))
    if len(products) < min_rows:
        raise ValueError(f"Nur {len(products)} Produktzeilen gefunden; erwartet mindestens {min_rows}")
    return products


class D1Client:
    def __init__(self):
        account = os.getenv("CLOUDFLARE_ACCOUNT_ID", "").strip()
        database = os.getenv("CLOUDFLARE_DATABASE_ID", "").strip()
        token = os.getenv("CLOUDFLARE_API_TOKEN", "").strip()
        if not all((account, database, token)):
            raise ValueError("CLOUDFLARE_ACCOUNT_ID, CLOUDFLARE_DATABASE_ID und CLOUDFLARE_API_TOKEN sind erforderlich")
        self.url = f"https://api.cloudflare.com/client/v4/accounts/{account}/d1/database/{database}/query"
        self.session = requests.Session()
        self.session.headers.update({"Authorization": f"Bearer {token}", "Content-Type": "application/json"})

    def query(self, sql=None, params=None, batch=None):
        payload = {"batch": batch} if batch is not None else {"sql": sql, "params": params or []}
        # Keine automatischen Schreib-Retries: ein unklarer Netzfehler darf
        # nicht durch blindes Wiederholen einen zweiten Import erzeugen.
        try:
            response = self.session.post(self.url, json=payload, timeout=60)
        except requests.RequestException:
            # Keine vollständigen Exceptions ausgeben: sie können URLs,
            # Header oder Unternehmensinformationen enthalten.
            raise RuntimeError("Cloudflare D1 ist nicht erreichbar") from None
        if not response.ok:
            raise RuntimeError(f"Cloudflare D1 HTTP-Fehler {response.status_code}")
        try:
            data = response.json()
        except ValueError:
            raise RuntimeError("Cloudflare D1 lieferte keine gültige JSON-Antwort") from None
        if not data.get("success"):
            raise RuntimeError("Cloudflare D1 hat die Anfrage abgelehnt")
        result = data.get("result", [])
        for entry in result:
            if not entry.get("success", True):
                raise RuntimeError("Cloudflare D1 hat eine SQL-Anweisung abgelehnt")
        return result

    def close(self):
        self.session.close()


def ensure_tables(client):
    # products wurde bereits im Cloudflare-Dashboard angelegt.
    client.query("""CREATE TABLE IF NOT EXISTS product_import_staging (
        run_id TEXT NOT NULL, product_id TEXT NOT NULL, name TEXT NOT NULL,
        remarks TEXT, product_code TEXT, internal_code TEXT,
        stock_minus_incoming REAL, stock_quantity REAL, incoming_quantity REAL,
        pending_in REAL, pending_out REAL, available_quantity REAL,
        cost REAL, amount REAL, assessment_cost REAL, tax_included_cost REAL,
        tax_included_amount REAL, PRIMARY KEY(run_id, product_id)
    )""")
    client.query("""CREATE TABLE IF NOT EXISTS product_imports (
        run_id TEXT PRIMARY KEY, source_file TEXT NOT NULL, source_sha256 TEXT NOT NULL,
        imported_at TEXT NOT NULL, product_count INTEGER NOT NULL
    )""")


def import_inventory(file_path):
    """Staging + ein atomarer D1-Batch für den Wechsel des Gesamtbestands."""
    file_path = Path(file_path)
    products = read_inventory(file_path)
    run_id = uuid.uuid4().hex
    sha = hashlib.sha256(file_path.read_bytes()).hexdigest()
    client = D1Client()
    try:
        ensure_tables(client)
        cols = ", ".join(["run_id"] + COLUMNS)
        placeholders = ", ".join("?" for _ in range(len(COLUMNS) + 1))
        sql = f"INSERT INTO {STAGE_TABLE} ({cols}) VALUES ({placeholders})"
        # Transaktionale kleine Batches; die sichtbare products-Tabelle bleibt
        # während der gesamten Uploadphase unverändert.
        for offset in range(0, len(products), 25):
            chunk = products[offset:offset+25]
            client.query(batch=[{"sql": sql, "params": [run_id] + [p[c] for c in COLUMNS]} for p in chunk])
            log_info("database", f"Staging: {min(offset+25, len(products))}/{len(products)}")

        check = client.query(
            f"SELECT COUNT(*) AS n FROM {STAGE_TABLE} WHERE run_id = ?", [run_id]
        )
        count = check[0]["results"][0]["n"]
        if count != len(products):
            raise RuntimeError(f"Staging unvollständig: {count} statt {len(products)}")

        now = datetime.now(timezone.utc).isoformat()
        field_names = ", ".join(COLUMNS)
        field_select = ", ".join(COLUMNS)
        # D1 batch() ist transaktional: entweder vollständig neuer Stand oder alter.
        client.query(batch=[
            {"sql": "DELETE FROM products", "params": []},
            {"sql": f"INSERT INTO products ({field_names}, updated_at) SELECT {field_select}, ? FROM {STAGE_TABLE} WHERE run_id = ?", "params": [now, run_id]},
            {"sql": "INSERT INTO product_imports (run_id, source_file, source_sha256, imported_at, product_count) VALUES (?, ?, ?, ?, ?)",
             "params": [run_id, file_path.name, sha, now, len(products)]},
            {"sql": f"DELETE FROM {STAGE_TABLE} WHERE run_id = ?", "params": [run_id]},
        ])
        log_info("database", f"D1 aktualisiert: {len(products)} Produkte, Import {run_id}")
        return len(products)
    finally:
        client.close()
