"""C8ERP -> XLS -> Cloudflare D1. Ein Start führt genau einen Export aus."""

import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv

from bots.logger_bot import log_error, log_info, setup_logging
from bots.login_bot import login
from bots.download_bot import download_inventory_report
from bots.database_bot import import_inventory


def main():
    load_dotenv()
    setup_logging()
    parser = argparse.ArgumentParser(description="C8ERP Cloud-Datenbank-Synchronisierung")
    parser.add_argument("--file", help="Vorhandene XLS/XLSX-Datei importieren, ohne C8ERP-Login")
    args = parser.parse_args()

    if args.file:
        count = import_inventory(Path(args.file))
        print(f"Import erfolgreich: {count} Produkte")
        return

    playwright = browser = context = page = None
    try:
        playwright, browser, context, page = login()
        folder = Path("data") / datetime.now().strftime("%Y-%m-%d") / "downloads"
        downloaded = download_inventory_report(page, folder)
        log_info("main", f"Bericht heruntergeladen: {downloaded}")
    finally:
        if context is not None:
            context.close()
        if browser is not None:
            browser.close()
        if playwright is not None:
            playwright.stop()

    count = import_inventory(downloaded)
    print(f"D1 erfolgreich aktualisiert: {count} Produkte")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        try:
            log_error("main", exc)
        except Exception:
            pass
        print(f"FEHLER bei der Synchronisierung (Typ: {type(exc).__name__}). Details nur lokal prüfen.", file=sys.stderr)
        raise SystemExit(1)
