"""Datensparsames Logging für öffentliche GitHub-Actions-Protokolle.

Keine Exceptions, URLs, Produktwerte, API-Responses oder Screenshots im Log.
"""

import logging
import os
import re
from pathlib import Path


SENSITIVE_KEYS = ("PASSWORD", "USERNAME", "COMPANY_ID", "WEBSITE_URL", "CLOUDFLARE_API_TOKEN", "CLOUDFLARE_ACCOUNT_ID", "CLOUDFLARE_DATABASE_ID")


def _sanitize(message):
    value = str(message)
    for key in SENSITIVE_KEYS:
        secret = os.environ.get(key, "")
        if secret and len(secret) >= 3:
            value = value.replace(secret, "[GEHEIM]")
    value = re.sub(r"https?://[^\s]+", "[URL]", value, flags=re.IGNORECASE)
    value = re.sub(r"(?i)bearer\s+\S+", "Bearer [GEHEIM]", value)
    return value


def setup_logging() -> None:
    Path("logs").mkdir(parents=True, exist_ok=True)
    # Standardmäßig nur lokale Logdatei. GitHub zeigt ohnehin stdout/stderr.
    logging.basicConfig(
        filename="logs/automation.log",
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        force=True,
    )


def log_info(step: str, message: str) -> None:
    logging.info("[%s] %s", _sanitize(step), _sanitize(message))


def log_error(step: str, error: Exception, page=None) -> None:
    # Fehlermeldung und Stacktrace können Tokens, URLs und Firmendaten
    # enthalten. Nur den Exception-Typ protokollieren.
    logging.error("[%s] Vorgang fehlgeschlagen (Fehlertyp: %s)",
                  _sanitize(step), type(error).__name__)
    # KEIN Screenshot: Auch Login-Felder/Bestände könnten sichtbar sein.
