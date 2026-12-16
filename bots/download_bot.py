"""C8ERP-Inventarbericht herunterladen, ohne identische Bestände abzulehnen.

Der Bot startet einen Export und speichert den Browser-Download unter
lagerbericht_YYYY-MM-DD_HH-MM.xls(x). Gleicher Dateiinhalt wie am Vortag
ist zulässig: Die eigentliche Auswertung übernimmt der Vergleichsbot.
Ein alter Download-Link darf weiterhin nicht als neuer Export gelten.
"""

import os
import re
import time
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv

from bots.logger_bot import log_error, log_info


load_dotenv()

REPORT_CENTER = os.getenv("REPORT_CENTER", "报表中心")
INVENTORY_REPORT = os.getenv("INVENTORY_REPORT", "库存报表(列表)")
EXPORT_LABELS = tuple(
    value.strip()
    for value in os.getenv(
        "EXPORT_LABELS", "导出Excel|导出报表|导出|下载Excel|下载"
    ).split("|")
    if value.strip()
)
DOWNLOAD_WAIT_SECONDS = max(30, int(os.getenv("DOWNLOAD_WAIT_SECONDS", "330")))
PAGE_READY_TIMEOUT = max(15, int(os.getenv("PAGE_READY_TIMEOUT", "120")))

# Nur echte Lagerbericht-Links. Das allgemeine Label "下载链接" ist nicht
# zwingend anklickbar und kann außerdem zu einem *alten* Export gehören.
DOWNLOAD_REPORT_NAMES = (
    "库存报表(列表).xls",
    "库存报表(列表).xlsx",
    "库存报表.xls",
    "库存报表.xlsx",
    "当前库存报表.xls",
    "当前库存报表.xlsx",
)


def _log(message):
    log_info("download", str(message))


def _frames(page):
    try:
        return list(page.frames)
    except Exception:
        return [page]


def _find_text(page, text, exact=True):
    for frame in _frames(page):
        try:
            locator = frame.get_by_text(text, exact=exact)
            count = locator.count()
            for index in range(min(count, 20)):
                candidate = locator.nth(index)
                try:
                    if candidate.is_visible():
                        return candidate
                except Exception:
                    return candidate
        except Exception:
            continue
    return None


def _click_text(page, text):
    locator = _find_text(page, text, exact=True) or _find_text(page, text, exact=False)
    if locator is None:
        return False
    try:
        locator.scroll_into_view_if_needed(timeout=5000)
    except Exception:
        pass
    try:
        locator.click(timeout=10000)
        return True
    except Exception as error:
        _log(f"Normaler Klick auf '{text}' fehlgeschlagen: {error}")
    try:
        locator.click(timeout=10000, force=True)
        return True
    except Exception as error:
        _log(f"Auch Force-Klick auf '{text}' fehlgeschlagen: {error}")
        return False


def _wait_for_text(page, text, timeout_seconds=PAGE_READY_TIMEOUT):
    _log(f"Warte auf '{text}'.")
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if _find_text(page, text, exact=True) is not None:
            return True
        if _find_text(page, text, exact=False) is not None:
            return True
        _pause(page)
    return False


def _pause(page, milliseconds=1000):
    try:
        page.wait_for_timeout(milliseconds)
    except Exception:
        time.sleep(milliseconds / 1000)


def _safe_filename(extension):
    if extension not in (".xls", ".xlsx"):
        extension = ".xls"
    return "lagerbericht_" + datetime.now().strftime("%Y-%m-%d_%H-%M") + extension


def _unique_target(folder, suffix):
    folder = Path(folder)
    path = folder / _safe_filename(suffix)
    if not path.exists():
        return path
    # Wunschformat bleibt erhalten; bei einer Kollision Sekunden ergänzen.
    stem = "lagerbericht_" + datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    path = folder / (stem + suffix)
    index = 2
    while path.exists():
        path = folder / f"{stem}_{index}{suffix}"
        index += 1
    return path


def _validate_saved_download(target, download_folder):
    """Prüft nur, dass ein echter Download als Excel-Datei gespeichert wurde.

    Ob Lagerdaten gleich geblieben sind, entscheidet der Vergleich der
    Produktnamen und Zahlen im compare_bot – nicht ein Datei-Hash.
    """
    target = Path(target)
    if not target.is_file() or target.stat().st_size < 64:
        raise RuntimeError(f"C8ERP-Download fehlt oder ist auffällig klein: {target}")
    if target.suffix.lower() not in (".xls", ".xlsx"):
        raise RuntimeError(f"C8ERP-Download hat keine Excel-Dateiendung: {target}")
    _log(f"Excel-Download erfolgreich gespeichert: {target} ({target.stat().st_size} Bytes)")
    _log("Ein unveränderter Lagerbestand ist erlaubt; die Inhaltsunterschiede prüft compare_bot.")
    return target


class DownloadWatcher:
    """Playwright-Callbacks merken Downloads nur vor; gespeichert wird später."""

    def __init__(self, download_folder):
        self.download_folder = Path(download_folder)
        self.download_folder.mkdir(parents=True, exist_ok=True)
        self.active = False
        self.pending = []
        self.saved_file = None

    def handle_download(self, download):
        if self.active and self.saved_file is None:
            self.pending.append(download)

    def save_pending_download(self):
        if self.saved_file is not None or not self.pending:
            return self.saved_file
        download = self.pending.pop(0)
        try:
            suggested = download.suggested_filename
        except Exception:
            suggested = "lagerbericht.xls"
        suffix = Path(suggested).suffix.lower()
        if suffix not in (".xls", ".xlsx"):
            # C8ERP meldet gelegentlich eine unpassende Dateiendung.
            suffix = ".xls"
        target = _unique_target(self.download_folder, suffix)
        _log(f"Playwright-Download empfangen: {suggested}")
        _log(f"Speichere echten Browser-Download: {target}")
        download.save_as(str(target))
        self.saved_file = target
        return target


def _find_skip_queue_button(page):
    labels = (
        "跳过队列", "跳过等待", "立即下载", "继续下载", "跳过",
        "Warteschlange überspringen", "Überspringen",
    )
    for label in labels:
        locator = _find_text(page, label, exact=True)
        if locator is None:
            locator = _find_text(page, label, exact=False)
        if locator is None:
            continue
        try:
            locator.click(timeout=7000)
            _log(f"Warteschlange übersprungen: {label}")
            return True
        except Exception as error:
            _log(f"Warteschlangen-Klick '{label}' fehlgeschlagen: {error}")
    return False


def _find_download_link(page):
    """Nur sichtbare Bericht-Dateilinks, kein allgemeines '下载链接'-Label."""
    for label in DOWNLOAD_REPORT_NAMES:
        for exact in (True, False):
            locator = _find_text(page, label, exact=exact)
            if locator is not None:
                return locator
    return None


def _link_signature(locator):
    """Erkennt, ob C8ERP den Link tatsächlich neu angelegt/aktualisiert hat.

    Die JS-Eigenschaft bleibt am DOM-Element hängen, auch wenn Playwright bei
    jeder Abfrage ein neues Locator-Objekt liefert. Kein geänderter DOM-Link
    bedeutet: der alte Download darf NICHT erneut als neu angeklickt werden.
    """
    if locator is None:
        return None
    try:
        return locator.evaluate(
            """el => {
                const node = el.closest('a, [role="link"], button, [onclick]') || el;
                if (!node.__c8erpDownloadIdentity) {
                    node.__c8erpDownloadIdentity = String(Date.now()) + ':' +
                        Math.random().toString(36).slice(2);
                }
                return {
                    identity: node.__c8erpDownloadIdentity,
                    href: node.getAttribute('href') || '',
                    onclick: node.getAttribute('onclick') || '',
                    text: (node.textContent || '').trim().slice(0, 400),
                };
            }""",
            timeout=3000,
        )
    except Exception as error:
        _log(f"Download-Link-Signatur konnte nicht gelesen werden: {error}")
        return None


def _link_is_fresh(before, after):
    if after is None:
        return False
    if before is None:
        return True
    return any(before.get(key) != after.get(key) for key in (
        "identity", "href", "onclick", "text"
    ))


def _find_export_button(page):
    for label in EXPORT_LABELS:
        for exact in (True, False):
            locator = _find_text(page, label, exact=exact)
            if locator is None:
                continue
            # Schutz gegen eine Verwechslung von "下载" als Export-Knopf
            # mit einem bereits existierenden Lagerbericht-Dateilink.
            try:
                is_file_link = locator.evaluate(
                    """el => {
                        const node = el.closest('a, [role="link"], button') || el;
                        const value = (node.getAttribute('href') || '') +
                                      ' ' + (node.textContent || '');
                        return /\\.xlsx?(?:$|\\?|\\s)/i.test(value);
                    }""",
                    timeout=3000,
                )
                if is_file_link:
                    continue
            except Exception:
                pass
            return locator, label
    return None, None


def _read_export_status(page):
    result = []
    for frame in _frames(page):
        try:
            body = frame.locator("body").inner_text(timeout=1500)
        except Exception:
            continue
        if "300s内重复下载无效" in body:
            result.append("C8ERP: Wiederholter Export innerhalb von 300 Sekunden ungültig")
        if "下载请求已加入队列" in body:
            result.append("C8ERP: Export-Anfrage in Warteschlange")
        if "稍后将自动下载文件" in body:
            result.append("C8ERP: Datei soll später automatisch heruntergeladen werden")
    return list(dict.fromkeys(result))


def _activate_export(locator, label):
    try:
        locator.scroll_into_view_if_needed(timeout=5000)
    except Exception:
        pass
    try:
        locator.click(timeout=10000)
    except Exception as error:
        _log(f"Export-Klick '{label}' fehlgeschlagen; Force-Klick wird versucht: {error}")
        locator.click(timeout=10000, force=True)


def download_inventory_report(page, download_folder):
    """Exportiert einen neuen Lagerbericht aus C8ERP und gibt seinen Pfad zurück.

    Eingabe wie bisher: Playwright-Page und Ordner ``data/YYYY-MM-DD/downloads``.
    Der einzige erfolgreiche Abschluss ist ein neuer Playwright-Download.
    """
    download_folder = Path(download_folder)
    download_folder.mkdir(parents=True, exist_ok=True)
    _log(f"Zielordner für C8ERP-Export: {download_folder}")

    if not _wait_for_text(page, REPORT_CENTER):
        raise RuntimeError(f"'{REPORT_CENTER}' wurde nach dem Login nicht gefunden.")
    if not _click_text(page, REPORT_CENTER):
        raise RuntimeError(f"'{REPORT_CENTER}' konnte nicht geöffnet werden.")
    _pause(page, 2000)

    if not _wait_for_text(page, INVENTORY_REPORT):
        raise RuntimeError(f"'{INVENTORY_REPORT}' wurde nicht gefunden.")
    if not _click_text(page, INVENTORY_REPORT):
        raise RuntimeError(f"'{INVENTORY_REPORT}' konnte nicht geöffnet werden.")
    _pause(page, 3000)

    # Ein vorhandener Link ist möglicherweise ein Export von gestern.
    previous_link = _find_download_link(page)
    previous_signature = _link_signature(previous_link)
    if previous_signature:
        _log("Alter C8ERP-Download-Link ist bereits vor dem Export sichtbar. "
             "Er wird NICHT als neuer Export akzeptiert.")

    _log(f"Suche Export-Schaltfläche unter: {EXPORT_LABELS}")
    export_button = None
    export_label = None
    deadline = time.monotonic() + PAGE_READY_TIMEOUT
    while time.monotonic() < deadline:
        export_button, export_label = _find_export_button(page)
        if export_button is not None:
            break
        _pause(page)
    if export_button is None:
        raise RuntimeError(f"Keine Export-Schaltfläche gefunden: {EXPORT_LABELS}")

    watcher = DownloadWatcher(download_folder)
    page.on("download", watcher.handle_download)
    try:
        # Ab jetzt eingehende Downloads gehören zur neuen Export-Aktion.
        watcher.active = True
        _log(f"Starte neuen C8ERP-Export mit genau einem Klick: {export_label}")
        _activate_export(export_button, export_label)
        _log("Neuer Export angefordert. Warte auf einen echten Browser-Download "
             "oder einen erkennbar neu erzeugten Download-Link.")

        started = time.monotonic()
        deadline = started + DOWNLOAD_WAIT_SECONDS
        last_status = ()
        queue_skipped = False
        last_attempted_signature = None
        stale_logged = False

        while time.monotonic() < deadline:
            if watcher.pending:
                saved = watcher.save_pending_download()
                return _validate_saved_download(saved, download_folder)

            if not queue_skipped:
                queue_skipped = _find_skip_queue_button(page)
                if watcher.pending:
                    continue

            current_link = _find_download_link(page)
            current_signature = _link_signature(current_link)
            if _link_is_fresh(previous_signature, current_signature):
                if current_signature != last_attempted_signature:
                    last_attempted_signature = current_signature
                    _log("Neuer/aktualisierter C8ERP-Download-Link erkannt; klicke einmal.")
                    try:
                        current_link.click(timeout=10000)
                    except Exception as error:
                        _log(f"Neuer Link konnte nicht geklickt werden: {error}")
                    if watcher.pending:
                        continue
            elif current_signature and previous_signature and not stale_logged:
                stale_logged = True
                _log("Vorhandener C8ERP-Link ist weiterhin unverändert. "
                     "Aus Sicherheitsgründen wird er nicht erneut angeklickt.")

            status = tuple(_read_export_status(page))
            if status != last_status:
                for item in status:
                    _log(item)
                last_status = status

            _pause(page, 1000)

        if watcher.pending:
            saved = watcher.save_pending_download()
            return _validate_saved_download(saved, download_folder)

        raise RuntimeError(
            "Kein nachweislich neuer C8ERP-Download innerhalb von "
            f"{DOWNLOAD_WAIT_SECONDS} Sekunden. "
            "Ein bereits vorhandener Export-Link wurde absichtlich nicht erneut "
            "angeklickt. Prüfe die Export-Warteschlange und die "
            "300-Sekunden-Sperre von C8ERP. Es wurde keine alte Datei "
            "als heutiger Bericht ausgegeben."
        )
    except Exception as error:
        try:
            log_error("download", error, page)
        except TypeError:
            log_error("download", error)
        raise
    finally:
        watcher.active = False
        try:
            page.remove_listener("download", watcher.handle_download)
        except Exception:
            pass


# Dieses Modul wird vom bestehenden main.py über download_inventory_report()
# aufgerufen; ein separater Start ohne angemeldeten Browser ist nicht möglich.
