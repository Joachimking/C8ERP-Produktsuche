"""Login bei C8ERP mit konfigurierbaren Wartezeiten.

Die Funktion login() bleibt kompatibel mit main.py und liefert
(playwright, browser, context, page) zurück.
"""

import os
import time

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

from bots.logger_bot import log_error, log_info


load_dotenv()


def _timeout_seconds(env_name: str, default: int) -> int:
    """Liest einen positiven Timeout-Wert aus .env."""
    raw = os.getenv(env_name, str(default)).strip()
    try:
        value = int(raw)
    except ValueError as exc:
        raise ValueError(
            f"{env_name} muss eine ganze Zahl in Sekunden sein (aktuell: {raw!r})."
        ) from exc

    if value < 1:
        raise ValueError(f"{env_name} muss mindestens 1 Sekunde betragen.")
    return value


def _report_center_visible(page, label: str) -> bool:
    """Prüft das tatsächlich sichtbare Berichtszentrum, auch in Frames."""
    try:
        for frame in page.frames:
            locator = frame.get_by_text(label, exact=True)
            for index in range(min(locator.count(), 10)):
                if locator.nth(index).is_visible():
                    return True
    except Exception:
        return False
    return False


def _login_fields_visible(page) -> bool:
    """Prüft, ob die Login-Maske noch sichtbar ist."""
    try:
        password_fields = page.get_by_placeholder("登录密码")
        for index in range(min(password_fields.count(), 10)):
            if password_fields.nth(index).is_visible():
                return True
    except Exception:
        # Bei Navigation kann die Seite kurzzeitig wechseln.
        pass
    return False


def _login_error_message(page) -> str | None:
    """Liest bekannte C8ERP-Fehlertexte ohne sensible Felder zu loggen."""
    try:
        body_text = page.locator("body").inner_text(timeout=5000)
    except Exception:
        return None

    known_errors = (
        "Login incorrect",
        "登录失败",
        "登录错误",
        "用户名或密码错误",
        "用户名或密码不正确",
        "账号或密码错误",
        "企业ID错误",
        "企业ID不存在",
        "密码错误",
    )
    text_lower = body_text.lower()
    for message in known_errors:
        if message.lower() in text_lower:
            return message
    return None


def login():
    website_url = os.getenv("WEBSITE_URL")
    company_id = os.getenv("COMPANY_ID")
    username = os.getenv("USERNAME")
    password = os.getenv("PASSWORD")

    if not website_url:
        raise ValueError("WEBSITE_URL fehlt in der .env")
    if not company_id:
        raise ValueError("COMPANY_ID fehlt in der .env")
    if not username:
        raise ValueError("USERNAME fehlt in der .env")
    if not password:
        raise ValueError("PASSWORD fehlt in der .env")

    # Alle Werte sind Sekunden, nicht Millisekunden.
    page_timeout = _timeout_seconds("LOGIN_PAGE_TIMEOUT_SECONDS", 120)
    login_timeout = _timeout_seconds("LOGIN_WAIT_SECONDS", 300)
    ready_timeout = _timeout_seconds("LOGIN_READY_TIMEOUT_SECONDS", 300)
    report_center = os.getenv("REPORT_CENTER", "报表中心").strip() or "报表中心"

    playwright = None
    browser = None
    page = None

    try:
        playwright = sync_playwright().start()
        browser = playwright.chromium.launch(headless=os.getenv("HEADLESS", "true").strip().lower() in ("true", "1", "yes", "on"))
        context = browser.new_context()
        page = context.new_page()

        page.set_default_timeout(page_timeout * 1000)
        page.set_default_navigation_timeout(page_timeout * 1000)

        log_info("login", "Browser wird gestartet.")
        log_info(
            "login",
            f"Wartezeiten: Seitenaufbau={page_timeout}s, "
            f"Anmeldung={login_timeout}s, Berichtszentrum={ready_timeout}s.",
        )

        page.goto(
            website_url,
            wait_until="domcontentloaded",
            timeout=page_timeout * 1000,
        )
        log_info("login", f"Website wurde geöffnet: {page.url}")

        # Vorhandenen Login-Ablauf unverändert beibehalten.
        page.get_by_placeholder("用户名").first.fill(username)
        page.get_by_placeholder("登录密码").first.fill(password)
        page.get_by_placeholder("请输入企业ID").first.fill(company_id)
        log_info("login", "Login-Daten wurden eingetragen.")

        log_info("login", "Login-Schaltfläche wird geklickt.")
        page.get_by_text("登录", exact=True).first.click()
        log_info("login", "Warte auf Abschluss des Login-Vorgangs.")

        # Zuerst maximal LOGIN_WAIT_SECONDS auf das Verlassen der Maske
        # oder das bereits geladene Berichtszentrum warten.
        login_deadline = time.monotonic() + login_timeout
        last_status_log = time.monotonic()
        while time.monotonic() < login_deadline:
            if page.is_closed():
                raise RuntimeError("Der C8ERP-Browser wurde beim Login geschlossen.")

            if _report_center_visible(page, report_center):
                log_info("login", "Berichtszentrum ist sichtbar: Login erfolgreich.")
                print(f"Login erfolgreich: {page.url}")
                return playwright, browser, context, page

            if not _login_fields_visible(page):
                log_info("login", "Login-Maske wurde verlassen; warte auf das Hauptmenü.")
                break

            if time.monotonic() - last_status_log >= 30:
                log_info("login", "C8ERP verarbeitet den Login weiterhin ...")
                last_status_log = time.monotonic()

            page.wait_for_timeout(1000)
        else:
            error_text = _login_error_message(page)
            if error_text:
                raise RuntimeError(f"C8ERP Login fehlgeschlagen: {error_text}")
            raise RuntimeError(
                f"Login-Maske nach {login_timeout} Sekunden noch sichtbar. "
                "C8ERP hat die Anmeldung nicht abgeschlossen."
            )

        # Eine verschwundene Login-Maske allein ist kein sicherer Login.
        # Der Download-Bot braucht das tatsächliche Menü 报表中心.
        log_info("login", f"Warte auf das C8ERP-Hauptmenü '{report_center}'.")
        ready_deadline = time.monotonic() + ready_timeout
        last_status_log = time.monotonic()
        while time.monotonic() < ready_deadline:
            if page.is_closed():
                raise RuntimeError("Der C8ERP-Browser wurde beim Laden geschlossen.")

            if _report_center_visible(page, report_center):
                log_info("login", f"Login erfolgreich. Berichtszentrum sichtbar. URL: {page.url}")
                print(f"Login erfolgreich: {page.url}")
                return playwright, browser, context, page

            if time.monotonic() - last_status_log >= 30:
                log_info("login", "Warte weiterhin auf das C8ERP-Hauptmenü ...")
                last_status_log = time.monotonic()

            page.wait_for_timeout(1000)

        error_text = _login_error_message(page)
        if error_text and _login_fields_visible(page):
            raise RuntimeError(f"C8ERP Login fehlgeschlagen: {error_text}")
        raise RuntimeError(
            f"C8ERP-Hauptmenü '{report_center}' wurde innerhalb von "
            f"{ready_timeout} Sekunden nach Verlassen der Login-Maske "
            "nicht sichtbar."
        )

    except Exception as error:
        log_error("login", error, page)
        if browser is not None:
            try:
                browser.close()
            except Exception:
                pass
        if playwright is not None:
            try:
                playwright.stop()
            except Exception:
                pass
        raise
