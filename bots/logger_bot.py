import logging
from datetime import datetime
from pathlib import Path


def get_today_folder() -> Path:
    today = datetime.now().strftime("%Y-%m-%d")

    folder = Path("data") / today

    folder.mkdir(
        parents=True,
        exist_ok=True,
    )

    return folder


def setup_logging() -> None:
    log_folder = Path("logs")

    log_folder.mkdir(
        parents=True,
        exist_ok=True,
    )

    log_file = log_folder / "automation.log"

    logging.basicConfig(
        filename=log_file,
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        force=True,
    )


def log_info(
    step: str,
    message: str,
) -> None:

    logging.info(
        "[%s] %s",
        step,
        message,
    )


def log_error(
    step: str,
    error: Exception,
    page=None,
) -> None:

    logging.exception(
        "[%s] %s",
        step,
        error,
    )

    if page is not None:

        try:
            screenshot_folder = (
                get_today_folder()
                / "screenshots"
            )

            screenshot_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            timestamp = datetime.now().strftime(
                "%H-%M-%S"
            )

            screenshot_file = (
                screenshot_folder
                / f"fehler_{step}_{timestamp}.png"
            )

            page.screenshot(
                path=str(screenshot_file),
                full_page=True,
            )

            logging.info(
                "[%s] Screenshot gespeichert: %s",
                step,
                screenshot_file,
            )

        except Exception as screenshot_error:

            logging.exception(
                "[%s] Screenshot konnte nicht "
                "gespeichert werden: %s",
                step,
                screenshot_error,
            )