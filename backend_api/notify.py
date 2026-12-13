"""Minimal operator-only failure email.

Customer emails are sent by the web app so that signed download links are
generated there. This module exists solely so a failed render cannot go
unnoticed. It deliberately includes only an order ID and an error code.
"""
from __future__ import annotations

import smtplib
from email.message import EmailMessage

from . import config


def operator_failure(order_id: str, error_code: str) -> bool:
    if not config.SMTP_USER or not config.OPERATOR_EMAIL:
        return False

    message = EmailMessage()
    message["Subject"] = f"Monsu render failed - {order_id}"
    message["From"] = config.SMTP_FROM
    message["To"] = config.OPERATOR_EMAIL
    message.set_content(
        f"A document render failed.\n\n"
        f"Order: {order_id}\n"
        f"Error: {error_code}\n\n"
        f"Open /admin to retry. No customer data is included in this alert."
    )

    try:
        with smtplib.SMTP(config.SMTP_HOST, config.SMTP_PORT, timeout=15) as smtp:
            if config.SMTP_USE_TLS:
                smtp.starttls()
            if config.SMTP_USER and config.SMTP_PASS:
                smtp.login(config.SMTP_USER, config.SMTP_PASS)
            smtp.send_message(message)
        return True
    except Exception:  # noqa: BLE001 - notifications must never break the queue
        return False
