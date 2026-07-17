"""Invia una singola email reale per verificare la configurazione Microsoft Graph."""

import argparse
from datetime import datetime

from email_sender import EmailSender


DEFAULT_RECIPIENT = "ufficioprogetti@moveoservizi.com"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--to", default=DEFAULT_RECIPIENT, help="Destinatario del test")
    args = parser.parse_args()

    now = datetime.now().astimezone()
    result = EmailSender().send_email(
        destinatario=args.to,
        oggetto=f"Test invio Microsoft Graph - {now:%d/%m/%Y %H:%M:%S}",
        testo=(
            "Questa è un'email automatica di test inviata tramite Microsoft Graph.\n\n"
            f"Data e ora: {now:%d/%m/%Y %H:%M:%S %Z}\n"
            "Mittente: noreply@moveoservizi.com\n"
        ),
    )

    if result.ok:
        print(f"Email accettata da Microsoft Graph per {result.recipient}.")
        if result.message_id:
            print(f"Request ID: {result.message_id}")
        return 0

    print(f"Invio fallito: {result.error}")
    print(f"Dettagli registrati in: {result.log_file}")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
