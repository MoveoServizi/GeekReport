"""
mail/graph_client.py — Autenticazione app-only (client credentials) e invio email
via Microsoft Graph, per le mailbox condivise Microsoft 365 (Exchange Online).

Le credenziali dell'app Azure AD sono condivise da tutte le mailbox Graph (un solo
App Registration invia "come" qualsiasi mailbox a cui è stato autorizzato tramite
un'Application Access Policy in Exchange Online) e si leggono da variabili
d'ambiente (file .env, non committato):
  GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET
"""

import base64
import mimetypes
import os
import time
from pathlib import Path
from typing import Optional

import msal
import requests
from dotenv import load_dotenv

load_dotenv()

GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


def _get_env(name: str) -> str:
    return os.environ.get(name, "").strip()


class GraphClient:
    """Client Graph riutilizzabile per un batch di invii.

    Non mantiene una connessione persistente (Graph è HTTP stateless): il "riuso"
    riguarda solo l'app MSAL, che mantiene internamente in cache il token finché
    resta valido (stesso ruolo di SMTPClient per il batch SMTP)."""

    def __init__(self, account: dict, timeout: int = 30):
        self.account = account
        self.timeout = timeout
        self._app = None

    def _confidential_app(self):
        if self._app is None:
            tenant_id = _get_env("GRAPH_TENANT_ID")
            client_id = _get_env("GRAPH_CLIENT_ID")
            client_secret = _get_env("GRAPH_CLIENT_SECRET")
            if not (tenant_id and client_id and client_secret):
                raise RuntimeError(
                    "Credenziali Microsoft Graph mancanti: imposta GRAPH_TENANT_ID, "
                    "GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET nel file .env"
                )
            self._app = msal.ConfidentialClientApplication(
                client_id,
                authority=f"https://login.microsoftonline.com/{tenant_id}",
                client_credential=client_secret,
            )
        return self._app

    def get_token(self) -> str:
        result = self._confidential_app().acquire_token_for_client(scopes=GRAPH_SCOPE)
        if "access_token" not in result:
            error = result.get("error_description") or result.get("error") or "errore sconosciuto"
            raise RuntimeError(f"Autenticazione Microsoft Graph fallita: {error}")
        return result["access_token"]

    def close(self):
        # Nessuna connessione persistente da chiudere.
        pass


def verifica_credenziali_graph(account: dict, timeout: int = 20) -> tuple[bool, str]:
    """
    Verifica che l'app Graph riesca ad autenticarsi (tenant/client id/secret validi).

    NOTA: non verifica il permesso di invio sulla singola mailbox — Graph non offre
    un endpoint "dry-run" con solo il permesso Mail.Send. Quello va verificato con
    un invio di test reale (pulsante "Test" già presente in Settings).
    """
    email = (account.get("email") or "").strip()
    if not email:
        return False, "Email mittente mancante"

    try:
        GraphClient(account, timeout=timeout).get_token()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def _build_attachment(
    data: bytes,
    filename: str,
    content_type: Optional[str],
    inline: bool = False,
    content_id: Optional[str] = None,
) -> dict:
    attachment = {
        "@odata.type": "#microsoft.graph.fileAttachment",
        "name": filename,
        "contentType": content_type or "application/octet-stream",
        "contentBytes": base64.b64encode(data).decode("ascii"),
    }
    if inline:
        attachment["isInline"] = True
        attachment["contentId"] = content_id or filename
    return attachment


def send_email_graph(
    account: dict,
    to_address: str,
    subject: str,
    body: str,
    pdf_bytes: Optional[bytes] = None,
    pdf_filename: Optional[str] = None,
    attachments_ram: Optional[list[dict]] = None,
    body_html: Optional[str] = None,
    inline_images: Optional[list[dict]] = None,
    client: Optional[GraphClient] = None,
    retries: int = 2,
):
    attachments: list[dict] = []

    if pdf_bytes:
        attachments.append(_build_attachment(pdf_bytes, pdf_filename or "busta.pdf", "application/pdf"))

    if attachments_ram:
        for att in attachments_ram:
            attachments.append(_build_attachment(att["data"], att["filename"], att.get("mimetype")))

    # Graph (a differenza di SMTP) non supporta un vero multipart/alternative
    # testo+HTML in un'unica sendMail: se c'è l'HTML (che include già il testo
    # convertito + la firma) si invia quello, altrimenti il solo testo semplice.
    if inline_images and body_html:
        for inline in inline_images:
            path = Path(inline.get("path"))
            if not path.exists():
                continue
            data = path.read_bytes()
            cid = inline.get("cid") or path.stem
            content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
            attachments.append(_build_attachment(data, path.name, content_type, inline=True, content_id=cid))

    message = {
        "subject": subject,
        "body": {
            "contentType": "HTML" if body_html else "Text",
            "content": body_html or (body or ""),
        },
        "toRecipients": [
            {"emailAddress": {"address": addr.strip()}}
            for addr in (to_address or "").split(",")
            if addr.strip()
        ],
    }
    if attachments:
        message["attachments"] = attachments

    payload = {"message": message, "saveToSentItems": True}

    local_client = None
    try:
        mail_client = client or GraphClient(account)
        if client is None:
            local_client = mail_client

        url = f"{GRAPH_BASE_URL}/users/{account['email']}/sendMail"
        last_exc = None

        for attempt in range(retries + 1):
            try:
                token = mail_client.get_token()
                resp = requests.post(
                    url,
                    headers={
                        "Authorization": f"Bearer {token}",
                        "Content-Type": "application/json",
                    },
                    json=payload,
                    timeout=mail_client.timeout,
                )
            except requests.RequestException as exc:
                last_exc = exc
                if attempt < retries:
                    time.sleep(min(1.0 * (2 ** attempt), 8.0))
                    continue
                raise

            if resp.status_code == 202:
                # sendMail non restituisce l'id del messaggio. Il request-id è
                # comunque utile per correlare l'invio con i log Microsoft 365.
                return resp.headers.get("request-id", "")

            last_exc = RuntimeError(f"Graph sendMail fallito ({resp.status_code}): {resp.text[:300]}")
            if attempt < retries:
                retry_after = resp.headers.get("Retry-After")
                delay = float(retry_after) if retry_after and retry_after.isdigit() else min(1.0 * (2 ** attempt), 8.0)
                time.sleep(delay)
                continue
            raise last_exc

        if last_exc:
            raise last_exc
    except Exception as exc:
        raise RuntimeError(f"Errore invio email (Graph) a {to_address}: {exc}")
    finally:
        if local_client is not None:
            local_client.close()
