# app.py
"""Entry-point Flask.

Nuova nomenclatura pagine:
- /MedicairGeek                -> Home (templates/home.html)
- /MedicairGeek/reportIncidente -> Report incidenti (Blueprint: report_incidente_bp)
- /MedicairGeek/reportIntervento -> Report intervento (placeholder, templates/reportIntervento.html)
- /MedicairGeek/storicoReport  -> Storico Report (Blueprint: consulta_report_bp)
- /MedicairGeek/disallineamentoQr -> Disallineamento QR (Blueprint: disallineamento_qr_bp)
"""
from __future__ import annotations

import base64
import binascii
import secrets
import threading
import time
from datetime import datetime, timedelta
from pathlib import Path

from flask import Flask, render_template, redirect, request, session, url_for

import gestione_utenti
from log_utils import log_activity
from report_incidente import report_incidente_bp
from consulta_report import consulta_report_bp
from info_impianto import ensure_info_impianto_cache, info_impianto_bp
from disallineamento_qr import disallineamento_qr_bp


# ------------------------------------------------------------------ login
# Utenti in utenti.json (password solo come hash), gestiti da terminale con
#   venv\Scripts\python.exe gestione_utenti.py lista|aggiungi|password|rimuovi|link
# Il QR dell'Operatore punta a /MedicairGeek/quick-login?token=<base64 di Operatore:password>
AUTH_ENABLED = True  # False = bypass completo dell'autenticazione (solo per debug locale)
PREFIX = "/MedicairGeek"
FILE_SECRET = Path(__file__).resolve().parent / ".secret_key"
LOGIN_EXEMPT = (
    f"{PREFIX}/login",
    f"{PREFIX}/logout",
    f"{PREFIX}/quick-login",
    f"{PREFIX}/static/",
)

# blocco anti brute-force: max 5 tentativi errati per IP in 10 minuti
_tentativi: dict[str, list[float]] = {}
_lock_tentativi = threading.Lock()
MAX_TENTATIVI, FINESTRA_SEC = 5, 600


def chiave_segreta() -> str:
    """Chiave per firmare i cookie di sessione, creata al primo avvio."""
    try:
        k = FILE_SECRET.read_text(encoding="utf-8").strip()
        if k:
            return k
    except FileNotFoundError:
        pass
    k = secrets.token_hex(32)
    FILE_SECRET.write_text(k, encoding="utf-8")
    return k


def _ip_client() -> str:
    # dietro Caddy l'IP vero e' in X-Forwarded-For
    return request.headers.get("X-Forwarded-For", "").split(",")[0].strip() or request.remote_addr or "?"


def _bloccato(ip: str) -> bool:
    adesso = time.time()
    with _lock_tentativi:
        lista = [t for t in _tentativi.get(ip, []) if adesso - t < FINESTRA_SEC]
        _tentativi[ip] = lista
        return len(lista) >= MAX_TENTATIVI


def _registra_fallito(ip: str) -> None:
    with _lock_tentativi:
        _tentativi.setdefault(ip, []).append(time.time())


def _next_sicuro(url: str | None) -> str:
    """Accetta solo redirect interni all'app (niente open redirect verso altri siti)."""
    url = (url or "").strip()
    if url.startswith(PREFIX) and not url.startswith("//") and "\\" not in url:
        return url
    return url_for("home")


def _apri_sessione(nome: str) -> None:
    session.clear()
    session.permanent = True
    session["user"] = gestione_utenti.normalizza(nome)


def is_exempt_path(path: str) -> bool:
    return any(path == p or path.startswith(p) for p in LOGIN_EXEMPT)


def create_app() -> Flask:
    app = Flask(__name__, static_folder="static", static_url_path="/MedicairGeek/static")
    app.config.update(
        SECRET_KEY=chiave_segreta(),
        MAX_CONTENT_LENGTH=300 * 1024 * 1024,  # 300MB
        SESSION_COOKIE_NAME="medicair_geek",
        SESSION_COOKIE_PATH=PREFIX,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        # 7 giorni: l'operatore sul campo non deve riscansionare il QR ogni turno
        PERMANENT_SESSION_LIFETIME=timedelta(days=7),
    )

    if AUTH_ENABLED and not gestione_utenti.carica_utenti():
        print("[Login] Nessun utente in utenti.json: crealo con  python gestione_utenti.py aggiungi NOME")

    @app.context_processor
    def utente_corrente():
        return {"current_user": session.get("user")}

    @app.before_request
    def require_login():
        if not AUTH_ENABLED or is_exempt_path(request.path):
            return None
        utente = session.get("user")
        if utente and gestione_utenti.esiste(utente):
            return None
        session.clear()  # utente rimosso da utenti.json -> fuori subito
        # dopo il login si torna alla pagina richiesta (solo per GET: un POST scaduto torna alla home)
        if request.method == "GET":
            return redirect(url_for("login", next=request.full_path.rstrip("?")))
        return redirect(url_for("login"))

    @app.get("/MedicairGeek/login")
    def login():
        if AUTH_ENABLED and gestione_utenti.esiste(session.get("user")):
            return redirect(_next_sicuro(request.args.get("next")))
        return render_template("login.html", error=None, next=request.args.get("next", ""))

    @app.post("/MedicairGeek/login")
    def login_post():
        ip = _ip_client()
        nome = gestione_utenti.normalizza(request.form.get("username"))
        password = request.form.get("password") or ""
        next_url = _next_sicuro(request.form.get("next"))

        if _bloccato(ip):
            log_activity(f"login_blocked | user={nome or 'unknown'} | ip={ip}")
            errore = "Troppi tentativi errati: riprova fra qualche minuto."
        elif gestione_utenti.verifica(nome, password):
            _apri_sessione(nome)
            log_activity(f"login_success | user={nome} | ip={ip} | next={next_url}")
            return redirect(next_url)
        else:
            _registra_fallito(ip)
            log_activity(f"login_failure | user={nome or 'unknown'} | ip={ip}")
            errore = "Utente o password errati."

        return render_template("login.html", error=errore, next=request.form.get("next", ""), username=nome)

    @app.get("/MedicairGeek/logout")
    def logout():
        user = session.get("user")
        session.clear()
        if user:
            log_activity(f"logout | user={user} | ip={_ip_client()}")
        return redirect(url_for("login"))

    @app.get("/MedicairGeek/quick-login")
    def quick_login():
        """Login da QR: token = base64 di "username:password".

        Il formato resta identico a quello dei QR gia' stampati per l'Operatore,
        ma ora la password viene verificata contro l'hash in utenti.json.
        Il link per un QR si genera con:  python gestione_utenti.py link NOME
        """
        ip = _ip_client()
        token = (request.args.get("token") or "").strip()
        redirect_to = _next_sicuro(request.args.get("next"))

        if _bloccato(ip):
            log_activity(f"quick_login_blocked | ip={ip}")
            return render_template("login.html", error="Troppi tentativi errati: riprova fra qualche minuto.", next="")

        try:
            # alcuni lettori QR sostituiscono "+" con spazio: lo ripristino
            decoded = base64.b64decode(token.replace(" ", "+"), validate=True).decode("utf-8")
            nome, password = decoded.split(":", 1)
        except (binascii.Error, UnicodeDecodeError, ValueError):
            _registra_fallito(ip)
            log_activity(f"quick_login_failure | reason=invalid_token | ip={ip}")
            return render_template("login.html", error="QR non valido: accedi con utente e password.", next="")

        if gestione_utenti.verifica(nome, password):
            _apri_sessione(nome)
            log_activity(f"quick_login_success | user={session['user']} | ip={ip} | next={redirect_to}")
            return redirect(redirect_to)

        _registra_fallito(ip)
        log_activity(f"quick_login_failure | user={gestione_utenti.normalizza(nome) or 'unknown'} | reason=invalid_credentials | ip={ip}")
        return render_template("login.html", error="QR non piu' valido (password cambiata?): accedi con utente e password.", next="")

    try:
        ensure_info_impianto_cache()
    except Exception as exc:
        print(f"[InfoImpianto] Cache init warning: {exc}")

    # Blueprint: report incidente
    app.register_blueprint(report_incidente_bp)

    # Blueprint: consultazione / storico
    app.register_blueprint(consulta_report_bp)

    # Blueprint: info impianto
    app.register_blueprint(info_impianto_bp)

    # Blueprint: disallineamento QR
    app.register_blueprint(disallineamento_qr_bp)

    # Home
    @app.get("/MedicairGeek")
    @app.get("/MedicairGeek/")
    def home():
        return render_template("home.html", title="MedicairGeek", now=datetime.now())

    # Report Intervento (placeholder)
    @app.get("/MedicairGeek/reportIntervento")
    def report_intervento_form():
        return render_template("reportIntervento.html", title="Report Intervento", now=datetime.now())

    return app


app = create_app()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=3570, debug=False)
