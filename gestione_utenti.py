"""Utenti di MedicairGeek (file utenti.json, password salvate solo come hash).

Stesso schema di medicair-matricole. Gli utenti si gestiscono SOLO da qui,
da terminale (non c'e' nessuna pagina web per modificarli). Dalla cartella del progetto:

    venv\\Scripts\\python.exe gestione_utenti.py lista
    venv\\Scripts\\python.exe gestione_utenti.py aggiungi  NOME     (chiede la password)
    venv\\Scripts\\python.exe gestione_utenti.py password  NOME     (cambia la password)
    venv\\Scripts\\python.exe gestione_utenti.py rimuovi   NOME
    venv\\Scripts\\python.exe gestione_utenti.py link      NOME     (link quick-login da mettere nel QR)
    venv\\Scripts\\python.exe gestione_utenti.py importa             (importa credentials.txt, una tantum)

Le modifiche valgono subito, senza riavviare il server.

ATTENZIONE: il QR dell'Operatore contiene il link quick-login con la password
codificata dentro. Se cambi la password di "operatore" il QR stampato smette
di funzionare: va rigenerato con il comando "link".
"""
from __future__ import annotations

import base64
import getpass
import json
import os
import sys
import threading

from werkzeug.security import check_password_hash, generate_password_hash

CARTELLA = os.path.dirname(os.path.abspath(__file__))
FILE_UTENTI = os.path.join(CARTELLA, "utenti.json")
FILE_CREDENZIALI_VECCHIO = os.path.join(CARTELLA, "credentials.txt")
URL_QUICK_LOGIN = "/MedicairGeek/quick-login?token="
MIN_CARATTERI = 4

_lock = threading.Lock()
_HASH_FINTO = generate_password_hash("x")


def normalizza(nome: str | None) -> str:
    return (nome or "").strip().lower()


def carica_utenti() -> dict[str, str]:
    """{nome_utente: hash_password}"""
    try:
        with open(FILE_UTENTI, "r", encoding="utf-8") as f:
            return json.load(f).get("utenti", {})
    except (FileNotFoundError, ValueError):
        return {}


def esiste(nome: str | None) -> bool:
    return normalizza(nome) in carica_utenti()


def _salva_utenti(utenti: dict[str, str]) -> None:
    tmp = FILE_UTENTI + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"utenti": utenti}, f, indent=2, ensure_ascii=False)
    os.replace(tmp, FILE_UTENTI)


def verifica(nome: str | None, password: str | None) -> bool:
    """True se nome e password sono corretti (nome non sensibile a maiuscole)."""
    h = carica_utenti().get(normalizza(nome))
    if not h:
        # confronto comunque, cosi' i tempi di risposta non rivelano se l'utente esiste
        check_password_hash(_HASH_FINTO, password or "")
        return False
    return check_password_hash(h, password or "")


def imposta_password(nome: str, password: str) -> None:
    nome = normalizza(nome)
    with _lock:
        utenti = carica_utenti()
        utenti[nome] = generate_password_hash(password)
        _salva_utenti(utenti)


def rimuovi(nome: str) -> bool:
    nome = normalizza(nome)
    with _lock:
        utenti = carica_utenti()
        if utenti.pop(nome, None) is None:
            return False
        _salva_utenti(utenti)
        return True


def token_quick_login(nome: str, password: str) -> str:
    """Token del QR: base64 di "Nome:password" (formato dei QR gia' stampati)."""
    return base64.b64encode(f"{nome}:{password}".encode("utf-8")).decode("ascii")


def importa_da_credentials_txt() -> list[str]:
    """Importa le righe username:password del vecchio credentials.txt (hash)."""
    if not os.path.exists(FILE_CREDENZIALI_VECCHIO):
        return []
    importati = []
    with open(FILE_CREDENZIALI_VECCHIO, "r", encoding="utf-8") as f:
        for riga in f:
            riga = riga.strip()
            if not riga or riga.startswith("#") or ":" not in riga:
                continue
            nome, password = riga.split(":", 1)
            nome, password = normalizza(nome), password.strip()
            if nome and password:
                imposta_password(nome, password)
                importati.append(nome)
    return importati


def _chiedi_password() -> str:
    print("(mentre scrivi la password non compare nulla: e' normale)")
    while True:
        p1 = getpass.getpass("Password: ")
        if len(p1) < MIN_CARATTERI:
            print(f"  -> la password deve avere almeno {MIN_CARATTERI} caratteri\n")
            continue
        if p1 != getpass.getpass("Ripeti password: "):
            print("  -> le due password non coincidono, riprova\n")
            continue
        return p1


def main(argv: list[str]) -> int:
    comandi = ("lista", "aggiungi", "password", "rimuovi", "link", "importa")
    if not argv or argv[0] not in comandi:
        print(__doc__)
        return 1
    comando = argv[0]

    if comando == "lista":
        utenti = carica_utenti()
        print("\n".join(sorted(utenti)) if utenti else "(nessun utente)")
        return 0

    if comando == "importa":
        importati = importa_da_credentials_txt()
        if not importati:
            print("Nessun utente importato (credentials.txt assente o vuoto)")
            return 1
        print("Importati: " + ", ".join(importati))
        print("Ora puoi cancellare credentials.txt: il login usa solo utenti.json.")
        return 0

    if len(argv) < 2:
        print("Manca il nome utente")
        return 1
    nome = normalizza(argv[1])
    presente = esiste(nome)

    if comando == "aggiungi":
        if presente:
            print(f"L'utente '{nome}' esiste gia' (usa 'password' per cambiarla)")
            return 1
        imposta_password(nome, _chiedi_password())
        print(f"Utente '{nome}' aggiunto")
    elif comando == "password":
        if not presente:
            print(f"Utente '{nome}' inesistente")
            return 1
        imposta_password(nome, _chiedi_password())
        print(f"Password di '{nome}' aggiornata")
        if nome == "operatore":
            print("ATTENZIONE: il QR dell'Operatore va rigenerato (comando 'link').")
    elif comando == "rimuovi":
        print(f"Utente '{nome}' rimosso" if rimuovi(nome) else f"Utente '{nome}' inesistente")
    elif comando == "link":
        if not presente:
            print(f"Utente '{nome}' inesistente")
            return 1
        password = getpass.getpass(f"Password attuale di '{nome}': ")
        if not verifica(nome, password):
            print("Password errata")
            return 1
        # usa il nome passato cosi' com'e' scritto (es. "Operatore"), il login non distingue maiuscole
        print(URL_QUICK_LOGIN + token_quick_login(argv[1].strip(), password))
        print("(anteponi l'indirizzo del server, es. http://SERVER:3100)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
