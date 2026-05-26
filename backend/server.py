"""
Wrapper FastAPI: monta l'applicazione Flask del gestionale sotto /api/.
Permette di usare l'ambiente preview di Emergent (ingress -> porta 8001 per /api/*).
Per l'uso locale / .exe, esegui invece direttamente: python /app/gestionale/app.py
"""
import os
import sys

from fastapi import FastAPI
from fastapi.responses import RedirectResponse
from a2wsgi import WSGIMiddleware

# Aggiunge la cartella del gestionale al path di import
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "gestionale"))

from app import app as flask_app  # noqa: E402  (Flask application)

# Configura Flask per generare URL con prefisso /api (montato via WSGI)
flask_app.config["APPLICATION_ROOT"] = "/api"

api = FastAPI(title="Gestionale Calze Terapeutiche - Wrapper")


@api.get("/")
async def root_redirect():
    return RedirectResponse(url="/api/", status_code=307)


# Monta l'app Flask sotto /api
api.mount("/api", WSGIMiddleware(flask_app))

# Esporta come `app` per uvicorn
app = api
