# -*- coding: utf-8 -*-
# API Vercel: GET /api/genera?anno=2026&entreprise=...&collaborateur=...&mission=...
# Restituisce il file .xlsx generato in memoria come download.
import os
import sys
import traceback
from urllib.parse import quote
from fastapi import FastAPI, HTTPException, Request, Response

# su Vercel la cartella api/ non e' sempre in sys.path: la aggiungo esplicitamente
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from builder import genera_xlsx

app = FastAPI(title="Flexsis – Rapport annuel")


@app.exception_handler(Exception)
async def errore_generico(request: Request, exc: Exception):
    # senza questo handler Vercel risponde 500 FUNCTION_INVOCATION_FAILED opaco;
    # lo stacktrace va su stderr e appare nei log della funzione su Vercel
    traceback.print_exc()
    return Response(
        content='{"detail": "Erreur lors de la génération du fichier"}',
        status_code=500,
        media_type="application/json",
    )


@app.get("/api/genera")
def genera(anno: int = 0, entreprise: str = "", collaborateur: str = "", mission: str = ""):
    if not anno or anno < 1900 or anno > 2999:
        raise HTTPException(status_code=400, detail="Année non valide (ex. 2026)")
    mission_val = None
    if mission.strip():
        try:
            mission_val = int(mission.strip())
        except ValueError:
            raise HTTPException(status_code=400, detail="Mission N° non valide")
    data, filename = genera_xlsx(anno, entreprise.strip(), collaborateur.strip(), mission_val)
    # Content-Disposition con nome UTF-8 (supporta spazi e accenti)
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
        },
    )


@app.get("/api/health")
def health():
    return {"status": "ok", "python": sys.version.split()[0]}
