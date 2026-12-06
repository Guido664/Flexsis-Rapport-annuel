# -*- coding: utf-8 -*-
# API Vercel: GET /api/genera?anno=2026&entreprise=...&collaborateur=...&mission=...
# Restituisce il file .xlsx generato in memoria come download.
from urllib.parse import quote
from fastapi import FastAPI, HTTPException, Response
from builder import genera_xlsx

app = FastAPI(title="Flexsis – Rapport annuel")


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
    return {"status": "ok"}
