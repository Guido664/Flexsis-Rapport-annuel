# Flexsis – Rapport annuel (Vercel)

App web che genera il rapporto annuale Flexsis: un file Excel con tutti i 12 mesi
impilati (un mese per pagina in stampa), scaricabile dal browser.

## Struttura

```
flexsis-vercel/
├── index.html          # form (Anno, Entreprise, Collaborateur, Mission N°)
├── api/
│   ├── index.py        # endpoint FastAPI: /api/genera (download .xlsx)
│   ├── builder.py      # logica di generazione (openpyxl, file in memoria)
│   └── logo.png        # logo Flexsis incluso nel foglio
├── requirements.txt    # fastapi + openpyxl
└── README.md
```

## Deploy


1. Pubblica questa cartella su un repository GitHub (o usa la CLI):

   ```bash
   npm i -g vercel
   cd flexsis-vercel
   vercel            # primo deploy (segui le domande, framework: Other)
   vercel --prod     # deploy in produzione
   ```

2. In alternativa: importa il repository su vercel.com (New Project) —
   il runtime Python viene rilevato da `requirements.txt` e `api/index.py`.

## Uso

- Apri l'URL del deployment: form con Anno, Entreprise, Collaborateur, Mission N°.
- "Genera e scarica" chiama `/api/genera?...` e scarica **Collaborateur_Anno.xlsx**.
- I campi vuoti restano vuoti nel foglio (template pulito).
- Endpoint di controllo: `/api/health`.

## Note

- Il file è generato in memoria: nessun salvataggio su disco, nessun storage.
- Anno valido: 1900–2999. Mission N°: opzionale, deve essere numerico se presente.
- Local test (opzionale): `uvicorn api.index:app` dalla cartella e apri
  `http://127.0.0.1:8000` (serve che openpyxl/fastapi siano installati in locale).
