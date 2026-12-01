# Gestionale Integrato OF/2024 — Web App Centralizzata

Applicazione Web Streamlit basata su SQLite (`rendicontazione_v2.db`) per la gestione integrata di:
- **Cruscotto Saldi e Rendicontazione AUO (OF/2024)** con calcolo automatico UCS, costi reali, acconti multi-tranche, impegni manuali ed export Excel/CSV/PDF.
- **Anagrafica Dipendenti e Co.co.co** con mansioni, sedi operative, trasversalità, costi orari e gestione dell'orario settimanale contrattuale.
- **Calendario Chiusure Ente e Cartellino Presenze Mensile** per Assunti (giornaliero con causali di legge, inclusa Legge 104 parziale) e Co.co.co.
- **Export Matrice Presenze e Tracciato Buoni Pasto Elettronici (`tracciato_BPE`)** con soglia oraria configurabile (default `8.0` ore) e mappatura matricole.
- **Consuntivo, Allocazione Mensile e Ottimizzazione Previsionale PuLP** con priorità scadenze, vincoli aula/stage, unicità mansione/progetto, vincolo livello trasversale e download PDF diretto da browser.

---

## Pubblicazione come Web App (accessibile da qualsiasi PC)

### Opzione A — Cloud su Render (consigliata, con disco persistente e HTTPS incluso)
1. Carica questo repository su GitHub/GitLab privato (i file `*.db` e `.env` sono già esclusi da `.gitignore` per proteggere i dati sensibili).
2. Su [Render](https://render.com) crea un nuovo **Blueprint** collegando il repository: verrà letto automaticamente `render.yaml` (Docker con solver `coinor-cbc`, disco persistente su `/app/data` e password generata automaticamente in `GESTIONE_CORSI_PASSWORD`).
3. Apri il link HTTPS assegnato da Render da **qualsiasi PC** (ufficio, casa o portatile), effettua il login e carica il tuo database esistente (`rendicontazione_v2.db`) dalla sidebar **💾 Salvataggio & Backup Sicuro → 📤 Ripristina da Backup**.

### Opzione B — Server Aziendale / VPS / NAS con Docker & HTTPS
1. Copia `.env.example` in `.env` e imposta `GESTIONE_CORSI_PASSWORD` (o `GESTIONE_CORSI_USERS` per account multipli) e `APP_DOMAIN`.
2. Copia `rendicontazione_v2.db` dentro la cartella `./data/`.
3. Avvia il servizio:
   - Solo HTTP / Rete interna / Reverse Proxy esistente:
     ```bash
     docker compose up -d --build
     ```
   - Con certificato HTTPS automatico (Let's Encrypt via Caddy, se il dominio punta al server):
     ```bash
     docker compose --profile https up -d --build
     ```

### Opzione C — PC Principale in Ufficio + Accesso da altri PC in Rete Locale (LAN/VPN)
- **Windows**: doppio clic su `avvia_app.bat`.
- **macOS / Linux**: `./avvia_app.sh`.
- L'app è raggiungibile dagli altri PC della stessa rete tramite l'indirizzo `http://<IP-LAN>:8501` mostrato all'avvio.

---

## Sicurezza, Backup e Variabili d'Ambiente
- `GESTIONE_CORSI_PASSWORD`: password unica di accesso (oppure `APP_PASSWORD` in `.streamlit/secrets.toml`).
- `GESTIONE_CORSI_USERS`: login multi-utente opzionale nel formato `utente1:pwd1,utente2:pwd2` (oppure sezione `[users]` in `.streamlit/secrets.toml`).
- `GESTIONE_CORSI_SERVER_MODE=1`: attiva SQLite in modalità `WAL` ad alte prestazioni multiutente; i backup scaricati dalla sidebar usano l'API online SQLite `.backup()` e includono sempre le ultime modifiche.
- `GESTIONE_CORSI_DB_PATH`: percorso personalizzato del database SQLite.
- `GESTIONE_CORSI_SEED_DB`: percorso opzionale di un database iniziale da copiare al primo avvio se `GESTIONE_CORSI_DB_PATH` non esiste ancora.
- `GESTIONE_CORSI_PORT`: porta HTTP locale (default `8501`).

## Test automatici
```bash
python -m unittest discover -s tests -v
```
