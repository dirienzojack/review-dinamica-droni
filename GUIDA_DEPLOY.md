# Guida alla Pubblicazione Online 24/7 (Gratis: GitHub + Render)

Questa cartella (`cloud_deploy`) è **già pronta** per essere caricata su GitHub e pubblicata online su Render in 5 minuti, così l'aggiornamento Scopus gira **24/7 anche a Mac spento** e la Web App ha un link HTTPS sempre accessibile.

---

## Passo 1 — Crea un repository su GitHub (1 minuto)
1. Vai su https://github.com/new (se non hai un account GitHub, crealo gratis).
2. Nome repository: `review-dinamica-droni` (può essere **Pubblico** o **Privato**; i tuoi segreti API non vengono mai caricati nel codice).
3. Clicca **Create repository** (lascia vuoto, senza README).
4. Apri il Terminale sul Mac e carica questa cartella:
   ```bash
   cd "/Users/dirienzojack/Desktop/Tesi Droni/05_Review_Dinamica_Python/cloud_deploy"
   git init
   git add .
   git commit -m "Prima pubblicazione Review Dinamica Scopus"
   git branch -M main
   git remote add origin https://github.com/TUO_USERNAME/review-dinamica-droni.git
   git push -u origin main
   ```

---

## Passo 2 — Attiva il controllo automatico 24/7 (GitHub Secrets, 1 minuto)
1. Nel tuo repository GitHub vai su **Settings → Secrets and variables → Actions → New repository secret**.
2. Aggiungi il secret obbligatorio:
   - **`SCOPUS_API_KEY`** = `572cd3758e5c8b7a03b1e142eddc5ed7`
3. *(Facoltativo, per l'invio reale delle email newsletter con mittente dedicato tipo `review.droni.scopus@gmail.com`):*
   - **`SMTP_USER`** = indirizzo email mittente dedicato
   - **`SMTP_PASSWORD`** = password per le app SMTP
   - **`APP_BASE_URL`** = l'URL Render ottenuto al Passo 3 (es. `https://review-dinamica-droni.onrender.com`)
4. Vai nella scheda **Actions** del repository → clicca su **Aggiornamento Orario Scopus (24/7)** → **Run workflow** per testarlo subito! Da quel momento girerà automaticamente ogni ora, 24/7.

---

## Passo 3 — Pubblica la Web App HTTPS gratis su Render (2 minuti)
1. Vai su https://render.com → accedi gratis con il tuo account **GitHub**.
2. Clicca **New + → Blueprint** (oppure **Web Service**) e seleziona il repository `review-dinamica-droni`.
3. Render riconosce automaticamente `render.yaml` (`python3 app.py`, piano **Free**).
4. Inserisci **`SCOPUS_API_KEY`** (`572cd3758e5c8b7a03b1e142eddc5ed7`) nelle *Environment Variables* richieste e clicca **Deploy**.
5. Dopo ~30 secondi ottieni il tuo link pubblico HTTPS (es. `https://review-dinamica-droni.onrender.com`) pronto da aprire da qualsiasi dispositivo o inviare al professore!
