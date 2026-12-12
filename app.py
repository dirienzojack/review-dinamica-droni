#!/usr/bin/env python3
"""
Web App — Review Dinamica Scopus (Tesi 9 DIMA, Sapienza)
Dashboard locale/cloud (zero dipendenze esterne, solo Python standard library)
che monitora periodicamente la Stringa 5 su Scopus, aggiorna CSV/Excel,
mostra notifiche sui nuovi studi trovati nell'ultima ora e permette
il download immediato dei file aggiornati e l'attivazione facoltativa delle email.
"""

import csv
import datetime
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import urllib.parse
from collections import Counter
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
os.makedirs(DATA_DIR, exist_ok=True)

ENV_PATH = os.path.join(SCRIPT_DIR, ".env")
UPDATER_SCRIPT = os.path.join(SCRIPT_DIR, "aggiorna_review_scopus.py")
CLEAN_CSV = os.path.join(DATA_DIR, "Scopus Stringa 5 Pulito.csv")
RESULTS_XLSX = os.path.join(DATA_DIR, "Risultati Stringa 5.xlsx")
SUMMARY_XLSX = os.path.join(DATA_DIR, "Scopus Stringhe Ricerca Nuove.xlsx")
HISTORY_CSV = os.path.join(DATA_DIR, "storico_aggiornamenti.csv")
NEW_STUDIES_LOG_CSV = os.path.join(DATA_DIR, "nuovi_studi_log.csv")
SUBSCRIBERS_CSV = os.path.join(DATA_DIR, "iscritti_newsletter.csv")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

STRINGA_5 = (
    '(UAV OR UAS OR RPAS OR RPA OR drone* OR "unmanned aerial vehicle" OR '
    '"unmanned aerial system" OR "unmanned aircraft vehicle" OR '
    '"unmanned aircraft system" OR "unmanned aircraft" OR '
    '"uncrewed aerial vehicle" OR "uncrewed aerial system" OR '
    '"uncrewed aircraft" OR "remotely piloted aircraft" OR '
    '"remotely piloted aircraft system") AND industr* AND '
    '(inspect* OR monitor* OR check* OR assess* OR exam* OR verific*)'
)

PORT = int(os.environ.get("PORT", "8501"))
REFRESH_INTERVAL_SECONDS = 3600  # 1 ora


def now_rome():
    """Restituisce data e ora correnti nel fuso orario italiano (Europe/Rome)."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.datetime.now(ZoneInfo("Europe/Rome")).replace(tzinfo=None)
    except Exception:
        return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=1))).replace(tzinfo=None)

# Stato condiviso thread-safe
STATE_LOCK = threading.Lock()
IS_UPDATING = False
LAST_ERROR = ""
NEXT_AUTO_UPDATE_TS = time.time() + REFRESH_INTERVAL_SECONDS
CACHED_DATA = None
CACHED_CSV_MTIME = 0


def load_env():
    cfg = {}
    if os.path.exists(ENV_PATH):
        with open(ENV_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                cfg[k.strip()] = v.strip().strip('"').strip("'")
    for k in ("SCOPUS_API_KEY", "SCOPUS_INSTTOKEN", "SENDER_NAME", "SMTP_HOST", "SMTP_PORT", "SMTP_USER", "SMTP_PASSWORD", "APP_BASE_URL"):
        if os.environ.get(k):
            cfg[k] = os.environ[k]
    return cfg


def load_subscribers():
    subs = []
    if not os.path.exists(SUBSCRIBERS_CSV):
        return subs
    with open(SUBSCRIBERS_CSV, "r", encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            em = (r.get("Email") or "").strip().lower()
            if em:
                subs.append({
                    "Email": em,
                    "Data_Iscrizione": r.get("Data_Iscrizione", ""),
                    "Token": r.get("Token", ""),
                })
    return subs


def save_subscribers(subs):
    tmp = SUBSCRIBERS_CSV + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["Email", "Data_Iscrizione", "Token"])
        w.writeheader()
        w.writerows(subs)
    os.replace(tmp, SUBSCRIBERS_CSV)


def subscribe_email(email_raw):
    em = (email_raw or "").strip().lower()
    if not EMAIL_RE.match(em):
        return False, "Inserisci un indirizzo email valido."
    with STATE_LOCK:
        subs = load_subscribers()
        if any(s["Email"] == em for s in subs):
            return True, "Questo indirizzo email è già iscritto alle notifiche."
        subs.append({
            "Email": em,
            "Data_Iscrizione": now_rome().strftime("%Y-%m-%d %H:%M:%S"),
            "Token": secrets.token_hex(8),
        })
        save_subscribers(subs)
    return True, f"Iscrizione attivata per {em}! Riceverai una mail ad ogni nuovo studio trovato."


def unsubscribe_email(email_raw, token=None):
    em = (email_raw or "").strip().lower()
    if not EMAIL_RE.match(em):
        return False, "Inserisci un indirizzo email valido."
    with STATE_LOCK:
        subs = load_subscribers()
        new_subs = []
        found = False
        for s in subs:
            if s["Email"] == em:
                if token is not None and s["Token"] and s["Token"] != token:
                    return False, "Link di disiscrizione non valido."
                found = True
                continue
            new_subs.append(s)
        if not found:
            return False, "Questo indirizzo email non risulta iscritto."
        save_subscribers(new_subs)
    return True, f"Disiscrizione completata per {em}."


def load_studies_cached():
    global CACHED_DATA, CACHED_CSV_MTIME
    mtime = os.path.getmtime(CLEAN_CSV) if os.path.exists(CLEAN_CSV) else 0
    if CACHED_DATA is not None and mtime == CACHED_CSV_MTIME:
        return CACHED_DATA

    rows = []
    if os.path.exists(CLEAN_CSV):
        with open(CLEAN_CSV, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for r in reader:
                rows.append({
                    "Authors": r.get("Authors", ""),
                    "Title": r.get("Title", ""),
                    "Year": r.get("Year", ""),
                    "Source": r.get("Source title", ""),
                    "Cited": int(r["Cited by"]) if (r.get("Cited by") or "").isdigit() else 0,
                    "Type": r.get("Document Type", ""),
                    "DOI": r.get("DOI", ""),
                    "Link": r.get("Link", ""),
                    "Keywords": r.get("Author Keywords", ""),
                    "EID": r.get("EID", ""),
                })

    years_counter = Counter(r["Year"] for r in rows if r["Year"].isdigit() and int(r["Year"]) >= 2000)
    years_sorted = sorted(years_counter.items(), key=lambda x: int(x[0]))
    sources_counter = Counter(r["Source"] for r in rows if r["Source"])
    top_sources = sources_counter.most_common(10)
    doc_types = Counter(r["Type"] for r in rows if r["Type"]).most_common()

    CACHED_DATA = {
        "rows": rows,
        "years": [{"year": y, "count": c} for y, c in years_sorted],
        "top_sources": [{"source": s, "count": c} for s, c in top_sources],
        "doc_types": [{"type": t, "count": c} for t, c in doc_types],
    }
    CACHED_CSV_MTIME = mtime
    return CACHED_DATA


def read_history():
    hist = []
    if os.path.exists(HISTORY_CSV):
        with open(HISTORY_CSV, "r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                hist.append(r)
    return hist


def read_recent_new_studies(hours=1):
    """Restituisce i nuovi studi rilevati nell'ultima ora (e gli ultimi 30 in totale)."""
    all_new = []
    recent_hour = []
    cutoff = now_rome() - datetime.timedelta(hours=hours)
    if os.path.exists(NEW_STUDIES_LOG_CSV):
        with open(NEW_STUDIES_LOG_CSV, "r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                all_new.append(r)
                ts_str = r.get("Timestamp_Rilevazione", "")
                try:
                    ts = datetime.datetime.strptime(ts_str, "%Y-%m-%d %H:%M:%S")
                    if ts >= cutoff:
                        recent_hour.append(r)
                except ValueError:
                    pass
    all_new.reverse()
    recent_hour.reverse()
    return recent_hour, all_new[:30]


def trigger_scopus_update():
    global IS_UPDATING, LAST_ERROR, NEXT_AUTO_UPDATE_TS
    with STATE_LOCK:
        if IS_UPDATING:
            return {"started": False, "message": "Aggiornamento già in corso."}
        IS_UPDATING = True
        LAST_ERROR = ""
    try:
        proc = subprocess.run(
            [sys.executable, UPDATER_SCRIPT],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "Errore sconosciuto").strip()
            with STATE_LOCK:
                LAST_ERROR = err[-400:]
            return {"ok": False, "error": LAST_ERROR}
        with STATE_LOCK:
            NEXT_AUTO_UPDATE_TS = time.time() + REFRESH_INTERVAL_SECONDS
        return {"ok": True, "output": proc.stdout.strip()}
    except Exception as e:
        with STATE_LOCK:
            LAST_ERROR = str(e)
        return {"ok": False, "error": str(e)}
    finally:
        with STATE_LOCK:
            IS_UPDATING = False


def auto_updater_loop():
    """Controlla automaticamente Scopus ogni 60 minuti in background."""
    global NEXT_AUTO_UPDATE_TS
    while True:
        time.sleep(15)
        if time.time() >= NEXT_AUTO_UPDATE_TS:
            trigger_scopus_update()


def build_status_payload():
    data = load_studies_cached()
    hist = read_history()
    recent_day, latest_new = read_recent_new_studies(hours=24)
    cfg = load_env()

    if hist:
        last = hist[-1]
        tot_all = int(last.get("Totali_Senza_Filtri", 0) or 0)
        tot_en = int(last.get("Solo_Inglese", 0) or 0)
        tot_post = int(last.get("Post_Processing", len(data["rows"])) or len(data["rows"]))
        last_update = last.get("Timestamp", "")
        last_new_count = int(last.get("Nuovi_Studi_Aggiunti", 0) or 0)
        api_view = last.get("API_View", "STANDARD")
    else:
        tot_all, tot_en, tot_post = 7258, 6960, len(data["rows"])
        last_update = "Mai eseguito"
        last_new_count = 0
        api_view = "STANDARD"

    with STATE_LOCK:
        updating = IS_UPDATING
        last_err = LAST_ERROR
        next_in = max(0, int(NEXT_AUTO_UPDATE_TS - time.time()))

    return {
        "stringa_5": STRINGA_5,
        "counts": {
            "total": tot_all,
            "english": tot_en,
            "post_processing": tot_post,
            "removed_no_author": max(0, tot_en - tot_post),
        },
        "last_update": last_update,
        "last_run_new_count": last_new_count,
        "new_last_hour_count": len(recent_day),
        "new_last_hour": recent_day[:30],
        "latest_new_all": latest_new[:20],
        "api_view": api_view,
        "is_updating": updating,
        "last_error": last_err,
        "next_auto_update_seconds": next_in,
        "history": hist[-20:][::-1],
        "charts": {
            "years": data["years"],
            "top_sources": data["top_sources"],
            "doc_types": data["doc_types"],
        },
        "newsletter": {
            "subscribers_count": len(load_subscribers()),
            "sender_configured": bool(cfg.get("SMTP_USER", "").strip() and cfg.get("SMTP_PASSWORD", "").strip()),
        },
    }


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="it">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Review Dinamica Scopus — Droni negli Impianti Industriali</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
  :root {
    --navy: #1F4E78;
    --navy-dark: #153654;
    --accent: #2563EB;
    --green: #15803D;
    --green-bg: #E2EFDA;
    --amber: #B45309;
    --amber-bg: #FEF3C7;
    --bg: #F3F6FA;
    --card: #FFFFFF;
    --text: #1F2937;
    --muted: #6B7280;
    --border: #E5E7EB;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif; background: var(--bg); color: var(--text); line-height: 1.5; }
  header { background: linear-gradient(135deg, var(--navy-dark), var(--navy)); color: #fff; padding: 20px 28px; box-shadow: 0 2px 10px rgba(0,0,0,0.12); }
  .header-inner { max-width: 1280px; margin: 0 auto; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; }
  .title-block h1 { font-size: 1.45rem; font-weight: 700; letter-spacing: -0.01em; }
  .title-block p { font-size: 0.88rem; opacity: 0.88; margin-top: 3px; }
  .header-actions { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
  .update-meta { text-align: right; font-size: 0.82rem; opacity: 0.92; }
  .btn { border: none; border-radius: 8px; padding: 9px 16px; font-size: 0.88rem; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; gap: 7px; text-decoration: none; transition: all 0.15s; }
  .btn-primary { background: #10B981; color: #fff; }
  .btn-primary:hover { background: #059669; }
  .btn-primary:disabled { opacity: 0.6; cursor: wait; }
  .btn-outline { background: #fff; color: var(--navy); border: 1px solid #CBD5E1; }
  .btn-outline:hover { background: #F1F5F9; border-color: var(--navy); }
  .btn-sm { padding: 6px 12px; font-size: 0.8rem; }

  main { max-width: 1280px; margin: 22px auto 48px; padding: 0 20px; display: flex; flex-direction: column; gap: 20px; }

  .notif-banner { border-radius: 12px; padding: 14px 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; border: 1px solid var(--border); background: #fff; box-shadow: 0 1px 4px rgba(0,0,0,0.04); }
  .notif-banner.has-new { background: var(--amber-bg); border-color: #F59E0B; color: #78350F; }
  .notif-banner.up-to-date { background: #ECFDF5; border-color: #A7F3D0; color: #065F46; }
  .notif-left { display: flex; align-items: center; gap: 12px; }
  .dot { width: 11px; height: 11px; border-radius: 50%; flex-shrink: 0; }
  .dot.green { background: #10B981; box-shadow: 0 0 0 4px rgba(16,185,129,0.2); }
  .dot.amber { background: #F59E0B; box-shadow: 0 0 0 4px rgba(245,158,11,0.25); }

  .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 16px; }
  .kpi-card { background: var(--card); border-radius: 12px; padding: 18px 20px; border: 1px solid var(--border); box-shadow: 0 1px 4px rgba(0,0,0,0.04); }
  .kpi-card.highlight { border-color: #86EFAC; background: linear-gradient(180deg, #F0FDF4 0%, #FFFFFF 100%); }
  .kpi-label { font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); font-weight: 600; }
  .kpi-value { font-size: 2rem; font-weight: 800; color: var(--navy); margin-top: 6px; }
  .kpi-card.highlight .kpi-value { color: var(--green); }
  .kpi-sub { font-size: 0.8rem; color: var(--muted); margin-top: 4px; }

  .card { background: var(--card); border-radius: 12px; padding: 20px; border: 1px solid var(--border); box-shadow: 0 1px 4px rgba(0,0,0,0.04); }
  .card-header { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; }
  .card-title { font-size: 1.05rem; font-weight: 700; color: var(--navy); }

  .downloads-row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
  .query-box { background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 8px; padding: 12px 14px; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 0.8rem; color: #334155; word-break: break-word; margin-top: 12px; }

  .charts-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
  @media (max-width: 900px) { .charts-grid { grid-template-columns: 1fr; } }
  .chart-wrap { position: relative; height: 290px; }

  .filters-bar { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; }
  .input, select { padding: 8px 12px; border: 1px solid #CBD5E1; border-radius: 8px; font-size: 0.86rem; background: #fff; color: var(--text); }
  .input.search { flex: 1; min-width: 240px; }

  .table-wrap { overflow-x: auto; }
  table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
  th { background: #F1F5F9; color: var(--navy); font-weight: 700; text-align: left; padding: 10px 12px; border-bottom: 2px solid #CBD5E1; white-space: nowrap; }
  td { padding: 9px 12px; border-bottom: 1px solid #E5E7EB; vertical-align: top; }
  tr:hover td { background: #F8FAFC; }
  a.study-link { color: var(--accent); text-decoration: none; font-weight: 600; }
  a.study-link:hover { text-decoration: underline; }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 0.74rem; font-weight: 600; background: #EFF6FF; color: #1D4ED8; }
  .pagination { display: flex; justify-content: space-between; align-items: center; margin-top: 14px; font-size: 0.84rem; color: var(--muted); }

  .two-col { display: grid; grid-template-columns: 1.2fr 1fr; gap: 20px; }
  @media (max-width: 900px) { .two-col { grid-template-columns: 1fr; } }

  .switch-row { display: flex; align-items: center; gap: 10px; margin-bottom: 14px; }
  .form-grid { display: grid; gap: 10px; }
  .form-grid label { font-size: 0.8rem; font-weight: 600; color: var(--muted); display: block; margin-bottom: 3px; }
  .form-grid input { width: 100%; }
  .msg-ok { color: var(--green); font-size: 0.84rem; font-weight: 600; }
  .msg-err { color: #DC2626; font-size: 0.84rem; font-weight: 600; }
  .new-list { margin-top: 10px; padding-left: 18px; font-size: 0.85rem; }
  .new-list li { margin-bottom: 5px; }
</style>
</head>
<body>
<header>
  <div class="header-inner">
    <div class="title-block">
      <h1>Review Dinamica Scopus — Droni negli Impianti Industriali</h1>
      <p>Monitoraggio automatico della letteratura scientifica tramite Scopus Search API</p>
    </div>
    <div class="header-actions">
      <div class="update-meta">
        <div>Ultimo aggiornamento: <b id="lastUpdate">—</b></div>
        <div>Prossimo controllo auto: <span id="nextCountdown">—</span> &bull; API: <span id="apiView">—</span></div>
      </div>
      <button id="refreshBtn" class="btn btn-primary" onclick="manualRefresh()">&#8635; Aggiorna ora da Scopus</button>
    </div>
  </div>
</header>

<main>
  <!-- Banner di notifica nuovi studi nell'ultima ora -->
  <div id="notifBanner" class="notif-banner up-to-date">
    <div class="notif-left">
      <div id="notifDot" class="dot green"></div>
      <div>
        <div id="notifTitle" style="font-weight:700;font-size:0.95rem;">Caricamento stato aggiornamenti...</div>
        <div id="notifSub" style="font-size:0.82rem;opacity:0.9;"></div>
        <ul id="notifList" class="new-list" style="display:none;"></ul>
      </div>
    </div>
    <div id="notifBadge"></div>
  </div>

  <!-- KPI Cards -->
  <section class="kpi-grid">
    <div class="kpi-card">
      <div class="kpi-label">Studi Totali (senza filtri)</div>
      <div class="kpi-value" id="kpiTotal">—</div>
      <div class="kpi-sub">Tutti i risultati Scopus della ricerca</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Studi Filtrati (solo Inglese)</div>
      <div class="kpi-value" id="kpiEnglish">—</div>
      <div class="kpi-sub">Filtro <code>LANGUAGE(english)</code></div>
    </div>
    <div class="kpi-card highlight">
      <div class="kpi-label">Studi dopo Post-processing</div>
      <div class="kpi-value" id="kpiPost">—</div>
      <div class="kpi-sub" id="kpiRemoved">Rimossi studi senza autore e ID autore</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Nuovi studi (ultime 24h)</div>
      <div class="kpi-value" id="kpiNewHour">0</div>
      <div class="kpi-sub">Intercettati automaticamente tramite EID</div>
    </div>
  </section>

  <!-- Download & Stringa attiva -->
  <section class="card">
    <div class="card-header">
      <div class="card-title">File aggiornati &amp; Stringa di ricerca attiva</div>
      <div class="downloads-row">
        <a class="btn btn-outline btn-sm" href="/api/download/csv">&#11015; Scarica CSV aggiornato</a>
        <a class="btn btn-outline btn-sm" href="/api/download/xlsx">&#11015; Scarica Excel Risultati</a>
        <a class="btn btn-outline btn-sm" href="/api/download/summary">&#11015; Scarica Excel Riepilogo</a>
      </div>
    </div>
    <div class="query-box" id="queryBox">—</div>
  </section>

  <!-- Grafici dinamici -->
  <section class="charts-grid">
    <div class="card">
      <div class="card-header"><div class="card-title">Andamento Pubblicazioni per Anno</div></div>
      <div class="chart-wrap"><canvas id="yearsChart"></canvas></div>
    </div>
    <div class="card">
      <div class="card-header"><div class="card-title">Top 10 Riviste / Conferenze (Source title)</div></div>
      <div class="chart-wrap"><canvas id="sourcesChart"></canvas></div>
    </div>
  </section>

  <!-- Tabella esplorabile degli studi -->
  <section class="card">
    <div class="card-header">
      <div class="card-title">Esplora il Dataset Aggiornato (<span id="filteredCount">—</span> studi)</div>
    </div>
    <div class="filters-bar">
      <input id="searchInput" class="input search" type="text" placeholder="Cerca per titolo, autore, rivista o parole chiave..." oninput="debouncedSearch()">
      <select id="yearFilter" onchange="loadStudies(1)"><option value="">Tutti gli anni</option></select>
      <select id="typeFilter" onchange="loadStudies(1)"><option value="">Tutti i tipi</option></select>
    </div>
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th style="width:18%;">Autori</th>
            <th style="width:38%;">Titolo</th>
            <th style="width:6%;">Anno</th>
            <th style="width:22%;">Rivista / Fonte</th>
            <th style="width:6%;">Cit.</th>
            <th style="width:10%;">Tipo / Link</th>
          </tr>
        </thead>
        <tbody id="studiesTbody"><tr><td colspan="6">Caricamento...</td></tr></tbody>
      </table>
    </div>
    <div class="pagination">
      <span id="pageInfo">—</span>
      <div style="display:flex;gap:8px;">
        <button class="btn btn-outline btn-sm" id="prevBtn" onclick="changePage(-1)">&larr; Precedente</button>
        <button class="btn btn-outline btn-sm" id="nextBtn" onclick="changePage(1)">Successiva &rarr;</button>
      </div>
    </div>
  </section>

  <!-- Storico aggiornamenti + Opzione Notifiche Email -->
  <section class="two-col">
    <div class="card">
      <div class="card-header"><div class="card-title">Cronologia Controlli Automatici</div></div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr><th>Data e Ora</th><th>Totali</th><th>Inglese</th><th>Post-proc.</th><th>Nuovi</th></tr>
          </thead>
          <tbody id="historyTbody"></tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <div class="card-header">
        <div class="card-title">Notifiche Email</div>
      </div>
      <p style="font-size:0.86rem;color:var(--muted);margin-bottom:14px;">
        Inserisci il tuo indirizzo email per iscriverti agli aggiornamenti automatici: riceverai una mail ogni volta che viene trovato un nuovo studio su Scopus (potrai disiscriverti in qualsiasi momento dal link in fondo all'email).
      </p>
      <div class="form-grid">
        <div>
          <label>Indirizzo email</label>
          <input class="input" id="emailTo" type="email" placeholder="es. nome.cognome@gmail.com">
        </div>
        <div style="display:flex;align-items:center;flex-wrap:wrap;gap:10px;margin-top:4px;">
          <button class="btn btn-primary btn-sm" onclick="newsletterAction('subscribe')">Iscriviti</button>
          <span id="emailSaveMsg"></span>
        </div>
      </div>
    </div>
  </section>
</main>

<script>
let currentPage = 1;
let totalPages = 1;
let nextSeconds = 3600;
let yearsChart = null;
let sourcesChart = null;
let searchTimer = null;

function fmtNum(n) { return Number(n || 0).toLocaleString('it-IT'); }
function fmtDateIT(ts) {
  if (!ts) return '—';
  const m = String(ts).match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/);
  return m ? `${m[3]}/${m[2]}/${m[1]}${m[4]}` : ts;
}
function esc(s) {
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

async function fetchStatus() {
  const res = await fetch('/api/status');
  const d = await res.json();

  document.getElementById('lastUpdate').textContent = fmtDateIT(d.last_update);
  document.getElementById('apiView').textContent = d.api_view || 'STANDARD';
  nextSeconds = d.next_auto_update_seconds || 0;
  document.getElementById('kpiTotal').textContent = fmtNum(d.counts.total);
  document.getElementById('kpiEnglish').textContent = fmtNum(d.counts.english);
  document.getElementById('kpiPost').textContent = fmtNum(d.counts.post_processing);
  document.getElementById('kpiRemoved').textContent = `Rimossi ${fmtNum(d.counts.removed_no_author)} studi senza autore e ID autore`;
  document.getElementById('kpiNewHour').textContent = fmtNum(d.new_last_hour_count);
  document.getElementById('queryBox').textContent = d.stringa_5;

  // Notification banner
  const banner = document.getElementById('notifBanner');
  const dot = document.getElementById('notifDot');
  const nTitle = document.getElementById('notifTitle');
  const nSub = document.getElementById('notifSub');
  const nList = document.getElementById('notifList');

  if (d.last_error) {
    banner.className = 'notif-banner has-new';
    dot.className = 'dot amber';
    nTitle.textContent = 'Attenzione: errore nell\'ultimo controllo Scopus';
    nSub.textContent = d.last_error;
    nList.style.display = 'none';
  } else if (d.new_last_hour_count > 0) {
    banner.className = 'notif-banner has-new';
    dot.className = 'dot amber';
    nTitle.textContent = `Nuovi studi rilevati nelle ultime 24 ore: +${d.new_last_hour_count}`;
    nSub.textContent = 'Il CSV e i file Excel sono già stati aggiornati automaticamente.';
    nList.innerHTML = d.new_last_hour.map(it =>
      `<li><b>[${esc(it.Year)}] ${esc(it.Title)}</b> — ${esc(it.Authors)} ${it.Link ? `<a class="study-link" href="${esc(it.Link)}" target="_blank">Apri su Scopus</a>` : ''}</li>`
    ).join('');
    nList.style.display = 'block';
  } else {
    banner.className = 'notif-banner up-to-date';
    dot.className = 'dot green';
    nTitle.textContent = 'Nessun nuovo studio rilevato nelle ultime 24 ore';
    nSub.textContent = `Database sincronizzato con Scopus all'ultimo controllo del ${fmtDateIT(d.last_update)}.`;
    nList.style.display = 'none';
  }

  // History table
  const hBody = document.getElementById('historyTbody');
  hBody.innerHTML = (d.history || []).map(h => `
    <tr>
      <td>${esc(fmtDateIT(h.Timestamp))}</td>
      <td>${fmtNum(h.Totali_Senza_Filtri)}</td>
      <td>${fmtNum(h.Solo_Inglese)}</td>
      <td><b>${fmtNum(h.Post_Processing)}</b></td>
      <td>${Number(h.Nuovi_Studi_Aggiunti) > 0 ? `<span class="badge" style="background:#FEF3C7;color:#B45309;">+${h.Nuovi_Studi_Aggiunti}</span>` : '0'}</td>
    </tr>
  `).join('') || '<tr><td colspan="5">Nessun controllo registrato.</td></tr>';

  // Populate dropdowns once
  const ySel = document.getElementById('yearFilter');
  if (ySel.options.length <= 1) {
    [...d.charts.years].reverse().forEach(y => {
      const opt = document.createElement('option');
      opt.value = y.year; opt.textContent = `${y.year} (${y.count})`;
      ySel.appendChild(opt);
    });
  }
  const tSel = document.getElementById('typeFilter');
  if (tSel.options.length <= 1) {
    d.charts.doc_types.forEach(t => {
      const opt = document.createElement('option');
      opt.value = t.type; opt.textContent = `${t.type} (${t.count})`;
      tSel.appendChild(opt);
    });
  }

  renderCharts(d.charts);
}

function renderCharts(charts) {
  const yCtx = document.getElementById('yearsChart').getContext('2d');
  if (yearsChart) yearsChart.destroy();
  yearsChart = new Chart(yCtx, {
    type: 'bar',
    data: {
      labels: charts.years.map(x => x.year),
      datasets: [{ label: 'Pubblicazioni', data: charts.years.map(x => x.count), backgroundColor: '#1F4E78', borderRadius: 4 }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
  });

  const sCtx = document.getElementById('sourcesChart').getContext('2d');
  if (sourcesChart) sourcesChart.destroy();
  sourcesChart = new Chart(sCtx, {
    type: 'bar',
    data: {
      labels: charts.top_sources.map(x => x.source.length > 34 ? x.source.slice(0, 34) + '…' : x.source),
      datasets: [{ label: 'Studi', data: charts.top_sources.map(x => x.count), backgroundColor: '#2563EB', borderRadius: 4 }]
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
  });
}

async function loadStudies(page) {
  currentPage = page || 1;
  const q = encodeURIComponent(document.getElementById('searchInput').value.trim());
  const y = encodeURIComponent(document.getElementById('yearFilter').value);
  const t = encodeURIComponent(document.getElementById('typeFilter').value);
  const res = await fetch(`/api/studies?page=${currentPage}&q=${q}&year=${y}&type=${t}`);
  const d = await res.json();
  totalPages = d.total_pages || 1;
  document.getElementById('filteredCount').textContent = fmtNum(d.total);
  document.getElementById('pageInfo').textContent = `Pagina ${d.page} di ${totalPages} (${fmtNum(d.total)} risultati)`;
  document.getElementById('prevBtn').disabled = d.page <= 1;
  document.getElementById('nextBtn').disabled = d.page >= totalPages;

  const tb = document.getElementById('studiesTbody');
  tb.innerHTML = d.items.map(r => `
    <tr>
      <td>${esc(r.Authors)}</td>
      <td><b>${esc(r.Title)}</b></td>
      <td>${esc(r.Year)}</td>
      <td>${esc(r.Source)}</td>
      <td>${r.Cited}</td>
      <td>
        <span class="badge">${esc(r.Type || 'Doc')}</span><br>
        ${r.Link ? `<a class="study-link" href="${esc(r.Link)}" target="_blank">Scopus &rarr;</a>` : ''}
      </td>
    </tr>
  `).join('') || '<tr><td colspan="6">Nessuno studio trovato con questi filtri.</td></tr>';
}

function debouncedSearch() {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => loadStudies(1), 220);
}
function changePage(delta) {
  const np = currentPage + delta;
  if (np >= 1 && np <= totalPages) loadStudies(np);
}

async function manualRefresh() {
  const btn = document.getElementById('refreshBtn');
  btn.disabled = true;
  btn.textContent = 'Aggiornamento in corso...';
  try {
    await fetch('/api/refresh', { method: 'POST' });
    await fetchStatus();
    await loadStudies(currentPage);
  } finally {
    btn.disabled = false;
    btn.innerHTML = '&#8635; Aggiorna ora da Scopus';
  }
}

async function newsletterAction(action) {
  const msg = document.getElementById('emailSaveMsg');
  const emailVal = document.getElementById('emailTo').value.trim();
  if (!emailVal) {
    msg.className = 'msg-err';
    msg.textContent = 'Inserisci un indirizzo email valido.';
    return;
  }
  msg.className = '';
  msg.textContent = 'Attendere...';
  const res = await fetch(`/api/newsletter/${action}`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ email: emailVal }),
  });
  const d = await res.json();
  if (d.ok) {
    msg.className = 'msg-ok';
    msg.textContent = d.message;
    document.getElementById('emailTo').value = '';
  } else {
    msg.className = 'msg-err';
    msg.textContent = d.message || 'Errore nell\'operazione.';
  }
}

setInterval(() => {
  if (nextSeconds > 0) nextSeconds--;
  const m = Math.floor(nextSeconds / 60);
  const s = nextSeconds % 60;
  document.getElementById('nextCountdown').textContent = `${m}m ${String(s).padStart(2,'0')}s`;
}, 1000);

// Auto-poll UI ogni 60 secondi per riflettere eventuali aggiornamenti in background
setInterval(fetchStatus, 60000);

fetchStatus();
loadStudies(1);
</script>
</body>
</html>
"""


class ReviewHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # log silenzioso

    def _send_json(self, obj, status=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, filepath, download_name, content_type):
        if not os.path.exists(filepath):
            self._send_json({"error": "File non trovato"}, status=404)
            return
        with open(filepath, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{download_name}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/index.html":
            body = HTML_PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path == "/api/status":
            self._send_json(build_status_payload())
        elif path == "/api/studies":
            qs = urllib.parse.parse_qs(parsed.query)
            q = (qs.get("q", [""])[0]).lower().strip()
            yr = (qs.get("year", [""])[0]).strip()
            tp = (qs.get("type", [""])[0]).strip()
            page = max(1, int(qs.get("page", ["1"])[0] or 1))
            per_page = 25

            rows = load_studies_cached()["rows"]
            filtered = []
            for r in rows:
                if yr and r["Year"] != yr:
                    continue
                if tp and r["Type"] != tp:
                    continue
                if q:
                    blob = f"{r['Authors']} {r['Title']} {r['Source']} {r['Keywords']}".lower()
                    if q not in blob:
                        continue
                filtered.append(r)

            total = len(filtered)
            total_pages = max(1, (total + per_page - 1) // per_page)
            page = min(page, total_pages)
            start = (page - 1) * per_page
            self._send_json({
                "total": total,
                "page": page,
                "total_pages": total_pages,
                "items": filtered[start:start + per_page],
            })
        elif path == "/api/download/csv":
            self._send_file(CLEAN_CSV, "Scopus_Risultati_Aggiornati.csv", "text/csv; charset=utf-8")
        elif path == "/api/download/xlsx":
            self._send_file(RESULTS_XLSX, "Scopus_Risultati_Aggiornati.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        elif path == "/api/download/summary":
            self._send_file(SUMMARY_XLSX, "Scopus_Riepilogo_Stringhe.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        elif path == "/unsubscribe":
            qs = urllib.parse.parse_qs(parsed.query)
            em = (qs.get("email", [""])[0]).strip()
            tok = (qs.get("token", [""])[0]).strip()
            ok, message = unsubscribe_email(em, token=tok if tok else None)
            html = (
                "<!DOCTYPE html><html lang='it'><head><meta charset='UTF-8'><title>Disiscrizione</title>"
                "<style>body{font-family:-apple-system,sans-serif;background:#F3F6FA;display:flex;justify-content:center;align-items:center;height:100vh;margin:0;}"
                ".box{background:#fff;padding:28px 32px;border-radius:12px;border:1px solid #E5E7EB;max-width:440px;text-align:center;box-shadow:0 2px 10px rgba(0,0,0,0.06);}"
                "a{color:#1F4E78;font-weight:600;text-decoration:none;}</style></head>"
                f"<body><div class='box'><h2 style='color:#1F4E78;'>{'Disiscrizione completata' if ok else 'Attenzione'}</h2>"
                f"<p>{message}</p><p style='margin-top:16px;'><a href='/'>&larr; Torna alla dashboard</a></p></div></body></html>"
            ).encode("utf-8")
            self.send_response(200 if ok else 400)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html)))
            self.end_headers()
            self.wfile.write(html)
        else:
            self._send_json({"error": "Not found"}, status=404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/refresh":
            res = trigger_scopus_update()
            self._send_json(res)
        elif parsed.path in ("/api/newsletter/subscribe", "/api/newsletter/unsubscribe"):
            length = int(self.headers.get("Content-Length", "0") or 0)
            raw = self.rfile.read(length).decode("utf-8") if length else "{}"
            try:
                body = json.loads(raw)
                em = body.get("email", "")
                if parsed.path.endswith("/subscribe"):
                    ok, message = subscribe_email(em)
                else:
                    ok, message = unsubscribe_email(em)
                self._send_json({"ok": ok, "message": message, "subscribers_count": len(load_subscribers())}, status=200 if ok else 400)
            except Exception as e:
                self._send_json({"ok": False, "message": str(e)}, status=400)
        else:
            self._send_json({"error": "Not found"}, status=404)


def main():
    t = threading.Thread(target=auto_updater_loop, daemon=True)
    t.start()
    server = ThreadingHTTPServer(("0.0.0.0", PORT), ReviewHandler)
    print(f"Review Dinamica Web App attiva su http://localhost:{PORT}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer fermato.")


if __name__ == "__main__":
    main()
