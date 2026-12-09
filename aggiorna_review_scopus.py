#!/usr/bin/env python3
"""
Review Dinamica Scopus — Tesi 9 (DIMA, Sapienza)
Interroga periodicamente la Scopus Search API ufficiale sulla Stringa 5,
individua nuovi studi tramite EID, applica il post-processing (rimozione
Author(s) ID e studi senza autore, ordinamento A->Z), aggiorna CSV ed Excel,
registra lo storico e invia una notifica email via Gmail.
"""

import argparse
import csv
import datetime
import json
import os
import re
import smtplib
import ssl
import subprocess
import sys
import time
import urllib.parse
import zipfile
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from xml.sax.saxutils import escape

# ---------------- PERCORSI ----------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
os.makedirs(DATA_DIR, exist_ok=True)

ENV_PATH = os.path.join(SCRIPT_DIR, ".env")
CLEAN_CSV = os.path.join(DATA_DIR, "Scopus Stringa 5 Pulito.csv")
RESULTS_XLSX = os.path.join(DATA_DIR, "Risultati Stringa 5.xlsx")
SUMMARY_XLSX = os.path.join(DATA_DIR, "Scopus Stringhe Ricerca Nuove.xlsx")

HISTORY_CSV = os.path.join(DATA_DIR, "storico_aggiornamenti.csv")
NEW_STUDIES_LOG_CSV = os.path.join(DATA_DIR, "nuovi_studi_log.csv")
SUBSCRIBERS_CSV = os.path.join(DATA_DIR, "iscritti_newsletter.csv")

# ---------------- STRINGA 5 (SCELTA DAL PROFESSORE) ----------------
STRINGA_5_RAW = (
    '(UAV OR UAS OR RPAS OR RPA OR drone* OR "unmanned aerial vehicle" OR '
    '"unmanned aerial system" OR "unmanned aircraft vehicle" OR '
    '"unmanned aircraft system" OR "unmanned aircraft" OR '
    '"uncrewed aerial vehicle" OR "uncrewed aerial system" OR '
    '"uncrewed aircraft" OR "remotely piloted aircraft" OR '
    '"remotely piloted aircraft system") AND industr* AND '
    '(inspect* OR monitor* OR check* OR assess* OR exam* OR verific*)'
)

BLOCK_1_4 = (
    '(UAV OR UAS OR RPAS OR drone* OR "unmanned aerial vehicle" OR '
    '"unmanned aerial system" OR "unmanned aircraft vehicle" OR '
    '"unmanned aircraft system" OR "unmanned aircraft" OR '
    '"uncrewed aerial vehicle" OR "uncrewed aerial system" OR '
    '"uncrewed aircraft" OR "remotely piloted aircraft" OR '
    '"remotely piloted aircraft system")'
)

ILLEGAL_XML_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def now_rome():
    """Restituisce data e ora correnti nel fuso orario italiano (Europe/Rome)."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.datetime.now(ZoneInfo("Europe/Rome"))
    except Exception:
        return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=1)))


def clean_str(s):
    if s is None:
        return ""
    return ILLEGAL_XML_RE.sub("", str(s)).strip()


def col_letter(idx):
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def load_env(path):
    cfg = {}
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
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


# ---------------- SCOPUS SEARCH API (via curl per TLS nativo macOS) ----------------
def scopus_api_get(query, api_key, inst_token="", start=0, count=25, view="COMPLETE", sort="-orig-load-date"):
    params = {
        "query": query,
        "start": str(start),
        "count": str(count),
        "view": view,
    }
    if sort:
        params["sort"] = sort
    url = "https://api.elsevier.com/content/search/scopus?" + urllib.parse.urlencode(params)
    cmd = [
        "curl", "-sS", "--max-time", "30",
        "-w", "\n%{http_code}",
        "-H", "Accept: application/json",
        "-H", f"X-ELS-APIKey: {api_key}",
    ]
    if inst_token:
        cmd.extend(["-H", f"X-ELS-Insttoken: {inst_token}"])
    cmd.append(url)

    last_code, last_data = 0, {}
    for attempt in range(3):
        proc = subprocess.run(cmd, capture_output=True, text=True)
        if proc.returncode == 0:
            stdout = proc.stdout
            body, _, code_str = stdout.rpartition("\n")
            http_code = int(code_str.strip()) if code_str.strip().isdigit() else 0
            try:
                data = json.loads(body) if body.strip() else {}
            except json.JSONDecodeError:
                data = {"raw": body[:500]}
            last_code, last_data = http_code, data
            # Retry automatico su errori temporanei Scopus (429, 500, 502, 503, 504)
            if http_code not in (0, 429, 500, 502, 503, 504):
                return http_code, data
        if attempt < 2:
            time.sleep(5 * (attempt + 1))
    return last_code, last_data


def query_scopus_with_fallback(query, api_key, inst_token="", start=0, count=25, sort="-orig-load-date"):
    """Prova view=COMPLETE (con Abstract/Keywords se in rete Sapienza o con InstToken), altrimenti fallback su STANDARD."""
    code, data = scopus_api_get(query, api_key, inst_token, start=start, count=count, view="COMPLETE", sort=sort)
    if code == 200:
        return "COMPLETE", data
    if code in (401, 403):
        # Fallback su view=STANDARD (sempre disponibile con API key gratuita)
        code2, data2 = scopus_api_get(query, api_key, inst_token, start=start, count=count, view="STANDARD", sort=sort)
        if code2 == 200:
            return "STANDARD", data2
        # Se anche sort=-orig-load-date non è permesso in STANDARD, riprova con -coverDate
        code3, data3 = scopus_api_get(query, api_key, inst_token, start=start, count=count, view="STANDARD", sort="-coverDate")
        if code3 == 200:
            return "STANDARD", data3
        raise RuntimeError(f"Errore Scopus API (HTTP {code3}): {data3}")
    if code == 400 and sort == "-orig-load-date":
        code2, data2 = scopus_api_get(query, api_key, inst_token, start=start, count=count, view="STANDARD", sort="-coverDate")
        if code2 == 200:
            return "STANDARD", data2
    raise RuntimeError(f"Errore Scopus API (HTTP {code}): {data}")


def parse_scopus_entry(entry, headers):
    """Converte un record JSON della Scopus Search API nelle 21 colonne del nostro CSV pulito."""
    # Autori: in COMPLETE c'è lista 'author', in STANDARD c'è 'dc:creator'
    authors_short = ""
    authors_full = ""
    if isinstance(entry.get("author"), list) and entry["author"]:
        short_list = []
        full_list = []
        for a in entry["author"]:
            authname = clean_str(a.get("authname", ""))
            surname = clean_str(a.get("surname", ""))
            given = clean_str(a.get("given-name", ""))
            if authname:
                short_list.append(authname)
            elif surname:
                short_list.append(surname)
            if surname and given:
                full_list.append(f"{surname}, {given}")
            elif authname:
                full_list.append(authname)
        authors_short = "; ".join(short_list)
        authors_full = "; ".join(full_list)
    else:
        creator = clean_str(entry.get("dc:creator", ""))
        authors_short = creator
        authors_full = creator

    cover_date = clean_str(entry.get("prism:coverDate", ""))
    year = cover_date[:4] if len(cover_date) >= 4 else ""

    page_range = clean_str(entry.get("prism:pageRange", ""))
    page_start, page_end = "", ""
    if "-" in page_range:
        parts = page_range.split("-", 1)
        page_start, page_end = parts[0].strip(), parts[1].strip()
    elif page_range:
        page_start = page_range

    scopus_link = ""
    for lnk in entry.get("link", []) or []:
        if lnk.get("@ref") == "scopus":
            scopus_link = clean_str(lnk.get("@href", ""))
            break

    oa_flag = entry.get("openaccessFlag")
    open_access = "All Open Access" if oa_flag is True else ""

    # Author keywords in COMPLETE view: 'authkeywords' (separate da ' | ')
    auth_kw = clean_str(entry.get("authkeywords", "")).replace(" | ", "; ")

    row_map = {
        "Authors": authors_short,
        "Author full names": authors_full,
        "Title": clean_str(entry.get("dc:title", "")),
        "Year": year,
        "Source title": clean_str(entry.get("prism:publicationName", "")),
        "Volume": clean_str(entry.get("prism:volume", "")),
        "Issue": clean_str(entry.get("prism:issueIdentifier", "")),
        "Art. No.": clean_str(entry.get("article-number", "")),
        "Page start": page_start,
        "Page end": page_end,
        "Cited by": clean_str(entry.get("citedby-count", "0")),
        "DOI": clean_str(entry.get("prism:doi", "")),
        "Link": scopus_link,
        "Abstract": clean_str(entry.get("dc:description", "")),
        "Author Keywords": auth_kw,
        "Index Keywords": "",
        "Document Type": clean_str(entry.get("subtypeDescription", "")),
        "Publication Stage": "Final",
        "Open Access": open_access,
        "Source": "Scopus",
        "EID": clean_str(entry.get("eid", "")),
    }
    return [row_map.get(h, "") for h in headers], row_map


# ---------------- GENERAZIONE EXCEL ----------------
WIDTH_MAP = {
    "Authors": 26, "Author full names": 30, "Title": 46, "Year": 8,
    "Source title": 32, "Volume": 9, "Issue": 8, "Art. No.": 12,
    "Page start": 10, "Page end": 10, "Cited by": 10, "DOI": 26,
    "Link": 36, "Abstract": 60, "Author Keywords": 36, "Index Keywords": 36,
    "Document Type": 18, "Publication Stage": 16, "Open Access": 18,
    "Source": 10, "EID": 22,
}
NUMERIC_COLS = {"Year", "Cited by"}
CENTER_COLS = {"Year", "Volume", "Issue", "Page start", "Page end", "Cited by", "Document Type", "Publication Stage", "Source"}


def write_results_xlsx(out_path, headers, data_rows):
    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><u/><sz val="9"/><color rgb="FF0563C1"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF5F7FA"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""

    num_cols = len(headers)
    col_letters = [col_letter(i) for i in range(1, num_cols + 1)]
    rows_xml = []
    hyperlinks = []

    hdr_cells = [
        f'<c r="{col_letters[i]}1" s="1" t="inlineStr"><is><t xml:space="preserve">{escape(clean_str(h))}</t></is></c>'
        for i, h in enumerate(headers)
    ]
    rows_xml.append(f'<row r="1" ht="28" customHeight="1">{"".join(hdr_cells)}</row>')

    for r_i, row in enumerate(data_rows, 2):
        zebra = (r_i % 2 == 1)
        cells = []
        for c_i, h in enumerate(headers):
            val = clean_str(row[c_i]) if c_i < len(row) else ""
            ref = f"{col_letters[c_i]}{r_i}"
            if h == "Link" and val.startswith("http"):
                st = 7 if zebra else 6
                hyperlinks.append((ref, val))
                cells.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>')
            elif h in NUMERIC_COLS and val.isdigit():
                st = 5 if zebra else 4
                cells.append(f'<c r="{ref}" s="{st}"><v>{int(val)}</v></c>')
            else:
                st = (5 if zebra else 4) if h in CENTER_COLS else (3 if zebra else 2)
                cells.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{escape(val)}</t></is></c>')
        rows_xml.append(f'<row r="{r_i}">{"".join(cells)}</row>')

    cols_xml = "<cols>" + "".join(
        f'<col min="{i}" max="{i}" width="{WIDTH_MAP.get(h, 18)}" customWidth="1"/>'
        for i, h in enumerate(headers, 1)
    ) + "</cols>"

    hl_items = []
    rel_items = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ]
    for i, (ref, url) in enumerate(hyperlinks, 1):
        rid = f"rId{i}"
        hl_items.append(f'<hyperlink ref="{ref}" r:id="{rid}"/>')
        rel_items.append(
            f'<Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            f'Target="{escape(url)}" TargetMode="External"/>'
        )
    rel_items.append('</Relationships>')

    sheet_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  {cols_xml}
  <sheetData>{"".join(rows_xml)}</sheetData>
  <autoFilter ref="A1:{col_letters[-1]}{len(data_rows)+1}"/>
  <hyperlinks>{"".join(hl_items)}</hyperlinks>
</worksheet>"""

    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
    r_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Scopus Stringa 5 Puliti" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    tmp = out_path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", r_rels)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/worksheets/_rels/sheet1.xml.rels", "\n".join(rel_items))
    os.replace(tmp, out_path)


def write_summary_xlsx(out_path, s5_total, s5_english, s5_post, last_update_str):
    summary_rows = [
        (f'{BLOCK_1_4} AND industr*', 14558, 13995, 13212, False),
        (f'{BLOCK_1_4} AND industr* AND (inspect* OR monitor* OR maintenan*)', 4638, 4436, 4149, False),
        (f'{BLOCK_1_4} AND industr* AND (safe* OR risk* OR hazard*)', 4127, 3965, 3763, False),
        (f'{BLOCK_1_4} AND industr* AND (inspect* OR monitor* OR maintenan*) AND (safe* OR risk* OR hazard*)', 1749, 1675, 1582, False),
        (STRINGA_5_RAW, s5_total, s5_english, s5_post, True),
    ]
    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="5">
    <font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF1F4E1F"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>
    <font><i/><sz val="9.5"/><color rgb="FF4B5563"/><name val="Calibri"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF5F7FA"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>"""

    s_rows = []
    def add_srow(r_idx, cells, ht):
        p = [f'<row r="{r_idx}" ht="{ht}" customHeight="1">']
        for c_idx, val, st, ctype in cells:
            ref = f"{col_letter(c_idx)}{r_idx}"
            if ctype == "n":
                p.append(f'<c r="{ref}" s="{st}"><v>{val}</v></c>')
            else:
                p.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{escape(clean_str(val))}</t></is></c>')
        p.append("</row>")
        s_rows.append("".join(p))

    add_srow(1, [(1, "Ricerca Bibliografica Scopus (Nuove Stringhe) — Droni negli Impianti Industriali", 2, "s")], 26)
    add_srow(2, [(1, f"Fonte: Scopus (Sapienza) | Stringa 5 aggiornata dinamicamente il {last_update_str}", 3, "s")], 20)
    add_srow(3, [
        (1, "Stringa di Ricerca Scopus (Article title, Abstract, Keywords)", 1, "s"),
        (2, "N. Studi Totali\n(senza filtri)", 1, "s"),
        (3, "N. Studi Filtrati\n(solo Inglese)", 1, "s"),
        (4, "N. Studi dopo\npost-processing", 1, "s"),
    ], 34)

    for idx, (q_str, tot, eng, post, is_selected) in enumerate(summary_rows, 1):
        r_idx = 3 + idx
        z = (idx % 2 == 0)
        st_q = 8 if is_selected else (5 if z else 4)
        st_n = 9 if is_selected else (7 if z else 6)
        add_srow(r_idx, [
            (1, q_str, st_q, "s"),
            (2, tot, st_n, "n"),
            (3, eng, st_n, "n"),
            (4, post, st_n, "n"),
        ], 52)

    sheet_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols>
    <col min="1" max="1" width="98" customWidth="1"/>
    <col min="2" max="2" width="22" customWidth="1"/>
    <col min="3" max="3" width="22" customWidth="1"/>
    <col min="4" max="4" width="24" customWidth="1"/>
  </cols>
  <sheetData>{"".join(s_rows)}</sheetData>
  <mergeCells count="2"><mergeCell ref="A1:D1"/><mergeCell ref="A2:D2"/></mergeCells>
  <pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/>
</worksheet>"""

    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
    r_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Nuove Stringhe Scopus" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    tmp = out_path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", r_rels)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    os.replace(tmp, out_path)


# ---------------- NOTIFICA NEWSLETTER (MULTI-UTENTE SMTP) ----------------
def load_subscribers():
    subs = []
    if not os.path.exists(SUBSCRIBERS_CSV):
        return subs
    with open(SUBSCRIBERS_CSV, "r", encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            em = (r.get("Email") or "").strip()
            if em:
                subs.append({"email": em, "token": (r.get("Token") or "").strip()})
    return subs


def send_gmail_notification(cfg, total_all, total_en, total_post, new_items, is_test=False):
    sender_user = cfg.get("SMTP_USER", "") or cfg.get("GMAIL_USER", "")
    sender_pwd = (cfg.get("SMTP_PASSWORD", "") or cfg.get("GMAIL_APP_PASSWORD", "")).replace(" ", "")
    sender_name = cfg.get("SENDER_NAME", "Review Dinamica Scopus")
    host = cfg.get("SMTP_HOST", "smtp.gmail.com")
    port = int(cfg.get("SMTP_PORT", "465"))
    base_url = cfg.get("APP_BASE_URL", "http://localhost:8501").rstrip("/")

    subscribers = load_subscribers()
    if not subscribers:
        print("[NEWSLETTER] Nessun iscritto attivo in iscritti_newsletter.csv — nessun invio.")
        return False
    if not sender_user or not sender_pwd:
        print(f"[NEWSLETTER] {len(subscribers)} iscritti attivi, ma mittente SMTP non ancora configurato in .env.")
        return False

    now_str = now_rome().strftime("%d/%m/%Y %H:%M")
    subject = (
        "[Review Dinamica Scopus] Test notifica newsletter"
        if is_test else
        f"[Review Dinamica Scopus] +{len(new_items)} nuovi studi trovati su Scopus"
    )

    items_txt = []
    items_html = []
    if new_items:
        for i, item in enumerate(new_items[:30], 1):
            items_txt.append(f"{i}. [{item['Year']}] {item['Title']} — {item['Authors']} ({item['Source title']})")
            if item.get("Link"):
                items_txt.append(f"   {item['Link']}")
            link_html = f'<a href="{escape(item["Link"])}">Apri su Scopus</a>' if item.get("Link") else ""
            items_html.append(
                f"<li><b>[{escape(item['Year'])}] {escape(item['Title'])}</b><br>"
                f"<span style='color:#4B5563'>{escape(item['Authors'])} — <i>{escape(item['Source title'])}</i> {link_html}</span></li>"
            )
        if len(new_items) > 30:
            items_txt.append(f"... e altri {len(new_items) - 30} nuovi studi nella dashboard.")
            items_html.append(f"<li><i>... e altri {len(new_items) - 30} nuovi studi nella dashboard.</i></li>")
    else:
        items_txt.append("Test invio newsletter riuscito.")
        items_html.append("<li>Test invio newsletter riuscito.</li>")

    def open_smtp():
        try:
            ctx = ssl.create_default_context()
            srv = smtplib.SMTP_SSL(host, port, context=ctx, timeout=20)
        except ssl.SSLError:
            ctx = ssl._create_unverified_context()
            srv = smtplib.SMTP_SSL(host, port, context=ctx, timeout=20)
        srv.login(sender_user, sender_pwd)
        return srv

    sent = 0
    with open_smtp() as server:
        for sub in subscribers:
            to_addr = sub["email"]
            unsub_url = f"{base_url}/unsubscribe?email={urllib.parse.quote(to_addr)}&token={urllib.parse.quote(sub['token'])}"

            plain_body = "\n".join([
                f"Aggiornamento Review Dinamica Scopus ({now_str})",
                "",
                f"- Totali (senza filtri): {total_all}",
                f"- Solo Inglese: {total_en}",
                f"- Post-processing: {total_post}",
                "",
                f"Nuovi studi aggiunti ({len(new_items)}):",
                *items_txt,
                "",
                f"Apri la dashboard: {base_url}",
                f"Per disiscriverti dalle notifiche: {unsub_url}",
            ])

            html_body = f"""
            <html><body style="font-family:Calibri,Arial,sans-serif;color:#1F2937;">
              <h2 style="color:#1F4E78;">Review Dinamica Scopus — Droni negli Impianti Industriali</h2>
              <p>Controllo eseguito il <b>{now_str}</b>:</p>
              <table style="border-collapse:collapse;margin:10px 0;">
                <tr><td style="padding:6px 12px;border:1px solid #D1D5DB;background:#F5F7FA;"><b>Totali (senza filtri)</b></td><td style="padding:6px 12px;border:1px solid #D1D5DB;">{total_all}</td></tr>
                <tr><td style="padding:6px 12px;border:1px solid #D1D5DB;background:#F5F7FA;"><b>Solo Inglese</b></td><td style="padding:6px 12px;border:1px solid #D1D5DB;">{total_en}</td></tr>
                <tr><td style="padding:6px 12px;border:1px solid #D1D5DB;background:#E2EFDA;"><b>Post-processing</b></td><td style="padding:6px 12px;border:1px solid #D1D5DB;background:#E2EFDA;"><b>{total_post}</b></td></tr>
              </table>
              <h3 style="color:#1F4E78;">Nuovi studi aggiunti ({len(new_items)})</h3>
              <ol>{"".join(items_html)}</ol>
              <p style="margin-top:16px;"><a href="{escape(base_url)}" style="color:#2563EB;font-weight:bold;">Apri la Web App aggiornata &rarr;</a></p>
              <hr style="border:none;border-top:1px solid #E5E7EB;margin:18px 0;">
              <p style="font-size:11px;color:#6B7280;">Ricevi questa email perché sei iscritto agli aggiornamenti automatici. <a href="{escape(unsub_url)}" style="color:#6B7280;">Disiscriviti in un click</a>.</p>
            </body></html>
            """

            msg = MIMEMultipart("alternative")
            msg["Subject"] = subject
            msg["From"] = f"{sender_name} <{sender_user}>"
            msg["To"] = to_addr
            msg.attach(MIMEText(plain_body, "plain", "utf-8"))
            msg.attach(MIMEText(html_body, "html", "utf-8"))
            server.sendmail(sender_user, [to_addr], msg.as_string())
            sent += 1

    print(f"[NEWSLETTER] Inviata con successo a {sent} iscritti!")
    return True


# ---------------- LOG STORICO ----------------
def append_history(ts, tot_all, tot_en, tot_post, new_count, api_view):
    exists = os.path.exists(HISTORY_CSV)
    with open(HISTORY_CSV, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if not exists:
            w.writerow(["Timestamp", "Totali_Senza_Filtri", "Solo_Inglese", "Post_Processing", "Nuovi_Studi_Aggiunti", "API_View"])
        w.writerow([ts, tot_all, tot_en, tot_post, new_count, api_view])


def append_new_studies_log(ts, new_items):
    if not new_items:
        return
    exists = os.path.exists(NEW_STUDIES_LOG_CSV)
    with open(NEW_STUDIES_LOG_CSV, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if not exists:
            w.writerow(["Timestamp_Rilevazione", "EID", "Authors", "Year", "Title", "Source title", "DOI", "Link"])
        for it in new_items:
            w.writerow([ts, it["EID"], it["Authors"], it["Year"], it["Title"], it["Source title"], it["DOI"], it["Link"]])


# ---------------- MAIN ----------------
def main():
    parser = argparse.ArgumentParser(description="Aggiornamento dinamico Scopus per Stringa 5")
    parser.add_argument("--dry-run", action="store_true", help="Interroga Scopus ma non modifica i file locali")
    parser.add_argument("--test-email", action="store_true", help="Invia un'email di prova tramite Gmail")
    parser.add_argument("--max-pages", type=int, default=8, help="Max pagine recenti (x25) da scansionare per nuovi EID")
    args = parser.parse_args()

    cfg = load_env(ENV_PATH)
    api_key = cfg.get("SCOPUS_API_KEY", "")
    inst_token = cfg.get("SCOPUS_INSTTOKEN", "")
    if not api_key:
        print("ERRORE: SCOPUS_API_KEY mancante in .env", file=sys.stderr)
        sys.exit(1)

    now_iso = now_rome().strftime("%Y-%m-%d %H:%M:%S")
    now_it = now_rome().strftime("%d/%m/%Y %H:%M")

    # 1. Carica dataset esistente
    with open(CLEAN_CSV, "r", encoding="utf-8-sig", newline="") as f:
        all_rows = list(csv.reader(f))
    headers = all_rows[0]
    existing_rows = all_rows[1:]
    eid_idx = headers.index("EID")
    a_idx = headers.index("Authors")
    t_idx = headers.index("Title")
    existing_eids = {clean_str(r[eid_idx]) for r in existing_rows if eid_idx < len(r) and clean_str(r[eid_idx])}

    # 2. Query Scopus totale (senza filtri) — gestione elegante di eventuali down temporanei Scopus (502/503/504/429)
    q_all = f"TITLE-ABS-KEY({STRINGA_5_RAW})"
    try:
        api_view, res_all = query_scopus_with_fallback(q_all, api_key, inst_token, start=0, count=1, sort="-coverDate")
    except RuntimeError as exc:
        print(f"[{now_iso}] Avviso temporaneo Scopus API: {exc}. Riproverò al prossimo controllo automatico.")
        return
    total_all = int(res_all.get("search-results", {}).get("opensearch:totalResults", 0))

    # 3. Conteggio esatto Solo Inglese
    q_en = f"TITLE-ABS-KEY({STRINGA_5_RAW}) AND LANGUAGE(english)"
    api_view, res_en_cnt = query_scopus_with_fallback(q_en, api_key, inst_token, start=0, count=1, sort="-coverDate")
    total_en = int(res_en_cnt.get("search-results", {}).get("opensearch:totalResults", 0))

    # 4. Ricerca incrementale ESATTA tramite campo Scopus ORIG-LOAD-DATE (ultimi 7 giorni)
    cutoff_ymd = (now_rome() - datetime.timedelta(days=7)).strftime("%Y%m%d")
    q_recent = f"{q_en} AND ORIG-LOAD-DATE > {cutoff_ymd}"
    new_rows_list = []
    new_items_meta = []
    seen_new_eids = set()

    for page in range(args.max_pages):
        start = page * 25
        api_view, res_rec = query_scopus_with_fallback(q_recent, api_key, inst_token, start=start, count=25, sort="-coverDate")
        sr = res_rec.get("search-results", {})
        rec_total = int(sr.get("opensearch:totalResults", 0) or 0)
        entries = sr.get("entry", []) or []
        if not entries or (len(entries) == 1 and entries[0].get("error")):
            break

        for entry in entries:
            eid = clean_str(entry.get("eid", ""))
            if not eid or eid in existing_eids or eid in seen_new_eids:
                continue
            row_vals, row_map = parse_scopus_entry(entry, headers)
            # Post-processing: escludi studi senza autore
            if not row_map["Authors"] or row_map["Authors"] == "[No author name available]":
                continue
            seen_new_eids.add(eid)
            new_rows_list.append(row_vals)
            new_items_meta.append(row_map)

        if start + len(entries) >= rec_total:
            break

    total_post = len(existing_rows) + len(new_rows_list)
    print(f"[{now_iso}] API View: {api_view}")
    print(f"  Totali (senza filtri): {total_all}")
    print(f"  Solo Inglese:          {total_en}")
    print(f"  Post-processing:       {total_post} (nuovi studi con autore aggiunti: {len(new_rows_list)})")

    if args.dry_run:
        print("  [DRY-RUN] Nessun file modificato.")
        for it in new_items_meta[:10]:
            print(f"    + [{it['Year']}] {it['Title']} ({it['Authors']})")
        if args.test_email:
            send_gmail_notification(cfg, total_all, total_en, total_post, new_items_meta, is_test=True)
        return

    # 4. Aggiorna CSV + Excel se ci sono nuovi studi (o aggiorna comunque riepilogo + storico)
    if new_rows_list:
        merged = existing_rows + new_rows_list
        merged.sort(key=lambda r: (clean_str(r[a_idx]).lower(), clean_str(r[t_idx]).lower()))

        tmp_csv = CLEAN_CSV + ".tmp"
        with open(tmp_csv, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(merged)
        os.replace(tmp_csv, CLEAN_CSV)

        write_results_xlsx(RESULTS_XLSX, headers, merged)
        print(f"  Aggiornati CSV e Risultati Stringa 5.xlsx ({len(merged)} studi).")

    write_summary_xlsx(SUMMARY_XLSX, total_all, total_en, total_post, now_it)
    append_history(now_iso, total_all, total_en, total_post, len(new_rows_list), api_view)
    append_new_studies_log(now_iso, new_items_meta)

    if new_rows_list:
        send_gmail_notification(cfg, total_all, total_en, total_post, new_items_meta, is_test=False)
    elif args.test_email:
        send_gmail_notification(cfg, total_all, total_en, total_post, [], is_test=True)


if __name__ == "__main__":
    main()
