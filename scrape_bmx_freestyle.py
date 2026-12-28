#!/usr/bin/env python3
"""Agente BMX Freestyle – risultati BMX Freestyle PARK (UCI Competitions -> Notion) (scheda 95)

Versione 0.1 (28/12/2026) · sessione 1 · modello: scrape_mtb.py 0.2 (scheda 78)
------------------------------------------------------------------------------
Legge dal sito ufficiale «UCI Competitions» (uci-competition.tech.uci.ch) la CLASSIFICA FINALE
delle gare principali: UNA RIGA PER CORRIDORE E PER GARA.

Gare lette (classe UCI della gara):
    JO   Giochi Olimpici                 CM   Campionati del Mondo
    CDM  Coppa del Mondo                 CC   Campionati continentali
    JR   Giochi multisport
Specialità: solo PRK (Park), l'unica prova di BMX Freestyle dei Giochi. Il Flatland (FLT) è escluso.
Categorie: solo Men Elite e Women Elite.

Regole:
- scrive SOLO righe nuove: non modifica e non cancella mai (regola 10 del README);
- «ID univoco» = UCI|<codice gara D2CP…>|PRK|<Gender>|<codice UCI del corridore>;
- righe già in Notion lette DUE volte (regola 12 del README: Notion a volte ne nasconde qualcuna);
- se a una classifica già scritta mancano poche righe NON le scrive: le segnala nel rapporto;
- una classifica senza vincitore o con corridori ripetuti non viene scritta.

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.
    In prova (DRY_RUN = true) possono mancare: l'agente legge il sito e prepara solo il rapporto.
Variabili del workflow:
    DRY_RUN     "true" = prova, non scrive
    DATA_INIZIO AAAA-MM-GG
    SOLO_GARA   facoltativo: testo del nome o della località, oppure il codice (es. D2CP77244)
Risultati del lancio: rapporto_bmx_freestyle.txt e prova_bmx_freestyle.csv (si apre con Excel).
"""

import csv
import os
import re
import sys
import time
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import requests

# ====================================================================== IMPOSTAZIONI
VERSIONE = "0.1"
CARTELLA = Path(".")
BASE = "https://uci-competition.tech.uci.ch"
API = BASE + "/api"
PAUSA = 1.0                 # secondi tra una richiesta e l'altra al sito UCI (cortesia)
PAUSA_NOTION = 0.35         # secondi tra una scrittura e l'altra su Notion
TEMPO_MAX_MINUTI = 330
POCHE_RIGHE = 5             # se ne mancano al massimo tante, forse Notion le sta nascondendo


def valore_campo(nome, predefinito=""):
    """Legge un campo del workflow. Nel campo va scritto solo il valore; tolgo comunque
    «solo_gara =» e le virgolette (errore già capitato, README §5)."""
    v = os.getenv(nome, "") or ""
    v = re.sub(rf"^\s*{nome}\s*[:=]\s*", "", v, flags=re.I).strip().strip("'\"").strip()
    return v or predefinito


NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)      # accetta anche il link completo
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo
DRY_RUN = valore_campo("DRY_RUN", "true").lower() != "false"
DATA_INIZIO = valore_campo("DATA_INIZIO", "2025-01-01")
SOLO_GARA = valore_campo("SOLO_GARA")

DISCIPLINA = "BFR"          # codice UCI del BMX Freestyle
SPECIALITA = "PRK"          # codice UCI del Park

# Classi UCI tenute e il «Livello» scritto in Notion (gli stessi nomi di BMX-Race e MTB)
LIVELLI = {
    "JO": "Giochi Olimpici",
    "CM": "Campionati del Mondo",
    "CDM": "Coppa del Mondo",
    "CC": "Campionati continentali",
    "JR": "Giochi multisport",
}
CATEGORIE = {"ME": "Men", "WE": "Women"}
STATI_NOTI = {"DNS", "DNF", "DSQ", "ABD"}

# Gare lette ma NON scritte finché Gualtiero non decide (scheda 95 §7, D3).
# Per includerle basta togliere la riga.
GARE_IN_ATTESA = {
    "D2CP76089": "Panamericani Junior 2025: gara giovanile che il sito chiama «Elite»",
}
# Il sito a volte scrive il nome dell'impianto al posto della città (scheda 95, anomalia F6)
CITTA = {"D2CP73823": "Riyadh", "D2CP77243": "Shanghai"}

# Nomi ESATTI delle colonne del database (scheda 95 §7.1)
COLONNE = {
    "titolo": "Riga", "corridore": "Corridore", "noc": "NOC", "iduci": "ID UCI",
    "gender": "Gender", "posizione": "Posizione", "stato": "Stato", "punti": "Punti UCI",
    "partenti": "Partenti", "torneo": "Torneo", "livello": "Livello", "data": "Data",
    "fonte": "Fonte", "uid": "ID univoco",
}

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_TOKEN}",
    "Notion-Version": "2022-06-28",          # stessa versione degli altri agenti dei risultati
    "Content-Type": "application/json",
}

INIZIO_LANCIO = time.time()
righe_rapporto = []
sessione = requests.Session()
sessione.headers.update({
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    "User-Agent": f"agente-bmx-freestyle-LA28/{VERSIONE} (+https://github.com/vier80/agente-bmx-freestyle)",
    "Accept": "application/json",
})
richieste_fatte = 0
errori_sito = []


# ====================================================================== PICCOLI AIUTI
def log(testo=""):
    """Stampa nel log di GitHub e conserva la riga per il rapporto."""
    print(testo, flush=True)
    righe_rapporto.append(str(testo))


def minuti():
    return (time.time() - INIZIO_LANCIO) / 60


def pulisci(testo):
    """Toglie tabulazioni e spazi doppi."""
    return re.sub(r"\s+", " ", testo or "").strip()


def codice_gara(g):
    """Codice stabile della gara. «v1Code» (D2CP…) c'è anche nelle gare 2027, dove «code» cambia forma."""
    return g.get("v1Code") or g["code"]


def nome_torneo(g):
    """Nome per il select «Torneo», senza virgole. Tutte le tappe di Coppa hanno lo stesso nome
    sul sito: aggiungo città, paese e giorno."""
    anno, paese = g["endDate"][:4], g.get("countryCode") or ""
    luogo = CITTA.get(codice_gara(g)) or re.split(r"[,|]", pulisci(g.get("venue")))[0].strip()
    if g["classCode"] == "CDM":
        n = f"UCI BMX Freestyle World Cup {anno} - {luogo} ({paese}) {g['endDate'][8:10]}-{g['endDate'][5:7]}"
    elif g["classCode"] == "CM":
        n = f"UCI BMX Freestyle World Championships {anno} - {luogo} ({paese})"
    else:
        n = pulisci((g.get("name") or "").replace(",", " "))
        n = re.sub(r"\s*[-–]\s*(Park|Flatland)\b.*$", "", n, flags=re.I)      # toglie « - Park & Flatland»
        n = (n if re.search(r"\b20\d{2}\b", n) else f"{n} {anno}") + f" ({paese})"
    return n.replace(",", " ")[:100]


def leggi_noc(x):
    """NOC a 3 lettere. Per i russi il sito dà RUS in «nationalityCode» e *** in «nationality»;
    per ER Jun Meng (SIN) è il contrario: il primo è vuoto (scheda 95, anomalie F3 e F4)."""
    for campo in ("nationalityCode", "nationality"):
        v = (x.get(campo) or "").strip().upper()
        if re.fullmatch(r"[A-Z]{3}", v):
            return v
    return ""


# ====================================================================== SITO UCI
def chiama(percorso, parametri=None):
    """Una chiamata al sito UCI con 3 tentativi. Restituisce il JSON (oppure None)."""
    global richieste_fatte
    errore = ""
    for tentativo in range(1, 4):
        try:
            r = sessione.get(API + percorso, params=parametri, timeout=60)
            richieste_fatte += 1
            time.sleep(PAUSA)
            if r.status_code == 200:
                try:
                    return r.json()
                except ValueError:
                    errore = "risposta non JSON"
            else:
                errore = f"HTTP {r.status_code}"
                if r.status_code in (401, 403, 404):      # inutile insistere
                    break
        except requests.RequestException as e:
            errore = f"{type(e).__name__}: {e}"
        time.sleep(3 * tentativo)
    errori_sito.append(f"{percorso} {parametri or ''}: {errore}")
    return None


def elenco_gare():
    """Gare principali già concluse dal DATA_INIZIO, con una prova di Park."""
    oggi, gare = date.today().isoformat(), []
    for classe in LIVELLI:
        salto, lette = 0, 0
        while True:
            dati = chiama("/competitions", {
                "disciplineCode": DISCIPLINA, "classCode": classe, "dateFrom": DATA_INIZIO, "dateTo": oggi,
                "sortBy": "startDate", "sortOrder": "asc", "limit": 50, "offset": salto})
            if dati is None:
                sys.exit(f"ERRORE: il sito UCI non dà l'elenco delle gare ({errori_sito[-1]}).")
            blocco = dati.get("items") or []
            lette += len(blocco)
            for g in blocco:
                if not any(t.get("code") == SPECIALITA for t in g.get("raceTypes") or []):
                    continue                                   # gare di solo Flatland
                if not g.get("endDate") or g["endDate"] < DATA_INIZIO or g["endDate"] >= oggi:
                    continue                                   # in corso: si legge quando è finita
                if SOLO_GARA:
                    dove = f"{g.get('name')} {g.get('venue')} {nome_torneo(g)}".lower()
                    if SOLO_GARA.lower() not in dove and SOLO_GARA not in (g.get("code"), g.get("v1Code")):
                        continue
                gare.append(g)
            salto += 50
            if not blocco or salto >= (dati.get("count") or 0):
                break
        log(f"  {classe}: {lette} gare di BMX Freestyle nell'elenco del sito")
    gare.sort(key=lambda g: (g["endDate"], g["code"]))
    return gare


def controlla(risultati):
    """Controlli su una classifica. Restituisce il motivo per NON scriverla, oppure ''."""
    codici = [str(x.get("riderRef") or "") for x in risultati]
    if len(set(codici)) != len(codici):
        return "lo stesso codice UCI compare due volte"
    if not any(x.get("rank") == 1 for x in risultati):
        return "manca il vincitore"
    return ""


def leggi_gara(g):
    """Tutte le righe (Men Elite e Women Elite) delle classifiche finali di Park di una gara."""
    righe, note = [], []
    dettaglio = chiama(f"/competitions/{g['id']}")
    if not dettaglio:
        return righe, ["⚠ dettaglio della gara non letto"]
    torneo, livello, codice = nome_torneo(g), LIVELLI[g["classCode"]], codice_gara(g)
    for p in dettaglio.get("races") or []:
        gender = CATEGORIE.get(p.get("categoryCode"))
        if not gender or p.get("raceTypeCode") != SPECIALITA:
            continue
        eventi = p.get("events") or []
        if not eventi:
            note.append(f"{gender}: prova senza classifica (saltata)")
            continue
        # di norma c'è una sola classifica («General Classification», codice GE)
        evento = next((e for e in eventi if e.get("classificationCode") == "GE"), eventi[0])
        if len(eventi) > 1:
            note.append(f"{gender}: {len(eventi)} classifiche, letta «{evento.get('name')}»")
        dati = chiama(f"/competitions/{g['id']}/events/{evento['id']}/results")
        risultati = (dati or {}).get("results") or []
        motivo = controlla(risultati) if risultati else "classifica vuota o non ancora pubblicata"
        if motivo:
            note.append(f"⚠ {gender}: classifica NON letta, {motivo}")
            continue
        fonte = f"{BASE}/competitions/{g['id']}/races/{p['id']}/events/{evento['id']}/results"
        for x in risultati:
            nome = pulisci(f"{x.get('lastName') or ''} {x.get('firstName') or ''}")
            id_uci, noc = str(x.get("riderRef") or "").strip(), leggi_noc(x)
            if not nome or not id_uci:
                note.append(f"⚠ {gender}: riga senza nome o senza codice UCI, saltata ({nome or '?'})")
                continue
            if not noc:
                note.append(f"⚠ {gender}: {nome} senza NOC")
            # La posizione si scrive ogni volta che il sito la dà, anche con uno stato: chi arriva in
            # finale e non parte (KINDERMANN, Montpellier 2026) è 12° con DNS (anomalia F2)
            rank, punti = x.get("rank"), x.get("points")
            righe.append({
                "Riga": f"{nome} · {torneo}", "Corridore": nome, "NOC": noc,
                "ID UCI": id_uci, "Gender": gender,
                "Posizione": rank if isinstance(rank, int) and rank > 0 else None,
                "Stato": (x.get("mark") or "").strip().upper(),
                "Punti UCI": float(punti) if isinstance(punti, (int, float)) else None,
                "Partenti": len(risultati),
                "Torneo": torneo, "Livello": livello, "Data": g["endDate"], "Fonte": fonte,
                # ID univoco: NON va mai cambiato (creerebbe doppioni)
                "ID univoco": f"UCI|{codice}|{SPECIALITA}|{gender}|{id_uci}",
            })
    return righe, note


# ====================================================================== NOTION
def notion(metodo, percorso, **kwargs):
    """Chiamata all'API di Notion; riprova se Notion è occupato (429).
    Sugli errori 5xx riprova solo le letture: una scrittura potrebbe essere già riuscita."""
    r = None
    scrittura = metodo == "POST" and percorso == "/pages"
    for tentativo in range(5):
        r = requests.request(metodo, "https://api.notion.com/v1" + percorso,
                             headers=NOTION_HEADERS, timeout=60, **kwargs)
        if r.status_code == 429 or (r.status_code >= 500 and not scrittura):
            time.sleep(float(r.headers.get("Retry-After", 2)) + tentativo)
            continue
        break
    if r.status_code == 404:
        raise RuntimeError("Notion non trova il database: aprilo, ••• → Connessioni, "
                           "aggiungi la connessione «Agente Squash».")
    if not r.ok:
        raise RuntimeError(f"Notion ha risposto {r.status_code}: {r.text[:400]}")
    return r.json()


def controlla_colonne():
    """Si ferma se nel database manca una colonna con il nome esatto della scheda 95."""
    props = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    mancanti = [c for c in COLONNE.values() if c not in props]
    if mancanti:
        sys.exit("ERRORE: nel database non trovo le colonne: " + ", ".join(mancanti)
                 + ". Colonne presenti: " + ", ".join(props))


LIMITE_NOTION = 10000   # una ricerca dell'API restituisce al massimo 10.000 righe (regola 11 del README)


def gia_in_notion():
    """«ID univoco» già scritti, letti a blocchi (Livello × Gender) per il limite delle 10.000 righe."""
    ids = set()
    filtri = [{"and": [{"property": COLONNE["livello"], "select": {"equals": livello}},
                       {"property": COLONNE["gender"], "select": {"equals": gender}}]}
              for livello in LIVELLI.values() for gender in CATEGORIE.values()]
    filtri.append({"property": COLONNE["livello"], "select": {"is_empty": True}})
    for filtro in filtri:
        n, cursore = 0, None
        while True:
            corpo = {"page_size": 100, "filter": filtro}
            if cursore:
                corpo["start_cursor"] = cursore
            dati = notion("POST", f"/databases/{DATABASE_ID}/query", json=corpo)
            for pagina in dati["results"]:
                n += 1
                parti = (pagina["properties"].get(COLONNE["uid"]) or {}).get("rich_text") or []
                uid = "".join(x.get("plain_text", "") for x in parti)
                if uid:
                    ids.add(uid)
            if not dati.get("has_more"):
                break
            cursore = dati["next_cursor"]
        if n >= LIMITE_NOTION:
            sys.exit(f"ERRORE: una lettura ha {n} righe, il limite di Notion. Va divisa ancora.")
    return ids


def testo(v):
    return {"rich_text": [{"text": {"content": str(v)[:2000]}}] if v else []}


def scelta(v):
    return {"select": {"name": str(v).replace(",", " ")[:100]} if v else None}


def crea_riga(r):
    """Scrive una riga nuova (non modifica e non cancella mai righe esistenti)."""
    props = {
        COLONNE["titolo"]: {"title": [{"text": {"content": r["Riga"][:2000]}}]},
        COLONNE["corridore"]: testo(r["Corridore"]), COLONNE["noc"]: testo(r["NOC"]),
        COLONNE["iduci"]: testo(r["ID UCI"]), COLONNE["gender"]: scelta(r["Gender"]),
        COLONNE["posizione"]: {"number": r["Posizione"]}, COLONNE["stato"]: scelta(r["Stato"]),
        COLONNE["punti"]: {"number": r["Punti UCI"]}, COLONNE["partenti"]: {"number": r["Partenti"]},
        COLONNE["torneo"]: scelta(r["Torneo"]), COLONNE["livello"]: scelta(r["Livello"]),
        COLONNE["data"]: {"date": {"start": r["Data"]}},
        COLONNE["fonte"]: {"url": r["Fonte"]}, COLONNE["uid"]: testo(r["ID univoco"]),
    }
    notion("POST", "/pages", json={"parent": {"database_id": DATABASE_ID}, "properties": props})


# ====================================================================== GIRO COMPLETO
COLONNE_CSV = ["ID univoco", "Torneo", "Livello", "Data", "Gender", "Posizione", "Stato",
               "Corridore", "NOC", "ID UCI", "Punti UCI", "Partenti", "Fonte", "Esito"]


def main():
    log(f"Agente BMX Freestyle {VERSIONE} · {datetime.now(timezone.utc):%d/%m/%Y %H:%M} UTC · "
        f"{'PROVA (non scrive su Notion)' if DRY_RUN else 'LANCIO VERO'} · dal {DATA_INIZIO} · solo Park"
        + (f" · solo gara «{SOLO_GARA}»" if SOLO_GARA else ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", DATA_INIZIO):
        sys.exit(f"ERRORE: DATA_INIZIO deve essere AAAA-MM-GG (ho ricevuto «{DATA_INIZIO}»).")

    # 1. Notion: controllo delle colonne e lettura (due volte) delle righe già scritte
    ids = set()
    if NOTION_TOKEN and DATABASE_ID:
        controlla_colonne()
        prima, seconda = gia_in_notion(), gia_in_notion()
        ids = prima | seconda
        log(f"Righe già in Notion: {len(ids):,}"
            + (f" (le due letture differiscono di {len(prima ^ seconda)})" if prima != seconda else ""))
    elif not DRY_RUN:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    else:
        log("Notion non letto (prova senza Secrets): tutte le righe risultano nuove.")

    # 2. Sito UCI: elenco delle gare
    gare = elenco_gare()
    log(f"Gare principali con il Park: {len(gare)}\n")
    if not gare:
        log("Nessuna gara scelta: controlla DATA_INIZIO e SOLO_GARA.")

    # 3. Lettura delle classifiche e scrittura delle righe nuove
    tutte, sospese, scritte, errori_notion, avvisi = [], 0, 0, 0, 0
    for g in gare:
        if minuti() > TEMPO_MAX_MINUTI:
            log(f"\n⏱ Limite di {TEMPO_MAX_MINUTI} minuti: mi fermo, il prossimo lancio riprende da qui.")
            break
        righe, note = leggi_gara(g)
        attesa = GARE_IN_ATTESA.get(codice_gara(g))
        for gender in CATEGORIE.values():
            blocco = [r for r in righe if r["Gender"] == gender]
            mancanti = [r for r in blocco if r["ID univoco"] not in ids]
            for r in blocco:
                r["Esito"] = "già in Notion" if r["ID univoco"] in ids else "nuova"
            if attesa:
                for r in blocco:
                    r["Esito"] = "in attesa di decisione (non scritta)"
                sospese += len(blocco)
                continue
            if mancanti and len(mancanti) < len(blocco) and len(mancanti) <= POCHE_RIGHE:
                # classifica già scritta quasi per intero: forse Notion nasconde le righe (regola 12)
                for r in mancanti:
                    r["Esito"] = "da controllare (non scritta)"
                note.append(f"⚠ {gender}: in Notion mancano {len(mancanti)} righe, NON scritte: "
                            + ", ".join(r["Corridore"] for r in mancanti))
                continue
            if DRY_RUN:
                continue
            for r in mancanti:
                try:
                    crea_riga(r)
                    scritte += 1
                    r["Esito"] = "scritta"
                    time.sleep(PAUSA_NOTION)
                except (RuntimeError, requests.RequestException) as e:
                    errori_notion += 1
                    r["Esito"] = f"ERRORE: {e}"[:200]
                    log(f"      Errore Notion: {e}")
        tutte.extend(righe)
        log(f"· {g['endDate']} {nome_torneo(g)} [{g['classCode']}, {codice_gara(g)}] · nuove "
            f"{sum(r['Esito'] in ('nuova', 'scritta') for r in righe)}")
        if attesa:
            log(f"    IN ATTESA, non scritta: {attesa}")
        for gender in CATEGORIE.values():
            blocco = [r for r in righe if r["Gender"] == gender]
            if blocco:
                podio = sorted((r for r in blocco if r["Posizione"] and r["Posizione"] <= 3),
                               key=lambda r: r["Posizione"])
                log(f"    {gender}: {len(blocco)} corridori · "
                    + ", ".join(f"{r['Corridore']} {r['NOC']}" for r in podio))
        for n in note:
            avvisi += n.startswith("⚠")
            log(f"    {n}")

    # 4. Rapporto
    with open(CARTELLA / "prova_bmx_freestyle.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLONNE_CSV, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(tutte)

    def conta(chiave):
        return " · ".join(f"{k} {v:,}" for k, v in Counter(r[chiave] for r in tutte if r[chiave]).most_common())

    visti = Counter(r["ID univoco"] for r in tutte)
    stati_nuovi = sorted({r["Stato"] for r in tutte if r["Stato"]} - STATI_NOTI)
    # stesso nome e stesso NOC con due codici UCI: per l'ELO andranno guardati a mano (anomalia F5)
    codici = {}
    for r in tutte:
        codici.setdefault((r["Corridore"].lower(), r["NOC"]), set()).add(r["ID UCI"])
    log("\n" + "=" * 70)
    log(f"Gare lette: {len(gare)} · righe lette: {len(tutte):,} · in attesa di decisione: {sospese}"
        f" · corridori diversi: {len({r['ID UCI'] for r in tutte}):,}"
        f" · nuove: {sum(r['Esito'] in ('nuova', 'scritta') for r in tutte):,} · scritte: {scritte:,}"
        f" · errori Notion: {errori_notion}")
    log(f"Per livello: {conta('Livello')}")
    log(f"Per genere: {conta('Gender')}")
    log(f"Stati: {conta('Stato') or 'nessuno'}")
    if stati_nuovi:
        log(f"  ⚠ stati mai visti prima: {', '.join(stati_nuovi)} (Notion crea l'opzione da solo)")
    log(f"Senza posizione e senza stato: {sum(not r['Posizione'] and not r['Stato'] for r in tutte)} (deve essere 0)"
        f" · senza NOC: {sum(not r['NOC'] for r in tutte)} (deve essere 0)")
    log(f"ID univoci ripetuti nel lancio: {sum(v > 1 for v in visti.values())} (deve essere 0)"
        f" · avvisi ⚠: {avvisi}")
    for (nome, noc), c in codici.items():
        if len(c) > 1:
            log(f"  nota: {nome.upper()} ({noc}) ha {len(c)} codici UCI: {', '.join(sorted(c))}")
    italiani = [r for r in tutte if r["NOC"] == "ITA"]
    log(f"Italiani: {len(italiani)} righe, {len({r['ID UCI'] for r in italiani})} corridori")
    for r in sorted(italiani, key=lambda x: (x["Posizione"] or 999, x["Data"]))[:15]:
        log(f"  {r['Posizione'] or r['Stato']} · {r['Corridore']} · {r['Torneo']}")
    log(f"Richieste al sito UCI: {richieste_fatte} · errori del sito: {len(errori_sito)}")
    for e in errori_sito[:20]:
        log(f"  ✗ {e}")
    log(f"Durata: {minuti():.1f} minuti")
    return errori_notion


if __name__ == "__main__":
    problemi = 0
    try:
        problemi = main()
    except SystemExit as e:
        if isinstance(e.code, str):      # errore spiegato a parole: lo metto anche nel rapporto
            log(e.code)
            e.code = 1
        raise
    finally:
        (CARTELLA / "rapporto_bmx_freestyle.txt").write_text("\n".join(righe_rapporto) + "\n", encoding="utf-8")
    # lancio «rosso» su GitHub se c'è qualcosa da guardare nel rapporto
    if errori_sito or problemi:
        sys.exit(1)
