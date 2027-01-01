"""Sezione CONCORSO: ripetizione spaziata sui quiz del concorso.

I quiz NON stanno nel codice (il repository e' pubblico): si leggono da
dati_concorso/quiz_concorso.json sul PC oppure dal cloud privato Supabase.

Dove finiscono i progressi:
- cloud attivo     -> <root>/concorso/ nel bucket
- cloud non attivo -> cartella dati_concorso/ sul PC; quando il cloud torna,
                      vengono uniti e caricati da soli.
"""
import datetime as dt
import json
import random
import re
import time
from pathlib import Path

import streamlit as st

CARTELLA = Path(__file__).parent / "dati_concorso"
FILE_QUIZ = "quiz_concorso.json"
FILE_PROGRESSI = "progressi.json"
FILE_DIARIO = "diario.json"
FILE_SIM = "simulazione.json"

ESAME = dt.date(2027, 2, 12)
ULTIMO_RIPASSO = dt.date(2027, 2, 11)
# Un errore torna 1, 3, 7 e 16 giorni dopo: questi sono i giorni tra un ripasso e l'altro.
ATTESE = [1, 2, 4, 9]
# Il riepilogo ripropone TUTTI i quiz svolti 1, 3, 7 e 16 giorni prima.
RIEPILOGO = [1, 3, 7, 16]
LETTERE = "ABCD"
GIORNI = ["lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica"]


# ------------------------------------------------------------
# DATE
# ------------------------------------------------------------
def adesso():
    try:
        from zoneinfo import ZoneInfo
        return dt.datetime.now(ZoneInfo("Europe/Rome"))
    except Exception:
        return dt.datetime.now()


def oggi():
    """La giornata di studio finisce alle 3 di notte."""
    return (adesso() - dt.timedelta(hours=3)).date()


# ------------------------------------------------------------
# ALGORITMO
# Scheda di un quiz: {"n": risposte date, "e": giorni in cui e' stato sbagliato,
#                     "f": 1 se giusto al primo colpo, "s": ripassi superati di fila,
#                     "d": data del prossimo ripasso o "", "u": ultima data, "t": orario,
#                     "p": giorno in cui e' stato svolto la prima volta}
# ------------------------------------------------------------
def aggiorna_scheda(scheda, giusta, giorno, orario=0):
    """Restituisce la nuova scheda dopo una risposta. giorno = datetime.date."""
    g = giorno.isoformat()
    if scheda is None:
        scheda = {"n": 0, "e": 0, "f": int(giusta), "s": 0, "d": "", "u": "", "p": g}
    s = dict(scheda)
    s["n"] += 1
    s["u"] = g
    s["t"] = orario
    if not giusta:
        if s.get("x") != g:  # gli errori ripetuti nello stesso giorno contano una volta
            s["e"] += 1
        s["x"] = g
        s["s"] = 0
        s["d"] = min(giorno + dt.timedelta(ATTESE[0]), max(ULTIMO_RIPASSO, giorno)).isoformat()
    elif s["d"] and g >= s["d"]:
        # Ripasso superato alla scadenza: si allunga l'attesa.
        s["s"] += 1
        if s["s"] >= len(ATTESE):
            s["d"] = ""
        else:
            prossima = giorno + dt.timedelta(ATTESE[s["s"]])
            if prossima > ULTIMO_RIPASSO:
                prossima = ULTIMO_RIPASSO if s["s"] < 2 and giorno < ULTIMO_RIPASSO else None
            s["d"] = prossima.isoformat() if prossima else ""
    # Giusta prima della scadenza (o quiz mai sbagliato): la data non cambia.
    return s


def errore_aperto(s):
    """Sbagliato almeno una volta e non ancora superato in due ripassi di fila."""
    return s["e"] > 0 and s["s"] < 2


def stato_vuoto():
    return {"seq": 0, "p": {}, "giorni": {}, "sim": []}


def registra(stato, rec):
    """rec = [seq, codice, giusta 0/1, giorno iso, orario]"""
    seq, codice, giusta, g, orario = rec
    stato["p"][codice] = aggiorna_scheda(
        stato["p"].get(codice), bool(giusta), dt.date.fromisoformat(g), orario
    )
    conta = stato["giorni"].setdefault(g, [0, 0])
    conta[0] += 1
    conta[1] += 0 if giusta else 1
    stato["seq"] = seq


def unisci(a, b):
    """Unisce i progressi di due archivi: per ogni quiz vince la risposta piu' recente."""
    r = {"seq": max(a["seq"], b["seq"]), "p": dict(a["p"]), "giorni": dict(a["giorni"])}
    for k, v in b["p"].items():
        w = r["p"].get(k)
        if w is None or (v.get("t", 0), v["n"]) > (w.get("t", 0), w["n"]):
            r["p"][k] = v
    for k, v in b["giorni"].items():
        w = r["giorni"].get(k, [0, 0])
        r["giorni"][k] = [max(v[0], w[0]), max(v[1], w[1])]
    r["sim"] = sorted({json.dumps(x, sort_keys=True) for x in a["sim"] + b["sim"]})
    r["sim"] = sorted((json.loads(x) for x in r["sim"]), key=lambda x: x["quando"])
    return r


# ------------------------------------------------------------
# ARCHIVI
# leggi() restituisce None solo se il file non esiste davvero.
# Ogni altro problema solleva un errore, cosi' non si sovrascrivono i progressi.
# ------------------------------------------------------------
class ArchivioPC:
    nome = "PC"

    def leggi(self, nome):
        f = CARTELLA / nome
        return json.loads(f.read_text("utf-8")) if f.exists() else None

    def scrivi(self, nome, dati):
        CARTELLA.mkdir(exist_ok=True)
        provvisorio = CARTELLA / (nome + ".tmp")
        provvisorio.write_text(json.dumps(dati, ensure_ascii=False, separators=(",", ":")), "utf-8")
        provvisorio.replace(CARTELLA / nome)


class ArchivioCloud:
    nome = "cloud"

    def __init__(self, client, impostazioni):
        self.bucket = client.storage.from_(impostazioni["bucket"])
        self.base = impostazioni["root"] + "/concorso"

    def leggi(self, nome):
        presenti = {x["name"] for x in (self.bucket.list(self.base, {"limit": 100}) or [])}
        if nome not in presenti:
            return None
        return json.loads(bytes(self.bucket.download(f"{self.base}/{nome}")).decode("utf-8"))

    def scrivi(self, nome, dati):
        self.bucket.upload(
            path=f"{self.base}/{nome}",
            file=json.dumps(dati, ensure_ascii=False, separators=(",", ":")).encode("utf-8"),
            file_options={"content-type": "application/json", "cache-control": "0", "upsert": "true"},
        )


def leggi_stato(archivio):
    stato = archivio.leggi(FILE_PROGRESSI) or stato_vuoto()
    diario = archivio.leggi(FILE_DIARIO) or []
    diario = [r for r in diario if r[0] > stato["seq"]]
    for r in diario:
        registra(stato, r)
    return stato


def completa_schede(dati, stato, archivio):
    """Le schede create prima del riepilogo non hanno il giorno di svolgimento: lo aggiunge una volta sola."""
    senza = [k for k, s in stato["p"].items() if "p" not in s]
    if not senza:
        return
    piano = {k: g for g, codici in dati["piano"].items() for k in codici}
    for k in senza:
        s = stato["p"][k]
        # Con una sola risposta il giorno e' certo; con piu' risposte vale quello previsto dal piano.
        s["p"] = s["u"] if s["n"] == 1 else min(s["u"], piano.get(k, s["u"]))
    archivio.scrivi(FILE_PROGRESSI, stato)


def carica_tutto(archivio):
    """Quiz e progressi. Se il cloud e' appena tornato, porta su anche i dati del PC."""
    pc = ArchivioPC()
    dati = archivio.leggi(FILE_QUIZ)
    if dati is None and archivio.nome == "cloud":
        dati = pc.leggi(FILE_QUIZ)
        if dati is not None:
            archivio.scrivi(FILE_QUIZ, dati)
    if dati is None:
        return None, None
    stato = leggi_stato(archivio)
    if archivio.nome == "cloud" and ((CARTELLA / FILE_PROGRESSI).exists() or (CARTELLA / FILE_DIARIO).exists()):
        stato = unisci(stato, leggi_stato(pc))
        archivio.scrivi(FILE_PROGRESSI, stato)
        archivio.scrivi(FILE_DIARIO, [])
        for nome in (FILE_PROGRESSI, FILE_DIARIO):
            f = CARTELLA / nome
            if f.exists():
                f.replace(CARTELLA / (nome + ".caricato"))
    completa_schede(dati, stato, archivio)
    return dati, stato


def salva_risposta(codice, giusta, correggi=False):
    """Aggiorna i progressi e scrive il diario. correggi=True sostituisce l'ultima risposta."""
    ss = st.session_state
    c = ss.cc
    stato, archivio = c["stato"], c["archivio"]
    if correggi:
        ultima = c["diario"].pop()
        stato["p"].pop(codice, None)
        if c["prima"] is not None:
            stato["p"][codice] = c["prima"]
        conta = stato["giorni"][ultima[3]]
        conta[0] -= 1
        conta[1] -= 0 if ultima[2] else 1
    elif len(c["diario"]) >= 40:
        # Ogni 40 risposte il diario confluisce nel file dei progressi.
        try:
            archivio.scrivi(FILE_PROGRESSI, stato)
            c["diario"] = []
        except Exception:
            pass
    if not correggi:
        c["prima"] = stato["p"].get(codice)
    rec = [stato["seq"] + 1, codice, int(giusta), oggi().isoformat(), int(time.time())]
    registra(stato, rec)
    c["diario"].append(rec)
    scrivi_diario()


def scrivi_diario():
    c = st.session_state.cc
    try:
        c["archivio"].scrivi(FILE_DIARIO, c["diario"])
        c["errore_salvataggio"] = ""
    except Exception as exc:
        c["errore_salvataggio"] = str(exc)


def ricarica():
    """Rilegge i progressi (utile se nel frattempo si e' studiato da un altro dispositivo)."""
    c = st.session_state.cc
    if c.get("errore_salvataggio"):
        scrivi_diario()
        if c["errore_salvataggio"]:
            return
    c["stato"] = leggi_stato(c["archivio"])
    completa_schede(c["dati"], c["stato"], c["archivio"])
    c["diario"] = [r for r in (c["archivio"].leggi(FILE_DIARIO) or [])]


# ------------------------------------------------------------
# LISTE DI QUIZ
# ------------------------------------------------------------
def da_ripassare(stato, giorno):
    g = giorno.isoformat()
    return sorted((k for k, s in stato["p"].items() if s["d"] and s["d"] <= g),
                  key=lambda k: (stato["p"][k]["s"], stato["p"][k]["d"]))


def svolti_per_giorno(c):
    """{giorno: [quiz svolti quel giorno]}, dal piu' recente, escluso oggi."""
    g = oggi().isoformat()
    giorni = {}
    for k in c["stato"]["p"]:
        p = c["stato"]["p"][k]["p"]
        if p < g:
            giorni.setdefault(p, []).append(k)
    return dict(sorted(giorni.items(), reverse=True))


def da_riepilogare(c, codici):
    """Quelli a cui oggi non si e' ancora risposto: cosi' si puo' interrompere e riprendere."""
    g = oggi().isoformat()
    return [k for k in codici if c["stato"]["p"][k]["u"] != g]


def nuovi(dati, stato, giorno):
    """(quiz nuovi di oggi, arretrati, prossimi) secondo il piano."""
    g = giorno.isoformat()
    di_oggi, arretrati, prossimi = [], [], []
    for data, codici in dati["piano"].items():
        lista = di_oggi if data == g else arretrati if data < g else prossimi
        lista.extend(k for k in codici if k not in stato["p"])
    return di_oggi, arretrati, prossimi


def estrai_simulazione(codici, quanti):
    """Estrazione casuale che rispetta il peso di ogni materia."""
    per_materia = {}
    for k in codici:
        per_materia.setdefault(k[:4], []).append(k)
    quote = {m: quanti * len(v) / len(codici) for m, v in per_materia.items()}
    presi = {m: int(q) for m, q in quote.items()}
    resto = quanti - sum(presi.values())
    for m in sorted(quote, key=lambda m: (quote[m] - presi[m], random.random()), reverse=True)[:resto]:
        presi[m] += 1
    scelti = [k for m, n in presi.items() for k in random.sample(per_materia[m], n)]
    random.shuffle(scelti)
    return scelti


CITA_LETTERE = re.compile(r"\b[a-dA-D]\)|\b[A-D] e [A-D]\b|\brispost[ae] [a-dA-D]\b")


def ordine_opzioni(quiz, mescola):
    ordine = [0, 1, 2, 3]
    if mescola and not any(CITA_LETTERE.search(o) for o in quiz[2]):
        random.shuffle(ordine)
    return ordine


# ------------------------------------------------------------
# SESSIONE DI STUDIO
# ------------------------------------------------------------
def avvia_mescolati(codici, titolo):
    avvia(random.sample(codici, len(codici)), titolo)


def avvia(codici, titolo):
    c = st.session_state.cc
    c["studio"] = {
        "titolo": titolo, "coda": list(codici), "i": 0, "totale": len(codici),
        "giuste": 0, "sbagliate": 0, "ripetuti": {}, "scelta": None, "ordine": None, "dubbio": False,
    }


def rispondi(indice):
    c = st.session_state.cc
    s = c["studio"]
    if s["scelta"] is not None:
        return
    codice = s["coda"][s["i"]]
    s["scelta"] = indice
    s["dubbio"] = False
    giusta = indice == c["quiz"][codice][3]
    if giusta:
        s["giuste"] += 1
    else:
        s["sbagliate"] += 1
        rimetti_in_coda(s, codice)
    salva_risposta(codice, giusta)


def rimetti_in_coda(s, codice):
    """Un quiz sbagliato si rivede ancora nella stessa sessione, 8 domande dopo (al massimo 2 volte)."""
    if s["ripetuti"].get(codice, 0) < 2:
        s["ripetuti"][codice] = s["ripetuti"].get(codice, 0) + 1
        s["coda"].insert(min(s["i"] + 9, len(s["coda"])), codice)


def ho_indovinato():
    c = st.session_state.cc
    s = c["studio"]
    if s["dubbio"]:
        return
    codice = s["coda"][s["i"]]
    s["dubbio"] = True
    s["giuste"] -= 1
    s["sbagliate"] += 1
    rimetti_in_coda(s, codice)
    salva_risposta(codice, False, correggi=True)


def avanti():
    s = st.session_state.cc["studio"]
    if s["scelta"] is None:
        return
    s["i"] += 1
    s["scelta"] = None
    s["ordine"] = None


def chiudi_studio():
    st.session_state.cc["studio"] = None


def mostra_esito(quiz, ordine, scelta):
    for posto, vera in enumerate(ordine):
        testo = pulisci(quiz[2][vera])
        if vera == quiz[3]:
            st.success(f"**{LETTERE[posto]}.** {testo}", icon="✅")
        elif vera == scelta:
            st.error(f"**{LETTERE[posto]}.** {testo}", icon="❌")
        else:
            st.markdown(f"<div class='cc-altra'><b>{LETTERE[posto]}.</b> {html(quiz[2][vera])}</div>",
                        unsafe_allow_html=True)


def pulisci(testo):
    """Neutralizza i simboli che Markdown interpreterebbe."""
    return re.sub(r"([\\`*_\[\]#$~<>|:])", r"\\\1", testo)


def html(testo):
    return testo.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def mostra_domanda(quiz, dati, sopra):
    st.caption(sopra)
    st.markdown(f"<div class='cc-domanda'>{html(quiz[1])}</div>", unsafe_allow_html=True)


def pagina_studio(c, dati):
    s = c["studio"]
    if s["i"] >= len(s["coda"]):
        st.subheader("Sessione finita")
        a, b = st.columns(2)
        a.metric("Risposte giuste", s["giuste"])
        b.metric("Da ripassare", s["sbagliate"])
        st.caption("Gli errori tornano da soli nel ripasso di domani.")
        st.button("Torna alla giornata", type="primary", on_click=chiudi_studio, width="stretch")
        return
    codice = s["coda"][s["i"]]
    quiz = c["quiz"][codice]
    if s["ordine"] is None:
        s["ordine"] = ordine_opzioni(quiz, c.get("mescola", True))
    st.progress(s["i"] / len(s["coda"]))
    ripetuta = " · di nuovo" if codice in s["coda"][: s["i"]] else ""
    mostra_domanda(quiz, dati, f"{s['titolo']} · {s['i'] + 1} di {len(s['coda'])} · "
                               f"{dati['materie'][codice[:4]]} · {codice}{ripetuta}")
    if s["scelta"] is None:
        with st.container(key="cc_opzioni"):
            for posto, vera in enumerate(s["ordine"]):
                st.button(f"**{LETTERE[posto]}.** {pulisci(quiz[2][vera])}", key=f"cc_o_{s['i']}_{posto}",
                          on_click=rispondi, args=(vera,), width="stretch")
        st.button("Interrompi", on_click=chiudi_studio, type="tertiary")
    else:
        mostra_esito(quiz, s["ordine"], s["scelta"])
        st.button("Avanti", type="primary", on_click=avanti, width="stretch", key=f"cc_av_{s['i']}")
        if s["dubbio"]:
            st.caption("Segnato come errore: torna nel ripasso.")
        elif s["scelta"] == quiz[3]:
            st.button("Ho tirato a indovinare", on_click=ho_indovinato, width="stretch", key=f"cc_du_{s['i']}")
        st.button("Interrompi", on_click=chiudi_studio, type="tertiary")


# ------------------------------------------------------------
# SIMULAZIONE
# ------------------------------------------------------------
def salva_sim():
    c = st.session_state.cc
    try:
        c["archivio"].scrivi(FILE_SIM, c["sim"] or {})
        c["errore_salvataggio"] = ""
    except Exception as exc:
        c["errore_salvataggio"] = str(exc)


def avvia_sim(codici, quanti, minuti):
    c = st.session_state.cc
    scelti = estrai_simulazione(codici, quanti)
    c["sim"] = {
        "coda": scelti, "i": 0, "risposte": {}, "fine": time.time() + minuti * 60, "minuti": minuti,
        "ordini": {k: ordine_opzioni(c["quiz"][k], True) for k in scelti}, "finita": False,
    }
    salva_sim()


def sim_rispondi(codice, vera):
    s = st.session_state.cc["sim"]
    if s["finita"] or time.time() > s["fine"]:
        return
    if s["risposte"].get(codice) == vera:
        del s["risposte"][codice]
    else:
        s["risposte"][codice] = vera
    salva_sim()


def sim_vai(passo):
    s = st.session_state.cc["sim"]
    s["i"] = max(0, min(len(s["coda"]) - 1, s["i"] + passo))


def sim_consegna():
    c = st.session_state.cc
    s = c["sim"]
    if s["finita"]:
        return
    s["finita"] = True
    giuste = sum(1 for k, v in s["risposte"].items() if v == c["quiz"][k][3])
    s["giuste"] = giuste
    stato, g, t = c["stato"], oggi().isoformat(), int(time.time())
    for k in s["coda"]:
        if k in s["risposte"]:
            registra(stato, [stato["seq"] + 1, k, int(s["risposte"][k] == c["quiz"][k][3]), g, t])
    stato["sim"].append({"quando": adesso().strftime("%Y-%m-%d %H:%M"), "quiz": len(s["coda"]),
                         "giuste": giuste, "date": len(s["risposte"])})
    try:
        c["archivio"].scrivi(FILE_PROGRESSI, stato)
        c["diario"] = []
        c["archivio"].scrivi(FILE_DIARIO, [])
        c["archivio"].scrivi(FILE_SIM, {})
        c["errore_salvataggio"] = ""
    except Exception as exc:
        # Resta tutto nel diario in memoria: "Riprova a salvare" lo riscrive.
        c["errore_salvataggio"] = str(exc)
        c["salva_tutto"] = True


def sim_chiudi():
    st.session_state.cc["sim"] = None
    salva_sim()


@st.fragment(run_every=1)
def orologio(fine):
    resta = int(fine - time.time())
    if resta <= 0:
        st.rerun()
    st.markdown(f"**Tempo rimasto: {resta // 60}:{resta % 60:02d}**")


def pagina_sim(c, dati):
    s = c["sim"]
    if not s["finita"] and time.time() > s["fine"]:
        sim_consegna()
    if s["finita"]:
        n, date = len(s["coda"]), len(s["risposte"])
        st.subheader("Risultato della simulazione")
        a, b, d = st.columns(3)
        a.metric("Giuste", f"{s['giuste']} su {n}")
        b.metric("Sbagliate", date - s["giuste"])
        d.metric("Non date", n - date)
        st.caption("Gli errori sono già nel ripasso di domani. Le risposte non date non cambiano i progressi.")
        st.button("Torna alla giornata", type="primary", on_click=sim_chiudi, width="stretch")
        st.markdown("#### Da rivedere")
        for k in s["coda"]:
            q, r = c["quiz"][k], s["risposte"].get(k)
            if r == q[3]:
                continue
            tua = pulisci(q[2][r]) if r is not None else "non data"
            with st.container(border=True):
                st.caption(f"{dati['materie'][k[:4]]} · {k}")
                st.markdown(f"**{pulisci(q[1])}**  \n❌ {tua}  \n✅ {pulisci(q[2][q[3]])}")
        return
    codice = s["coda"][s["i"]]
    quiz = c["quiz"][codice]
    orologio(s["fine"])
    st.progress(len(s["risposte"]) / len(s["coda"]), text=f"Risposte date: {len(s['risposte'])} su {len(s['coda'])}")
    mostra_domanda(quiz, dati, f"Domanda {s['i'] + 1} di {len(s['coda'])}")
    with st.container(key="cc_opzioni"):
        for posto, vera in enumerate(s["ordini"][codice]):
            scelta = s["risposte"].get(codice) == vera
            st.button(f"**{LETTERE[posto]}.** {pulisci(quiz[2][vera])}", key=f"cc_s_{s['i']}_{posto}",
                      type="primary" if scelta else "secondary", on_click=sim_rispondi,
                      args=(codice, vera), width="stretch")
    a, b = st.columns(2)
    a.button("Indietro", on_click=sim_vai, args=(-1,), disabled=s["i"] == 0, width="stretch")
    b.button("Avanti", on_click=sim_vai, args=(1,), disabled=s["i"] == len(s["coda"]) - 1, width="stretch")
    with st.expander("Consegna"):
        mancanti = len(s["coda"]) - len(s["risposte"])
        st.write(f"Ti mancano {mancanti} risposte." if mancanti else "Hai risposto a tutto.")
        st.button("Consegna adesso", type="primary", on_click=sim_consegna)


# ------------------------------------------------------------
# PAGINA DELLA GIORNATA
# ------------------------------------------------------------
def riga(titolo, codici, spiegazione, chiave, principale=False, mescolati=False):
    with st.container(border=True):
        a, b = st.columns([3, 1], vertical_alignment="center")
        a.markdown(f"**{titolo}: {len(codici)}**  \n{spiegazione}")
        b.button("Inizia", key=chiave, disabled=not codici, type="primary" if principale else "secondary",
                 on_click=avvia_mescolati if mescolati else avvia, args=(codici, titolo), width="stretch")


def pagina_giornata(c, dati):
    stato, g = c["stato"], oggi()
    ripasso = da_ripassare(stato, g)
    di_oggi, arretrati, prossimi = nuovi(dati, stato, g)
    fatte, errori = stato["giorni"].get(g.isoformat(), [0, 0])
    visti = len(stato["p"])
    aperti = [k for k, s in stato["p"].items() if errore_aperto(s)]

    mancano = (ESAME - g).days
    st.subheader(f"{GIORNI[g.weekday()].capitalize()} {g.day}/{g.month}")
    st.caption(f"Mancano {mancano} giorni all'esame." if mancano > 1 else
               "L'esame è domani." if mancano == 1 else "Oggi c'è l'esame." if mancano == 0 else "")
    m = st.columns(4)
    m[0].metric("Risposte oggi", fatte)
    m[1].metric(f"Quiz visti su {len(c['quiz'])}", visti)
    m[2].metric("Errori aperti", len(aperti))
    m[3].metric("Arretrati", len(arretrati))

    riga("Ripasso", ripasso, "Errori arrivati a scadenza. Parti da qui.", "cc_b1", bool(ripasso))
    riga("Quiz nuovi", di_oggi, "Quelli previsti oggi dal piano.", "cc_b2", not ripasso and bool(di_oggi))
    giorni = svolti_per_giorno(c)
    riepilogo = [k for n in RIEPILOGO
                 for k in da_riepilogare(c, giorni.get((g - dt.timedelta(n)).isoformat(), []))]
    if riepilogo:
        riga("Riepilogo", riepilogo, "Tutti i quiz svolti 1, 3, 7 e 16 giorni fa, giusti e sbagliati. "
             "Per farne un giorno alla volta apri la pagina Riepilogo.", "cc_b5", mescolati=True)
    if arretrati:
        riga("Arretrati", arretrati, "Quiz dei giorni scorsi non ancora fatti.", "cc_b3")
    if prossimi and not di_oggi and not arretrati and not ripasso:
        riga("Porta avanti", prossimi[:50], "Se hai ancora tempo: i prossimi 50 quiz del piano.", "cc_b4")
    c["mescola"] = st.toggle("Mescola l'ordine delle risposte", value=c.get("mescola", True),
                             help="Così impari la risposta e non la lettera.")


def nome_giorno(data):
    d = dt.date.fromisoformat(data)
    return f"{GIORNI[d.weekday()].capitalize()} {d.day}/{d.month}"


def pagina_riepilogo(c, dati):
    giorni = svolti_per_giorno(c)
    st.caption("Rifai tutti i quiz svolti in un giorno, giusti e sbagliati. Se interrompi, oggi riprendi da dove "
               "eri rimasto. Se ne sbagli uno, torna tra gli errori da ripassare.")
    if not giorni:
        st.info("Il riepilogo parte dal giorno dopo i primi quiz svolti.")
        return
    previsti = []
    for n in RIEPILOGO:
        data = (oggi() - dt.timedelta(n)).isoformat()
        if data not in giorni:
            continue
        previsti.append(data)
        tutti = giorni[data]
        restano = da_riepilogare(c, tutti)
        quando = "ieri" if n == 1 else f"{n} giorni fa"
        riga(f"{nome_giorno(data)}, {quando}", restano,
             f"{len(tutti) - len(restano)} su {len(tutti)} già rivisti oggi." if restano else "Completato per oggi.",
             f"cc_r{n}", mescolati=True)
    altri = [d for d in giorni if d not in previsti]
    if altri:
        st.markdown("#### Un altro giorno")
        data = st.selectbox("Giorno", altri, format_func=lambda d: f"{nome_giorno(d)}: {len(giorni[d])} quiz",
                            label_visibility="collapsed", key="cc_altro")
        restano = da_riepilogare(c, giorni[data])
        st.button("Inizia", key="cc_ra", disabled=not restano, on_click=avvia_mescolati,
                  args=(restano, f"Riepilogo {nome_giorno(data).lower()}"))


def pagina_allenamento(c, dati):
    stato = c["stato"]
    materie = dati["materie"]
    scelte = st.multiselect("Materie", list(materie), format_func=lambda m: materie[m],
                            placeholder="Tutte le materie", key="cc_mat")
    tipo = st.radio("Quali quiz", ["Errori aperti", "Sbagliati almeno 3 volte", "Mai visti", "Tutti"],
                    horizontal=True, key="cc_tipo")
    quanti = st.number_input("Quanti al massimo", 5, 500, 30, 5, key="cc_quanti")
    p = stato["p"]
    prove = {
        "Errori aperti": lambda k: k in p and errore_aperto(p[k]),
        "Sbagliati almeno 3 volte": lambda k: k in p and p[k]["e"] >= 3,
        "Mai visti": lambda k: k not in p,
        "Tutti": lambda k: True,
    }
    codici = [k for k in c["quiz"] if (not scelte or k[:4] in scelte) and prove[tipo](k)]
    st.caption(f"{len(codici)} quiz disponibili.")
    if st.button("Inizia", type="primary", disabled=not codici, key="cc_all"):
        avvia(random.sample(codici, min(int(quanti), len(codici))), "Allenamento")
        st.rerun()


def pagina_nuova_sim(c, dati):
    stato = c["stato"]
    if c["sim_sospesa"]:
        with st.container(border=True):
            s = c["sim_sospesa"]
            st.markdown(f"**Simulazione in corso:** {len(s['risposte'])} risposte su {len(s['coda'])}.")
            if st.button("Riprendi", type="primary"):
                c["sim"], c["sim_sospesa"] = s, None
                st.rerun()
    a, b = st.columns(2)
    quanti = a.number_input("Numero di quiz", 10, 200, 100, 10, key="cc_sq")
    minuti = b.number_input("Minuti", 5, 240, 60, 5, key="cc_sm")
    st.caption("Numero e tempo sono da adattare al bando. Le materie hanno lo stesso peso che hanno nella banca dati.")
    solo = st.toggle("Solo quiz già studiati", value=len(stato["p"]) < len(c["quiz"]), key="cc_solo")
    codici = [k for k in c["quiz"] if k in stato["p"]] if solo else list(c["quiz"])
    if len(codici) < quanti:
        st.info(f"Hai studiato {len(codici)} quiz: ne servono almeno {quanti}.")
    if st.button("Inizia la simulazione", type="primary", disabled=len(codici) < quanti):
        c["sim_sospesa"] = None
        avvia_sim(codici, int(quanti), int(minuti))
        st.rerun()
    if stato["sim"]:
        st.markdown("#### Simulazioni fatte")
        st.dataframe([{"Quando": x["quando"], "Giuste": x["giuste"], "Sbagliate": x["date"] - x["giuste"],
                       "Non date": x["quiz"] - x["date"], "Quiz": x["quiz"]} for x in reversed(stato["sim"])],
                     hide_index=True, width="stretch")


def pagina_andamento(c, dati):
    p = c["stato"]["p"]
    righe = []
    for m, nome in dati["materie"].items():
        tutti = [k for k in c["quiz"] if k[:4] == m]
        visti = [p[k] for k in tutti if k in p]
        righe.append({
            "Materia": nome, "Visti": len(visti) / len(tutti) * 100,
            "Giusti al primo colpo": sum(s["f"] for s in visti) / len(visti) * 100 if visti else None,
            "Errori aperti": sum(errore_aperto(s) for s in visti),
        })
    righe.sort(key=lambda r: -r["Errori aperti"])
    st.caption("In alto le materie con più errori ancora aperti.")
    st.dataframe(righe, hide_index=True, width="stretch", height=38 * len(righe) + 40, column_config={
        "Visti": st.column_config.ProgressColumn(format="%.0f%%", min_value=0, max_value=100),
        "Giusti al primo colpo": st.column_config.NumberColumn(format="%.0f%%"),
    })


STILE = """<style>
.cc-domanda {font-size:1.2rem; line-height:1.5; font-weight:600; margin:.2rem 0 1rem;}
.cc-altra {padding:.7rem 1rem; margin-bottom:1rem; opacity:.7;}
.st-key-cc_opzioni button {justify-content:flex-start; text-align:left; min-height:3rem; height:auto; padding:.6rem 1rem;}
.st-key-cc_opzioni button[kind="primary"] {background:#2563eb !important; border-color:#2563eb !important; color:white !important;}
.st-key-cc_opzioni button > div {justify-content:flex-start; width:100%;}
.st-key-cc_opzioni button p {text-align:left; white-space:normal; font-size:1rem;}
</style>"""


def salva_tutto():
    c = st.session_state.cc
    try:
        if c.get("salva_tutto"):
            c["archivio"].scrivi(FILE_PROGRESSI, c["stato"])
            c["diario"] = []
            c["salva_tutto"] = False
        c["archivio"].scrivi(FILE_DIARIO, c["diario"])
        c["errore_salvataggio"] = ""
    except Exception as exc:
        c["errore_salvataggio"] = str(exc)


def in_corso():
    """True durante una sessione o una simulazione: l'app nasconde il titolo per lasciare spazio."""
    c = st.session_state.get("cc")
    return bool(c and (c["studio"] or c["sim"]) and st.session_state.get("active_tab") == "concorso")


def mostra(client, impostazioni, cloud_attivo):
    ss = st.session_state
    st.markdown(STILE, unsafe_allow_html=True)
    tipo = "cloud" if cloud_attivo else "PC"
    if "cc" not in ss or (ss.cc["archivio"].nome != tipo and not ss.cc["studio"] and not ss.cc["sim"]):
        archivio = ArchivioCloud(client, impostazioni) if cloud_attivo else ArchivioPC()
        try:
            with st.spinner("Carico i quiz..."):
                dati, stato = carica_tutto(archivio)
                if dati is None:
                    st.error("Non trovo i quiz. Riattiva Supabase, poi apri l'app una volta dal PC: "
                             "li caricherà nel cloud da sola.")
                    return
                sim = archivio.leggi(FILE_SIM) or None
                diario = [r for r in (archivio.leggi(FILE_DIARIO) or [])]
        except Exception as exc:
            st.error(f"Non riesco a leggere i progressi, quindi non apro nulla per non sovrascriverli. "
                     f"Ricarica la pagina tra poco. Dettaglio: {exc}")
            return
        ss.cc = {"archivio": archivio, "dati": dati, "quiz": {q[0]: q for q in dati["quiz"]}, "stato": stato,
                 "diario": diario, "prima": None, "studio": None, "sim": None, "sim_sospesa": sim,
                 "errore_salvataggio": ""}
    c = ss.cc
    dati = c["dati"]
    if c["errore_salvataggio"]:
        st.warning("L'ultima risposta non è stata salvata. Non chiudere la pagina e riprova.")
        st.button("Riprova a salvare", on_click=salva_tutto)
    if c["sim"] or c["studio"]:
        # Finita la sessione il selettore si ricrea sulla pagina da cui si era partiti.
        c["giro"] = c.get("giro", 0) + 1
        c["partenza"] = c.get("pagina", "Oggi")
    if c["sim"]:
        return pagina_sim(c, dati)
    if c["studio"]:
        return pagina_studio(c, dati)
    if c["archivio"].nome == "PC":
        st.info("Cloud non attivo: i progressi si salvano su questo PC. Quando Supabase torna, si caricano da soli.")
    pagine = {"Oggi": pagina_giornata, "Riepilogo": pagina_riepilogo, "Allenamento": pagina_allenamento,
              "Simulazione": pagina_nuova_sim, "Andamento": pagina_andamento}
    scelta = st.segmented_control("Pagina", list(pagine), default=c.get("partenza", "Oggi"),
                                  key=f"cc_pagina_{c.get('giro', 0)}", label_visibility="collapsed") or "Oggi"
    c["pagina"] = scelta
    pagine[scelta](c, dati)
    if c["archivio"].nome == "cloud":
        st.button("Aggiorna i progressi da un altro dispositivo", on_click=ricarica, type="tertiary")
