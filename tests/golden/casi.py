"""Genera tests/golden/casi.json: input realistici per confrontare il C# con lo script originale (seme fisso)."""
import json
import random
from datetime import datetime, timedelta
from pathlib import Path

R = random.Random(31)

CLIENTI = ["ROSSI COSTRUZIONI SRL", "Bianchi S.p.A.", "Officina Verdi snc", "SOCIETA' AGRICOLA Le Vigne",
           "Coop. Sociale Arcobaleno SOC. COOP. A R.L.", "Ferri & Figli S.A.S.", "Alfa Impianti S.R.L.",
           "Az. Agricola Monte Bello", "Pasticceria Dolce srl", "Studio Neri ss", "SAFETIA SRL"]
CARTELLE = ["DVR", "POS", "Corsi", "Preventivi", "Verbali", "Documenti", "Download", "Emergenza"]
DOCS = ["DVR {c}.docx", "POS cantiere via Roma.docx", "Preventivo {c} rev.2.xlsx", "Verbale sopralluogo {c}.pdf",
        "Registro presenze corso antincendio.xlsx", "Attestati {c}.pdf", "Slide corso RLS.pptx", "Documento1",
        "Cartella1", "Relazione rumore {c}.docx", "Planimetria evacuazione.dwg", "appunti.txt"]
TITOLI_WEB = ["Normattiva - Decreto legislativo 81/2008", "Gmail - Posta in arrivo (3) - mario.rossi@gmail.com",
              "YouTube - Video divertenti", "Eduplanweb - Anagrafiche aziende", "Odoo - Preventivi",
              "INAIL - Circolare n. 12", "Amazon.it : offerte", "Facebook", "Intesa Sanpaolo home banking",
              "Zoom Meeting", "Fascicolo sanitario elettronico", "Corriere della Sera", "LinkedIn - Safetia",
              "webmail: info@ditta-esterna.it - Messaggio", "Google Meet - riunione con {c}", "Booking.com hotel Roma",
              "meteo.it previsioni", "PuntoSicuro - quesiti", "Sky Sport news", "Invitalia bando voucher"]
MAIL = ["Posta in arrivo - info@safetia.it - Outlook", "RE: preventivo {c} - Messaggio (HTML)",
        "FW: documenti {c} - Messaggio (HTML)", "Senza titolo - Messaggio (HTML)", "R: verbale corso - Messaggio",
        "Offerta {c} - Messaggio (Testo normale)", "I: fattura n. 12 - Messaggio"]
APP_TITOLI = {
    "WINWORD": lambda c: R.choice(DOCS).format(c=c) + " - Word",
    "EXCEL": lambda c: R.choice(DOCS).format(c=c) + " - Excel",
    "POWERPNT": lambda c: "Slide corso preposti.pptx - PowerPoint",
    "OUTLOOK": lambda c: R.choice(MAIL).format(c=c),
    "chrome": lambda c: R.choice(TITOLI_WEB).format(c=c) + " - Google Chrome",
    "msedge": lambda c: R.choice(TITOLI_WEB).format(c=c) + " - Personale - Microsoft\u200b Edge",
    "AcroRd32": lambda c: R.choice(DOCS).format(c=c) + " - Adobe Acrobat Reader",
    "explorer": lambda c: c,
    "Teams": lambda c: R.choice(["Chat | Microsoft Teams", "Riunione con " + c + " | Microsoft Teams"]),
    "Zoom": lambda c: "Zoom Meeting",
    "WhatsApp": lambda c: "WhatsApp",
    "acad": lambda c: "Autodesk AutoCAD - [Planimetria " + c + ".dwg]",
    "notepad": lambda c: "appunti.txt - Blocco note",
    "olk": lambda c: "Posta - Outlook",
    "ScreenSaver": lambda c: "",
    "Calculator": lambda c: "Calcolatrice",
    "": lambda c: "",
}


def percorso(app, c):
    if app not in ("WINWORD", "EXCEL", "AcroRd32", "explorer") or R.random() < 0.3:
        return ""
    base = R.choice([r"D:\T1 Dropbox\DOC-SA\CLIENTI", r"C:\Users\Tecnico\Documents", r"D:\Lavori"])
    return "\\".join([base, c, R.choice(CARTELLE), R.choice(DOCS).format(c=c)])


def iso(d):
    return d.strftime("%Y-%m-%dT%H:%M:%S")


def giornata(seed_n):
    giorno = datetime(2026, 11, 2) + timedelta(days=seed_n)
    t = giorno.replace(hour=8, minute=R.randint(0, 50), second=R.randint(0, 59))
    seg = []
    for _ in range(R.randint(5, 160)):
        app = R.choice(list(APP_TITOLI))
        c = R.choice(CLIENTI)
        dur = R.choice([3, 5, 8, 15, 25, 40, 90, 300, 900, 1800, 3600])
        gap = R.choice([0, 0, 0, 5, 10, 30, 70, 400, 1200])
        t += timedelta(seconds=gap)
        seg.append({"Inizio": iso(t), "Fine": iso(t + timedelta(seconds=dur)), "App": app,
                    "Titolo": APP_TITOLI[app](c), "Percorso": percorso(app, c),
                    "Cliente": R.choice(["", "", "", c])})
        t += timedelta(seconds=dur)
    fine = t
    inizio = datetime.fromisoformat(seg[0]["Inizio"])
    span = (fine - inizio).total_seconds()
    man = []
    for k in range(R.randint(0, 4)):
        a = inizio + timedelta(seconds=R.uniform(-1800, span))
        a = a.replace(microsecond=0)
        b = a + timedelta(seconds=R.choice([300, 900, 1800, 3600]))
        man.append({"Id": "M%d" % k, "Inizio": iso(a), "Fine": iso(b), "RS": R.choice(CLIENTI + [""]),
                    "Attivita": R.choice(["Telefonata ricevuta: richiesta preventivo", "Sopralluogo cantiere",
                                          "Riunione interna", "Pausa pranzo", "Ricerca su amazon"]),
                    "Documenti": "", "Tipo": R.choice(["Telefonata ricevuta", "Sopralluogo dal cliente", "Riunione / call",
                                                       "Pausa", "Varie", "Telefonata fatta"]),
                    "Percorsi": "", "Capo": R.choice(["SI", "NO", ""]), "Priorita": R.choice(["", "A", "C", "E"]),
                    "Piano": R.choice(["", "", "P1"]), "Approvata": R.choice(["", "", "SI"]), "Luogo": ""})
    esc = []
    for _ in range(R.randint(0, 2)):
        a = (inizio + timedelta(seconds=R.uniform(0, span))).replace(microsecond=0)
        esc.append({"Inizio": iso(a), "Fine": iso(a + timedelta(seconds=R.choice([60, 600, 2400])))})
    piani = [{"Id": "P%d" % k, "Priorita": R.choice(["", "A", "B", "D"]), "RS": R.choice(CLIENTI + [""]),
              "Attivita": "Pianificata %d" % k, "Presunto": R.choice(["", "30", "90"]),
              "Stato": R.choice(["", "Fatta", "Rimandata", "Eliminata", "Da fare"]), "Tipo": "Preventivi e offerte"}
             for k in range(R.randint(0, 3))]
    return {"Giorno": iso(giorno), "Segmenti": seg, "Manuali": man, "Esclusioni": esc, "Piani": piani,
            "Max": R.choice([5, 10, 20])}


def casi():
    out = []
    add = lambda fn, *a: out.append({"fn": fn, "args": list(a)})
    for s in ["1.234,5", "12,5", "-3", "abc", "1.000", "  7 ", "", "1,2,3", "0,5", "12.345.678,9"]:
        add("NumeroIt", s)
    filtri = ["", "=Rossi|Bianchi|(vuoto)", "da 5 a 10", "tra 10 e 2", "3-8", "fino a 4", "al massimo 6",
              "almeno 2", "sotto i 5", "più di 7", "piu 3", ">= 4", "<>5", "<2", "7", "rossi", "SAFETIA", "=x|"]
    valori = [("Rossi", None), ("", None), ("ROSSI COSTRUZIONI", None), ("5", 5), ("10", 10), ("2,5", 2.5), ("8", 8), ("safetia srl", None)]
    for f in filtri:
        for v in valori:
            add("Filtro", f, v[0], v[1])
    for r in ['"a";"b";"c"', 'a;b;;c', '"x;y";"z ""q"""', '', '"";"";""', 'senza virgolette', '"aperta;b']:
        add("SplitCsv", r)
    for s in [0, -5, 59.4, 59.5, 60.5, 3599, 3600, 86399, 90061.7]:
        add("Durata3", s)
    for t in ["9", "9:5", "09:05", "09:05:30", "9.05", "24:00", "12:60", "ab", "", " 7:45 "]:
        add("OraTesto", t)
    for t in ["1:30", "90", "1,5h", "45'", "2h", "", "abc", "0:05", "1.25h", "45\u2019"]:
        add("Minuti", t)
    for t in ["a", " b ", "F", "", "-", "AB", "e"]:
        add("Priorita", t)
    for a, b in [("Rossi Costruzioni SRL", "ROSSI COSTRUZIONI S.R.L."), ("Bianchi", "Bianchi S.p.A."),
                 ("Ab", "Ab"), ("Officina Verdi snc", "Verdi"), ("Alfa", "Beta"), ("Soc. Agricola Le Vigne", "le vigne")]:
        add("StessoCliente", a, b)
    for app in list(APP_TITOLI):
        for _ in range(6):
            c = R.choice(CLIENTI)
            add("Interpretazione", app, APP_TITOLI[app](c), percorso(app, c), R.choice(["", "", c]))
    for _ in range(40):
        c = R.choice(CLIENTI)
        add("RSDaTesto", R.choice(["Spett.le " + c + "\nVia Roma 1", "DVR - " + c, "Offerta per " + c + " | pag 1",
                                   "ss caricando " + c.lower(), "Intestazione\tCliente: " + c, "SAFETIA SRL\nservizi", ""]))
    for t in TITOLI_WEB + MAIL + ["Ricerca acquisto su ebay", "pagamento pagoPA multa", "Prenotazione visita CUP",
                                  "mario.rossi@safetia.it", "info@studio.it - posta", "Tinder", "730 precompilato"]:
        add("NonPertinente", t.format(c="Rossi"))
    for n in range(30):
        add("Giornata", giornata(n))
    base = datetime(2026, 11, 3, 9, 0, 0)
    for _ in range(40):
        cor = None if R.random() < 0.2 else {"Inizio": iso(base), "Fine": iso(base + timedelta(seconds=R.choice([5, 60]))),
                                            "App": R.choice(["WINWORD", "chrome"]), "Titolo": "T", "Pratica": R.choice(["", "x"])}
        ora = base + timedelta(seconds=R.choice([10, 64, 100, 86400]))
        cam = {"Ora": iso(ora), "App": R.choice(["WINWORD", "chrome", "LockApp", ""]), "Titolo": R.choice(["T", "U"]),
               "Pratica": R.choice(["", "x"]), "InattivoSec": R.choice([0, 3, 400])}
        add("Step", cor, cam, 300)
    # output (mail, Excel, registro): aggiunti in fondo per non cambiare i casi precedenti
    add("Legenda")
    for t in ["capo@safetia.it", "a@b.it; A@B.IT, c@d", " x@y.com ;;  ", "nome cognome <n@c.it>", "", "u@v.w;z@k.org"]:
        add("Destinatari", t)
    testi = ["Buonasera,\r\ndi seguito il report delle attività svolte il {Data}.\r\n{Tabella}",
             "Ciao {Nome}, righe: {Righe}", "Report del {Data} per {nome}\n<b>prova</b> & co.", "{Tabella}"]
    for n in range(8):
        g = giornata(100 + n)
        eff = {c.lower(): R.choice([3600.0, 7200.5, 36000.0]) for c in R.sample(CLIENTI, 2)}
        prev = {c.lower(): R.choice([1.5, 2.0, 40.0]) for c in R.sample(CLIENTI, 3)}
        log = [{"DataOra": "2026-11-0%dT18:0%d" % (k + 1, k), "Mittente": "a@safetia.it", "Destinatario": "capo@safetia.it",
                "Oggetto": "2026-11-0%d Diario del giorno - Rossi" % (k + 1), "Righe": str(k), "Allegato": "x.xlsx",
                "Esito": R.choice(["Bozza aperta", "Errore: Outlook non risponde"])} for k in range(R.randint(0, 3))]
        add("Uscite", g, R.choice(testi), "Rossi Mario", eff, prev, log)
    reg = [{"Data": "2026-11-0%d" % R.randint(1, 4), "Priorita": R.choice(["", "A", "C"]), "OraInizio": "%02d:%02d:00" % (R.randint(8, 17), R.randint(0, 59)),
            "OraFine": "18:00:00", "Secondi": str(R.randint(60, 9000)), "Tipo": R.choice(["Varie", "Pausa", "Telefonata fatta"]), "RS": R.choice(CLIENTI),
            "Attivita": "x", "Documenti": "", "Capo": "NO", "Operatore": "Rossi", "Esportato": "2026-11-05T18:00", "Sessione": R.choice(["", "", "1"])} for _ in range(12)]
    nuove = [dict(r, Data="2026-11-03", Sessione="") for r in reg[:3]]
    add("Registro", reg, "2026-11-03", nuove, "")
    add("Registro", reg, "2026-11-03", nuove, "1")
    return out


if __name__ == "__main__":
    p = Path(__file__).with_name("casi.json")
    p.write_text(json.dumps(casi(), ensure_ascii=False, indent=0), encoding="utf-8")
    print(p, len(json.loads(p.read_text(encoding="utf-8"))))
