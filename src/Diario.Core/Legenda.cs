namespace Diario.Core;

public sealed record VoceLegenda(string Gruppo, string Icona, string Tasto, string Descrizione);

/// <summary>Get-LegendaTasti: icone e descrizioni dei tasti (finestra Legenda ed export Excel).</summary>
public static class Legenda
{
    static readonly Dictionary<string, string> DescrTipi = new()
    {
        ["Verifica attività urgenti"] = "Primi 10 minuti: controllo solo delle attività urgenti, senza leggere altre e-mail",
        ["Sopralluogo dal cliente"] = "Visita presso il cliente: rilievi, verifiche, verbale",
        ["Stesura documenti e invio per e-mail"] = "Redazione di DVR, POS, PSC, relazioni, verbali e invio al cliente",
        ["Analisi documenti e schemi del cliente"] = "Lettura di documenti ricevuti, schemi di impianto, richieste del cliente",
        ["Consegna dal cliente"] = "Consegna di documenti o materiale presso il cliente",
        ["Ricevimento clienti"] = "Cliente ricevuto in ufficio",
        ["Ricerca e studio della normativa"] = "Norme, leggi, interpelli, circolari (Normattiva, Gazzetta, INAIL, VVF...)",
        ["Creazione slide"] = "Preparazione presentazioni e dispense in PowerPoint",
        ["Preventivi e offerte"] = "Preparazione, aggiornamento e invio di preventivi e offerte",
        ["Gestione commesse e pianificazione"] = "Organizzazione delle commesse, consuntivi ore, pianificazione sopralluoghi",
        ["Prova di emergenza"] = "Organizzazione o assistenza a prove di evacuazione",
        ["Trasferta"] = "Viaggio di andata e ritorno dal cliente o dal cantiere",
        ["Emergenze / problemi / imprevisti"] = "Attività non prevista che ha interrotto il lavoro pianificato",
        ["Ricerca docente"] = "Ricerca e contatto dei docenti per i corsi",
        ["Organizzazione pre-corso"] = "Edizioni, iscrizioni, modulistica, convocazioni prima del corso",
        ["Docenza"] = "Ore di lezione in aula o in videoconferenza",
        ["Tutoraggio"] = "Assistenza ai corsi in svolgimento (aula o webinar Zoom)",
        ["Organizzazione post-corso"] = "Verbali, verifiche, chiusura del corso",
        ["Attestati e scansioni"] = "Preparazione attestati e scansione della modulistica",
        ["Gestionale e anagrafiche"] = "Eduplanweb, ODOO, anagrafiche aziende e lavoratori",
        ["Marketing - social - vendite"] = "Social, pubblicazioni, attività commerciali",
        ["Formazione e aggiornamento personale"] = "Corsi e lezioni seguiti dall'operatore",
        ["Gestione e-mail / WhatsApp / Teams"] = "Lettura e risposta a messaggi su più canali",
        ["Telefonata fatta"] = "Chiamata in uscita: scrivere con chi",
        ["Telefonata ricevuta"] = "Chiamata in entrata: scrivere chi ha chiamato",
        ["Riunione / call"] = "Riunioni in presenza o online con clienti o fornitori",
        ["Mail ricevute (lettura)"] = "Lettura delle mail in arrivo (MAIL IN)",
        ["Mail inviate"] = "Scrittura e invio di mail (MAIL OUT)",
        ["Coordinamento interno"] = "Punto della situazione con colleghi e responsabili",
        ["Pratiche amministrative e bandi"] = "Voucher, MIMIT, Invitalia, accreditamenti, pratiche",
        ["Sviluppo strumenti interni"] = "Modelli, template e software interni Safetia",
        ["Pianificazione di domani"] = "Elenco delle cose da fare il giorno dopo (circa 10 minuti)",
        ["Interrotto"] = "Attività interrotta: scrivere per cosa",
        ["Pausa"] = "Pausa: non conta nelle ore lavorate",
        ["Assenza / permesso"] = "Assenza o permesso: non conta nelle ore lavorate",
        ["Varie"] = "Attività non classificata",
    };

    static string E(int c) => char.ConvertFromUtf32(c);

    public static List<VoceLegenda> Tasti()
    {
        var l = new List<VoceLegenda>();
        void A(string g, string i, string t, string d) => l.Add(new VoceLegenda(g, i, t, d));
        string g;
        g = "Barra comandi";
        A(g, E(0x1F4C5), "Cambia giorno", "Calendario per aprire un altro giorno (giorni con attività in grassetto); se il Diario di quel giorno è già stato inviato lo segnala, ma si può inviare di nuovo");
        A(g, E(0x1F4C5), "Oggi", "Mostra il report del giorno corrente");
        A(g, E(0x2795), "Aggiungi / Pianifica", "Con gli orari: attività svolta (anche a PC spento). Senza orari: attività pianificata, in alto e collegata da sola alle attività dello stesso cliente. Le aziende scritte vengono ricordate e suggerite");
        A(g, E(0x1F517), "Collega a pianificata", "Collega a mano le righe selezionate a un'attività pianificata");
        A(g, E(0x1F5D1), "Elimina riga", "Selezionare la riga e premere Elimina riga (o il tasto Canc): chiede \"Sei sicuro di eliminare questa riga?\". Il tempo diventa pausa");
        A(g, E(0x1F3F7), "Tipo attività", "Assegna il tipo di attività alle righe selezionate (anche 1 clic sulla cella)");
        A(g, E(0x1F6AB), "Seleziona / Deseleziona le attività personali", "Seleziona le righe rosse (attività che sembrano personali): poi Elimina riga o Approva riga; di nuovo clic = toglie la selezione");
        A(g, E(0x2714), "Approva riga", "Conferma come lavoro una riga rossa segnalata al controllo prima dell'invio");
        A(g, E(0x1F4BE), "Salva", "Salva subito le correzioni del report (salvataggio automatico ogni minuto)");
        A(g, E(0x23F9), "SOSPENDI DIARIO", "Ferma la rilevazione e mostra il report");
        A(g, E(0x25B6), "AVVIA DIARIO", "Tre scelte: ricomincia da dove aveva sospeso (stesso giorno); nuovo giorno - invia le attività non ancora inviate; nuovo giorno - cancella le attività già inviate e riparti da tabella vuota (attivo solo se inviate, con data e ora di invio)");
        A(g, E(0x1F4CA), "Esporta in Excel (menu File)", "Crea il file \"Diario del giorno\" nella cartella \"Diario del giorno\" del desktop e aggiorna \"Diario - registro.xlsx\"");
        A(g, E(0x1F4BE), "Salva con nome (menu File)", "Crea il file Excel nel percorso scelto");
        A(g, E(0x1F4C2), "Apri cartella (menu File)", "Apre la cartella degli export");
        A(g, E(0x1F4C1), "Sfoglia cartella", "Sceglie la cartella degli export");
        A(g, E(0x2753), "Legenda tasti (menu ? o F1)", "Apre questa tabella");
        A(g, "", "Spegni Diario", "In alto: chiude il programma dopo conferma; i dati nella tabella non si azzerano");
        A(g, E(0x1F5D1), "Reset dati", "In alto: cancella le attività del giorno visualizzato dopo due conferme (Excel esportati e registro restano)");
        A(g, E(0x1F4A1), "Segnalazione per migliorare", "Descrizione, immagini dagli appunti, allegati o trascinamento: bozza in Outlook per chi cura il programma");
        g = "Priorità (modulo DR-GC15)";
        A(g, "A", "Priorità A", "URGENTE: se non la faccio avrò/creo problemi");
        A(g, "B", "Priorità B", "URGENTE: se non la faccio avrò/creo problemi");
        A(g, "C", "Priorità C", "IMPORTANTE: fare, ma posso rimandare");
        A(g, "D", "Priorità D", "Non ho tempo e posso delegarla");
        A(g, "E", "Priorità E", "Eliminare");
        A(g, "", "Come si usa", "Clic sulla lettera = si seleziona (qui, nelle finestre e sulle righe selezionate); di nuovo clic = si deseleziona. Clic sulla cella Priorità = assegna, di nuovo clic con la stessa lettera = toglie. A in alto, poi B, C, D, E. Facoltativa");
        g = "Pianificazione";
        A(g, E(0x23ED), "Riporta a domani", "Copia al giorno dopo le attività pianificate selezionate non fatte: si ritrovano in alto aprendo il programma domani");
        g = "Invio mail";
        A(g, E(0x1F4DD), "Testo mail...", "Testo della mail con segnaposto {Nome} {Data} {Righe} {Tabella}");
        A(g, E(0x1F4EE), "Cambia casella", "Sceglie la casella di Outlook da cui inviare il report (chiesta al primo avvio)");
        A(g, "", "Colonna Scegli", "Spunta le attività da inviare al gestionale; clic sull'intestazione = tutte o nessuna");
        A(g, E(0x1F4C5), "Copia nel calendario Outlook", "Attività di almeno 1 ora = un appuntamento ciascuna; le più brevi in un appuntamento dalle 18:00 alle 18:30. Nessun doppione");
        A(g, E(0x1F5C2), "Invio e-mail solo attività selezionate", "Mail con le sole attività spuntate. Oggetto: \"Invio attività svolte da inserire a gestionale Eduplanweb del AAAA-MM-GG dalle ore HH:MM alle ore HH:MM\"");
        A(g, E(0x1F4DD), "Modifica testi (controllo prima dell'invio)", "Torna alla tabella con le righe spuntate selezionate, per correggerne il testo");
        A(g, E(0x1F5D1), "Elimina e poi invia (controllo prima dell'invio)", "Elimina le righe spuntate (il tempo diventa pausa), considera lavoro le altre e prosegue con la bozza");
        A(g, E(0x2709), "Vedi bozza e-mail e poi invia", "Controlla le righe, chiede conferma, salva l'Excel nella cartella del desktop, aggiorna il registro e apre la bozza in Outlook: controllarla e premere Invia");
        A(g, E(0x2714), "Registra (pannello pausa)", "Registra telefonata, riunione o attività svolta lontano dal PC");
        g = "Tipi di attività";
        foreach (var c in Catalogo.Categorie) A(g + " - " + c.Gruppo, c.Icona, c.Nome, DescrTipi.GetValueOrDefault(c.Nome, ""));
        g = "Palette sopra l'orologio (sempre visibile)";
        A(g, E(0x1F4F2), "In arrivo", "Telefonata in arrivo: clic quando inizia e quando finisce, poi nome del cliente, descrizione dell'attività e priorità");
        A(g, E(0x1F4DE), "In uscita", "Telefonata in uscita: clic quando inizia e quando finisce, poi nome del cliente, descrizione dell'attività e priorità");
        A(g, E(0x1F465), "Riunione", "Grigio a riposo, rosso quando è attivo: clic all'inizio e alla fine della riunione, poi nome del cliente (SAFETIA se interna), descrizione e priorità");
        A(g, E(0x1F4CB), "Apri app / Chiudi app", "Apre il Diario del giorno; quando è aperto il tasto diventa \"Chiudi app\". Tasti verdi con \"Diario attivo\", grigi con \"Diario in pausa\", rossi quando premuti. Palette spostabile trascinandola");
        A(g, "", "Pausa (automatica)", "Calcolata dal programma: mouse e tastiera fermi oltre 5 minuti, esclusi i tempi delle telefonate registrate");
        g = "Riquadri in alto";
        A(g, "", "PER RAGIONE SOCIALE", "Schema sempre visibile: tempo e % per ragione sociale con barra; clic su un riquadro = mostra solo quelle righe");
        A(g, "", "Riga verde IN CORSO", "Attività che si sta svolgendo adesso: ora di fine e durata aggiornate ogni secondo; il suo riquadro per ragione sociale è verde");
        A(g, "", "TEMPO LAVORATO OGGI", "Ore di lavoro (PC, telefonate, attività registrate), senza pause e assenze");
        A(g, "", "TEMPO FATTURATO AL CLIENTE", "Ore e % su lavorato con ragione sociale di un cliente e non \"in capo a Safetia\". Obiettivo 75%: rosso sotto 65%, arancione 65-75%, verde da 75% (soglie modificabili)");
        A(g, "", "TEMPO ADDEBITATO A SAFETIA", "Ore e % restanti: lavoro per SAFETIA o \"in capo a Safetia\"");
        g = "Colori della tabella";
        A(g, "", "Riga grigia", "Pausa o assenza: non conta nelle ore lavorate");
        A(g, "", "Riga azzurra", "Telefonata fatta o ricevuta");
        A(g, "", "Riga gialla", "Attività pianificata (verde se fatta, grigia se rimandata o eliminata)");
        A(g, "", "Testo in corsivo", "Riga inserita o corretta dall'operatore");
        A(g, "", "Riga rossa \"DA VERIFICARE\"", "Attività che sembra personale (posta personale, siti non pertinenti, pratiche personali): sempre in rosso. Approvare, modificare o eliminare");
        A(g, "", "Orari e durata", "Ora inizio e ora fine in HH:MM; durata con HH:MM in grassetto e secondi normali");
        return l;
    }
}
