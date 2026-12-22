# Gmailer

Script Google Apps Script per inviare mailing list con Gmail da Google Fogli, organizzate in gruppi di massimo 25 destinatari in CCN (BCC).

## Funzionalità

- Invio da una bozza Gmail selezionata tramite l'oggetto esatto.
- Firma incorporata da Google Drive, mantenimento degli allegati e delle immagini inline recuperabili.
- Invio di prova, invio manuale per gruppo, invio di tutti i gruppi e programmazione con data e ora in fuso Europe/Rome.
- Controllo degli indirizzi ed esclusione dei duplicati, del mittente e delle PEC riconoscibili.
- Registrazione degli invii, data e ora, stati e ripresa controllata in caso di interruzione.

## Installazione

1. Crea o apri un foglio Google con una scheda denominata `Mailing`.
2. Apri **Estensioni → Apps Script** e copia integralmente il contenuto di [Mailing_Gmail_ottimizzato.gs](Mailing_Gmail_ottimizzato.gs) nell'editor.
3. In **Servizi**, aggiungi **Gmail API** (identificatore `Gmail`, versione v1). Il file [appsscript.json](appsscript.json) riporta la configurazione del progetto, se si sceglie di utilizzare il manifest.
4. Salva il progetto, ricarica il foglio e seleziona **Mailing Gmail → Apri Impostazioni**.
5. Inserisci l'oggetto esatto di una bozza Gmail, il nome del mittente, l'eventuale link o ID dell'immagine firma su Drive e la pausa tra gruppi in millisecondi.
6. Seleziona **Sistema colori/stato**, poi **Invia test** per verificare il contenuto prima di procedere.

## Struttura del foglio Mailing

| Colonna | Contenuto |
| --- | --- |
| A | Identificativo del gruppo |
| B | Indirizzi email separati da virgola, punto e virgola o spazi |
| C | Stato (vuoto, IN CORSO, INVIATA, DA VERIFICARE) |
| D | Data e ora dell'invio |

La prima riga contiene le intestazioni. Gli stati e le date sono aggiornati dallo script. Le schede `Impostazioni` e `Registro invii` vengono create se mancanti.

In alternativa al posizionamento automatico della firma in fondo alla bozza, inserire il segnaposto `{{FIRMA_IMG}}` nel punto desiderato. Il file Drive deve essere accessibile dall'account che esegue lo script.

## Programmazione e sicurezza

Dal menu Mailing Gmail, seleziona **Programma invio** e inserisci la data nel formato GG/MM/AAAA HH:MM. Il trigger opera con l'account che lo crea; l'orario effettivo può essere ritardato da Google. Modifiche al piano o al messaggio dopo la programmazione bloccano l'invio: annulla e riprogramma.

Lo stato INVIATA indica che Gmail ha accettato il messaggio, non garantisce l'effettiva consegna. Per uno stato IN CORSO o DA VERIFICARE, controlla prima la Posta inviata e soltanto dopo correggi lo stato nel foglio. Per una nuova campagna è disponibile il reset degli stati, senza cancellare il registro storico.

Rispetta i limiti di invio Gmail, la normativa applicabile e le preferenze dei destinatari. Il riconoscimento automatico delle PEC non è esaustivo. Il repository non contiene indirizzi della mailing list, credenziali o identificativi dei file Drive.

Il codice è stato verificato sintatticamente e con simulazioni locali di invio ed errore. È necessario effettuare un test reale sul proprio account prima di un invio massivo.
