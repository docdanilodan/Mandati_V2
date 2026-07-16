# FinancePlus Mandato - Streamlit

Versione corretta per l'estrazione dei dati dell'amministratore dalla visura camerale.

## Correzioni principali

- Il campo **Amministratore / rappresentante dell'impresa** contiene esclusivamente nome e cognome.
- La lettura privilegia il **punto 5 - Amministratori** della visura.
- Se il punto 5 non è disponibile, usa il riepilogo della prima pagina.
- Le intestazioni, tra cui **Controllo contabile**, non possono essere interpretate come nominativo.
- Il campo **Residenza / domicilio amministratore** legge comune, provincia, indirizzo e CAP dal blocco del rappresentante.
- Carica, luogo e data di nascita e codice fiscale restano in campi separati.

## Streamlit Cloud

Impostare:

```text
Main file path: app.py
```

Caricare nel repository direttamente tutti i file contenuti in questa cartella, senza inserire una cartella esterna aggiuntiva.

## Aggiornamento luglio 2026 - PDF, anteprima e multi-mandato

- Il pulsante **Genera, salva e mostra mandato PDF** compila il modello Word e converte subito il risultato in PDF.
- L'anteprima PDF viene mostrata immediatamente dopo la generazione e nella scheda **Anteprima e download**.
- Ogni cliente puo avere un numero illimitato di mandati.
- Ogni nuovo mandato riceve un progressivo separato e non sovrascrive i precedenti.
- Lo storico e disponibile nella scheda **Storico mandati**, con anteprima e download PDF/DOCX.
- I dati sono registrati in `data/financeplus_mandato.sqlite3`; i file sono archiviati in `data/mandati/`.
- Su Streamlit Cloud `packages.txt` installa LibreOffice per la conversione PDF.

**Main file path consigliato:** `streamlit_app.py`.
