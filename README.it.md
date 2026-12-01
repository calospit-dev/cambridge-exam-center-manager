[Read in English](README.md)

# Cambridge Exam Center Manager

![Preview](docs/images/preview.jpg)

Applicazione desktop open-source in Python per centri d'esame, dedicata all'automazione della sincronizzazione dati, calcolo tariffe, pianificazione e reportistica Excel.

> **Disclaimer:** Questo è un progetto open-source indipendente e **non** è affiliato, approvato o collegato ufficialmente a Cambridge University Press & Assessment.

## Funzionalità

- **Sincronizzazione Portale in Sola Lettura (`cecp_sync.py`):** estrae in sicurezza sessioni e dati candidati tramite Playwright in modalità strict read-only.
- **Motore Tariffe e Margini (`business_engine.py`):** calcola tariffe standard e campagne ISP, margini e segmentazione tra candidati interni ed esterni.
- **Reportistica Excel (`excel_reporter.py`):** genera report direzionali multi-foglio in formato `.xlsx`.
- **Interfaccia Desktop (`gui_cecp_app.py`):** GUI in Tkinter per gestire credenziali, avviare sincronizzazioni e modificare i listini.

## Requisiti

- Python 3.10+
- `playwright`, `openpyxl`

## Configurazione

1. Copia `config_tariffe.example.json` in `config_tariffe.json` e personalizza il tuo listino.
2. Copia `.env.example` in `.env` (oppure imposta le variabili `CECP_USER` e `CECP_PASSWORD`).
3. Avvia l'applicazione:
   ```bash
   python gui_cecp_app.py
   ```
   Su Windows puoi anche avviare `Avvia_Report_CECP.bat`.

## Licenza

MIT

## Evoluzione e Changelog

- **Fase 1 — Sync Portale e Motore Tariffe:** Sincronizzazione Playwright in sola lettura e calcolo tariffe standard/ISP.
- **Fase 2 — Report Excel e GUI Desktop (`v1.0.0`):** Aggiunta generazione report multi-foglio `.xlsx` e interfaccia desktop Tkinter.
