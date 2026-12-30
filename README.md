# Dossiertool

Lokale tool voor dossieroverzichten: invoeren via een webvorm in je browser, je bestaande
Excel importeren, en per verdachte een Word-document genereren met alle relevante feiten,
belastend/ontlastend bewijs en je eigen beoordeling. Alle gegevens blijven lokaal op je pc
(SQLite-database `dossier.db`); er is geen internetverbinding of clouddienst nodig.

## Installatie

1. Installeer Python 3.10 of nieuwer.
2. Installeer de dependencies:

   ```bash
   pip install -r requirements.txt
   ```

## Starten

```bash
python dossiertool.py
```

Open daarna http://127.0.0.1:8765 in je browser. Stoppen kan met Ctrl+C.

## Werking

- **Excel importeren**: laadt je dossieroverzicht (.xlsx) in. De import vervangt alle bestaande
  gegevens. Ondersteunde bladen: Personen, Feiten, Koppelingen, Bewijs, Bewijskoppeling en
  Beoordeling (dezelfde opbouw als het bestaande Excel-model).
- **Handmatig invoeren**: via de bladen Personen, Feiten, Koppelingen, Bewijsmiddelen,
  Bewijs koppelen en Mijn beoordeling. Bij koppelvelden kun je uit lijsten kiezen.
- **Word-document per verdachte**: op het overzichtspagina klik je bij een verdachte op
  "Word-document", of download je alle documenten tegelijk als ZIP.

## Bestanden

- `dossiertool.py` – het complete programma (webserver, database, import en Word-export)
- `dossier.db` – lokale database, wordt automatisch aangemaakt
