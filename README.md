# Schwundlisten

Schlanke PHP/SQLite Web‑App zum Erfassen von Schwundlisten.

Funktionen:
- Persistente Drag&Drop‑Sortierung der Artikel (mit Undo/Redo)
- A4‑PDF‑Export mit sauberem Layout (rechte Ausrichtung, Euro, Mehrseiten)
- Excel/CSV‑Import (SpreadsheetML/CSV)
- Monatsberichte per E‑Mail (PHPMailer)

Technik:
- Backend: PHP + SQLite
- Frontend: Vanilla JS + Tailwind CSS (CDN)

Ordner:
- `assets/` – Frontend (JS)
- `data/` – SQLite‑Datenbank und Backups (gitignored)
- `PHPMailer/` – Mailversand

Lokaler Start:
- In Webserver Root (z. B. Laragon) unter `_SCHWUNDLISTEN/` bereitstellen
- Browser: `http://localhost/_SCHWUNDLISTEN/`

Export PDF:
- Button „Als PDF (A4) exportieren“ in der Fußleiste

Hinweis:
- `data/` ist in `.gitignore` und wird nicht versioniert.
