# Umfrage Spiele-Aktivitäten

- `index.html` – Umfrage (Name, Vorname, 15 Aktivitäten mit «Dabei?» / «Mitnehmen?», Unterschrift)
- `admin.html` – Admin-Bereich: Liste nach Name/Datum, Übersicht pro Aktivität, Excel-Export (CSV)
- `apps-script/Code.gs` – Backend (Google Apps Script + Google Sheet), speichert die Antworten

## Backend einrichten (einmalig)

1. Neues Google Sheet anlegen (sheets.new).
2. Im Sheet: **Erweiterungen → Apps Script**. Inhalt von `apps-script/Code.gs` einfügen.
3. Oben `ADMIN_PASSWORD` auf ein eigenes Passwort setzen, speichern.
4. **Bereitstellen → Neue Bereitstellung → Typ: Web-App**
   - Ausführen als: **Ich**
   - Zugriff: **Jeder**
   - Zugriff erlauben (Google-Konto bestätigen).
5. Die angezeigte Web-App-URL (`https://script.google.com/macros/s/.../exec`) in `config.js` bei `API_URL` eintragen, committen, pushen.

Die Antworten stehen zusätzlich direkt im Google Sheet (Tabellenblatt «Antworten»).
