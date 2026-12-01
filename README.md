# Umfrage Spiele-Aktivitäten

Live: https://rboegli09-byte.github.io/umfrage-aktivitaeten/

- `index.html` – Umfrage (Name, Vorname, 15 Aktivitäten mit «Dabei?» / «Mitnehmen?», Unterschrift)
- `admin.html` – Admin-Bereich: Liste nach Name/Datum, Übersicht pro Aktivität, Excel-Export (CSV)
- `config.js` – Supabase-Verbindung + Aktivitätenliste

## Backend: Supabase-Projekt `umfrage-aktivitaeten` (eu-central-2, Free)

- Tabelle `public.antworten` – RLS an, keine Policies (direkt gesperrt).
- `submit_antwort(...)` – öffentlich, prüft Eingaben, speichert.
- `admin_antworten(p_pw)` – gibt alle Antworten zurück, nur mit Admin-Passwort.
- Passwort-Hash in `private.admin_config`. Passwort ändern (Supabase → SQL Editor):

```sql
update private.admin_config set pw_hash = extensions.crypt('NEUES_PASSWORT', extensions.gen_salt('bf'));
```

Achtung: Free-Projekte werden nach ~1 Woche ohne Nutzung pausiert – im Supabase-Dashboard wieder starten.
