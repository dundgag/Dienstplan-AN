# Dienstplan Anästhesie

Web-App für den Dienstplan des Anästhesie-Teams. Die App läuft auf GitHub Pages, **alle Daten liegen in eurer Google-Tabelle**. Auf GitHub liegt nur das Programm, keine Namen, keine Dienste, keine Passwörter.

- **Zugriff:** Man meldet sich mit dem eigenen Google-Konto an. Wer die Tabelle in Google sehen oder bearbeiten darf, darf das auch in der App, und niemand sonst.
- **Eine Datenquelle:** Was in der App eingetragen wird, steht sofort in der Tabelle. Was in der Tabelle geändert wird, zeigt die App beim nächsten Laden (automatisch alle 2 Minuten oder über „Jetzt neu laden“).

---

## Einrichtung (einmalig, ca. 20 Minuten)

### 1. GitHub Pages einschalten
Repository → **Settings → Pages** → „Build and deployment“ → Source: **Deploy from a branch**, Branch: **main**, Ordner **/ (root)** → **Save**.
Nach ein bis zwei Minuten läuft die App unter **https://dundgag.github.io/Dienstplan-AN/**

### 2. Google-Anmeldung erlauben (Google Cloud)
1. https://console.cloud.google.com öffnen, oben **Projekt auswählen → Neues Projekt**, Name z. B. „Dienstplan“.
2. **APIs & Dienste → Bibliothek** → „**Google Sheets API**“ suchen → **Aktivieren**.
3. **Google Auth Platform** (früher „OAuth-Zustimmungsbildschirm“) öffnen:
   - **Branding:** App-Name „Dienstplan Anästhesie“, eure E-Mail als Support- und Kontaktadresse.
   - **Zielgruppe (Audience):** Nutzertyp **Extern**, Status **Testen**. Unter **Testnutzer** die Google-Adressen aller Kolleg:innen eintragen (bis 100).
   - **Datenzugriff (Data access):** Bereich hinzufügen: `https://www.googleapis.com/auth/spreadsheets`.
4. **Clients → Client erstellen**: Anwendungstyp **Webanwendung**, Name „Dienstplan“.
   Unter **Autorisierte JavaScript-Quellen**: `https://dundgag.github.io` (ohne Schrägstrich am Ende, ohne Ordner).
   **Erstellen** → die **Client-ID** kopieren (endet auf `.apps.googleusercontent.com`).
5. Die Client-ID in `config.js` bei `clientId` eintragen (oder Claude im Chat geben, dann wird sie eingetragen).

Beim ersten Anmelden zeigt Google „**Google hat diese App nicht überprüft**“. Das ist normal für interne Apps im Testmodus: **Erweitert → Weiter zu Dienstplan Anästhesie** tippen und den Zugriff auf Tabellen erlauben.

### 3. Google-Tabelle verbinden
- Zum Testen am besten eine **Kopie** der echten Tabelle nehmen (Datei → Kopie erstellen).
- Die Tabelle wie bisher für die Kolleg:innen **freigeben** (Bearbeiter = dürfen eintragen, Betrachter = nur ansehen).
- Die ID der Tabelle (der lange Teil in der Adresse zwischen `/d/` und `/edit`) in `config.js` bei `spreadsheetId` eintragen. Alternativ fragt die App beim ersten Öffnen nach dem Link.
- Fehlen in der Tabelle die Blätter **Team**, **Kürzel** und **Einstellungen**, bietet die App an, sie anzulegen. Vorhandene Blätter werden nicht verändert.

---

## Aufbau der Tabelle
Gleich wie beim Apps-Script (Ordner `apps-script/`), beide können parallel genutzt werden.

| Blatt | Inhalt |
|---|---|
| **Team** | Eine Zeile pro Person: Name, Kürzel, Position (CA/OA/FA/AA), macht keine Dienste, Wunsch-/Höchstzahlen, Urlaub, FB, Überstunden-Übertrag, **Im Haus** (z. B. `01.02.2027-30.04.2027; 01.09.2027-`) |
| **Kürzel** | Alle Kürzel. Die **Füllfarbe der Kürzel-Zelle** ist die Farbe im Plan. |
| **Einstellungen** | OP-Säle, Leute draußen, Dienst-Kürzel, freie Wochenenden, Planungsfrist |
| **Januar 2027** usw. | Ein Blatt pro Monat. Wird in der App über „Monat anlegen“ erstellt. |
| **_App** (versteckt) | Zusatzdaten der App: Planungsphase, Änderungsprotokoll, Saalplanung |

**Einträge in den Personenspalten:** fest `U`, `FB`, `21` … · Wunsch `U?` · unbedingt `U!` · Dienst gewünscht `+D` · kein Dienst `-D` (mit `!` = unbedingt)

---

## Auf dem Handy wie eine App
iPhone: Seite in Safari öffnen → Teilen → **Zum Home-Bildschirm**. Android: Chrome-Menü → **App installieren** / **Zum Startbildschirm hinzufügen**.

## Nur-Ansicht (Standard)

Die App **schreibt nie in die Google-Tabelle**. Eingetragen wird wie bisher nur in der Tabelle; die App ist Anzeige- und Planungshilfe:
Dienstplan, NEF, Tagesübersicht, Mein Plan, Zahlen, Hinweise (Konflikte, Besetzung, freie Wochenenden) und **Dienstvorschläge als Entwurf** (werden nicht gespeichert – bei Bedarf als CSV exportieren und in der Tabelle eintragen).

Die App liest die **bestehende Tabelle in ihrem bisherigen Aufbau**: je Monat ein Blatt, mit einer Kopfzeile, die „Dienst Anä 1“, „Dienst Anä 2“, „Rufdienst“, „Pflege“, die Personenspalten und „Anwesenheit“ enthält; Monat und Jahr stehen oben im Blatt (z. B. „Dezember 2026“) oder im Blattnamen. Positionen werden aus der Zeile „DIENSTREIHE“ abgeleitet (1 = OA, 1/2 = FA, 2 = AA bzw. FA bei „(F)“, LDF/RDKD/NA = keine Dienste), der Chef aus der Rufdienst-Spalte, Wunsch- und Höchstzahlen aus den Zeilen „WUNSCHZAHL“ / „HÖCHSTZAHL“.

Google fragt nur nach **Leserechten** (`spreadsheets.readonly`). Wer später doch aus der App schreiben will, setzt in `config.js` zusätzlich `edit: true`.

## Einfacher Weg: als Google-Web-App (ohne Google Cloud)

1. script.google.com → **Neues Projekt** → Name „Dienstplan“.
2. Inhalt von `google-web-app/Code.gs` in `Code.gs` kopieren und bei `TABELLE` den Link eurer Google-Tabelle eintragen.
3. Projekteinstellungen (Zahnrad) → Haken bei „appsscript.json-Manifestdatei im Editor anzeigen“ → Inhalt von `google-web-app/appsscript.json` einfügen (SpreadsheetApp.openById braucht das volle Tabellen-Recht; das Script liest trotzdem nur).
4. Speichern → **Bereitstellen → Neue Bereitstellung** → Typ **Web-App** → „Ausführen als: Nutzer, der auf die Web-App zugreift“, „Zugriff: Jeder mit Google-Konto“ → Bereitstellen → Zugriff erlauben.
5. Die angezeigte Web-App-Adresse an die Kollegen geben. Jeder sieht nur, was er in der Tabelle sehen darf. Die App selbst wird automatisch von GitHub geladen.
