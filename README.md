# Übungsbuch – App zur Excel „Jahresplan / Verleseliste“

Eine Web-App (eine einzige HTML-Datei, läuft auch offline) zum Pflegen der Excel-Datei
`Jahresplan_2027.xlsm` der Freiwilligen Feuerwehr – am Handy und am PC.

## Was die App kann

- **Anwesenheit** je Übung abhaken (X = da, E = entschuldigt, G = Gutpunkt) – oder als Tabelle je Reiter wie in Excel
- **Gäste / Gutpunkte** bei Atemschutz-, Maschinisten- und Einsatzgruppenübungen eintragen
- **Übungen** anlegen, ändern, löschen (Datum ändern → die Kreuzerl wandern mit)
- **Mitglieder** anlegen, ändern (Namensänderung → Kreuzerl und Gutpunkte wandern mit), sortieren nach Zug/Gruppe
- **Auswertung**: Jahresauswertung, Zu wenig Übungen (rot/gelb, ▼), Kameraden-Statistik, Beteiligung je Gruppe
- **Drucken / PDF** – wie die Buttons im Reiter „Einstellungen“:
  Auswertungen, Verleseliste, Jahresplan (+ Gruppeneinteilung), Einsatzbericht (Vorder- und Rückseite), Anwesenheitslisten
- **Einstellungen**: Stunden je Übung, Mindestbeteiligung, Jahr, Hinweistext, Kommando & Beauftragte, Fahrzeuge, Datencheck

## So wird gearbeitet

1. `Uebungsbuch.html` öffnen (am PC in Edge/Chrome, am Handy über die gehostete Adresse).
2. **Excel-Datei öffnen** → die `.xlsm` aus OneDrive / Google Drive wählen.
3. Eintragen.
4. **Speichern**:
   - PC (Edge/Chrome): „In … speichern“ überschreibt die Datei direkt im OneDrive-Ordner.
   - Handy: „Teilen → OneDrive / Google Drive“ und die alte Datei ersetzen, oder „Herunterladen“.

Ungespeicherte Änderungen bleiben im Browser erhalten („Letzten Stand öffnen“).
Es wird nichts hochgeladen – die Daten bleiben auf dem Gerät.

## Wie die Datei geschrieben wird

- Die `.xlsm` wird direkt auf XML-Ebene geändert. Makros (`vbaProject.bin`), Formeln, Formate,
  Bilder und Druckbereiche bleiben **unverändert**.
- Geschrieben werden nur die Eingabefelder: Mitglieder (B–L), Übungen (B–H), Gutpunkte (B, C, G),
  Einstellungen, Kommando und die Kreuzerl-Felder der sechs Anwesenheitsreiter.
- Der versteckte **Kreuzerl-Speicher** wird im selben Format wie vom Makro geschrieben (Blatt + Name + Datum,
  Aufbau-Text, Mitgliederzeilen). Öffnet man die Datei danach am PC mit Makros, passt alles zusammen.
- Beim Lesen macht die App dasselbe wie das Makro `KreuzerlPruefen`: Wurden Mitglieder oder Übungen ohne Makros
  geändert (z. B. in Excel am Handy), werden die Kreuzerl nach Name und Datum aus dem Kreuzerl-Speicher übernommen.
- Excel rechnet beim Öffnen alles neu (`fullCalcOnLoad`).

Die Rechenlogik (Rang-Spalten, Soll, Teilnahmen, Entschuldigt, Beteiligung, Gutpunkte, Jahresauswertung,
Kameraden-Statistik, Zu wenig Übungen inkl. Überschuss-Übertrag) ist aus den Excel-Formeln nachgebaut und gegen eine
vollständige Neuberechnung der Datei (LibreOffice) geprüft: 0 Abweichungen.

## Grenzen (wie in der Excel-Datei)

max. 150 Mitglieder · 300 Übungen · 200 Gutpunkte · 40 Termine je Anwesenheitsreiter.
Nicht gleichzeitig in Excel und in der App ändern – es gewinnt der zuletzt gespeicherte Stand.

## Entwicklung

```
src/xlsx.js    XLSX lesen/patchen (JSZip)
src/model.js   Datenmodell + Rechenlogik (Nachbau der Formeln)
src/app.js     Oberfläche
src/print.js   Druckansichten
python3 build.py   → Uebungsbuch.html (alles eingebettet, offline lauffähig)
```

## Aufruf am Handy (GitHub Pages)

https://stefanunterweger-dot.github.io/ff-bungspflege-dashboard/

Einmalig im Repo: Settings → Pages → Branch `main`, Ordner `/ (root)` → Save.

## Direkt in OneDrive (automatisch speichern)

Mit „☁︎ Aus OneDrive öffnen“ meldet sich die App mit dem Microsoft-Konto an (Microsoft Graph, `Files.ReadWrite`),
öffnet die `.xlsm` direkt aus OneDrive und schreibt jede Änderung nach ca. 3 Sekunden automatisch zurück.
Wurde die Datei inzwischen woanders geändert, fragt die App nach (neu laden oder eigenen Stand speichern).
OneDrive hebt alte Versionen auf (Versionsverlauf).

Einmalig nötig: App-Registrierung in Microsoft Entra
- Kontotypen: für privates OneDrive „beliebiges Organisationsverzeichnis und persönliche Microsoft-Konten“
- Plattform „Single-Page-Anwendung“, Umleitungs-URI `https://stefanunterweger-dot.github.io/ff-bungspflege-dashboard/`
- API-Berechtigung Microsoft Graph (delegiert): `Files.ReadWrite`, `User.Read`
- Client-ID in der App unter Einstellungen → OneDrive-Einstellungen eintragen
