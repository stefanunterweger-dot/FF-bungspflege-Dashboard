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

## So wird gearbeitet („Weg A“ – alles bleibt im OneDrive)

Die Datei liegt **nur einmal** im OneDrive. Es gibt keine Kopien und kein Teilen-Menü.

**Am iPhone – eintragen in der Excel-App, ansehen in der App**
- Kreuzerl (x / e / g aus der Auswahlliste) und Gutpunkte trägst du in der **Excel-App** direkt in
  `Jahresplan_2027.xlsm` im OneDrive ein. Excel speichert automatisch.
- Die Web-App läuft am iPhone im Modus **„Ansehen & Drucken“**: Übersicht, Anwesenheit, Auswertungen und PDFs.
  Sie speichert dort nichts. Der Knopf **„In Excel eintragen“** öffnet die Excel-App. Unter
  Einstellungen → Dieses Gerät lässt sich ein Link direkt auf die Datei hinterlegen (am PC in Excel:
  Datei › Informationen › Pfad kopieren).
- Nach dem Eintragen in der App **„Neu öffnen“** tippen, dann zeigt sie den neuen Stand.
- Mitglieder und Übungen bitte nur am PC ändern, weil am iPhone der Kreuzerl-Schutz (Makro) nicht läuft.
- Grund: Apple lässt Web-Apps am iPhone nicht direkt in Dateien speichern, und der Umweg über
  „In Dateien sichern“ → OneDrive hängt wegen eines bekannten Fehlers der OneDrive-Erweiterung („Warten …“, Datum 01.01.01).

**Am PC – Edge oder Chrome**
1. **Excel-Datei öffnen** und die `.xlsm` im synchronisierten OneDrive-Ordner wählen.
2. Eintragen.
3. **Speichern** schreibt direkt in die Datei. Wurde sie inzwischen geändert (z. B. am iPhone in Excel), führt die App
   beide Stände zusammen und fragt vorher nach. Wenn dasselbe Kreuzerl an beiden Stellen geändert wurde, gilt der Wert
   aus der App. Ist die Datei gerade in Excel geöffnet, meldet die App das, und die Eintragungen bleiben erhalten.

**Prüfungen**: Die App warnt, wenn in der Datei die Makros fehlen, und zeigt den Stand (Datum, Uhrzeit) der geöffneten
Datei an. Der Datencheck meldet ungültige Einträge (alles außer x / e / g) und Kreuzerl in Spalten ohne Übungstermin.

Der Gerätemodus lässt sich unter Einstellungen → Dieses Gerät umschalten.
Es wird nichts hochgeladen, die Daten bleiben auf dem Gerät bzw. im eigenen OneDrive.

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
Am besten trägt immer nur ein Gerät zur selben Zeit ein.

## Entwicklung

```
src/xlsx.js    XLSX lesen/patchen (JSZip)
src/model.js   Datenmodell + Rechenlogik (Nachbau der Formeln)
src/merge.js   Zusammenführen (Stand beim Öffnen / App / aktuelle Datei)
src/app.js     Oberfläche
src/print.js   Druckansichten
python3 build.py   → Uebungsbuch.html (alles eingebettet, offline lauffähig)
```

## Aufruf am Handy (GitHub Pages)

https://stefanunterweger-dot.github.io/FF-bungspflege-Dashboard/

Einmalig im Repo: Settings → Pages → Branch `main`, Ordner `/ (root)` → Save.

