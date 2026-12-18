# Fahrrapport

Ein kleines Werkzeug für Fahrerinnen und Fahrer im Schultransport: Fahrten Tag für Tag erfassen und am Monatsende den Rapport des Arbeitgebers ausfüllen – direkt im Browser, am Computer oder am Handy.

**Web-App öffnen:** `https://pbrauchli52-netizen.github.io/Fahrrapport/`

## Datenschutz

Das Tool läuft vollständig im Browser. Es gibt keine Anmeldung, keinen Server und keine Datenbank.

- Alle Eingaben bleiben auf dem eigenen Gerät (im Browser-Speicher) und auf Wunsch in einer eigenen Datendatei, z.B. im kDrive-, OneDrive- oder Google-Drive-Ordner.
- Dieses Repository enthält nur das Programm, **keine Fahrten, Namen oder anderen Daten**.
- Das Tool lädt nichts aus dem Internet nach; alle Programmteile liegen hier im Repository.

## Funktionen

**Reiter „Fahrten“**
- Fahrten mit Datum, Schule, Stationen, Kilometern sowie Von- und Bis-Zeit erfassen; die Dauer wird berechnet
- Stationen als ausgefallen (rot) oder zusätzlich (blau) markieren, mit Kommentar; angepasste Kinderzahl wie „Basel (3x 2x)“
- Art der Fahrt: übernommene Tour, Extrafahrt, diverse Fahrt, ausgefallen, anderer Fahrer, schulfrei – farbig nach den Regeln der Vorlage
- Fahrten auf den nächsten Werktag kopieren, Fahrt-Vorlagen, Rückgängig
- Monatsübersicht mit Stunden pro Tag

**Reiter „Tanken“**
- Km-Stand und Liter beim Tanken, Waschen mit Preis, Privatkilometer mit Bemerkung
- Gefahrene Kilometer und Verbrauch werden berechnet, der Übertrag vom Vormonat automatisch übernommen

**Monatsabschluss**
- Prüfung vor dem Abgeben (fehlende Angaben, unplausible Werte)
- Excel-Rapport: Die Excel-Vorlage des Arbeitgebers wird direkt ausgefüllt – Schulblätter, Wochenende & Ergänzungen, Strichli-Liste und Tank-Rapport. Formate, Formeln und Blattschutz der Vorlage bleiben erhalten.
- Monat abschliessen, damit nichts mehr aus Versehen geändert wird
- Zusätzlich: Rapport als PDF pro Schule, Rapport-Blatt Zwischenverdienst, Backup der Daten

## Einrichten

1. Web-App im Browser öffnen und **auf dem Homescreen installieren**:
   - Android (Edge oder Chrome): Menü ⋮ → „Zum Startbildschirm hinzufügen“ bzw. „App installieren“
   - iPhone (Safari): Teilen → „Zum Home-Bildschirm“
   - Computer (Edge oder Chrome): Symbol „App installieren“ in der Adresszeile
2. Unter **„Angaben auf dem Rapport“** einmal Name, PLZ, Wohnort, Fahrzeug-Nr. und Arbeitgeber eintragen.
3. Unter **„Speicherort“** eine Datendatei im eigenen Cloud-Ordner anlegen (auf weiteren Geräten: dieselbe Datei öffnen). Wo der Browser kein automatisches Speichern erlaubt, gibt es die Knöpfe „Laden“ und „Speichern“.
4. Unter **„Excel-Rapport“** einmal die Excel-Vorlage des Arbeitgebers hochladen und jede Schule einem Blatt zuordnen (mit Kürzel und Ort).

Danach genügt es, die Fahrten laufend einzutragen und am Monatsende „Excel-Rapport erstellen“ zu tippen.

Ohne Web-App geht es auch mit der Einzeldatei `Fahrrapport_vX.XX.html`: im Cloud-Ordner ablegen und im Browser öffnen.

## Dateien

| Datei | Inhalt |
|---|---|
| `index.html` | Startseite der Web-App |
| `app.js` | Programm (kommentiert, in 10 Bereiche gegliedert) |
| `style.css` | Gestaltung |
| `jspdf.umd.min.js` | Bibliothek [jsPDF](https://github.com/parallax/jsPDF) für die PDF-Rapporte (MIT-Lizenz) |
| `jszip.min.js` | Bibliothek [JSZip](https://github.com/Stuk/jszip) zum Lesen und Schreiben der Excel-Datei (MIT-Lizenz) |
| `sw.js` | Service Worker: hält das Tool für den Start ohne Internet bereit (speichert nur Programmdateien) |
| `manifest.webmanifest`, `*.png` | Name und Symbol der installierten App |

Alle Dateien liegen direkt im Hauptordner, ohne Unterordner.

## Aktualisieren

1. Neue Dateien in den Branch hochladen, aus dem GitHub Pages veröffentlicht (Settings → Pages, meist `main` / root), und bestehende Dateien ersetzen.
2. Nach ein bis zwei Minuten die App schliessen und neu öffnen. Die Versionsnummer steht im Tool unten im Feld „Speicherort“.

Die Daten bleiben bei einem Update erhalten.

## Voraussetzungen

Aktueller Browser: Edge, Chrome, Firefox oder Safari. Automatisches Speichern in eine Datendatei funktioniert in Edge und Chrome (Computer und Android); in den übrigen Browsern wird von Hand geladen und gespeichert.
