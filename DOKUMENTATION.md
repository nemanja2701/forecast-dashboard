# Forecast-Auswertungs-Dashboard

**Technische Dokumentation & Bedienungsanleitung**

Version 1.0 · Stand: Juni 2026

---

## Inhaltsverzeichnis

1. [Übersicht](#1-übersicht)
2. [Funktionsumfang](#2-funktionsumfang)
3. [Technologie-Stack](#3-technologie-stack)
4. [Installation & Einrichtung](#4-installation--einrichtung)
5. [Bedienungsanleitung](#5-bedienungsanleitung)
6. [Unterstützte Datenformate](#6-unterstützte-datenformate)
7. [KI-Spaltenerkennung im Detail](#7-ki-spaltenerkennung-im-detail)
8. [Berechnungslogik](#8-berechnungslogik)
9. [Schwellenwert-System](#9-schwellenwert-system)
10. [Export-Funktion](#10-export-funktion)
11. [Projektstruktur](#11-projektstruktur)
12. [Anpassung & Erweiterung](#12-anpassung--erweiterung)
13. [Bekannte Einschränkungen](#13-bekannte-einschränkungen)
14. [FAQ](#14-faq)

---

## 1. Übersicht

### Projektbeschreibung

Das **Forecast-Auswertungs-Dashboard** ist eine moderne, vollständig im Browser laufende Web-Anwendung zur Analyse von Soll-/Ist-Abweichungen in Projektportfolios. Anwender können CSV- oder Excel-Dateien per Drag & Drop hochladen, und das System erkennt automatisch die relevanten Spalten, berechnet Abweichungen und hebt kritische Projekte hervor.

Die Anwendung wurde mit dem Fokus auf **Bedienkomfort, Robustheit und sofortige Einsatzfähigkeit** entwickelt: keine Server-Infrastruktur, kein Login, keine Datenübertragung an Dritte — alle Berechnungen finden lokal im Browser statt.

### Zielgruppe

- **Controller & Projektmanager**, die regelmäßig Forecast-Abweichungen prüfen
- **Beratungs- und Auditteams**, die Datenanalysen in Kundenumgebungen ohne IT-Setup benötigen
- **Geschäftsführungen**, die KPI-Übersichten auf Knopfdruck wünschen

### Hauptmerkmale

| Merkmal | Nutzen |
|---|---|
| Drag-&-Drop-Upload | Sekundenschneller Import ohne manuelle Konfiguration |
| Automatische Spaltenerkennung | Funktioniert auch bei unterschiedlichen Spaltenbezeichnungen verschiedener Quellsysteme |
| Konfigurierbare Schwelle (% oder €) | Anpassung an die jeweilige Projektgröße oder Auditrichtlinie |
| Visuelle Hervorhebung | Kritische Projekte werden auf einen Blick erkennbar |
| Export der Auswertung | Weiterverarbeitung in Excel oder anderen Tools möglich |
| Vollständig clientseitig | Datenschutzkonform – keine Daten verlassen den Browser |

---

## 2. Funktionsumfang

### 2.1 Datenimport

- Drag-&-Drop-Zone für Dateien
- Klassischer Klick-Upload als Alternative
- Unterstützung der Formate **CSV, TSV, XLSX, XLS, XLSM, XLSB, ODS**
- Automatische Auswahl des ersten befüllten Tabellenblatts bei Excel-Dateien mit mehreren Sheets
- Fehlerbehandlung bei beschädigten oder leeren Dateien

### 2.2 Spaltenerkennung („KI-Mapping")

- Heuristische Zuordnung der CSV/Excel-Header zu den drei Zielfeldern (Projektnummer, Forecast, Ist)
- Konfidenzanzeige (hoch / mittel / niedrig)
- Manueller Korrektur-Dialog bei unsicherer Erkennung

### 2.3 Berechnungen

- **Differenz** = Ist-Wert − Forecast
- **Abweichung in Prozent** = (Differenz ÷ Basis) × 100
- Wählbare Bezugsbasis: Forecast (Standard) oder Ist-Wert
- Robuster Parser für deutsche und englische Zahlenformate (`1.234,56 €` und `1,234.56`)

### 2.4 Visualisierung

- **KPI-Leiste** mit vier zentralen Kennzahlen:
  - Anzahl Projekte gesamt
  - Anzahl kritischer Projekte (über Schwelle)
  - Forecast-Gesamtsumme
  - Ist-Gesamtsumme inkl. Delta in € und %
- **Sortierbare Tabelle** mit allen Projektzeilen
- **Rote Hervorhebung** kritischer Zeilen mit Indikator-Punkt und Badge
- **Farbcodierte Differenzen** (grün für Überschuss, rot für Unterschreitung)

### 2.5 Filter & Suche

- Volltextsuche über Projektnummern
- Ein-Klick-Filter „Nur kritische Projekte anzeigen"
- Spalten-Sortierung in beide Richtungen durch Klick auf den Spaltenkopf
- Live-Aktualisierung aller KPIs bei jeder Änderung

### 2.6 Export

- Download aller kritischen Projekte als **Excel-Datei (.xlsx)** oder **CSV-Datei (.csv)**
- Automatischer Dateiname mit Datum (z. B. `kritische-projekte_2026-06-01.xlsx`)
- CSV mit Semikolon-Trenner und UTF-8-BOM für direkte Kompatibilität mit deutschsprachigen Excel-Versionen

---

## 3. Technologie-Stack

| Bibliothek | Version | Verwendungszweck |
|---|---|---|
| **React** | 18.3 | UI-Framework |
| **Vite** | 5.3 | Build-Tool & Dev-Server |
| **Tailwind CSS** | 3.4 | Utility-CSS-Framework |
| **PapaParse** | 5.4 | CSV/TSV-Parsing |
| **SheetJS (xlsx)** | 0.18 | Excel-Format-Parsing und -Export |
| **Lucide React** | 0.383 | SVG-Icon-Bibliothek |

### Begründung der Auswahl

- **React + Vite** statt Next.js, da die Anwendung keine Server-Seitenrendering-Funktionen benötigt und ein einfacher Static-Build genügt.
- **PapaParse + SheetJS parallel** statt einer einzigen Library: PapaParse ist deutlich robuster bei der Auto-Erkennung von CSV-Trennzeichen, SheetJS ist Standard für Excel-Formate.
- **Tailwind CSS** für schnelles, konsistentes Styling. Die Komponente nutzt zusätzlich eingebettetes CSS für die distinktive Optik.
- **Lucide** für minimalistische, einheitliche Icons mit kleinem Bundle-Footprint.

---

## 4. Installation & Einrichtung

### Voraussetzungen

- **Node.js** Version 18 oder höher
- **npm** (oder alternativ yarn / pnpm)
- Beliebiger moderner Browser (Chrome, Firefox, Safari, Edge in aktueller Version)

### Schritte

```bash
# 1. Projekt entpacken oder klonen
git clone <repository-url>
cd forecast-dashboard

# 2. Abhängigkeiten installieren
npm install

# 3. Entwicklungs-Server starten
npm run dev
```

Der Dev-Server öffnet automatisch `http://localhost:5173` im Browser.

### Produktions-Build

```bash
npm run build      # erzeugt Static Files im Ordner /dist
npm run preview    # lokale Vorschau des Production-Builds
```

Der Inhalt von `/dist` kann auf jeden Static-Hoster (Vercel, Netlify, GitHub Pages, S3, Apache) deployed werden — kein Backend erforderlich.

---

## 5. Bedienungsanleitung

### Schritt 1: Datei hochladen

Beim Aufruf der Anwendung erscheint ein leerer Startzustand mit der Upload-Zone in der oberen Bildschirmhälfte.

**Möglichkeiten:**
- Datei vom Desktop auf die Upload-Zone ziehen, oder
- auf die Upload-Zone klicken und im Dateidialog auswählen

Akzeptiert werden alle gängigen Tabellenformate (siehe Abschnitt 6).

### Schritt 2: Spaltenzuordnung prüfen

Nach dem Upload analysiert die Anwendung die Spaltennamen und versucht, automatisch die richtigen Felder zuzuordnen.

- **Erkennt das System die Spalten sicher**, erscheint sofort die Auswertung.
- **Bei Unsicherheit** öffnet sich ein Mapping-Dialog mit Konfidenzanzeige je Feld. Hier können die drei Spalten (Projektnummer, Forecast, Ist) manuell über Dropdowns ausgewählt und mit „Zuordnung übernehmen" bestätigt werden.

Das Mapping lässt sich jederzeit über den Button **„Mapping"** in der Steuerungsleiste erneut öffnen.

### Schritt 3: Schwellenwert festlegen

In der Steuerungsleiste befindet sich die **Schwelle**-Eingabe mit zwei Modi:

- **% (Prozent):** Ein Projekt gilt als kritisch, wenn die prozentuale Abweichung den Wert überschreitet.
- **€ (Euro):** Ein Projekt gilt als kritisch, wenn die Differenz in Euro den Wert überschreitet.

Standardwerte sind 5 % bzw. 5.000 €. Beide Werte werden separat gespeichert — beim Umschalten zwischen den Modi gehen Eingaben nicht verloren.

### Schritt 4: Auswertung interpretieren

Die **KPI-Leiste** zeigt die wichtigsten Kennzahlen:

- **Projekte gesamt** — Anzahl aller eingelesenen Datensätze
- **Kritisch** — Anzahl Projekte über der Schwelle, zusätzlich der Anteil in %
- **Forecast gesamt** — Summe aller geschätzten Werte
- **Ist gesamt** — Summe aller tatsächlichen Werte, inklusive Delta und Gesamt-Abweichung

Die **Tabelle** listet alle Projekte sortierbar auf. Kritische Zeilen sind rot hinterlegt, mit einem Indikator-Punkt vor der Projektnummer und einem ausgefüllten roten Badge in der Abweichungs-Spalte.

### Schritt 5: Filtern und Sortieren

- **Suche** über das Lupen-Feld nach Projektnummer (Teiltreffer erlaubt)
- **„Nur kritische"**-Filter blendet alle unkritischen Projekte aus
- **Klick auf einen Spaltenkopf** sortiert die Tabelle auf- oder absteigend (zweiter Klick kehrt die Reihenfolge um)

### Schritt 6: Export

Über den **Export**-Button öffnet sich ein Dropdown mit zwei Optionen:

- **Excel (.xlsx)** — geeignet für Microsoft Excel, Apple Numbers, LibreOffice Calc
- **CSV (.csv)** — semikolon-getrennt mit BOM, optimal für deutsche Excel-Versionen

Es werden alle kritischen Projekte exportiert, unabhängig von einer aktiven Suche oder Filterung. Der Dateiname enthält das Tagesdatum.

### Schritt 7: Zurücksetzen

Der **Reset**-Button oben rechts setzt die Anwendung in den Ausgangszustand zurück (entfernt alle Daten, Suchen und Filter).

---

## 6. Unterstützte Datenformate

### Übersicht

| Format | Endung | Parser | Hinweise |
|---|---|---|---|
| Comma-Separated Values | `.csv` | PapaParse | Auto-Erkennung von Komma / Semikolon / Tab |
| Tab-Separated Values | `.tsv` | PapaParse | |
| Klartext | `.txt` | PapaParse | Bei tabellarischer Struktur |
| Excel Workbook | `.xlsx` | SheetJS | ab Excel 2007 |
| Excel 97–2003 | `.xls` | SheetJS | älteres Binärformat |
| Excel mit Makros | `.xlsm` | SheetJS | Makros werden ignoriert |
| Excel Binary | `.xlsb` | SheetJS | |
| OpenDocument Spreadsheet | `.ods` | SheetJS | LibreOffice, Apple Numbers Export |

### Anforderungen an die Datenstruktur

Die Datei muss folgende Eigenschaften erfüllen:

1. **Header in der ersten Zeile** — Spaltennamen, anhand derer die Zuordnung erfolgt
2. **Mindestens drei Spalten**, die folgendes enthalten:
   - eine **Projektkennung** (Text oder Zahl)
   - einen **geschätzten Wert** (Forecast / Budget / Plan, numerisch)
   - einen **tatsächlichen Wert** (Ist / Actual / Real, numerisch)
3. **Eine Zeile pro Projekt**

Zusätzliche Spalten werden ignoriert.

### Beispiel

| Projektnummer | Budget | Ist-Wert |
|---|---|---|
| PRJ-1001 | 120.000 | 118.500 |
| PRJ-1002 | 85.000 | 97.200 |

Auch englischsprachige oder ungewöhnliche Header werden erkannt:

| Project ID | Forecast | Actual |
|---|---|---|
| ... | ... | ... |

---

## 7. KI-Spaltenerkennung im Detail

### Funktionsweise

Beim Upload wird der erste Datensatz mit seinen Spaltenüberschriften ausgelesen. Für jedes Zielfeld (Projektnummer, Forecast, Ist) liegen Schlüsselwort-Listen vor, die das System mit den vorhandenen Spaltennamen abgleicht.

Der Vergleich erfolgt **nach Normalisierung** (Kleinschreibung, Umlaut-Auflösung, Entfernung nicht-alphanumerischer Zeichen). Beispiele:

- `Proj-Nr` → `projnr`
- `Geschätzter Wert` → `geschaetzterwert`
- `Budget [€]` → `budget`

### Scoring-Algorithmus

Pro Spalte und Zielfeld wird ein Score zwischen 0 und 1 berechnet:

| Match-Typ | Score | Beispiel |
|---|---|---|
| Exakter Treffer | 1.00 | `forecast` ↔ `forecast` |
| Präfix-Übereinstimmung | 0.85 | `geschätzt` ↔ `geschaetzterwert` |
| Teilstring | 0.70 | `ist` in `tatsächlich-ist-wert` |
| Kein Treffer | 0.00 | |

Anschließend werden die Spalten per **Greedy-Algorithmus** den Zielfeldern zugeordnet: Der höchste Score wird zuerst verarbeitet, jede Spalte und jedes Zielfeld können nur einmal verwendet werden.

### Konfidenz

Die niedrigste Einzelkonfidenz definiert die Gesamt-Konfidenz des Mappings. Liegt diese unter 0,7 oder fehlt ein Zielfeld vollständig, öffnet sich automatisch der manuelle Korrektur-Dialog.

Drei Konfidenzstufen werden visuell unterschieden:

- **hoch** (≥ 0.85) — grün
- **mittel** (≥ 0.70) — gelb
- **niedrig** (< 0.70) — rot

### Schlüsselwort-Listen

Die aktuellen Listen (Quellcode: `FELD_DEFINITIONEN` in `App.jsx`):

**Projektnummer**
> projektnummer, projekt, proj, pnr, p-nr, kennung, auftrag, nummer, nr, number, no, id, kostenstelle

**Forecast (geschätzter Wert)**
> forecast, schätz, schaetz, geschätzt, geschaetzt, budget, plan, soll, prognose, estimate, erwartet, kalkulation, kalk

**Ist (tatsächlicher Wert)**
> tatsächlich, tatsaechlich, tatsäch, ist, actual, real, effektiv, final, ergebnis, abrechnung, verbraucht

Die Listen sind direkt im Quellcode anpassbar (siehe Abschnitt 12).

---

## 8. Berechnungslogik

### Differenz

```
Differenz = Ist-Wert − Forecast
```

- **Positive Differenz** (Ist > Forecast) → grün dargestellt mit Pluszeichen
- **Negative Differenz** (Ist < Forecast) → rot dargestellt mit Minuszeichen

### Abweichung in Prozent

```
Abweichung % = (Ist − Forecast) ÷ Basis × 100
```

Die **Basis** ist standardmäßig der Forecast. Über die Umschaltung in der Kopfleiste lässt sich auch der Ist-Wert als Bezugsgröße wählen — dies ist relevant, wenn etwa nachträglich der Ist-Wert als „Referenz" gelten soll.

### Zahlenparser

Der eingebaute Parser (`parseNumber`) erkennt automatisch:

| Eingabe | Interpretation |
|---|---|
| `1234.56` | 1234.56 (englisch) |
| `1.234,56` | 1234.56 (deutsch) |
| `1,234.56` | 1234.56 (englisch mit Tausendertrennzeichen) |
| `1.234.567` | 1234567 (deutsches Tausendertrennzeichen, da keine Dezimalstelle erkennbar) |
| `1.234,56 €` | 1234.56 (Währungssymbol wird entfernt) |
| `"-500"` (String) | -500 |
| Leere Zelle | NaN → Zeile wird ignoriert oder als „–" dargestellt |

### Kritisch-Logik

Eine Zeile gilt als **kritisch**, wenn:

- im **Prozent-Modus**: `|Abweichung %| > Schwelle`
- im **Euro-Modus**: `|Differenz €| > Schwelle`

Der Schwellenwert ist konfigurierbar (siehe nächster Abschnitt).

---

## 9. Schwellenwert-System

### Zwei Modi

Die Schwelle für die Kritisch-Markierung kann wahlweise in einer der beiden Einheiten festgelegt werden:

**Prozent-Modus** — relative Bewertung
- Gut geeignet, wenn Projektgrößen stark variieren
- Beispiel: Schwelle 5 % → ein kleines Projekt mit 10 % Abweichung wird genauso markiert wie ein großes mit 10 %

**Euro-Modus** — absolute Bewertung
- Gut geeignet, wenn ein bestimmter Geldbetrag die Schmerzgrenze darstellt
- Beispiel: Schwelle 10.000 € → nur Abweichungen ab 10.001 € sind kritisch, unabhängig vom Projektvolumen

### Bedienung

In der Steuerungsleiste befindet sich:

- Ein Modus-Toggle (`%` / `€`)
- Ein Eingabefeld für den Wert

Beide Werte werden separat im State gehalten. Wer also im Prozent-Modus 7 eingibt und anschließend zu Euro wechselt, findet dort weiterhin den zuletzt verwendeten Euro-Wert vor.

### Eingabe-Verhalten

- Nur Ziffern und ein einzelner Dezimaltrenner (Punkt oder Komma) werden akzeptiert
- Leere Eingabe ist erlaubt und entspricht intern dem Wert 0
- Kein vorausgefülltes Pseudo-Null beim Tippen
- Keine Spinner-Pfeile (saubere Optik)

---

## 10. Export-Funktion

### Aufruf

Der **Export**-Button befindet sich in der Steuerungsleiste neben dem Filter. Er ist nur aktiv, wenn mindestens ein kritisches Projekt vorhanden ist. Ein Klick öffnet ein Dropdown mit den verfügbaren Formaten.

### Exportierte Daten

| Spalte | Inhalt |
|---|---|
| Projektnummer | Wie in der Quelldatei |
| Forecast (€) | Numerischer Wert |
| Ist (€) | Numerischer Wert |
| Differenz (€) | Berechneter Wert |
| Abweichung (%) | Auf zwei Nachkommastellen gerundet |

Es werden **alle kritischen Projekte** der geladenen Datei exportiert, unabhängig von aktiven Such- oder Filtereinstellungen.

### Excel-Export (.xlsx)

- Sheet-Name: „Kritische Projekte"
- Spaltenbreiten voreingestellt für angenehme Optik
- Zahlen als echte Zahlenzellen (sortierbar, formatierbar)

### CSV-Export (.csv)

- Trennzeichen: Semikolon `;`
- Zeichencodierung: UTF-8 mit BOM (Byte Order Mark)
- → Öffnet sich in deutschen Excel-Versionen direkt mit korrekt erkannten Spalten und Umlauten

### Dateibenennung

```
kritische-projekte_<YYYY-MM-DD>.<ext>
```

Beispiel: `kritische-projekte_2026-06-01.xlsx`

---

## 11. Projektstruktur

```
forecast-dashboard/
├── .vscode/
│   └── extensions.json         # empfohlene VSCode-Extensions
├── src/
│   ├── App.jsx                 # Hauptkomponente, ~1000 Zeilen
│   ├── index.css               # globale Styles + Tailwind-Direktiven
│   └── main.jsx                # React-Einstiegspunkt
├── .gitignore
├── index.html                  # HTML-Einstiegspunkt
├── package.json                # Abhängigkeiten & Skripte
├── postcss.config.js           # PostCSS-Konfiguration für Tailwind
├── README.md                   # Projekt-Übersicht
├── DOKUMENTATION.md            # diese Datei
├── tailwind.config.js          # Tailwind-Konfiguration
└── vite.config.js              # Vite-Konfiguration
```

### Aufbau der `App.jsx`

Die Hauptkomponente ist in logische Abschnitte gegliedert:

1. **Hilfsfunktionen** (`parseNumber`, `eur`, `pct`, `normalize`)
2. **Feld-Definitionen** mit Schlüsselwortlisten
3. **`guessMapping`** — Spaltenerkennungs-Algorithmus
4. **`berechneZeilen`** — Berechnung der Auswertung
5. **`App`** — Hauptkomponente mit State, Memos und Render
6. **Unterkomponenten** (`KpiCard`, `Th`, `Konfidenz`)
7. **Styles** als CSS-Template-String

---

## 12. Anpassung & Erweiterung

### Schwellen-Defaults ändern

Datei: `src/App.jsx`, oben im Dateibereich:

```js
const SCHWELLE_DEFAULT_PCT = 5;     // Prozent
const SCHWELLE_DEFAULT_EUR = 5000;  // Euro
```

### Spalten-Erkennungs-Keywords ergänzen

Datei: `src/App.jsx`, Konstante `FELD_DEFINITIONEN`. Beispiel für die Ergänzung um englische Begriffe:

```js
forecast: {
  label: "Geschätzter Wert (Forecast)",
  keywords: [
    "forecast", "schätz", /* ... */,
    "projected", "anticipated"  // <-- neu
  ],
},
```

### Farbschema anpassen

Datei: `src/App.jsx`, im Style-Block die CSS-Variablen:

```css
.fc-root {
  --bg: #0d0f14;        /* Hintergrund */
  --panel: #15181f;     /* Panels */
  --amber: #f5b841;     /* Akzentfarbe */
  --danger: #ff5a52;    /* Kritisch */
  --ok: #4fd1c5;        /* Unkritisch */
}
```

### Weitere mögliche Erweiterungen

- **Mehrere Datei-Uploads** zur Vergleichsansicht
- **Diagramm** (Balken oder Streu) für Forecast/Ist
- **Zeitlicher Trend** bei wiederholtem Hochladen
- **Anbindung an Datenquellen** (Google Sheets, REST-API)
- **Mehrsprachigkeit** (i18n)
- **Druckoptimierung** für Berichte
- **Speichern in `localStorage`** für persistente Sessions

---

## 13. Bekannte Einschränkungen

- **Kein gleichzeitiger Vergleich mehrerer Dateien** – jede Datei ersetzt die vorhergehende.
- **Sehr große Dateien** (>50.000 Zeilen) können die Performance des Browsers belasten.
- **Verbundene Zellen oder Pivot-Strukturen in Excel** werden nicht intelligent aufgelöst – die Datei sollte tabellarisch flach vorliegen.
- **Keine Persistenz** – nach Browser-Reload sind die Daten verloren (bewusste Designentscheidung aus Datenschutzgründen).
- **Keine User-Authentifizierung** – die Anwendung ist für den lokalen oder geschützten internen Einsatz konzipiert.

---

## 14. FAQ

**Werden meine Daten irgendwo gespeichert oder hochgeladen?**

Nein. Die gesamte Verarbeitung erfolgt im Browser. Es gibt keinen Server-Upload und keine externe API.

**Was passiert, wenn meine Spalten nicht erkannt werden?**

Die Anwendung öffnet automatisch einen manuellen Mapping-Dialog. Dort können die drei Spalten per Dropdown zugewiesen werden.

**Kann ich auch leere Zellen oder fehlerhafte Werte importieren?**

Ja. Zeilen mit komplett ungültigen Werten werden bei der Berechnung ausgeblendet, Zeilen mit teils fehlerhaften Werten erscheinen mit einem Platzhalter („–") in der Tabelle.

**Funktioniert die Anwendung auch offline?**

Ja, nach dem ersten Laden funktioniert sie ohne Internetverbindung. Lediglich die Web-Fonts werden bei der ersten Nutzung nachgeladen.

**Wie kann ich die App auf einer eigenen Domain hosten?**

Nach `npm run build` entsteht ein `/dist`-Ordner. Dieser kann auf jedem Static-Hoster (Vercel, Netlify, GitHub Pages, Apache, Nginx) ausgeliefert werden. Es wird kein Backend benötigt.

**Kann ich die Schwellen oder Spaltenerkennung dauerhaft an meine Bedürfnisse anpassen?**

Ja, durch direkte Anpassung im Quellcode (siehe Abschnitt 12). Bei Bedarf lässt sich auch eine Konfigurationsdatei oder ein Settings-Dialog ergänzen.

---

## Anhang: Glossar

| Begriff | Erklärung |
|---|---|
| **Forecast** | Geschätzter / geplanter Wert eines Projekts |
| **Ist-Wert** | Tatsächlich angefallener oder gebuchter Wert |
| **Differenz** | Numerische Abweichung in Euro |
| **Abweichung %** | Relative Abweichung bezogen auf eine Basisgröße |
| **Schwelle** | Grenzwert, ab dem ein Projekt als kritisch eingestuft wird |
| **Mapping** | Zuordnung der Quell-Spaltennamen zu den drei internen Zielfeldern |
| **Konfidenz** | Sicherheitseinschätzung des Mapping-Algorithmus (0–1) |
| **KPI** | Key Performance Indicator – zentrale Kennzahl |

---

*Diese Dokumentation bezieht sich auf Version 1.0 des Forecast-Auswertungs-Dashboards. Aktualisierungen und Erweiterungen werden über das GitHub-Repository veröffentlicht.*
