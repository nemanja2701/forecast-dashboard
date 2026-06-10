import { useState, useMemo, useRef, useCallback, useEffect } from "react";
import { motion, AnimatePresence, useReducedMotion, animate } from "framer-motion";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import Backdrop from "./Backdrop.jsx";
import {
  Upload,
  FileSpreadsheet,
  Search,
  AlertTriangle,
  TrendingUp,
  TrendingDown,
  Layers,
  LineChart,
  Inbox,
  Sparkles,
  Check,
  X,
  ArrowUpDown,
  RotateCcw,
  Wand2,
  Download,
  ChevronDown,
  Flame,
} from "lucide-react";

// Forecast vs. Ist: CSV/Excel rein, Abweichungen raus.
// Spalten werden per Keyword-Heuristik gemappt, bei Unsicherheit fragt das UI nach.

// parsed Zahlen aus CSV/Excel-Zellen. de "1.234,56 €" und en "1,234.56".
function parseNumber(value) {
  if (value === null || value === undefined) return NaN;
  if (typeof value === "number") return value;

  // Währung + Whitespace raus
  let s = String(value).trim().replace(/[€$£\s\u00A0]/g, "");
  if (s === "") return NaN;

  const hasComma = s.includes(",");
  const hasDot = s.includes(".");

  if (hasComma && hasDot) {
    // beide da -> das letzte ist das Dezimaltrennzeichen
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      // de: 1.234,56
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // en: 1,234.56
      s = s.replace(/,/g, "");
    }
  } else if (hasComma) {
    // nur Komma -> Dezimal
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (hasDot) {
    // nur Punkt: evtl. Tausender (1.234.567)
    if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, "");
    }
  }

  const n = parseFloat(s);
  return Number.isFinite(n) ? n : NaN;
}

// € formatieren
const eur = (n) =>
  Number.isFinite(n)
    ? n.toLocaleString("de-DE", {
        style: "currency",
        currency: "EUR",
        maximumFractionDigits: 0,
      })
    : "–";

const pct = (n) =>
  Number.isFinite(n)
    ? `${n > 0 ? "+" : ""}${n.toLocaleString("de-DE", {
        maximumFractionDigits: 1,
        minimumFractionDigits: 1,
      })} %`
    : "–";

const SCHWELLE_DEFAULT_PCT = 5;    // Default in %
const SCHWELLE_DEFAULT_EUR = 5000; // Default in €

// Zielfelder + die Keywords, nach denen wir in den Headern suchen.
const FELD_DEFINITIONEN = {
  projektnummer: {
    label: "Projektnummer",
    keywords: [
      "projektnummer", "projekt", "proj", "pnr", "p-nr", "kennung",
      "auftrag", "nummer", "nr", "number", "no", "id", "kostenstelle",
    ],
  },
  forecast: {
    label: "Geschätzter Wert (Forecast)",
    keywords: [
      "forecast", "schätz", "schaetz", "geschätzt", "geschaetzt", "budget",
      "plan", "soll", "prognose", "estimate", "erwartet", "kalkulation", "kalk",
    ],
  },
  ist: {
    label: "Tatsächlicher Wert (Ist)",
    keywords: [
      "tatsächlich", "tatsaechlich", "tatsäch", "ist", "actual", "real",
      "effektiv", "final", "ergebnis", "abrechnung", "verbraucht",
    ],
  },
};

function normalize(str) {
  return String(str)
    .toLowerCase()
    .replace(/[äöü]/g, (m) => ({ ä: "ae", ö: "oe", ü: "ue" }[m]))
    .replace(/[^a-z0-9]/g, "");
}

// wie gut passt ein Header zu einem Feld? 0..1
function scoreHeader(header, keywords) {
  const h = normalize(header);
  if (!h) return 0;
  let best = 0;
  for (const kw of keywords) {
    const k = normalize(kw);
    if (h === k) best = Math.max(best, 1); // exakter Treffer
    else if (h.startsWith(k) || k.startsWith(h)) best = Math.max(best, 0.85);
    else if (h.includes(k)) best = Math.max(best, 0.7);
  }
  return best;
}

// greedy mapping: höchste Scores zuerst, jeder Header nur einmal
function guessMapping(headers) {
  // pro Feld alle Header scoren
  const scored = {};
  for (const feld of Object.keys(FELD_DEFINITIONEN)) {
    scored[feld] = headers
      .map((header) => ({
        header,
        score: scoreHeader(header, FELD_DEFINITIONEN[feld].keywords),
      }))
      .sort((a, b) => b.score - a.score);
  }

  // alles in einen Topf und nach Score sortieren
  const candidates = [];
  for (const feld of Object.keys(scored)) {
    for (const c of scored[feld]) candidates.push({ feld, ...c });
  }
  candidates.sort((a, b) => b.score - a.score);

  const mapping = { projektnummer: null, forecast: null, ist: null };
  const confidence = { projektnummer: 0, forecast: 0, ist: 0 };
  const benutzteHeader = new Set();

  for (const c of candidates) {
    if (mapping[c.feld]) continue;
    if (benutzteHeader.has(c.header)) continue;
    if (c.score <= 0) continue;
    mapping[c.feld] = c.header;
    confidence[c.feld] = c.score;
    benutzteHeader.add(c.header);
  }

  // schwächstes Feld bestimmt, ob wir uns sicher sind
  const minConf = Math.min(...Object.values(confidence));
  const vollständig = Object.values(mapping).every(Boolean);
  // unsicher = Feld fehlt oder schwächste Zuordnung < 0.7
  const unsicher = !vollständig || minConf < 0.7;

  return { mapping, confidence, unsicher };
}

// Rohzeilen + Mapping -> fertige Zeilen mit Differenz, Abweichung und kritisch-Flag
function berechneZeilen(rohzeilen, mapping, basis, schwelleModus, schwelleWert) {
  return rohzeilen
    .map((row, i) => {
      const projektnummer =
        row[mapping.projektnummer] != null && row[mapping.projektnummer] !== ""
          ? String(row[mapping.projektnummer])
          : `Zeile ${i + 1}`;
      const forecast = parseNumber(row[mapping.forecast]);
      const ist = parseNumber(row[mapping.ist]);
      const differenz = ist - forecast;

      // Bezugsbasis fürs %: Forecast (default) oder Ist
      const nenner = basis === "ist" ? ist : forecast;
      const abweichungPct =
        Number.isFinite(differenz) && Number.isFinite(nenner) && nenner !== 0
          ? (differenz / nenner) * 100
          : NaN;

      // kritisch = über der Schwelle, je nach Modus % oder €
      const kritisch =
        schwelleModus === "eur"
          ? Number.isFinite(differenz) && Math.abs(differenz) > schwelleWert
          : Number.isFinite(abweichungPct) && Math.abs(abweichungPct) > schwelleWert;

      return { projektnummer, forecast, ist, differenz, abweichungPct, kritisch };
    })
    .filter((r) => Number.isFinite(r.forecast) || Number.isFinite(r.ist));
}

const LEERES_MAPPING = { projektnummer: null, forecast: null, ist: null };

// framer-motion varianten: container staffelt die Kinder, fadeUp = rein + leicht hoch
const container = {
  hidden: {},
  show: { transition: { staggerChildren: 0.07, delayChildren: 0.05 } },
};
const fadeUp = {
  hidden: { opacity: 0, y: 16 },
  show: { opacity: 1, y: 0, transition: { duration: 0.4, ease: [0.22, 1, 0.36, 1] } },
};

// count-up für die KPI-Zahlen (bei reduced-motion direkt der Endwert)
function AnimatedNumber({ value, format = (n) => Math.round(n), reduce }) {
  const [display, setDisplay] = useState(value);
  const prev = useRef(value);
  useEffect(() => {
    if (reduce || !Number.isFinite(value)) {
      setDisplay(value);
      prev.current = value;
      return;
    }
    const controls = animate(prev.current, value, {
      duration: 0.8,
      ease: "easeOut",
      onUpdate: (v) => setDisplay(v),
    });
    prev.current = value;
    return () => controls.stop();
  }, [value, reduce]);
  return <>{format(display)}</>;
}

export default function App() {
  const reduce = useReducedMotion();
  const [rohzeilen, setRohzeilen] = useState([]);
  const [headers, setHeaders] = useState([]);
  const [mapping, setMapping] = useState(LEERES_MAPPING);
  const [confidence, setConfidence] = useState({
    projektnummer: 0, forecast: 0, ist: 0,
  });
  const [zeigeMapping, setZeigeMapping] = useState(false);
  const [entwurfMapping, setEntwurfMapping] = useState(LEERES_MAPPING);

  const [dateiName, setDateiName] = useState("");
  const [fehler, setFehler] = useState("");
  const [dragActive, setDragActive] = useState(false);

  const [suche, setSuche] = useState("");
  const [nurKritisch, setNurKritisch] = useState(false);
  const [basis, setBasis] = useState("forecast"); // "forecast" | "ist"
  const [sort, setSort] = useState({ key: "abweichungPct", dir: "desc" });

  // Schwelle als String halten, sonst klebt eine "0" im leeren Feld
  const [schwelleModus, setSchwelleModus] = useState("pct"); // "pct" | "eur"
  const [schwellePctText, setSchwellePctText] = useState(String(SCHWELLE_DEFAULT_PCT));
  const [schwelleEurText, setSchwelleEurText] = useState(String(SCHWELLE_DEFAULT_EUR));
  // nur Ziffern + ein Dezimaltrenner durchlassen
  const setzeSchwelleText = (modus, text) => {
    const v = text.replace(",", ".");
    if (v === "" || /^\d*\.?\d*$/.test(v)) {
      modus === "eur" ? setSchwelleEurText(v) : setSchwellePctText(v);
    }
  };
  const schwellePct = parseFloat(schwellePctText) || 0;
  const schwelleEur = parseFloat(schwelleEurText) || 0;
  const schwelleWert = schwelleModus === "eur" ? schwelleEur : schwellePct;
  const schwelleLabel = schwelleModus === "eur" ? eur(schwelleEur) : `${schwellePct} %`;

  const inputRef = useRef(null);
  const exportRef = useRef(null);
  const [zeigeExportMenu, setZeigeExportMenu] = useState(false);

  // Klick nach außen -> Export-Menü zu
  useEffect(() => {
    if (!zeigeExportMenu) return;
    const handler = (e) => {
      if (exportRef.current && !exportRef.current.contains(e.target)) {
        setZeigeExportMenu(false);
      }
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [zeigeExportMenu]);

  // Felder + Zeilen ins State, Mapping raten
  const uebernehmeDaten = useCallback((felder, daten, name) => {
    const reine = felder.filter(Boolean);
    if (reine.length === 0 || daten.length === 0) {
      setFehler("Die Datei enthält keine erkennbaren Spalten oder Zeilen.");
      return;
    }
    const { mapping: m, confidence: c, unsicher } = guessMapping(reine);
    setRohzeilen(daten);
    setHeaders(reine);
    setMapping(m);
    setEntwurfMapping(m);
    setConfidence(c);
    setDateiName(name);
    setFehler("");
    setZeigeMapping(unsicher); // unsicher -> Mapping-UI aufmachen
  }, []);

  // CSV / TSV
  const parseTextDatei = useCallback((file) => {
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: (result) =>
        uebernehmeDaten(result.meta.fields || [], result.data || [], file.name),
      error: () => setFehler("Die Datei konnte nicht gelesen werden."),
    });
  }, [uebernehmeDaten]);

  // Excel via SheetJS
  const parseExcelDatei = useCallback((file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array", cellDates: true });
        // erstes Sheet, das überhaupt was drin hat
        let felder = [];
        let daten = [];
        for (const sheetName of wb.SheetNames) {
          const ws = wb.Sheets[sheetName];
          // defval="" behält leere Zellen, raw=true lässt Zahlen Zahlen
          const json = XLSX.utils.sheet_to_json(ws, { defval: "", raw: true });
          if (json.length > 0) {
            daten = json;
            felder = Object.keys(json[0]);
            break;
          }
        }
        if (daten.length === 0) {
          setFehler("Keine Daten im Tabellenblatt gefunden.");
          return;
        }
        uebernehmeDaten(felder, daten, file.name);
      } catch (err) {
        setFehler("Die Excel-Datei konnte nicht verarbeitet werden.");
      }
    };
    reader.onerror = () => setFehler("Die Datei konnte nicht gelesen werden.");
    reader.readAsArrayBuffer(file);
  }, [uebernehmeDaten]);

  // nach Endung an den richtigen Parser
  const verarbeiteDatei = useCallback((file) => {
    setFehler("");
    if (!file) return;
    const name = file.name.toLowerCase();
    if (/\.(csv|tsv|txt)$/i.test(name) || file.type === "text/csv") {
      parseTextDatei(file);
    } else if (/\.(xlsx|xls|xlsm|xlsb|ods)$/i.test(name)) {
      parseExcelDatei(file);
    } else {
      setFehler("Nicht unterstütztes Format. Erlaubt: CSV, TSV, XLSX, XLS, XLSM, XLSB, ODS.");
    }
  }, [parseTextDatei, parseExcelDatei]);

  // drag & drop
  const onDrop = useCallback(
    (e) => {
      e.preventDefault();
      setDragActive(false);
      const file = e.dataTransfer.files?.[0];
      verarbeiteDatei(file);
    },
    [verarbeiteDatei]
  );

  const zeilen = useMemo(
    () => berechneZeilen(rohzeilen, mapping, basis, schwelleModus, schwelleWert),
    [rohzeilen, mapping, basis, schwelleModus, schwelleWert]
  );

  // KPIs für die Kopfleiste
  const kpi = useMemo(() => {
    const summeForecast = zeilen.reduce(
      (s, r) => s + (Number.isFinite(r.forecast) ? r.forecast : 0), 0);
    const summeIst = zeilen.reduce(
      (s, r) => s + (Number.isFinite(r.ist) ? r.ist : 0), 0);
    const kritisch = zeilen.filter((r) => r.kritisch).length;
    // größte Abweichung -> skaliert die Spark-Bars
    const maxAbsDev = zeilen.reduce(
      (m, r) => Number.isFinite(r.abweichungPct) ? Math.max(m, Math.abs(r.abweichungPct)) : m, 0);
    // Top 3 fürs Highlight oben
    const topKritisch = [...zeilen]
      .filter((r) => r.kritisch)
      .sort((a, b) => Math.abs(b.abweichungPct) - Math.abs(a.abweichungPct))
      .slice(0, 3);
    return {
      anzahl: zeilen.length,
      kritisch,
      summeForecast,
      summeIst,
      delta: summeIst - summeForecast,
      deltaPct: summeForecast ? ((summeIst - summeForecast) / summeForecast) * 100 : NaN,
      maxAbsDev,
      topKritisch,
    };
  }, [zeilen]);

  // filtern + sortieren
  const sichtbar = useMemo(() => {
    let arr = zeilen;
    if (nurKritisch) arr = arr.filter((r) => r.kritisch);
    if (suche.trim()) {
      const q = suche.trim().toLowerCase();
      arr = arr.filter((r) => r.projektnummer.toLowerCase().includes(q));
    }
    const { key, dir } = sort;
    const f = dir === "asc" ? 1 : -1;
    return [...arr].sort((a, b) => {
      let av = a[key], bv = b[key];
      if (key === "projektnummer") return f * String(av).localeCompare(String(bv));
      av = Number.isFinite(av) ? av : -Infinity;
      bv = Number.isFinite(bv) ? bv : -Infinity;
      return f * (av - bv);
    });
  }, [zeilen, nurKritisch, suche, sort]);

  const sortiereNach = (key) =>
    setSort((s) =>
      s.key === key ? { key, dir: s.dir === "asc" ? "desc" : "asc" } : { key, dir: "desc" }
    );

  // große Tabellen nicht animieren, sonst ruckelt's
  const animateRows = !reduce && sichtbar.length <= 80;

  const mappingBestaetigen = () => {
    setMapping(entwurfMapping);
    setZeigeMapping(false);
  };

  const zuruecksetzen = () => {
    setRohzeilen([]);
    setHeaders([]);
    setMapping(LEERES_MAPPING);
    setEntwurfMapping(LEERES_MAPPING);
    setConfidence({ projektnummer: 0, forecast: 0, ist: 0 });
    setDateiName("");
    setSuche("");
    setNurKritisch(false);
    setFehler("");
    setZeigeMapping(false);
  };

  // kritische Projekte als flaches Array für den Export
  const baueExportZeilen = () =>
    zeilen
      .filter((r) => r.kritisch)
      .map((r) => ({
        Projektnummer: r.projektnummer,
        "Forecast (€)": Number.isFinite(r.forecast) ? r.forecast : "",
        "Ist (€)": Number.isFinite(r.ist) ? r.ist : "",
        "Differenz (€)": Number.isFinite(r.differenz) ? r.differenz : "",
        "Abweichung (%)":
          Number.isFinite(r.abweichungPct)
            ? Math.round(r.abweichungPct * 100) / 100
            : "",
      }));

  // Dateiname mit Datum dran
  const baueDateiName = (ext) => {
    const d = new Date();
    const ts = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    return `kritische-projekte_${ts}.${ext}`;
  };

  const exportiereXlsx = () => {
    const daten = baueExportZeilen();
    if (daten.length === 0) return;
    const ws = XLSX.utils.json_to_sheet(daten);
    // Spaltenbreiten, damit's in Excel nicht zu eng wird
    ws["!cols"] = [{ wch: 16 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 16 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Kritische Projekte");
    XLSX.writeFile(wb, baueDateiName("xlsx"));
  };

  const exportiereCsv = () => {
    const daten = baueExportZeilen();
    if (daten.length === 0) return;
    // Semikolon -> deutsches Excel macht direkt Spalten; BOM für die Umlaute
    const csv = Papa.unparse(daten, { delimiter: ";" });
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = baueDateiName("csv");
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="fc-root">
      <style>{styles}</style>
      <Backdrop reduce={reduce} />

      {/* Header */}
      <motion.header
        className="fc-header"
        initial={reduce ? false : { opacity: 0, y: -12 }}
        animate={{ opacity: 1, y: 0 }}
        transition={{ duration: 0.5, ease: [0.22, 1, 0.36, 1] }}
      >
        <div className="fc-header-left">
          <motion.div
            className="fc-logo"
            whileHover={{ rotate: -8, scale: 1.06 }}
            transition={{ type: "spring", stiffness: 300, damping: 15 }}
          >
            <LineChart size={20} strokeWidth={2.2} />
          </motion.div>
          <div>
            <h1 className="fc-title">Forecast<span className="fc-slash"> // </span>Abweichungsanalyse</h1>
            <p className="fc-subtitle">
              {dateiName ? (
                <><FileSpreadsheet size={13} /> {dateiName}</>
              ) : "Keine Datei geladen"}
            </p>
          </div>
        </div>
        <div className="fc-header-right">
          <div className="fc-basis-switch" role="tablist" aria-label="Bezugsbasis">
            <span className="fc-basis-label">Basis</span>
            {[["forecast", "Forecast"], ["ist", "Ist"]].map(([k, l]) => (
              <button
                key={k}
                className={`fc-basis-btn ${basis === k ? "is-active" : ""}`}
                onClick={() => setBasis(k)}
              >{l}</button>
            ))}
          </div>
          <button className="fc-ghost-btn" onClick={zuruecksetzen} title="Daten zurücksetzen">
            <RotateCcw size={15} /> Reset
          </button>
        </div>
      </motion.header>

      {/* KPIs (nur wenn Daten da sind) */}
      <AnimatePresence>
      {rohzeilen.length > 0 && (
      <motion.section
        className="fc-kpis"
        variants={container}
        initial={reduce ? false : "hidden"}
        animate="show"
        exit={reduce ? undefined : { opacity: 0 }}
      >
        <KpiCard
          icon={<Layers size={18} />}
          label="Projekte gesamt"
          numeric={kpi.anzahl}
          format={(n) => Math.round(n).toLocaleString("de-DE")}
          reduce={reduce}
          accent="ink"
        />
        <KpiCard
          icon={<AlertTriangle size={18} />}
          label={`Kritisch (> ${schwelleLabel})`}
          numeric={kpi.kritisch}
          format={(n) => Math.round(n).toLocaleString("de-DE")}
          reduce={reduce}
          sub={kpi.anzahl ? `${((kpi.kritisch / kpi.anzahl) * 100).toFixed(0)} % aller Projekte` : "–"}
          accent={kpi.kritisch > 0 ? "danger" : "ok"}
          ringPercent={kpi.anzahl ? (kpi.kritisch / kpi.anzahl) * 100 : 0}
        />
        <KpiCard
          icon={<TrendingUp size={18} />}
          label="Forecast gesamt"
          numeric={kpi.summeForecast}
          format={eur}
          reduce={reduce}
          accent="ink"
          mono
        />
        <KpiCard
          icon={kpi.delta >= 0 ? <TrendingUp size={18} /> : <TrendingDown size={18} />}
          label="Ist gesamt"
          numeric={kpi.summeIst}
          format={eur}
          reduce={reduce}
          sub={`${kpi.delta >= 0 ? "▲" : "▼"} ${eur(Math.abs(kpi.delta))}  (${pct(kpi.deltaPct)})`}
          accent={
            (schwelleModus === "eur"
              ? Math.abs(kpi.delta) > schwelleWert
              : Math.abs(kpi.deltaPct) > schwelleWert)
              ? "danger" : "ok"
          }
          mono
        />
      </motion.section>
      )}
      </AnimatePresence>

      {/* Upload */}
      <motion.section
        className={`fc-dropzone ${dragActive ? "is-drag" : ""}`}
        onDragOver={(e) => { e.preventDefault(); setDragActive(true); }}
        onDragLeave={(e) => { e.preventDefault(); setDragActive(false); }}
        onDrop={onDrop}
        onClick={() => inputRef.current?.click()}
        whileHover={reduce ? undefined : { scale: 1.006 }}
        whileTap={reduce ? undefined : { scale: 0.994 }}
        animate={dragActive && !reduce ? { scale: 1.012 } : { scale: 1 }}
        transition={{ type: "spring", stiffness: 400, damping: 28 }}
        role="button"
        tabIndex={0}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".csv,.tsv,.txt,.xlsx,.xls,.xlsm,.xlsb,.ods,text/csv,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.oasis.opendocument.spreadsheet"
          className="fc-hidden-input"
          onChange={(e) => verarbeiteDatei(e.target.files?.[0])}
        />
        <div className="fc-dropzone-icon"><Upload size={22} /></div>
        <div className="fc-dropzone-text">
          <strong>Tabelle ablegen oder klicken zum Auswählen</strong>
          <span>CSV, TSV & alle Excel-Formate (XLSX, XLS, XLSM, XLSB, ODS)</span>
        </div>
        <div className="fc-ai-badge"><Sparkles size={13} /> KI-Spaltenerkennung aktiv</div>
      </motion.section>

      <AnimatePresence>
        {fehler && (
          <motion.div
            className="fc-error"
            initial={reduce ? false : { opacity: 0, height: 0, marginBottom: 0 }}
            animate={{ opacity: 1, height: "auto", marginBottom: 14 }}
            exit={reduce ? undefined : { opacity: 0, height: 0, marginBottom: 0 }}
            transition={{ duration: 0.25 }}
          >
            <X size={15} /> {fehler}
          </motion.div>
        )}
      </AnimatePresence>

      {/* Mapping-UI, falls die Erkennung unsicher war */}
      <AnimatePresence>
      {zeigeMapping && (
        <motion.section
          className="fc-mapping"
          style={{ overflow: "hidden" }}
          initial={reduce ? false : { opacity: 0, y: -10, height: 0 }}
          animate={{ opacity: 1, y: 0, height: "auto" }}
          exit={reduce ? undefined : { opacity: 0, y: -10, height: 0 }}
          transition={{ duration: 0.3, ease: [0.22, 1, 0.36, 1] }}
        >
          <div className="fc-mapping-head">
            <div className="fc-mapping-title">
              <Wand2 size={16} />
              <span>Spaltenzuordnung bestätigen</span>
            </div>
            <p>Die automatische Erkennung ist sich nicht sicher. Bitte prüfe die Zuordnung.</p>
          </div>
          <div className="fc-mapping-grid">
            {Object.keys(FELD_DEFINITIONEN).map((feld) => (
              <div key={feld} className="fc-mapping-field">
                <label>
                  {FELD_DEFINITIONEN[feld].label}
                  <Konfidenz wert={confidence[feld]} />
                </label>
                <select
                  value={entwurfMapping[feld] || ""}
                  onChange={(e) =>
                    setEntwurfMapping((m) => ({ ...m, [feld]: e.target.value || null }))
                  }
                >
                  <option value="">— Spalte wählen —</option>
                  {headers.map((h) => (
                    <option key={h} value={h}>{h}</option>
                  ))}
                </select>
              </div>
            ))}
          </div>
          <div className="fc-mapping-actions">
            <button
              className="fc-primary-btn"
              disabled={!Object.values(entwurfMapping).every(Boolean)}
              onClick={mappingBestaetigen}
            >
              <Check size={15} /> Zuordnung übernehmen
            </button>
            <button className="fc-ghost-btn" onClick={() => setZeigeMapping(false)}>
              Abbrechen
            </button>
          </div>
        </motion.section>
      )}
      </AnimatePresence>

      {/* Empty State */}
      {rohzeilen.length === 0 && !zeigeMapping && (
        <motion.section
          className="fc-empty-state"
          variants={container}
          initial={reduce ? false : "hidden"}
          animate="show"
        >
          <motion.div
            initial={false}
            animate={reduce ? undefined : { y: [0, -10, 0] }}
            transition={reduce ? undefined : { duration: 5, repeat: Infinity, ease: "easeInOut" }}
          >
            <EmptyStateIllustration />
          </motion.div>
          <motion.h2 variants={fadeUp}>Bereit für die Analyse</motion.h2>
          <motion.p variants={fadeUp}>Lade eine CSV- oder Excel-Datei über die Upload-Zone oben, um Forecast und Ist-Werte gegenüberzustellen.</motion.p>
        </motion.section>
      )}

      {/* Suche, Schwelle, Filter, Export */}
      {rohzeilen.length > 0 && (<>
      <section className="fc-controls">
        <div className="fc-search">
          <Search size={16} />
          <input
            placeholder="Projektnummer suchen…"
            value={suche}
            onChange={(e) => setSuche(e.target.value)}
          />
          {suche && <button onClick={() => setSuche("")} className="fc-clear"><X size={14} /></button>}
        </div>

        {/* Schwelle: % oder € umschalten + Wert */}
        <div className="fc-thresh" title="Ab welcher Abweichung gilt ein Projekt als kritisch?">
          <span className="fc-thresh-label">Schwelle</span>
          <div className="fc-thresh-modus">
            <button
              className={`fc-thresh-btn ${schwelleModus === "pct" ? "is-active" : ""}`}
              onClick={() => setSchwelleModus("pct")}
              type="button"
            >%</button>
            <button
              className={`fc-thresh-btn ${schwelleModus === "eur" ? "is-active" : ""}`}
              onClick={() => setSchwelleModus("eur")}
              type="button"
            >€</button>
          </div>
          {schwelleModus === "pct" ? (
            <input
              key="pct"
              type="text"
              inputMode="decimal"
              value={schwellePctText}
              onChange={(e) => setzeSchwelleText("pct", e.target.value)}
              className="fc-thresh-input"
              placeholder="5"
              aria-label="Schwellenwert in Prozent"
            />
          ) : (
            <input
              key="eur"
              type="text"
              inputMode="decimal"
              value={schwelleEurText}
              onChange={(e) => setzeSchwelleText("eur", e.target.value)}
              className="fc-thresh-input"
              placeholder="5000"
              aria-label="Schwellenwert in Euro"
            />
          )}
        </div>

        <button
          className={`fc-filter-btn ${nurKritisch ? "is-active" : ""}`}
          onClick={() => setNurKritisch((v) => !v)}
        >
          <AlertTriangle size={15} />
          Nur kritische ({kpi.kritisch})
        </button>

        {/* Export geht nur, wenn's kritische Projekte gibt */}
        <div className="fc-export-wrap" ref={exportRef}>
          <button
            className="fc-ghost-btn"
            disabled={kpi.kritisch === 0}
            onClick={() => setZeigeExportMenu((v) => !v)}
            title={kpi.kritisch === 0 ? "Keine kritischen Projekte zum Exportieren" : "Kritische Projekte exportieren"}
          >
            <Download size={15} /> Export
            <ChevronDown size={13} style={{ marginLeft: 2, opacity: 0.7 }} />
          </button>
          {zeigeExportMenu && (
            <div className="fc-export-menu" role="menu">
              <button onClick={() => { exportiereXlsx(); setZeigeExportMenu(false); }}>
                <FileSpreadsheet size={14} />
                <div>
                  <strong>Excel (.xlsx)</strong>
                  <span>Für Microsoft Excel / Numbers</span>
                </div>
              </button>
              <button onClick={() => { exportiereCsv(); setZeigeExportMenu(false); }}>
                <FileSpreadsheet size={14} />
                <div>
                  <strong>CSV (.csv)</strong>
                  <span>Semikolon-getrennt, mit BOM</span>
                </div>
              </button>
            </div>
          )}
        </div>

        {!zeigeMapping && (
          <button className="fc-ghost-btn" onClick={() => { setEntwurfMapping(mapping); setZeigeMapping(true); }}>
            <Wand2 size={15} /> Mapping
          </button>
        )}
      </section>

      {/* Top 3 Ausreißer */}
      {kpi.topKritisch.length > 0 && (
        <section className="fc-top-crit">
          <div className="fc-top-crit-head">
            <Flame size={14} />
            <span>Auffälligste Abweichungen</span>
          </div>
          <motion.div
            className="fc-top-crit-grid"
            variants={container}
            initial={reduce ? false : "hidden"}
            animate="show"
            key={kpi.topKritisch.map((r) => r.projektnummer).join("|")}
          >
            {kpi.topKritisch.map((r) => {
              const positiv = r.differenz >= 0;
              return (
                <motion.div
                  key={r.projektnummer}
                  className="fc-top-crit-card"
                  variants={fadeUp}
                  whileHover={reduce ? undefined : { y: -4, scale: 1.015 }}
                  transition={{ type: "spring", stiffness: 320, damping: 22 }}
                >
                  <div className="fc-top-crit-stripe" />
                  <div className="fc-top-crit-row">
                    <span className="fc-top-crit-id">{r.projektnummer}</span>
                    {positiv ? <TrendingUp size={14} /> : <TrendingDown size={14} />}
                  </div>
                  <div className="fc-top-crit-pct">{pct(r.abweichungPct)}</div>
                  <div className="fc-top-crit-diff">
                    {positiv ? "+" : ""}{eur(r.differenz)} <span>vs. Forecast</span>
                  </div>
                </motion.div>
              );
            })}
          </motion.div>
        </section>
      )}

      {/* Tabelle */}
      <section className="fc-table-wrap">
        <table className="fc-table">
          <thead>
            <tr>
              <Th label="Projektnummer" sortKey="projektnummer" sort={sort} onSort={sortiereNach} align="left" />
              <Th label="Forecast" sortKey="forecast" sort={sort} onSort={sortiereNach} />
              <Th label="Ist-Wert" sortKey="ist" sort={sort} onSort={sortiereNach} />
              <Th label="Differenz" sortKey="differenz" sort={sort} onSort={sortiereNach} />
              <Th label="Abweichung" sortKey="abweichungPct" sort={sort} onSort={sortiereNach} />
            </tr>
          </thead>
          <tbody>
            {sichtbar.length === 0 && (
              <tr><td colSpan={5} className="fc-empty">Keine Datensätze gefunden.</td></tr>
            )}
            {sichtbar.map((r, i) => {
              const rowKey = `${r.projektnummer}-${i}`;
              const rowCls = r.kritisch ? "fc-row-crit" : "";
              const cells = (
                <>
                  <td className="fc-td-id">
                    {r.kritisch && <span className="fc-dot" />}
                    {r.projektnummer}
                  </td>
                  <td className="fc-num">{eur(r.forecast)}</td>
                  <td className="fc-num">{eur(r.ist)}</td>
                  <td className={`fc-num ${r.differenz >= 0 ? "fc-pos" : "fc-neg"}`}>
                    {Number.isFinite(r.differenz) ? `${r.differenz >= 0 ? "+" : ""}${eur(r.differenz)}` : "–"}
                  </td>
                  <td className="fc-num">
                    <div className="fc-dev-cell">
                      <span className={`fc-badge ${r.kritisch ? "is-crit" : r.differenz >= 0 ? "is-pos" : "is-neg"}`}>
                        {pct(r.abweichungPct)}
                      </span>
                      <DeviationBar
                        value={r.abweichungPct}
                        maxAbs={kpi.maxAbsDev}
                        kritisch={r.kritisch}
                        reduce={reduce}
                      />
                    </div>
                  </td>
                </>
              );
              return animateRows ? (
                <motion.tr
                  key={rowKey}
                  className={rowCls}
                  initial={{ opacity: 0, x: -10 }}
                  animate={{ opacity: 1, x: 0 }}
                  transition={{ duration: 0.3, ease: "easeOut", delay: Math.min(i, 25) * 0.022 }}
                >
                  {cells}
                </motion.tr>
              ) : (
                <tr key={rowKey} className={rowCls}>{cells}</tr>
              );
            })}
          </tbody>
        </table>
      </section>

      <footer className="fc-footer">
        {sichtbar.length} von {zeilen.length} Projekten angezeigt · Schwelle ±{schwelleLabel} · Basis: {basis === "ist" ? "Ist-Wert" : "Forecast"}
      </footer>
      </>)}
    </div>
  );
}

// --- Subkomponenten ---

function KpiCard({ icon, label, value, numeric, format, reduce, sub, accent = "ink", mono, ringPercent }) {
  const ringDisplay = Number.isFinite(ringPercent) ? Math.min(100, Math.max(0, ringPercent)) : null;
  return (
    <motion.div
      className={`fc-kpi fc-kpi-${accent}`}
      variants={fadeUp}
      whileHover={reduce ? undefined : { y: -3 }}
      transition={{ type: "spring", stiffness: 350, damping: 24 }}
    >
      <div className="fc-kpi-top">
        <span className="fc-kpi-icon">{icon}</span>
        <span className="fc-kpi-label">{label}</span>
      </div>
      <div className="fc-kpi-body">
        <div className="fc-kpi-text">
          <div className={`fc-kpi-value ${mono ? "fc-mono" : ""}`}>
            {numeric !== undefined
              ? <AnimatedNumber value={numeric} format={format} reduce={reduce} />
              : value}
          </div>
          {sub && <div className="fc-kpi-sub">{sub}</div>}
        </div>
        {ringDisplay !== null && (
          <motion.div
            className="fc-ring"
            style={{ "--ring-pct": ringDisplay }}
            initial={reduce ? false : { "--ring-pct": 0 }}
            animate={{ "--ring-pct": ringDisplay }}
            transition={{ duration: 0.9, ease: "easeOut" }}
            aria-label={`${ringDisplay.toFixed(0)} Prozent`}
          >
            <span>{ringDisplay.toFixed(0)}%</span>
          </motion.div>
        )}
      </div>
    </motion.div>
  );
}

function Th({ label, sortKey, sort, onSort, align = "right" }) {
  const active = sort.key === sortKey;
  return (
    <th
      className={`fc-th ${align === "left" ? "fc-th-left" : ""} ${active ? "is-sorted" : ""}`}
      onClick={() => onSort(sortKey)}
    >
      <span>{label}</span>
      <ArrowUpDown size={12} className="fc-th-icon" />
    </th>
  );
}

function Konfidenz({ wert }) {
  const stufe = wert >= 0.85 ? "hoch" : wert >= 0.7 ? "mittel" : wert > 0 ? "niedrig" : "keine";
  const cls = wert >= 0.85 ? "ok" : wert >= 0.7 ? "warn" : "bad";
  return <span className={`fc-conf fc-conf-${cls}`}>{stufe}</span>;
}

// Mini spark-bar: negativ wächst nach links, positiv nach rechts
function DeviationBar({ value, maxAbs, kritisch, reduce }) {
  if (!Number.isFinite(value) || maxAbs <= 0) {
    return <svg className="fc-sparkbar" viewBox="0 0 100 8" aria-hidden="true" />;
  }
  const pctOfMax = Math.min(Math.abs(value) / maxAbs, 1);
  const widthPct = pctOfMax * 48; // max 48% je Seite, 2% Luft an der Mitte
  const positiv = value > 0;
  const x = positiv ? 50 : 50 - widthPct;
  // Farbe je nach Zustand
  const fill = kritisch
    ? "var(--danger)"
    : positiv ? "var(--pos)" : "#ff8a84";
  return (
    <svg className="fc-sparkbar" viewBox="0 0 100 8" preserveAspectRatio="none" aria-hidden="true">
      {/* Hintergrundspur */}
      <rect x="0" y="3" width="100" height="2" rx="1" fill="rgba(245,222,179,0.06)" />
      {/* Mittellinie */}
      <line x1="50" y1="0" x2="50" y2="8" stroke="rgba(245,222,179,0.25)" strokeWidth="0.6" />
      {/* Balken wächst aus der Mitte raus */}
      <motion.rect
        y="2"
        height="4"
        rx="1"
        fill={fill}
        initial={reduce ? false : { width: 0, x: 50 }}
        animate={{ width: widthPct, x }}
        transition={{ duration: 0.5, ease: [0.22, 1, 0.36, 1] }}
      />
    </svg>
  );
}

// Deko-SVG fürs Empty State: Balkenpaare, Trendlinie, ein Ausreißer
function EmptyStateIllustration() {
  return (
    <svg
      className="fc-empty-illu"
      viewBox="0 0 280 170"
      width="280"
      height="170"
      role="img"
      aria-label="Forecast-Analyse-Illustration"
    >
      {/* Horizontale Hilfslinien */}
      <g stroke="rgba(245,222,179,0.06)" strokeWidth="1">
        <line x1="20" y1="45" x2="260" y2="45" />
        <line x1="20" y1="85" x2="260" y2="85" />
        <line x1="20" y1="125" x2="260" y2="125" />
      </g>
      {/* Baseline */}
      <line x1="20" y1="145" x2="260" y2="145" stroke="rgba(245,222,179,0.20)" strokeWidth="1" />

      {/* Balkenpaare: gedämpft = Forecast, amber = Ist */}
      <g>
        {/* Paar 1 */}
        <rect x="42" y="90"  width="14" height="55" rx="2" fill="rgba(245,222,179,0.18)" />
        <rect x="60" y="78"  width="14" height="67" rx="2" fill="var(--amber)" />
        {/* Paar 2 */}
        <rect x="102" y="60" width="14" height="85" rx="2" fill="rgba(245,222,179,0.18)" />
        <rect x="120" y="52" width="14" height="93" rx="2" fill="var(--amber)" />
        {/* Paar 3 */}
        <rect x="162" y="100" width="14" height="45" rx="2" fill="rgba(245,222,179,0.18)" />
        <rect x="180" y="115" width="14" height="30" rx="2" fill="var(--danger)" />
        {/* Paar 4 */}
        <rect x="222" y="75"  width="14" height="70" rx="2" fill="rgba(245,222,179,0.18)" />
        <rect x="240" y="62"  width="14" height="83" rx="2" fill="var(--amber)" />
      </g>

      {/* Trend-Linie über den Balkenspitzen */}
      <polyline
        points="67,78 127,52 187,115 247,62"
        fill="none"
        stroke="var(--amber)"
        strokeWidth="1.2"
        strokeDasharray="2,3"
        opacity="0.6"
      />
      <g fill="var(--amber)">
        <circle cx="67" cy="78" r="2.2" />
        <circle cx="127" cy="52" r="2.2" />
        <circle cx="247" cy="62" r="2.2" />
      </g>
      {/* Ausreißer als Warnpunkt */}
      <g className="fc-illu-target">
        <circle cx="187" cy="115" r="6" fill="none" stroke="var(--danger)" strokeWidth="1.5" />
        <circle cx="187" cy="115" r="2.4" fill="var(--danger)" />
      </g>

      {/* Schwebende Partikel */}
      <g fill="var(--amber)">
        <circle cx="30" cy="25" r="1.5" opacity="0.5" />
        <circle cx="252" cy="18" r="2" opacity="0.4" />
        <circle cx="44" cy="55" r="1.2" opacity="0.35" />
      </g>
    </svg>
  );
}

// Styles inline gehalten, dann ist die Komponente self-contained
const styles = `
@import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,600&family=Spline+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@500;600&display=swap');

/* Basis-Dunkel nur auf html (hinter dem z-index:-1 Canvas); body/#root transparent */
html { background:#0d0f14; }
html, body, #root { margin:0; min-height:100vh; }

.fc-root{
  --bg:#0d0f14; --panel:#15181f; --panel-2:#1a1e27; --line:rgba(245,222,179,.10);
  --ink:#ece6d8; --muted:#8b8f9a; --amber:#f5b841; --danger:#ff5a52;
  --danger-bg:rgba(255,90,82,.12); --ok:#4fd1c5; --pos:#7ddb8f;
  font-family:'Spline Sans',system-ui,sans-serif;
  /* transparent lassen, damit das fixe Canvas (z-index:-1) durchscheint.
     Basis-Dunkel sitzt auf body/#root. Nur der Amber-Schimmer bleibt als Overlay. */
  background:
    radial-gradient(120% 80% at 100% 0%, rgba(245,184,65,.06), transparent 60%);
  color:var(--ink); min-height:100vh; padding:22px clamp(14px,3vw,34px) 40px;
  box-sizing:border-box;
}
.fc-root *{box-sizing:border-box;}
.fc-mono{font-family:'IBM Plex Mono',monospace;font-variant-numeric:tabular-nums;}

/* three.js-Canvas hinter den Content (negativ, sonst killt's die z-index der Dropdowns) */
.fc-backdrop{position:fixed;inset:0;z-index:-1;pointer-events:none;}
.fc-backdrop canvas{display:block;}

/* reduced-motion: Dauerschleifen aus */
@media (prefers-reduced-motion: reduce){
  .fc-dot, .fc-illu-target{animation:none !important;}
}

/* Header */
.fc-header{display:flex;justify-content:space-between;align-items:center;gap:16px;flex-wrap:wrap;margin-bottom:22px;}
.fc-header-left{display:flex;align-items:center;gap:14px;}
.fc-logo{width:44px;height:44px;border-radius:12px;display:grid;place-items:center;
  background:linear-gradient(135deg,var(--amber),#d99520);color:#1a1407;
  box-shadow:0 6px 20px rgba(245,184,65,.25);}
.fc-title{font-family:'Fraunces',serif;font-weight:600;font-size:clamp(20px,3vw,27px);margin:0;letter-spacing:-.01em;line-height:1.05;}
.fc-slash{color:var(--amber);font-weight:500;}
.fc-subtitle{margin:3px 0 0;color:var(--muted);font-size:12.5px;display:flex;align-items:center;gap:6px;}
.fc-header-right{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
.fc-basis-switch{display:flex;align-items:center;gap:4px;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:4px;}
.fc-basis-label{font-size:11px;color:var(--muted);padding:0 6px;text-transform:uppercase;letter-spacing:.08em;}
.fc-basis-btn{border:0;background:transparent;color:var(--muted);font:inherit;font-size:12.5px;padding:5px 11px;border-radius:7px;cursor:pointer;transition:.15s;}
.fc-basis-btn.is-active{background:var(--amber);color:#1a1407;font-weight:600;}

/* Buttons */
.fc-ghost-btn{display:inline-flex;align-items:center;gap:6px;background:var(--panel);border:1px solid var(--line);
  color:var(--ink);font:inherit;font-size:12.5px;padding:8px 13px;border-radius:9px;cursor:pointer;transition:.15s;}
.fc-ghost-btn:hover{background:var(--panel-2);border-color:rgba(245,222,179,.22);}
.fc-ghost-btn:disabled{opacity:.4;cursor:not-allowed;}
.fc-ghost-btn:disabled:hover{background:var(--panel);border-color:var(--line);}
.fc-primary-btn{display:inline-flex;align-items:center;gap:7px;background:var(--amber);border:0;color:#1a1407;
  font:inherit;font-weight:600;font-size:13px;padding:9px 16px;border-radius:9px;cursor:pointer;transition:.15s;}
.fc-primary-btn:hover{filter:brightness(1.06);}
.fc-primary-btn:disabled{opacity:.4;cursor:not-allowed;}

/* KPIs */
.fc-kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:18px;}
@media(max-width:860px){.fc-kpis{grid-template-columns:repeat(2,1fr);}}
@media(max-width:460px){.fc-kpis{grid-template-columns:1fr;}}
.fc-kpi{background:
    radial-gradient(85% 65% at 100% 0%, rgba(245,184,65,.05), transparent 70%),
    var(--panel);
  border:1px solid var(--line);border-radius:16px;padding:16px 17px;position:relative;overflow:hidden;
  transition:transform .18s, border-color .18s;}
.fc-kpi:hover{transform:translateY(-1px);border-color:rgba(245,222,179,.18);}
.fc-kpi::after{content:"";position:absolute;left:0;top:0;bottom:0;width:3px;background:var(--muted);opacity:.5;}
.fc-kpi-danger::after{background:var(--danger);opacity:1;}
.fc-kpi-ok::after{background:var(--ok);opacity:1;}
.fc-kpi-ink::after{background:var(--amber);opacity:.8;}
.fc-kpi-top{display:flex;align-items:center;gap:8px;color:var(--muted);margin-bottom:11px;}
.fc-kpi-icon{display:grid;place-items:center;}
.fc-kpi-label{font-size:12px;letter-spacing:.01em;}
.fc-kpi-body{display:flex;align-items:center;justify-content:space-between;gap:10px;}
.fc-kpi-text{display:flex;flex-direction:column;min-width:0;}
.fc-kpi-value{font-family:'Fraunces',serif;font-size:clamp(20px,3vw,26px);font-weight:600;letter-spacing:-.01em;line-height:1.05;}
.fc-kpi-value.fc-mono{font-family:'IBM Plex Mono',monospace;font-size:clamp(17px,2.4vw,21px);font-weight:600;}
.fc-kpi-sub{margin-top:6px;font-size:12px;color:var(--muted);}
.fc-kpi-danger .fc-kpi-sub{color:var(--danger);}

/* Mini-Ring-Chart in der "Kritisch"-KPI */
.fc-ring{position:relative;width:46px;height:46px;border-radius:50%;flex:none;
  background:conic-gradient(var(--danger) calc(var(--ring-pct) * 1%), rgba(245,222,179,.08) 0);
  display:grid;place-items:center;}
.fc-ring::before{content:"";position:absolute;inset:5px;border-radius:50%;background:var(--panel);}
.fc-ring > span{position:relative;font-family:'IBM Plex Mono',monospace;font-size:10.5px;font-weight:700;color:var(--ink);letter-spacing:-.02em;}
.fc-kpi-ok .fc-ring{background:conic-gradient(var(--ok) calc(var(--ring-pct) * 1%), rgba(245,222,179,.08) 0);}

/* Dropzone */
.fc-dropzone{display:flex;align-items:center;gap:16px;flex-wrap:wrap;cursor:pointer;
  border:1.5px dashed rgba(245,222,179,.22);border-radius:16px;padding:16px 20px;
  background:rgba(255,255,255,.012);transition:.18s;margin-bottom:14px;}
.fc-dropzone:hover{border-color:var(--amber);background:rgba(245,184,65,.05);}
.fc-dropzone.is-drag{border-color:var(--amber);background:rgba(245,184,65,.10);}
.fc-dropzone-icon{width:46px;height:46px;border-radius:12px;display:grid;place-items:center;background:var(--panel-2);color:var(--amber);flex:none;}
.fc-dropzone-text{display:flex;flex-direction:column;gap:2px;}
.fc-dropzone-text strong{font-size:14px;font-weight:600;}
.fc-dropzone-text span{font-size:12px;color:var(--muted);}
.fc-ai-badge{margin-left:auto;display:inline-flex;align-items:center;gap:6px;font-size:11.5px;
  background:rgba(245,184,65,.12);color:var(--amber);padding:6px 11px;border-radius:20px;border:1px solid rgba(245,184,65,.2);}
.fc-hidden-input{display:none;}

.fc-error{display:flex;align-items:center;gap:8px;background:var(--danger-bg);color:var(--danger);
  border:1px solid rgba(255,90,82,.3);border-radius:10px;padding:10px 14px;font-size:13px;margin-bottom:14px;}

/* Mapping */
.fc-mapping{background:var(--panel);border:1px solid rgba(245,184,65,.25);border-radius:16px;padding:18px 20px;margin-bottom:16px;}
.fc-mapping-title{display:flex;align-items:center;gap:8px;font-family:'Fraunces',serif;font-size:17px;font-weight:600;color:var(--amber);}
.fc-mapping-head p{margin:6px 0 14px;color:var(--muted);font-size:13px;}
.fc-mapping-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:13px;margin-bottom:16px;}
@media(max-width:720px){.fc-mapping-grid{grid-template-columns:1fr;}}
.fc-mapping-field label{display:flex;justify-content:space-between;align-items:center;font-size:12.5px;color:var(--muted);margin-bottom:6px;gap:8px;}
.fc-mapping-field select{width:100%;background:var(--panel-2);color:var(--ink);border:1px solid var(--line);
  border-radius:9px;padding:9px 11px;font:inherit;font-size:13px;cursor:pointer;}
.fc-mapping-field select:focus{outline:none;border-color:var(--amber);}
.fc-mapping-actions{display:flex;gap:10px;}
.fc-conf{font-size:10.5px;padding:2px 7px;border-radius:6px;text-transform:uppercase;letter-spacing:.05em;font-weight:600;}
.fc-conf-ok{background:rgba(79,209,197,.15);color:var(--ok);}
.fc-conf-warn{background:rgba(245,184,65,.15);color:var(--amber);}
.fc-conf-bad{background:var(--danger-bg);color:var(--danger);}

/* Controls */
.fc-controls{display:flex;align-items:center;gap:11px;flex-wrap:wrap;margin-bottom:14px;}
.fc-search{display:flex;align-items:center;gap:8px;flex:1;min-width:200px;background:var(--panel);
  border:1px solid var(--line);border-radius:10px;padding:9px 13px;color:var(--muted);}
.fc-search input{flex:1;background:transparent;border:0;color:var(--ink);font:inherit;font-size:13.5px;outline:none;}
.fc-search input::placeholder{color:var(--muted);}
.fc-clear{background:transparent;border:0;color:var(--muted);cursor:pointer;display:grid;place-items:center;padding:2px;}
.fc-filter-btn{display:inline-flex;align-items:center;gap:7px;background:var(--panel);border:1px solid var(--line);
  color:var(--muted);font:inherit;font-size:13px;padding:9px 14px;border-radius:10px;cursor:pointer;transition:.15s;}
.fc-filter-btn:hover{border-color:rgba(255,90,82,.3);color:var(--ink);}
.fc-filter-btn.is-active{background:var(--danger-bg);border-color:rgba(255,90,82,.4);color:var(--danger);font-weight:600;}

/* Schwellenwert-Eingabe */
.fc-thresh{display:flex;align-items:center;gap:8px;background:var(--panel);border:1px solid var(--line);
  border-radius:10px;padding:4px 10px 4px 12px;}
.fc-thresh-label{font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.08em;}
.fc-thresh-modus{display:flex;background:var(--panel-2);border-radius:7px;padding:2px;gap:2px;}
.fc-thresh-btn{border:0;background:transparent;color:var(--muted);font:inherit;font-size:12.5px;font-weight:600;
  padding:4px 10px;border-radius:5px;cursor:pointer;transition:.15s;min-width:28px;}
.fc-thresh-btn.is-active{background:var(--amber);color:#1a1407;}
.fc-thresh-input{width:90px;background:var(--panel-2);border:1px solid var(--line);border-radius:7px;
  color:var(--ink);font-family:'IBM Plex Mono',monospace;font-size:13px;font-weight:600;
  padding:6px 9px;outline:none;text-align:right;transition:.15s;}
.fc-thresh-input:focus{border-color:var(--amber);}

/* Export-Dropdown */
.fc-export-wrap{position:relative;}
.fc-export-menu{position:absolute;top:calc(100% + 6px);right:0;z-index:20;
  background:var(--panel);border:1px solid var(--line);border-radius:10px;
  box-shadow:0 12px 30px rgba(0,0,0,.45);padding:6px;min-width:230px;
  animation:fcMenuIn .12s ease-out;}
@keyframes fcMenuIn { from { opacity:0; transform:translateY(-4px); } to { opacity:1; transform:translateY(0); } }
.fc-export-menu button{display:flex;align-items:flex-start;gap:10px;width:100%;text-align:left;
  background:transparent;border:0;color:var(--ink);font:inherit;font-size:13px;
  padding:9px 11px;border-radius:7px;cursor:pointer;transition:.12s;}
.fc-export-menu button:hover{background:var(--panel-2);}
.fc-export-menu button > svg{color:var(--amber);margin-top:2px;flex:none;}
.fc-export-menu button > div{display:flex;flex-direction:column;gap:1px;}
.fc-export-menu button strong{font-size:13px;font-weight:600;}
.fc-export-menu button span{font-size:11.5px;color:var(--muted);}

/* Top-3 kritische Projekte – Highlight-Streifen oberhalb der Tabelle */
.fc-top-crit{margin-bottom:14px;}
.fc-top-crit-head{display:flex;align-items:center;gap:7px;font-size:11px;text-transform:uppercase;
  letter-spacing:.1em;color:var(--danger);font-weight:600;margin-bottom:9px;padding-left:2px;}
.fc-top-crit-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;}
@media(max-width:780px){.fc-top-crit-grid{grid-template-columns:1fr;}}
.fc-top-crit-card{position:relative;background:linear-gradient(180deg, rgba(255,90,82,.08), rgba(255,90,82,.02));
  border:1px solid rgba(255,90,82,.22);border-radius:13px;padding:13px 15px;overflow:hidden;
  transition:transform .15s, border-color .15s;}
.fc-top-crit-card:hover{transform:translateY(-2px);border-color:rgba(255,90,82,.4);}
.fc-top-crit-stripe{position:absolute;left:0;top:0;bottom:0;width:3px;background:var(--danger);}
.fc-top-crit-row{display:flex;align-items:center;justify-content:space-between;gap:8px;
  color:var(--danger);margin-bottom:6px;}
.fc-top-crit-id{font-size:13px;font-weight:600;letter-spacing:-.005em;}
.fc-top-crit-pct{font-family:'IBM Plex Mono',monospace;font-size:clamp(20px,2.5vw,24px);font-weight:700;
  color:var(--ink);letter-spacing:-.02em;line-height:1.1;}
.fc-top-crit-diff{font-family:'IBM Plex Mono',monospace;font-size:12px;color:var(--muted);margin-top:3px;}
.fc-top-crit-diff span{margin-left:4px;font-family:'Spline Sans',sans-serif;opacity:.7;}

/* Spark-Bar in der Tabellenzelle */
.fc-dev-cell{display:flex;flex-direction:column;align-items:flex-end;gap:5px;}
.fc-sparkbar{width:88px;height:8px;display:block;}

/* Tabelle */
.fc-table-wrap{background:var(--panel);border:1px solid var(--line);border-radius:16px;overflow:auto;}
.fc-table{width:100%;border-collapse:collapse;min-width:640px;}
.fc-th{text-align:right;padding:13px 18px;font-size:11px;text-transform:uppercase;letter-spacing:.08em;
  color:var(--muted);font-weight:600;cursor:pointer;user-select:none;white-space:nowrap;border-bottom:1px solid var(--line);transition:.15s;}
.fc-th:hover{color:var(--ink);}
.fc-th-left{text-align:left;}
.fc-th.is-sorted{color:var(--amber);}
.fc-th-icon{vertical-align:middle;margin-left:5px;opacity:.6;}
.fc-table tbody tr{border-bottom:1px solid rgba(245,222,179,.05);transition:background .12s;}
.fc-table tbody tr:last-child{border-bottom:0;}
.fc-table tbody tr:hover{background:rgba(255,255,255,.02);}
.fc-table td{padding:13px 18px;font-size:13.5px;text-align:right;}
.fc-td-id{text-align:left;font-weight:500;display:flex;align-items:center;gap:9px;}
.fc-num{font-family:'IBM Plex Mono',monospace;font-variant-numeric:tabular-nums;}
.fc-pos{color:var(--pos);}
.fc-neg{color:var(--danger);}

/* Kritische Zeilen – auffällige rote Markierung */
.fc-row-crit{background:var(--danger-bg) !important;box-shadow:inset 3px 0 0 var(--danger);}
.fc-row-crit:hover{background:rgba(255,90,82,.18) !important;}
.fc-row-crit .fc-td-id{color:var(--danger);font-weight:600;}
.fc-dot{width:7px;height:7px;border-radius:50%;background:var(--danger);box-shadow:0 0 8px var(--danger);flex:none;
  animation:fcDotPulse 2.4s ease-in-out infinite;}
@keyframes fcDotPulse {
  0%,100% { box-shadow:0 0 6px var(--danger); }
  50% { box-shadow:0 0 12px var(--danger), 0 0 22px rgba(255,90,82,.35); }
}

.fc-badge{display:inline-block;font-family:'IBM Plex Mono',monospace;font-size:12.5px;font-weight:600;
  padding:3px 9px;border-radius:7px;min-width:64px;}
.fc-badge.is-pos{background:rgba(125,219,143,.13);color:var(--pos);}
.fc-badge.is-neg{background:rgba(255,90,82,.10);color:#ff8a84;}
.fc-badge.is-crit{background:var(--danger);color:#1a0606;}

.fc-empty{text-align:center !important;color:var(--muted);padding:34px !important;font-size:14px;}

/* Leerer Startzustand */
.fc-empty-state{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:14px;
  padding:30px 20px 50px;text-align:center;color:var(--muted);}
.fc-empty-illu{margin-bottom:6px;filter:drop-shadow(0 8px 24px rgba(245,184,65,.08));}
.fc-illu-target{transform-origin:187px 115px;animation:fcPulseTarget 2s ease-in-out infinite;}
@keyframes fcPulseTarget {
  0%, 100% { opacity:1; transform:scale(1); }
  50% { opacity:.55; transform:scale(1.4); }
}
.fc-empty-state h2{font-family:'Fraunces',serif;font-weight:600;font-size:22px;color:var(--ink);margin:0;letter-spacing:-.01em;}
.fc-empty-state p{font-size:14px;max-width:420px;line-height:1.55;margin:0;}

.fc-footer{margin-top:14px;text-align:center;color:var(--muted);font-size:11.5px;letter-spacing:.02em;}
`;
