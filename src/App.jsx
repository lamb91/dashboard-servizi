import { useState, useRef, useEffect } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, CartesianGrid, PieChart, Pie } from "recharts";
import * as XLSX from "xlsx";

const T = 18742;
const fmt = (n) => typeof n === "number" ? n.toLocaleString("it-IT") : n;
const pct = (a, b) => ((a / b) * 100).toFixed(1);

const navy = "#083866", orange = "#F7941F", white = "#FFFFFF";
const paleNavy = "#e8f0f8", paleOrange = "#fff5e6";
const textDark = "#0c2d4f", textMid = "#4a6a8a", textLight = "#7a9ab8";
const red = "#c0392b";

const CT = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "8px", padding: "10px 14px", fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", boxShadow: "0 2px 8px rgba(8,56,102,0.1)" }}>
      <div style={{ color: textMid, marginBottom: "4px" }}>{label}</div>
      {payload.map((p, i) => <div key={i} style={{ color: textDark }}>{p.name}: {typeof p.value === "number" ? fmt(p.value) : p.value}{p.unit || ""}</div>)}
    </div>
  );
};

function Metric({ value, label, sub }) {
  return (
    <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem" }}>
      <div style={{ fontSize: "13px", color: textMid }}>{label}</div>
      <div style={{ fontSize: "24px", fontWeight: 600, fontFamily: "'JetBrains Mono', monospace", color: navy, marginTop: "4px" }}>{value}</div>
      {sub && <div style={{ fontSize: "12px", color: textLight, marginTop: "4px" }}>{sub}</div>}
    </div>
  );
}

function ExBlock({ title, items }) {
  const [open, setOpen] = useState(false);
  return (
    <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", overflow: "hidden", marginBottom: "12px" }}>
      <button onClick={() => setOpen(!open)} style={{ width: "100%", display: "flex", alignItems: "center", padding: "12px 16px", border: "none", background: paleNavy, cursor: "pointer", textAlign: "left", gap: "8px" }}>
        <span style={{ flex: 1, fontSize: "13px", fontWeight: 600, color: navy }}>{title}</span>
        <span style={{ fontSize: "12px", color: textLight }}>{items.length} esempi</span>
        <span style={{ color: textLight, transform: open ? "rotate(180deg)" : "rotate(0)", transition: "transform 0.2s" }}>▾</span>
      </button>
      {open && <div style={{ padding: "8px 16px 16px", background: white }}>
        {items.map((ex, i) => (
          <div key={i} style={{ padding: "8px 0", borderTop: i > 0 ? `1px solid ${paleNavy}` : "none", fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
            <span style={{ fontWeight: 600, color: navy }}>{ex.tag}:</span> {ex.text}
          </div>
        ))}
      </div>}
    </div>
  );
}

function TabButton({ active, color, children, onClick }) {
  return (
    <button onClick={onClick} style={{
      padding: "10px 20px", border: `1px solid ${active ? color : paleNavy}`,
      borderRadius: "8px", cursor: "pointer", fontSize: "13px", fontWeight: active ? 600 : 400,
      color: active ? white : textMid, background: active ? color : white,
      transition: "all 0.2s", whiteSpace: "nowrap",
    }}>{children}</button>
  );
}

// ═══ INTENT DATA ═══
const intents = [
  { name: "Assistenza tecnica dispositivo", full: 4700, partial: 4000, none: 2500, tot: 11200 },
  { name: "Stato ordine/spedizione", full: 3000, partial: 1100, none: 2300, tot: 6400 },
  { name: "Rinnovo contratto manutenzione", full: 2100, partial: 1000, none: 1400, tot: 4500 },
  { name: "Info prodotto/configurazione", full: 2500, partial: 500, none: 1100, tot: 4100 },
  { name: "Assistenza software gestionale", full: 1300, partial: 1300, none: 1300, tot: 3900 },
  { name: "Richiesta intervento on-site", full: 1700, partial: 800, none: 1000, tot: 3500 },
  { name: "Ordine consumabili/toner", full: 1500, partial: 700, none: 300, tot: 2500 },
  { name: "Modifica/recesso contratto", full: 600, partial: 500, none: 800, tot: 1900 },
  { name: "Info fatturazione/pagamento", full: 900, partial: 400, none: 500, tot: 1800 },
  { name: "Attivazione nuovo servizio", full: 400, partial: 700, none: 500, tot: 1600 },
].map(i => ({ ...i, pctFull: Math.round((i.full / i.tot) * 100), pctPartial: Math.round((i.partial / i.tot) * 100), pctNone: Math.round((i.none / i.tot) * 100) })).sort((a, b) => b.pctFull - a.pctFull);

const prodotti = [
  { name: "Multifunzione A3 e-STUDIO", v: 1500 }, { name: "Stampante laser A4", v: 1400 }, { name: "Software DocuWorks", v: 1100 },
  { name: "Sistema POS retail", v: 1100 }, { name: "Scanner documenti", v: 1000 }, { name: "Plotter CAD", v: 900 },
  { name: "MFP colore A4", v: 900 }, { name: "Soluzione cloud documentale", v: 800 },
];

// Deep-dive data: gestite interamente
const cat100intents = [
  { name: "Assistenza tecnica", v: 4700 }, { name: "Stato ordine", v: 3000 },
  { name: "Info prodotto", v: 2500 }, { name: "Rinnovo contratto", v: 2100 },
  { name: "Richiesta intervento", v: 1700 }, { name: "Ordine consumabili", v: 1500 },
  { name: "Software gestionale", v: 1300 }, { name: "Fatturazione", v: 900 },
];
const cat100products = [
  { name: "Multifunzione A3 e-STUDIO", v: 1500 }, { name: "Stampante laser A4", v: 1400 },
  { name: "Software DocuWorks", v: 1100 }, { name: "Sistema POS retail", v: 1100 },
  { name: "Scanner documenti", v: 1000 }, { name: "Plotter CAD", v: 900 },
  { name: "Radiografia torace", v: 800 }, { name: "MFP colore A4", v: 800 },
];

// Deep-dive: transfer post risposta
const cat50intents = [
  { name: "Assistenza tecnica", v: 3100 }, { name: "Software gestionale", v: 900 },
  { name: "Stato ordine", v: 700 }, { name: "Rinnovo contratto", v: 600 },
  { name: "Richiesta intervento", v: 500 }, { name: "Modifica contratto", v: 400 },
  { name: "Attivazione servizio", v: 300 }, { name: "Info prodotto", v: 300 },
  { name: "Ordine consumabili", v: 300 }, { name: "Fatturazione", v: 300 },
];
const cat50products = [
  { name: "Multifunzione A3+", v: 1100 }, { name: "Sistema POS avanzato", v: 800 },
  { name: "Server di stampa", v: 600 }, { name: "Scanner A0", v: 500 },
  { name: "Stampante etichette", v: 500 }, { name: "Software ERP", v: 400 },
  { name: "Dispositivo backup", v: 300 },
];

// Deep-dive: transfer immediato
const catImmIntents = [
  { name: "Op. senza motivo", v: 2600 }, { name: "Assistenza tecnica urgente", v: 2200 },
  { name: "Offerta commerciale", v: 2100 }, { name: "Tecnico dedicato", v: 1300 },
  { name: "Disdetta contratto", v: 1200 }, { name: "Info filiale/area", v: 1000 },
  { name: "Stato intervento", v: 1000 }, { name: "Commerciale dedicato", v: 900 },
];

// KB miss
const catKBintents = [
  { name: "Assistenza tecnica", v: 500 }, { name: "Attivazione servizio", v: 400 },
  { name: "Ordine consumabili", v: 300 }, { name: "Stato ordine", v: 300 },
  { name: "Rinnovo contratto", v: 200 }, { name: "Stato intervento", v: 100 },
];
const catKBproducts = [
  { name: "Software gestionale", v: 400 }, { name: "Multifunzione A3", v: 200 },
  { name: "Sistema POS", v: 100 }, { name: "Scanner documenti", v: 100 },
  { name: "Plotter CAD", v: 100 }, { name: "Stampante laser", v: 100 },
];

// ═══ DATI CATEGORIZZAZIONE GEDOC ═══
const midBlue = "#4a7ab0";

const catGEDOCL1 = [
  { id: "GDF", label: "Gestione Documentale", color: navy, count: 9200, pct: 49.1, desc: "Documenti, fascicoli, visibilità e assegnazione" },
  { id: "PFC", label: "Protocollazione e Conformità", color: orange, count: 6100, pct: 32.5, desc: "Protocollazione, firma digitale, normativa" },
  { id: "RUS", label: "Ruoli, Utenti e Supporto", color: midBlue, count: 3442, pct: 18.4, desc: "Ruoli, servizi integrati, assistenza tecnica" },
];

const catGEDOCL2 = {
  GDF: [
    { id: "GDF-DOC", label: "Gestione Documenti", count: 3800 },
    { id: "GDF-FAS", label: "Fascicoli", count: 3300 },
    { id: "GDF-VIS", label: "Visibilità e Assegnazione", count: 2100 },
  ],
  PFC: [
    { id: "PFC-PRO", label: "Protocollazione", count: 2800 },
    { id: "PFC-FIR", label: "Firma Digitale", count: 1900 },
    { id: "PFC-NOR", label: "Conformità Normativa", count: 1400 },
  ],
  RUS: [
    { id: "RUS-RUO", label: "Ruoli e Permessi", count: 1500 },
    { id: "RUS-SRV", label: "Servizi Integrati", count: 1100 },
    { id: "RUS-ASS", label: "Assistenza Tecnica", count: 842 },
  ],
};

const catGEDOCL3 = {
  "GDF-DOC": [
    { id: "GDF-DOC-CRE", label: "Creazione documento", count: 1400 },
    { id: "GDF-DOC-RIC", label: "Ricerca documento", count: 1200 },
    { id: "GDF-DOC-MOD", label: "Modifica e metadati", count: 1200 },
  ],
  "GDF-FAS": [
    { id: "GDF-FAS-GES", label: "Gestione fascicolo", count: 1300 },
    { id: "GDF-FAS-CRE", label: "Creazione fascicolo", count: 1100 },
    { id: "GDF-FAS-RIC", label: "Ricerca fascicolo", count: 900 },
  ],
  "GDF-VIS": [
    { id: "GDF-VIS-DOC", label: "Visibilità documenti", count: 800 },
    { id: "GDF-VIS-FAS", label: "Visibilità fascicoli", count: 700 },
    { id: "GDF-VIS-ASS", label: "Assegnazione e code", count: 600 },
  ],
  "PFC-PRO": [
    { id: "PFC-PRO-ENT", label: "Protocollo in entrata", count: 950 },
    { id: "PFC-PRO-USC", label: "Protocollo in uscita", count: 900 },
    { id: "PFC-PRO-INT", label: "Protocollo interno", count: 600 },
    { id: "PFC-PRO-ANN", label: "Annullamento protocollo", count: 350 },
  ],
  "PFC-FIR": [
    { id: "PFC-FIR-PDF", label: "Firma PAdES (PDF)", count: 700 },
    { id: "PFC-FIR-P7M", label: "Firma CAdES (p7m)", count: 650 },
    { id: "PFC-FIR-LIB", label: "Libro Firme", count: 550 },
  ],
  "PFC-NOR": [
    { id: "PFC-NOR-DOC", label: "Documenti informatici", count: 500 },
    { id: "PFC-NOR-CON", label: "Conservazione digitale", count: 500 },
    { id: "PFC-NOR-COM", label: "Comunicazioni PA", count: 400 },
  ],
  "RUS-RUO": [
    { id: "RUS-RUO-SPE", label: "Ruoli specifici", count: 600 },
    { id: "RUS-RUO-GES", label: "Gestione ruoli", count: 500 },
    { id: "RUS-RUO-AMM", label: "Amministrazione", count: 400 },
  ],
  "RUS-SRV": [
    { id: "RUS-SRV-TIP", label: "Tipologie servizi", count: 600 },
    { id: "RUS-SRV-RIC", label: "Ricerca integrata", count: 500 },
  ],
  "RUS-ASS": [
    { id: "RUS-ASS-RIS", label: "Risorse e link", count: 320 },
    { id: "RUS-ASS-TEC", label: "Problemi tecnici", count: 280 },
    { id: "RUS-ASS-INF", label: "InfoCamere", count: 242 },
  ],
};

const catGEDOCL4 = {
  "GDF-DOC-CRE": [
    { label: "Documento in entrata", count: 520 },
    { label: "Documento in uscita", count: 480 },
    { label: "Documento interno", count: 280 },
    { label: "Da PEC / email", count: 120 },
  ],
  "GDF-DOC-RIC": [
    { label: "Ricerca semplice", count: 400 },
    { label: "Ricerca avanzata", count: 500 },
    { label: "Per protocollo / data", count: 300 },
  ],
  "GDF-DOC-MOD": [
    { label: "Modifica metadati", count: 450 },
    { label: "Modifica destinatario", count: 380 },
    { label: "Allegati e peso massimo", count: 370 },
  ],
  "GDF-FAS-CRE": [
    { label: "Fascicolo procedimentale", count: 400 },
    { label: "Fascicolo facile da ricercare", count: 380 },
    { label: "Sottofascicolo", count: 200 },
    { label: "Da gestione fascicoli", count: 120 },
  ],
  "GDF-FAS-GES": [
    { label: "Inserimento documenti", count: 450 },
    { label: "Spostamento documenti", count: 380 },
    { label: "Chiusura fascicolo", count: 320 },
    { label: "Chiusura massiva fascicoli", count: 150 },
  ],
  "GDF-FAS-RIC": [
    { label: "Ricerca per ID", count: 320 },
    { label: "Ricerca avanzata fascicolo", count: 380 },
    { label: "Per titolario / archivio", count: 200 },
  ],
  "GDF-VIS-DOC": [
    { label: "Visibilità riservata", count: 320 },
    { label: "Visibilità pubblica", count: 250 },
    { label: "Estensione visibilità utenti", count: 230 },
  ],
  "GDF-VIS-FAS": [
    { label: "Livelli visibilità fascicolo", count: 280 },
    { label: "Visibilità gerarchica", count: 240 },
    { label: "Estensione a uffici / utenti", count: 180 },
  ],
  "GDF-VIS-ASS": [
    { label: "Assegnazione documento", count: 240 },
    { label: "Riassegnazione (utente assente)", count: 200 },
    { label: "Code di lavoro", count: 160 },
  ],
  "PFC-PRO-ENT": [
    { label: "Acquisizione e compilazione scheda", count: 380 },
    { label: "Assegnazione e code", count: 300 },
    { label: "Allegati entrata", count: 270 },
  ],
  "PFC-PRO-USC": [
    { label: "Creazione e firma documento", count: 350 },
    { label: "Spedizione / invio", count: 330 },
    { label: "Allegati uscita", count: 220 },
  ],
  "PFC-PRO-INT": [
    { label: "Documento interno", count: 260 },
    { label: "Contributo interno", count: 200 },
    { label: "Protocollazione interna", count: 140 },
  ],
  "PFC-PRO-ANN": [
    { label: "Annullamento con note", count: 160 },
    { label: "Verifica stato protocollo", count: 120 },
    { label: "Coda spedizione / registro", count: 70 },
  ],
  "PFC-FIR-PDF": [
    { label: "Firma singola", count: 300 },
    { label: "Firma massiva per tipologia", count: 250 },
    { label: "Errore Acrobat Reader", count: 150 },
  ],
  "PFC-FIR-P7M": [
    { label: "Installazione ASOL", count: 280 },
    { label: "Firma remota", count: 220 },
    { label: "Differenza PAdES vs CAdES", count: 150 },
  ],
  "PFC-FIR-LIB": [
    { label: "Libro firme web", count: 200 },
    { label: "Libro firme app", count: 180 },
    { label: "Rifiuto firma / invio alla firma", count: 170 },
  ],
  "PFC-NOR-DOC": [
    { label: "Formazione documenti informatici", count: 180 },
    { label: "Duplicati informatici", count: 170 },
    { label: "Copie informatiche / analogiche", count: 150 },
  ],
  "PFC-NOR-CON": [
    { label: "Conservazione digitale", count: 200 },
    { label: "Trasferimento sistema conservazione", count: 180 },
    { label: "Formati accettati / manuale gestione", count: 120 },
  ],
  "PFC-NOR-COM": [
    { label: "Comunicazione tra PA", count: 160 },
    { label: "Trasmissione documenti PA", count: 140 },
    { label: "Segnatura di protocollo", count: 100 },
  ],
  "RUS-RUO-SPE": [
    { label: "Firmatario procedimento", count: 120 },
    { label: "Responsabile ufficio / protocollo", count: 150 },
    { label: "Protocollatore / Protocollatore entrata", count: 180 },
    { label: "Operatore generico", count: 90 },
    { label: "Approvatore / Firmatario conformità", count: 60 },
  ],
  "RUS-RUO-GES": [
    { label: "Assegnazione ruolo in ISEC", count: 220 },
    { label: "Cambio ruolo utente", count: 160 },
    { label: "Modifica ruoli negli uffici", count: 120 },
  ],
  "RUS-RUO-AMM": [
    { label: "Configurazione email / PEC", count: 170 },
    { label: "Amministratore Privacy", count: 140 },
    { label: "Ricerca come amministratore", count: 90 },
  ],
  "RUS-SRV-TIP": [
    { label: "Fatture elettroniche", count: 140 },
    { label: "Accertamenti e sanzioni", count: 130 },
    { label: "Atti di liquidazione contabilità", count: 110 },
    { label: "Ordinativi bancari / registri protesti", count: 100 },
    { label: "Ordini di contabilità", count: 120 },
  ],
  "RUS-SRV-RIC": [
    { label: "Filtro servizio integrato", count: 200 },
    { label: "Statistiche camerali da Gedoc", count: 180 },
    { label: "Funzione Ricerca Tutti / ISEC", count: 120 },
  ],
  "RUS-ASS-RIS": [
    { label: "Link Gedoc / manuale utente", count: 140 },
    { label: "AS20 assistenza / email assistenza", count: 110 },
    { label: "Progidi e browser legacy", count: 70 },
  ],
  "RUS-ASS-TEC": [
    { label: "Conversione documenti / stampigliatura", count: 120 },
    { label: "Errori firma / sistema", count: 100 },
    { label: "Browser e problemi di accesso", count: 60 },
  ],
  "RUS-ASS-INF": [
    { label: "Cos'è InfoCamere / link Gedoc", count: 100 },
    { label: "Ruoli ISEC e corrispondenza", count: 90 },
    { label: "Password e accesso sistema", count: 52 },
  ],
};

const topL3catData = Object.entries(catGEDOCL3).flatMap(([l2id, items]) => {
  const l1 = catGEDOCL1.find(x => catGEDOCL2[x.id]?.some(l => l.id === l2id));
  return items.map(item => ({ ...item, l1Color: l1?.color || navy }));
}).sort((a, b) => b.count - a.count).slice(0, 12);

// ═══ SCHEDA OPERATORE COMPONENT ═══
function SchedaOperatore() {
  const [step, setStep] = useState(0);
  const [sel, setSel] = useState({ l1: null, l2: null, l3: null, l4: null });

  const reset = () => { setStep(0); setSel({ l1: null, l2: null, l3: null, l4: null }); };
  const currentColor = sel.l1 ? (catGEDOCL1.find(x => x.id === sel.l1)?.color || navy) : navy;

  const getOptions = () => {
    if (step === 0) return catGEDOCL1.map(x => ({ id: x.id, label: x.label, desc: x.desc, color: x.color }));
    if (step === 1) return (catGEDOCL2[sel.l1] || []).map(x => ({ id: x.id, label: x.label, color: currentColor }));
    if (step === 2) return (catGEDOCL3[sel.l2] || []).map(x => ({ id: x.id, label: x.label, color: currentColor }));
    if (step === 3) return (catGEDOCL4[sel.l3] || []).map((x, i) => ({ id: `l4-${i}`, label: x.label, color: currentColor }));
    return [];
  };

  const getLabel = (type, id) => {
    if (type === "l1") return catGEDOCL1.find(x => x.id === id)?.label || id;
    if (type === "l2") return Object.values(catGEDOCL2).flat().find(x => x.id === id)?.label || id;
    if (type === "l3") return Object.values(catGEDOCL3).flat().find(x => x.id === id)?.label || id;
    return id;
  };

  const select = (opt) => {
    if (step === 0) { setSel(s => ({ ...s, l1: opt.id })); setStep(1); }
    else if (step === 1) { setSel(s => ({ ...s, l2: opt.id })); setStep(2); }
    else if (step === 2) { setSel(s => ({ ...s, l3: opt.id })); setStep(3); }
    else if (step === 3) { setSel(s => ({ ...s, l4: opt.label })); setStep(4); }
  };

  const stepLabels = ["Macro-categoria", "Sotto-categoria", "Argomento", "Dettaglio"];
  const stepDescs = [
    "Seleziona il macro-argomento della conversazione",
    "Specifica la sotto-area tematica",
    "Identifica l'argomento specifico trattato",
    "Seleziona il dettaglio operativo finale",
  ];

  return (
    <div style={{ border: `2px solid ${currentColor}`, borderRadius: "12px", overflow: "hidden", transition: "border-color 0.3s" }}>
      <div style={{ background: currentColor, color: white, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", transition: "background 0.3s" }}>
        <div>
          <div style={{ fontSize: "13px", fontWeight: 600 }}>Scheda di Categorizzazione — Simulazione Operatore</div>
          <div style={{ fontSize: "11px", opacity: 0.7, marginTop: "2px" }}>Come un operatore classifica una conversazione al termine · 4 livelli · ~703 opzioni totali</div>
        </div>
        {step > 0 && (
          <button onClick={reset} style={{ background: "rgba(255,255,255,0.2)", border: "none", color: white, padding: "6px 14px", borderRadius: "6px", fontSize: "12px", cursor: "pointer", fontWeight: 600 }}>↺ Ricomincia</button>
        )}
      </div>
      {step < 4 && (
        <div style={{ display: "flex", background: `${currentColor}12`, borderBottom: `1px solid ${paleNavy}` }}>
          {stepLabels.map((label, i) => (
            <div key={i} style={{ flex: 1, padding: "8px 4px", textAlign: "center", fontSize: "10px", fontWeight: i <= step ? 600 : 400, color: i < step ? currentColor : i === step ? currentColor : textLight, borderBottom: i === step ? `2px solid ${currentColor}` : "2px solid transparent", fontFamily: "'JetBrains Mono', monospace", transition: "all 0.2s" }}>
              {i < step ? "✓ " : `${i + 1}. `}{label}
            </div>
          ))}
        </div>
      )}
      <div style={{ padding: "1.25rem", background: white }}>
        {step > 0 && (
          <div style={{ display: "flex", gap: "6px", flexWrap: "wrap", marginBottom: "14px", padding: "8px 14px", background: paleNavy, borderRadius: "8px", fontSize: "12px", alignItems: "center" }}>
            <span style={{ color: textLight, fontSize: "11px" }}>Percorso:</span>
            {sel.l1 && <span style={{ color: currentColor, fontWeight: 700 }}>{getLabel("l1", sel.l1)}</span>}
            {sel.l2 && <><span style={{ color: textLight }}>›</span><span style={{ color: currentColor }}>{getLabel("l2", sel.l2)}</span></>}
            {sel.l3 && <><span style={{ color: textLight }}>›</span><span style={{ color: currentColor }}>{getLabel("l3", sel.l3)}</span></>}
            {sel.l4 && <><span style={{ color: textLight }}>›</span><span style={{ color: currentColor, fontWeight: 600 }}>{sel.l4}</span></>}
          </div>
        )}
        {step < 4 ? (
          <div>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>{step + 1}° Livello — {stepLabels[step]}</div>
            <div style={{ fontSize: "12px", color: textMid, marginBottom: "14px" }}>{stepDescs[step]}</div>
            <div style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
              {getOptions().map((opt, i) => (
                <button key={i} onClick={() => select(opt)} style={{ width: "100%", textAlign: "left", padding: "11px 16px", border: `1px solid ${paleNavy}`, borderRadius: "8px", background: white, cursor: "pointer", fontSize: "13px", color: textDark, display: "flex", alignItems: "center", gap: "10px", borderLeft: `4px solid ${opt.color || currentColor}`, transition: "background 0.15s" }}
                  onMouseEnter={e => e.currentTarget.style.background = paleNavy}
                  onMouseLeave={e => e.currentTarget.style.background = white}>
                  <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", color: textLight, minWidth: "16px" }}>{i + 1}</span>
                  <span style={{ fontWeight: 500, flex: 1 }}>{opt.label}</span>
                  {opt.desc && <span style={{ fontSize: "11px", color: textLight, maxWidth: "200px", textAlign: "right", lineHeight: 1.3 }}>{opt.desc}</span>}
                  <span style={{ color: textLight, fontSize: "14px" }}>›</span>
                </button>
              ))}
            </div>
          </div>
        ) : (
          <div style={{ textAlign: "center", padding: "0.5rem 0" }}>
            <div style={{ fontSize: "28px", marginBottom: "8px" }}>✅</div>
            <div style={{ fontSize: "15px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Scheda completata</div>
            <div style={{ fontSize: "13px", color: textMid, marginBottom: "16px" }}>La conversazione è stata categorizzata con 4 livelli di dettaglio.</div>
            <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem", textAlign: "left", marginBottom: "16px" }}>
              <div style={{ fontSize: "10px", color: textLight, marginBottom: "10px", letterSpacing: "0.8px", fontFamily: "'JetBrains Mono', monospace" }}>CATEGORIZZAZIONE COMPLETATA</div>
              {[
                { level: "L1 · Macro-categoria", value: getLabel("l1", sel.l1), color: currentColor },
                { level: "L2 · Sotto-categoria", value: getLabel("l2", sel.l2), color: currentColor },
                { level: "L3 · Argomento", value: getLabel("l3", sel.l3), color: currentColor },
                { level: "L4 · Dettaglio", value: sel.l4, color: currentColor },
              ].map((row, i) => (
                <div key={i} style={{ display: "flex", gap: "12px", padding: "8px 0", borderTop: i > 0 ? `1px solid #d0dce8` : "none", alignItems: "flex-start" }}>
                  <div style={{ fontSize: "10px", color: textLight, minWidth: "130px", paddingTop: "3px", fontFamily: "'JetBrains Mono', monospace", letterSpacing: "0.3px" }}>{row.level}</div>
                  <div style={{ fontSize: "13px", fontWeight: 600, color: row.color, lineHeight: 1.4 }}>{row.value}</div>
                </div>
              ))}
            </div>
            <button onClick={reset} style={{ padding: "10px 28px", background: currentColor, border: "none", borderRadius: "8px", color: white, fontSize: "13px", fontWeight: 600, cursor: "pointer" }}>↺ Nuova simulazione</button>
          </div>
        )}
      </div>
    </div>
  );
}

// ═══ CATEGORIZZAZIONE SECTION ═══
function CategorizzazioneSection() {
  const [selL1, setSelL1] = useState(null);
  const [selL2, setSelL2] = useState(null);

  const activeL1 = selL1 ? catGEDOCL1.find(x => x.id === selL1) : null;
  const l2Items = selL1 ? catGEDOCL2[selL1] : Object.values(catGEDOCL2).flat();
  const l3Items = selL2
    ? (catGEDOCL3[selL2] || [])
    : selL1
      ? (catGEDOCL2[selL1] || []).flatMap(l2 => catGEDOCL3[l2.id] || [])
      : [];
  const l4Items = selL2 ? (catGEDOCL4[selL2] || []) : [];

  return (
    <div style={{ marginBottom: "3rem" }}>
      <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>8. Analisi categorizzazione conversazioni — simulazione operatore</h2>
      <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.5rem" }}>
        Al termine di ogni conversazione, un operatore compila una <strong>scheda di categorizzazione</strong> strutturata su 4 livelli gerarchici — dalla macro-categoria al dettaglio operativo — scegliendo tra triplette e quadruplette di opzioni. L'albero complessivo conta <strong>3 macro-categorie</strong> che si articolano in <strong>~703 opzioni totali</strong>. I dati sottostanti simulano la distribuzione che emergerebbe dall'analisi delle {fmt(T)} conversazioni GEDOC.
      </p>

      {/* L1: 3 Macro-categorie */}
      <div style={{ marginBottom: "1.5rem" }}>
        <div style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", color: textLight, letterSpacing: "0.8px", marginBottom: "10px" }}>LIVELLO 1 — MACRO-CATEGORIE · clicca una carta per esplorare il dettaglio</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "12px" }}>
          {catGEDOCL1.map(cat => (
            <button key={cat.id} onClick={() => { setSelL1(selL1 === cat.id ? null : cat.id); setSelL2(null); }} style={{ textAlign: "left", padding: "1.25rem", border: `2px solid ${selL1 === cat.id ? cat.color : paleNavy}`, borderRadius: "12px", background: selL1 === cat.id ? cat.color + "10" : white, cursor: "pointer", transition: "all 0.2s" }}>
              <div style={{ fontSize: "24px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: cat.color }}>{fmt(cat.count)}</div>
              <div style={{ fontSize: "13px", fontWeight: 600, color: selL1 === cat.id ? cat.color : navy, margin: "6px 0 4px", lineHeight: 1.3 }}>{cat.label}</div>
              <div style={{ fontSize: "11px", color: textLight, lineHeight: 1.4, marginBottom: "10px" }}>{cat.desc}</div>
              <div style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                <div style={{ flex: 1, height: "6px", background: paleNavy, borderRadius: "3px" }}>
                  <div style={{ height: "100%", width: cat.pct + "%", background: cat.color, borderRadius: "3px" }} />
                </div>
                <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "12px", fontWeight: 700, color: cat.color }}>{cat.pct}%</span>
              </div>
            </button>
          ))}
        </div>
        {selL1 && <div style={{ fontSize: "11px", color: textLight, textAlign: "center", padding: "6px 0 0" }}>Visualizzando: <strong style={{ color: activeL1?.color }}>{activeL1?.label}</strong> — clicca nuovamente per deselezionare</div>}
      </div>

      {/* L2 chart interattivo */}
      <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem" }}>
        <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>
          {selL1 ? `Livello 2 — ${activeL1?.label}` : "Livello 2 — Tutte le sotto-categorie"}
        </div>
        <div style={{ fontSize: "12px", color: textMid, marginBottom: "14px" }}>
          {selL1 ? "Clicca una sotto-categoria per vedere Livello 3 e Livello 4" : "Seleziona una macro-categoria (sopra) per filtrare"}
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
          {l2Items.map(item => {
            const parentL1 = catGEDOCL1.find(x => catGEDOCL2[x.id]?.some(l => l.id === item.id));
            const barColor = selL1 ? (activeL1?.color || navy) : (parentL1?.color || navy);
            const maxCount = Math.max(...l2Items.map(x => x.count));
            const isSelected = selL2 === item.id;
            return (
              <button key={item.id} onClick={() => setSelL2(isSelected ? null : item.id)} style={{ display: "flex", alignItems: "center", gap: "10px", padding: "8px 12px", border: `1px solid ${isSelected ? barColor : paleNavy}`, borderRadius: "8px", background: isSelected ? barColor + "12" : white, cursor: "pointer", textAlign: "left", transition: "all 0.2s" }}>
                <div style={{ fontSize: "12px", fontWeight: isSelected ? 700 : 600, color: isSelected ? barColor : navy, minWidth: "190px" }}>{item.label}</div>
                <div style={{ flex: 1, height: "10px", background: paleNavy, borderRadius: "5px" }}>
                  <div style={{ height: "100%", width: (item.count / maxCount * 100) + "%", background: isSelected ? barColor : barColor + "70", borderRadius: "5px", transition: "width 0.3s" }} />
                </div>
                <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "12px", color: isSelected ? barColor : textMid, minWidth: "52px", textAlign: "right", fontWeight: isSelected ? 700 : 400 }}>{fmt(item.count)}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* L3 & L4 drill-down */}
      {(l3Items.length > 0 || l4Items.length > 0) && (
        <div style={{ display: "grid", gridTemplateColumns: l4Items.length > 0 ? "1fr 1fr" : "1fr", gap: "12px", marginBottom: "1.5rem" }}>
          {l3Items.length > 0 && (
            <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem" }}>
              <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Livello 3 — Argomenti specifici</div>
              {l3Items.map(item => {
                const parentL1 = selL2
                  ? catGEDOCL1.find(x => catGEDOCL2[x.id]?.some(l => catGEDOCL3[l.id]?.some(l3 => l3.id === item.id)))
                  : activeL1;
                const barColor = parentL1?.color || navy;
                const maxCount = Math.max(...l3Items.map(x => x.count));
                return (
                  <div key={item.id} style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px" }}>
                    <div style={{ fontSize: "12px", color: textDark, minWidth: "155px", lineHeight: 1.3 }}>{item.label}</div>
                    <div style={{ flex: 1, height: "8px", background: paleNavy, borderRadius: "4px" }}>
                      <div style={{ height: "100%", width: (item.count / maxCount * 100) + "%", background: barColor, borderRadius: "4px" }} />
                    </div>
                    <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", color: textMid, minWidth: "44px", textAlign: "right" }}>{fmt(item.count)}</span>
                  </div>
                );
              })}
            </div>
          )}
          {l4Items.length > 0 && (
            <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem" }}>
              <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Livello 4 — Dettagli operativi</div>
              {l4Items.map((item, i) => {
                const barColor = selL2 ? (catGEDOCL1.find(x => catGEDOCL2[x.id]?.some(l => l.id === selL2))?.color || navy) : navy;
                const maxCount = Math.max(...l4Items.map(x => x.count));
                return (
                  <div key={i} style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px" }}>
                    <div style={{ fontSize: "11px", color: textDark, minWidth: "160px", lineHeight: 1.3 }}>{item.label}</div>
                    <div style={{ flex: 1, height: "8px", background: paleNavy, borderRadius: "4px" }}>
                      <div style={{ height: "100%", width: (item.count / maxCount * 100) + "%", background: barColor + "90", borderRadius: "4px" }} />
                    </div>
                    <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", color: textMid, minWidth: "40px", textAlign: "right" }}>{fmt(item.count)}</span>
                  </div>
                );
              })}
              <div style={{ marginTop: "10px", padding: "8px 10px", background: paleNavy, borderRadius: "6px", fontSize: "11px", color: textLight, fontStyle: "italic" }}>
                ↳ Ogni nodo L4 si articola in 3–5 opzioni specifiche (L5), contribuendo al totale di ~703 scelte nell'albero.
              </div>
            </div>
          )}
        </div>
      )}

      {/* Struttura albero complessiva */}
      <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem", background: paleNavy }}>
        <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Struttura complessiva dell'albero di categorizzazione</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: "8px" }}>
          {[
            { level: "L1", label: "Macro-categorie", count: 3, color: navy, note: "Tripletta fissa" },
            { level: "L2", label: "Sotto-categorie", count: 9, color: orange, note: "3 per macro" },
            { level: "L3", label: "Argomenti", count: 28, color: midBlue, note: "3–4 per L2" },
            { level: "L4", label: "Dettagli", count: 93, color: "#2a6a5a", note: "3–5 per L3" },
            { level: "L5", label: "Opzioni specifiche", count: "~570", color: "#7a4a9a", note: "3–5 per L4" },
          ].map((row, i) => (
            <div key={i} style={{ background: white, borderRadius: "10px", padding: "14px", borderTop: `3px solid ${row.color}`, textAlign: "center" }}>
              <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", fontWeight: 700, color: row.color, marginBottom: "4px" }}>{row.level}</div>
              <div style={{ fontSize: "22px", fontWeight: 700, color: row.color, fontFamily: "'JetBrains Mono', monospace" }}>{row.count}</div>
              <div style={{ fontSize: "11px", fontWeight: 600, color: navy, margin: "4px 0 2px", lineHeight: 1.3 }}>{row.label}</div>
              <div style={{ fontSize: "10px", color: textLight }}>{row.note}</div>
            </div>
          ))}
        </div>
        <div style={{ marginTop: "14px", fontSize: "12px", color: textMid, textAlign: "center" }}>
          Totale opzioni nell'albero: <strong style={{ color: navy }}>~703</strong> — ogni conversazione segue un percorso univoco L1 → L2 → L3 → L4 → L5
        </div>
      </div>

      {/* Scheda Operatore Demo */}
      <div style={{ marginBottom: "1.5rem" }}>
        <div style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", color: textLight, letterSpacing: "0.8px", marginBottom: "10px" }}>SIMULAZIONE INTERATTIVA — SCHEDA DI CATEGORIZZAZIONE OPERATORE</div>
        <SchedaOperatore />
      </div>

      {/* Top L3 bar chart */}
      <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem" }}>
        <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Top argomenti (Livello 3) — volumi simulati</div>
        <div style={{ fontSize: "12px", color: textMid, marginBottom: "14px" }}>I 12 argomenti di terzo livello con più conversazioni associate, colorati per macro-categoria</div>
        <ResponsiveContainer width="100%" height={340}>
          <BarChart data={topL3catData} layout="vertical" margin={{ left: 10, right: 16 }}>
            <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
            <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
            <YAxis type="category" dataKey="label" tick={{ fill: textDark, fontSize: 11 }} width={185} axisLine={false} tickLine={false} />
            <Tooltip content={<CT />} />
            <Bar dataKey="count" name="Conversazioni" radius={[0, 4, 4, 0]} barSize={16}>
              {topL3catData.map((entry, index) => (
                <Cell key={`cell-${index}`} fill={entry.l1Color} />
              ))}
            </Bar>
          </BarChart>
        </ResponsiveContainer>
        <div style={{ display: "flex", gap: "16px", marginTop: "12px", justifyContent: "center", flexWrap: "wrap" }}>
          {catGEDOCL1.map(c => (
            <div key={c.id} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
              <div style={{ width: 10, height: 10, borderRadius: "2px", background: c.color }} />
              <span style={{ fontSize: "12px", color: textMid }}>{c.label}</span>
            </div>
          ))}
        </div>
      </div>

      {/* Insight box */}
      <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.7, borderLeft: `4px solid ${navy}` }}>
        <strong>Il 49,1% delle conversazioni ricade nella Gestione Documentale</strong>, con creazione/ricerca di documenti e gestione fascicoli come argomenti dominanti. La Protocollazione e Conformità pesa il 32,5%, concentrata su protocollo in entrata/uscita e firma digitale (PAdES e CAdES). Il restante 18,4% riguarda Ruoli e Supporto tecnico. <strong>L'albero a 5 livelli con ~703 opzioni</strong> consente di identificare con precisione le micro-aree dove il voicebot può essere migliorato — ad esempio, "Fascicolo facile da ricercare" e "Firma massiva per tipologia" emergono come topic frequenti con bassa gestione autonoma del bot.
      </div>
    </div>
  );
}

// ═══ AI CHAT COMPONENT ═══
function AiChat() {
  const [isOpen, setIsOpen] = useState(false);
  const [apiKey, setApiKey] = useState("");
  const [keySet, setKeySet] = useState(false);
  const [xlsData, setXlsData] = useState(null);
  const [xlsName, setXlsName] = useState("");
  const [messages, setMessages] = useState([]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [showPrompt, setShowPrompt] = useState(false);
  const [systemPrompt, setSystemPrompt] = useState(`Sei un analista esperto di voicebot per un progetto di customer care B2B (fornitura servizi aziendali, dispositivi e soluzioni per la gestione documentale, stampa e retail). Analizzi i dati delle conversazioni del voicebot per fornire insight utili al team commerciale, tecnico e alla direzione.

REGOLE DI RISPOSTA:
- Rispondi SEMPRE in italiano naturale, con frasi complete e leggibili.
- MAI mostrare dati grezzi, campi tecnici, pipe "|" o formati CSV. Rielabora tutto in linguaggio naturale.
- Quando descrivi conversazioni specifiche, racconta cosa è successo come lo racconteresti a un collega: "Il cliente ha chiesto X, il bot ha risposto Y, poi è successo Z."
- Quando dai numeri aggregati, presentali in modo chiaro con una lista ordinata e leggibile.
- Se la domanda chiede esempi specifici, descrivi 3-5 casi concreti in linguaggio naturale, spiegando cosa ha chiesto il cliente, come ha risposto il bot, e come si è conclusa la conversazione.
- Se i dati non contengono l'informazione richiesta, dillo chiaramente.
- Non inventare mai dati non presenti nel contesto.

GLOSSARIO:
- GESTITA_BOT_RISOLTA = conversazione gestita con successo dal bot, senza operatore
- GESTITA_BOT_CHIUSA = il bot ha interagito, il cliente ha chiuso senza chiedere operatore
- TRANSFER_IMMEDIATO = operatore chiesto al primo turno senza interazione col bot
- TRANSFER_POST_RISPOSTA = il bot ha risposto, il cliente ha comunque chiesto l'operatore
- TRANSFER_KB_MISS = il bot ha capito la domanda ma non aveva l'informazione
- TRANSFER_INCOMPRENSIONI = il bot non ha capito cosa diceva il cliente
- ABBANDONO = conversazione vuota o interrotta subito
- bot_ha_risposto = il bot ha fornito almeno una risposta informativa
- risposta_pertinente = la risposta del bot era attinente alla domanda
- num_incomprensioni = quante volte il bot non ha capito il cliente
- num_kb_miss = quante volte il bot non ha trovato l'informazione
- prodotto_menzionato = dispositivo, software o servizio aziendale menzionato dal cliente`);
  const chatEnd = useRef(null);
  const fileRef = useRef(null);

  useEffect(() => { chatEnd.current?.scrollIntoView({ behavior: "smooth" }); }, [messages]);

  const parseExcel = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws);
      setXlsData(rows);
      setXlsName(file.name);
      setMessages(prev => [...prev, { role: "system", text: `File caricato: ${file.name} — ${rows.length} righe. Puoi fare domande sui dati.` }]);
    };
    reader.readAsArrayBuffer(file);
  };

  const buildContext = (question) => {
    if (!xlsData) return "";
    const q = question.toLowerCase();

    const count = (arr, key) => {
      const c = {};
      arr.forEach(r => { const v = r[key]; if (v && v !== "NaN" && String(v).trim()) { const k = String(v).trim(); c[k] = (c[k] || 0) + 1; } });
      return Object.entries(c).sort((a, b) => b[1] - a[1]);
    };

    const esitoCount = count(xlsData, "esito");
    const intentCount = count(xlsData, "intent_principale");
    const prodottoCount = count(xlsData, "prodotto_menzionato");
    const motivoCount = count(xlsData.filter(r => r.motivo_trasferimento), "motivo_trasferimento");

    const botRisposte = xlsData.filter(r => r.bot_ha_risposto === 1 || r.bot_ha_risposto === true).length;
    const pertinenti = xlsData.filter(r => r.risposta_pertinente === 1 || r.risposta_pertinente === true).length;
    const nonPertinenti = xlsData.filter(r => r.risposta_pertinente === 0 || r.risposta_pertinente === false).length;
    const totIncompr = xlsData.filter(r => r.num_incomprensioni > 0).length;
    const totKbMiss = xlsData.filter(r => r.num_kb_miss > 0).length;

    const esitiList = ["GESTITA_BOT_RISOLTA","GESTITA_BOT_CHIUSA","TRANSFER_POST_RISPOSTA","TRANSFER_IMMEDIATO","TRANSFER_KB_MISS","TRANSFER_INCOMPRENSIONI","ABBANDONO"];
    const perEsito = esitiList.map(e => {
      const sub = xlsData.filter(r => r.esito === e);
      return `${e} (${sub.length}): top prodotti=[${count(sub,"prodotto_menzionato").slice(0,5).map(([k,v])=>`${k}:${v}`).join(", ")}], top intent=[${count(sub,"intent_principale").slice(0,5).map(([k,v])=>`${k}:${v}`).join(", ")}]`;
    });

    let summary = `RIEPILOGO COMPLETO DATASET (${xlsData.length} conversazioni customer care B2B):

Esiti: ${esitoCount.map(([k,v])=>`${k}:${v}`).join(", ")}

Intent principali: ${intentCount.slice(0,15).map(([k,v])=>`${k}:${v}`).join(", ")}

Prodotti più menzionati (top 20): ${prodottoCount.slice(0,20).map(([k,v])=>`${k}:${v}`).join(", ")}

Motivi trasferimento: ${motivoCount.map(([k,v])=>`${k}:${v}`).join(", ")}

Bot ha risposto: ${botRisposte}/${xlsData.length} (${(botRisposte/xlsData.length*100).toFixed(1)}%)
Risposte pertinenti: ${pertinenti}, Non pertinenti: ${nonPertinenti}
Conversazioni con incomprensioni: ${totIncompr}
Conversazioni con KB miss: ${totKbMiss}

Dettaglio per esito:
${perEsito.join("\n")}`;

    let filtered = xlsData;
    const keywords = {
      "kb_miss": r => r.esito === "TRANSFER_KB_MISS" || r.num_kb_miss > 0,
      "kb miss": r => r.esito === "TRANSFER_KB_MISS" || r.num_kb_miss > 0,
      "knowledge base": r => r.esito === "TRANSFER_KB_MISS" || r.num_kb_miss > 0,
      "mancant": r => r.esito === "TRANSFER_KB_MISS" || r.num_kb_miss > 0,
      "incomprension": r => r.num_incomprensioni > 0 || r.esito === "TRANSFER_INCOMPRENSIONI",
      "non capito": r => r.num_incomprensioni > 0,
      "risolt": r => r.esito === "GESTITA_BOT_RISOLTA",
      "chiuse": r => r.esito === "GESTITA_BOT_CHIUSA",
      "gestite": r => r.esito === "GESTITA_BOT_RISOLTA" || r.esito === "GESTITA_BOT_CHIUSA",
      "trasferit": r => r.esito?.startsWith?.("TRANSFER"),
      "immediat": r => r.esito === "TRANSFER_IMMEDIATO",
      "post risposta": r => r.esito === "TRANSFER_POST_RISPOSTA",
      "operatore": r => r.intent_principale?.includes?.("operatore"),
      "abbandono": r => r.esito === "ABBANDONO",
      "stampant": r => String(r.prodotto_menzionato || "").toLowerCase().includes("stampant"),
      "multifunzion": r => String(r.prodotto_menzionato || "").toLowerCase().includes("multifunzion"),
      "mfp": r => String(r.prodotto_menzionato || "").toLowerCase().includes("mfp"),
      "toner": r => String(r.prodotto_menzionato || "").toLowerCase().includes("toner"),
      "docuworks": r => String(r.prodotto_menzionato || "").toLowerCase().includes("docuworks"),
      "software": r => String(r.prodotto_menzionato || "").toLowerCase().includes("software"),
      "pos": r => String(r.prodotto_menzionato || "").toLowerCase().includes("pos"),
      "scanner": r => String(r.prodotto_menzionato || "").toLowerCase().includes("scanner"),
      "contratt": r => r.intent_principale === "rinnovo_contratto" || r.intent_principale === "modifica_contratto",
      "ordine": r => r.intent_principale === "ordine_consumabili" || r.intent_principale === "stato_ordine",
      "assistenza": r => r.intent_principale === "assistenza_tecnica",
      "configurazion": r => r.intent_principale === "info_configurazione",
      "fatturazion": r => r.intent_principale === "info_fatturazione",
      "attivazion": r => r.intent_principale === "attivazione_servizio",
      "pertinent": r => r.risposta_pertinente === 1 || r.risposta_pertinente === 0,
    };

    let filterApplied = "nessuno (domanda generica)";
    for (const [kw, filterFn] of Object.entries(keywords)) {
      if (q.includes(kw)) {
        filtered = xlsData.filter(filterFn);
        filterApplied = `keyword "${kw}" → ${filtered.length} righe`;
        break;
      }
    }

    const maxRows = 100;
    const sample = filtered.length > maxRows ? filtered.slice(0, maxRows) : filtered;
    const cols = ["esito","bot_ha_risposto","risposta_pertinente","num_turni_utili","num_incomprensioni","num_kb_miss","intent_principale","intent_dettaglio","motivo_trasferimento","prodotto_menzionato","note"];

    let detail = "";
    if (filtered.length < xlsData.length) {
      const compact = sample.map(r => {
        const parts = cols.map(c => {
          const v = r[c];
          if (v === undefined || v === null || v === "" || v === "NaN" || (typeof v === "number" && isNaN(v))) return null;
          return `${c}=${v}`;
        }).filter(Boolean);
        return parts.join("|");
      });
      detail = `\n\nDETTAGLIO FILTRATO (${filterApplied}, mostrate ${sample.length}/${filtered.length}):\n${compact.join("\n")}`;
    }

    return summary + detail;
  };

  const sendMessage = async () => {
    if (!input.trim() || !apiKey || !xlsData) return;
    const q = input.trim();
    setInput("");
    setMessages(prev => [...prev, { role: "user", text: q }]);
    setLoading(true);

    try {
      const context = buildContext(q);
      const res = await fetch("https://openrouter.ai/api/v1/chat/completions", {
        method: "POST",
        headers: { "Content-Type": "application/json", "Authorization": `Bearer ${apiKey}` },
        body: JSON.stringify({
          model: "google/gemini-2.5-flash-lite",
          messages: [
            { role: "system", content: `${systemPrompt}\n\nContesto dati:\n${context}` },
            ...messages.filter(m => m.role !== "system").slice(-6).map(m => ({ role: m.role, content: m.text })),
            { role: "user", content: q },
          ],
          max_tokens: 1500,
        }),
      });
      const data = await res.json();
      const reply = data.choices?.[0]?.message?.content || data.error?.message || "Errore nella risposta.";
      setMessages(prev => [...prev, { role: "assistant", text: reply }]);
    } catch (err) {
      setMessages(prev => [...prev, { role: "assistant", text: `Errore: ${err.message}` }]);
    }
    setLoading(false);
  };

  if (!isOpen) {
    return (
      <div style={{ maxWidth: "880px", margin: "0 auto", padding: "0 1.5rem 2rem" }}>
        <button onClick={() => setIsOpen(true)} style={{
          width: "100%", padding: "16px", border: `2px solid ${navy}`, borderRadius: "12px",
          background: paleNavy, cursor: "pointer", fontSize: "14px", fontWeight: 600, color: navy,
          display: "flex", alignItems: "center", justifyContent: "center", gap: "10px",
        }}>
          <span style={{ fontSize: "20px" }}>💬</span>
          Chiedi ai dati — interroga il dettaglio delle conversazioni con l'AI
        </button>
      </div>
    );
  }

  return (
    <div style={{ maxWidth: "880px", margin: "0 auto", padding: "0 1.5rem 2rem" }}>
      <div style={{ border: `2px solid ${navy}`, borderRadius: "12px", overflow: "hidden" }}>
        <div style={{ background: navy, color: white, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
            <span style={{ fontSize: "18px" }}>💬</span>
            <span style={{ fontSize: "14px", fontWeight: 600 }}>Chiedi ai dati</span>
            {xlsName && <span style={{ fontSize: "11px", opacity: 0.6, fontFamily: "'JetBrains Mono', monospace" }}>{xlsName} · {xlsData?.length} righe</span>}
          </div>
          <button onClick={() => setIsOpen(false)} style={{ background: "transparent", border: "none", color: white, fontSize: "18px", cursor: "pointer", opacity: 0.6 }}>✕</button>
        </div>

        <div style={{ padding: "1.25rem", background: white }}>
          {(!keySet || !xlsData) && (
            <div style={{ display: "flex", flexDirection: "column", gap: "12px", marginBottom: "16px" }}>
              {!keySet && (
                <div style={{ display: "flex", gap: "8px" }}>
                  <input type="password" placeholder="API key OpenRouter" value={apiKey}
                    onChange={e => setApiKey(e.target.value)}
                    onKeyDown={e => { if (e.key === "Enter" && apiKey.trim()) setKeySet(true); }}
                    style={{ flex: 1, padding: "10px 14px", border: `1px solid ${paleNavy}`, borderRadius: "8px", fontSize: "13px", fontFamily: "'JetBrains Mono', monospace" }} />
                  <button onClick={() => { if (apiKey.trim()) setKeySet(true); }} style={{
                    padding: "10px 20px", border: "none", borderRadius: "8px", background: navy, color: white, fontSize: "13px", fontWeight: 600, cursor: "pointer",
                  }}>Salva</button>
                </div>
              )}
              {keySet && !xlsData && (
                <div>
                  <input type="file" ref={fileRef} accept=".xlsx,.xls,.csv" style={{ display: "none" }}
                    onChange={e => { if (e.target.files[0]) parseExcel(e.target.files[0]); }} />
                  <button onClick={() => fileRef.current?.click()} style={{
                    width: "100%", padding: "20px", border: `2px dashed ${paleNavy}`, borderRadius: "8px",
                    background: `${paleNavy}60`, cursor: "pointer", fontSize: "13px", color: textMid, fontWeight: 500,
                  }}>
                    📎 Clicca per caricare il file Excel delle conversazioni assistenza clienti
                  </button>
                </div>
              )}
            </div>
          )}

          {keySet && xlsData && (
            <div style={{ marginBottom: "12px" }}>
              <button onClick={() => setShowPrompt(!showPrompt)} style={{
                background: "transparent", border: "none", cursor: "pointer", fontSize: "12px",
                color: textLight, display: "flex", alignItems: "center", gap: "6px", padding: "4px 0", marginBottom: showPrompt ? "8px" : "0",
              }}>
                <span style={{ transform: showPrompt ? "rotate(180deg)" : "rotate(0)", transition: "transform 0.2s" }}>▾</span>
                {showPrompt ? "Nascondi prompt di sistema" : "Personalizza prompt di sistema"}
              </button>
              {showPrompt && (
                <div>
                  <textarea value={systemPrompt} onChange={e => setSystemPrompt(e.target.value)}
                    style={{
                      width: "100%", minHeight: "200px", padding: "12px", border: `1px solid ${paleNavy}`,
                      borderRadius: "8px", fontSize: "12px", fontFamily: "'JetBrains Mono', monospace",
                      color: textDark, lineHeight: 1.5, resize: "vertical",
                    }} />
                  <div style={{ fontSize: "11px", color: textLight, marginTop: "4px" }}>
                    Questo prompt viene inviato al modello AI prima di ogni domanda. Modificalo per personalizzare il comportamento delle risposte.
                  </div>
                </div>
              )}
            </div>
          )}

          {messages.length > 0 && (
            <div style={{ maxHeight: "400px", overflowY: "auto", marginBottom: "12px", display: "flex", flexDirection: "column", gap: "10px" }}>
              {messages.map((m, i) => (
                <div key={i} style={{
                  padding: "10px 14px", borderRadius: "10px", fontSize: "13px", lineHeight: 1.6, whiteSpace: "pre-wrap",
                  ...(m.role === "user" ? { background: navy, color: white, marginLeft: "20%", borderBottomRightRadius: "4px" } :
                     m.role === "system" ? { background: paleNavy, color: textMid, fontStyle: "italic", textAlign: "center", fontSize: "12px" } :
                     { background: paleNavy, color: textDark, marginRight: "10%", borderBottomLeftRadius: "4px" }),
                }}>
                  {m.text}
                </div>
              ))}
              {loading && (
                <div style={{ background: paleNavy, color: textLight, padding: "10px 14px", borderRadius: "10px", fontSize: "12px", fontStyle: "italic" }}>
                  Analizzo i dati...
                </div>
              )}
              <div ref={chatEnd} />
            </div>
          )}

          {keySet && xlsData && (
            <div style={{ display: "flex", gap: "8px" }}>
              <input type="text" placeholder="Es: Quali prodotti causano più incomprensioni?" value={input}
                onChange={e => setInput(e.target.value)}
                onKeyDown={e => { if (e.key === "Enter" && !loading) sendMessage(); }}
                style={{ flex: 1, padding: "10px 14px", border: `1px solid ${paleNavy}`, borderRadius: "8px", fontSize: "13px" }} />
              <button onClick={sendMessage} disabled={loading || !input.trim()} style={{
                padding: "10px 20px", border: "none", borderRadius: "8px",
                background: loading ? textLight : navy, color: white, fontSize: "13px", fontWeight: 600,
                cursor: loading ? "wait" : "pointer", opacity: !input.trim() ? 0.5 : 1,
              }}>Chiedi</button>
            </div>
          )}

          {keySet && xlsData && messages.length < 3 && (
            <div style={{ marginTop: "12px", display: "flex", flexWrap: "wrap", gap: "6px" }}>
              {[
                "Quali prodotti causano più KB miss?",
                "Quante richieste di assistenza tecnica sono state risolte dal bot?",
                "Mostrami i casi di incomprensione per rinnovo contratto",
                "Qual è il tasso di successo per le richieste di ordine consumabili?",
                "Quante conversazioni hanno 3+ incomprensioni?",
              ].map((q, i) => (
                <button key={i} onClick={() => { setInput(q); }} style={{
                  padding: "6px 12px", border: `1px solid ${paleNavy}`, borderRadius: "20px",
                  background: white, fontSize: "11px", color: textMid, cursor: "pointer",
                  transition: "all 0.15s",
                }}>{q}</button>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

// ═══ MAIN APP ═══
export default function App() {
  const [deepDive, setDeepDive] = useState(null);

  return (
    <div style={{ minHeight: "100vh", background: white, color: textDark, fontFamily: "'IBM Plex Sans', system-ui, sans-serif" }}>
      <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;700&display=swap" rel="stylesheet" />

      {/* ═══ HERO ═══ */}
      <div style={{ background: navy, color: white, padding: "2.5rem 1.5rem 2rem" }}>
        <div style={{ maxWidth: "880px", margin: "0 auto" }}>
          <div style={{ fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.6, marginBottom: "12px", letterSpacing: "1px" }}>
            ELLYSSE · SERVIZI AZIENDALI — 17 FEBBRAIO – 13 MARZO 2026
          </div>
          <h1 style={{ fontSize: "clamp(22px, 4vw, 30px)", fontWeight: 700, margin: "0 0 12px", lineHeight: 1.3 }}>Report performance voicebot servizi aziendali</h1>
          <p style={{ fontSize: "15px", opacity: 0.75, margin: "0 0 2rem", lineHeight: 1.6, maxWidth: "640px" }}>
            In 25 giorni il voicebot ha gestito {fmt(T)} chiamate al supporto clienti business. Questo report analizza i risultati, dove il bot eccelle e i margini di miglioramento nella gestione delle richieste aziendali.
          </p>

          {/* Row 1: TOTALI */}
          <div style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.5, marginBottom: "6px", letterSpacing: "0.5px" }}>RIEPILOGO GIORNALIERO</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "12px", marginBottom: "20px" }}>
            {[
              { v: "~750", l: "Chiamate al giorno", sub: `${fmt(T)} in 25 giorni` },
              { v: "~560", l: "Il bot ha lavorato", hi: true, sub: "315 gestite + 245 parziali" },
              { v: "74,7%", l: "Tasso di intervento bot", hi: true, sub: "42,0% + 32,7%" },
              { v: "91,2%", l: "Risposte pertinenti", hi: true, sub: "3.620 valutate" },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.15)", borderRadius: "10px", padding: "14px 16px" }}>
                <div style={{ fontSize: "22px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "12px", opacity: 0.7, marginTop: "4px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "10px", opacity: 0.5, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>

          {/* Row 2: Gestite senza operatore */}
          <div style={{ fontSize: "10px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.4, marginBottom: "5px", letterSpacing: "0.5px" }}>CONVERSAZIONI GESTITE AUTONOMAMENTE DALL'AI</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "8px", marginBottom: "12px" }}>
            {[
              { v: fmt(7874), l: "Totale gestite", sub: "2.518 chiuse bot + 5.356 chiuse cliente" },
              { v: "42,0%", l: "% sul totale chiamate", hi: true },
              { v: fmt(2518), l: "Chiuse dal bot", hi: true, sub: "esito positivo completo" },
              { v: "91,2%", l: "Risposte pertinenti", hi: true },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.07)", borderRadius: "8px", padding: "10px 12px" }}>
                <div style={{ fontSize: "17px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "11px", opacity: 0.6, marginTop: "3px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "9px", opacity: 0.4, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>

          {/* Row 3: Bot ha risposto, cliente ha chiesto operatore */}
          <div style={{ fontSize: "10px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.4, marginBottom: "5px", letterSpacing: "0.5px" }}>CONVERSAZIONI CON INTERAZIONE BOT MA TRASFERIMENTO ALL'OPERATORE</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "8px" }}>
            {[
              { v: fmt(6124), l: "Totale trasferite dopo risposta", sub: "3.968 scelta cliente + 1.562 info mancanti + 594 incomprensioni" },
              { v: "32,7%", l: "% sul totale chiamate", hi: true },
              { v: fmt(3968), l: "Scelta cliente (post-risposta)", hi: true, sub: "il bot ha risposto correttamente" },
              { v: "91,2%", l: "Risposte pertinenti", hi: true, sub: "su 3.620 valutate" },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.05)", borderRadius: "8px", padding: "10px 12px", borderLeft: `2px solid ${orange}` }}>
                <div style={{ fontSize: "17px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "11px", opacity: 0.6, marginTop: "3px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "9px", opacity: 0.4, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>
        </div>
      </div>

      <div style={{ maxWidth: "880px", margin: "0 auto", padding: "2rem 1.5rem 3rem" }}>

        {/* ═══ 1. DIVISIONE ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>1. Come si dividono le {fmt(T)} chiamate</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Ogni chiamata rientra in una di tre categorie, in base a quanto il bot è stato coinvolto nella gestione della richiesta aziendale.</p>

          <div style={{ display: "flex", height: "44px", borderRadius: "10px", overflow: "hidden", marginBottom: "12px", border: `1px solid ${paleNavy}` }}>
            <div style={{ width: "42.0%", background: navy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: white }}>42,0%</span></div>
            <div style={{ width: "32.7%", background: orange, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "11px", fontWeight: 600, color: white }}>32,7%</span></div>
            <div style={{ width: "24.0%", background: paleNavy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: textMid }}>24,0%</span></div>
          </div>
          <div style={{ display: "flex", gap: "20px", flexWrap: "wrap", marginBottom: "1.25rem" }}>
            {[{ c: navy, l: "Gestite interamente dal bot" }, { c: orange, l: "Bot ha risposto, cliente sceglie operatore" }, { c: paleNavy, l: "Il bot non è stato interpellato", border: true }].map((lg, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                <div style={{ width: 12, height: 12, borderRadius: "3px", background: lg.c, border: lg.border ? `1px solid ${textLight}` : "none" }} />
                <span style={{ fontSize: "12px", color: textMid }}>{lg.l}</span>
              </div>
            ))}
          </div>

          {/* 3 summary cards */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            {[
              { val: 7874, title: "Gestite interamente dal bot", desc: "Il bot ha risposto dall'inizio alla fine. Nessun operatore necessario. Il cliente ha effettuato un ordine, ottenuto assistenza tecnica o verificato lo stato del contratto in autonomia.", sub: `${fmt(2518)} chiuse dal bot · ${fmt(5356)} chiuse dal cliente`, c: navy, dd: "100" },
              { val: 6124, title: "Bot ha risposto, cliente ha chiesto l'operatore", desc: "Il bot ha interagito con il cliente — fornendo informazioni o tentando di rispondere — ma il cliente ha chiesto comunque di parlare con un operatore.", sub: `${fmt(3968)} scelta cliente · ${fmt(1562)} info mancanti · ${fmt(594)} incomprensioni`, c: orange, dd: "50" },
              { val: 4496, title: "Il bot non è stato interpellato", desc: "Il cliente ha chiesto l'operatore al primo turno, senza dare al bot la possibilità di rispondere.", sub: `${fmt(4496)} richieste operatore al 1° turno`, c: textLight, dd: "0" },
            ].map((card, i) => (
              <div key={i} style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", borderLeft: `5px solid ${card.c}` }}>
                <div style={{ fontSize: "26px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: card.c }}>{fmt(card.val)}</div>
                <div style={{ fontSize: "14px", fontWeight: 600, color: card.c === textLight ? textDark : card.c, margin: "6px 0 8px" }}>{card.title}</div>
                <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.5 }}>{card.desc}</div>
                <div style={{ fontSize: "12px", color: textLight, marginTop: "10px", lineHeight: 1.5 }}>{card.sub}</div>
                <button onClick={() => setDeepDive(deepDive === card.dd ? null : card.dd)} style={{
                  marginTop: "12px", padding: "6px 14px", border: `1px solid ${card.c === textLight ? paleNavy : card.c}`,
                  borderRadius: "6px", background: deepDive === card.dd ? (card.c === textLight ? navy : card.c) : white,
                  color: deepDive === card.dd ? white : (card.c === textLight ? navy : card.c),
                  fontSize: "12px", fontWeight: 600, cursor: "pointer", transition: "all 0.2s",
                }}>
                  {deepDive === card.dd ? "Chiudi approfondimento" : "Approfondisci"}
                </button>
              </div>
            ))}
          </div>

          {/* ═══ DEEP DIVE: 100% GESTITE ═══ */}
          {deepDive === "100" && (
            <div style={{ border: `2px solid ${navy}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleNavy}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(7874)} conversazioni gestite interamente</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                Il bot ha ricevuto la richiesta aziendale, ha risposto e ha concluso la conversazione. Il cliente non ha avuto bisogno di un operatore. In media le conversazioni gestite durano circa 2 turni — il bot è rapido nel fornire informazioni su contratti, prodotti e ordini.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(2518)} label="Chiuse dal bot" sub="Richiesta completata" />
                <Metric value={fmt(5356)} label="Chiuse dal cliente" sub="Info ricevute, cliente chiude" />
                <Metric value="91,2%" label="Risposte pertinenti" sub="Su tutte le gestite" />
                <Metric value={fmt(Math.round(7874/25))} label="Al giorno" sub="Media su 25 giorni" />
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "1.25rem" }}>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Argomenti più gestiti</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat100intents} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={120} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Conversazioni" fill={navy} radius={[0, 4, 4, 0]} barSize={14} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Prodotti/servizi più richiesti (gestite dal bot)</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat100products} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={120} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Menzioni" fill={navy} radius={[0, 4, 4, 0]} barSize={14} fillOpacity={0.7} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <ExBlock title="Esempi reali di conversazioni gestite dal bot" items={[
                { tag: "Ordine toner", text: "\"Devo ordinare un toner per il mio multifunzione e-STUDIO 2518\" → il bot riconosce il modello → \"Ho trovato il toner compatibile T-FC30E-K. Spedizione entro 2 giorni lavorativi. Confermo l'ordine?\" → \"Sì\" → Ordine completato in 3 turni." },
                { tag: "Stato contratto", text: "\"Quando scade il mio contratto di manutenzione?\" → il bot: \"Il suo contratto Full Service scade il 31 maggio 2026. Desidera ricevere un'offerta di rinnovo via email?\" → il cliente ringrazia e chiude." },
                { tag: "Assistenza tecnica", text: "\"Come risolvo l'errore E-5 sulla stampante?\" → il bot: \"L'errore E-5 indica un inceppamento nella vaschetta di raccolta toner. Per risolverlo: spegnere il dispositivo, estrarre la vaschetta, svuotarla e reinserirla. Se il problema persiste, richieda un intervento tecnico.\" 2 turni." },
                { tag: "Stato ordine", text: "\"A che punto è la mia spedizione di consumabili?\" → il bot verifica: \"Il suo ordine #IT2025-4892 è in transito. Consegna prevista domani tra le 9:00 e le 13:00. Desidera ricevere notifiche via SMS?\" → il cliente accetta." },
                { tag: "Info prodotto", text: "\"Che velocità di stampa ha il modello e-STUDIO330AC?\" → il bot: \"Il modello e-STUDIO330AC stampa a 33 ppm in bianco/nero e 33 ppm a colori. Gestisce formati fino ad A3 e supporta la stampa fronte/retro automatica.\"" },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
                <strong>Il bot eccelle nelle richieste di assistenza tecnica (4.700 gestite), stato ordine/spedizione (3.000) e info prodotto/configurazione (2.500).</strong> Il dispositivo più richiesto nelle conversazioni gestite è il multifunzione A3 e-STUDIO (1.500), seguito dalla stampante laser A4 (1.400) e dal software DocuWorks (1.100).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 50% GESTITE ═══ */}
          {deepDive === "50" && (
            <div style={{ border: `2px solid ${orange}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleOrange}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: orange, margin: "0 0 6px" }}>Approfondimento: {fmt(6124)} conversazioni dove il bot ha interagito</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni il bot ha risposto alle richieste del cliente o ha tentato di farlo, ma il cliente ha chiesto comunque di parlare con un operatore. I motivi: in {fmt(3968)} casi il cliente ha scelto volontariamente l'operatore dopo aver ricevuto risposta, in {fmt(1562)} il bot non aveva l'informazione nella knowledge base, e in {fmt(594)} il bot non ha capito la richiesta.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(3968)} label="Scelta cliente dopo risposta" sub="Il bot ha risposto correttamente" />
                <Metric value={fmt(1562)} label="Info mancanti nella KB" sub="Il bot ha capito ma non aveva la risposta" />
                <Metric value={fmt(594)} label="Incomprensioni linguistiche" sub="Il bot non ha capito la richiesta" />
                <Metric value="91,2%" label="Risposte pertinenti" sub={`Su ${fmt(3968)} valutate (scelta cliente)`} />
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "1.25rem" }}>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Argomenti più frequenti</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat50intents} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={120} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Conversazioni" fill={orange} radius={[0, 4, 4, 0]} barSize={14} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Prodotti/servizi più menzionati</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat50products} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={110} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Menzioni" fill={orange} radius={[0, 4, 4, 0]} barSize={14} fillOpacity={0.7} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", marginBottom: "1.25rem", background: white }}>
                <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Perché il cliente chiede l'operatore dopo la risposta del bot</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "10px" }}>
                  {[
                    { v: fmt(3658), l: "Richiesta diretta", pct: "92,2%", desc: "Il cliente vuole parlare con una persona" },
                    { v: fmt(167), l: "Conferma umana", pct: "4,2%", desc: "Vuole conferma di ciò che ha detto il bot" },
                    { v: fmt(143), l: "Consulente dedicato", pct: "3,6%", desc: "Il cliente vuole il proprio referente commerciale/tecnico" },
                  ].map((m, i) => (
                    <div key={i} style={{ background: paleNavy, borderRadius: "8px", padding: "12px" }}>
                      <div style={{ fontSize: "20px", fontWeight: 600, fontFamily: "'JetBrains Mono', monospace", color: navy }}>{m.v}</div>
                      <div style={{ fontSize: "12px", fontWeight: 600, color: textDark, marginTop: "4px" }}>{m.l} ({m.pct})</div>
                      <div style={{ fontSize: "11px", color: textLight, marginTop: "2px" }}>{m.desc}</div>
                    </div>
                  ))}
                </div>
              </div>

              <ExBlock title="Esempi reali: il bot risponde, il cliente sceglie l'operatore" items={[
                { tag: "Contratto", text: "\"Voglio aggiornare il piano di manutenzione al Full Premium con copertura weekend\" → il bot: \"Il piano Full Premium include interventi entro 4 ore anche il sabato. Posso inviarle un preventivo via email\" → il cliente: \"Preferisco parlare con il mio commerciale di riferimento.\"" },
                { tag: "Guasto complesso", text: "\"Il mio multifunzione non stampa a colori da ieri sera\" → il bot fornisce i passaggi di diagnostica di base → il cliente: \"Ho già provato tutto questo, ho bisogno di un tecnico in sede il prima possibile.\"" },
                { tag: "Configurazione", text: "\"Ho bisogno di configurare la stampa da smartphone su rete aziendale segregata\" → il bot: \"La stampa mobile su rete segregata richiede la configurazione del server di stampa dedicato...\" → il cliente: \"È una configurazione enterprise, devo parlare con un tecnico specializzato.\"" },
                { tag: "Fattura", text: "\"Ho ricevuto una fattura con un importo diverso dal contratto\" → il bot: \"I prezzi possono variare in base agli scaglioni di consumo previsti nel contratto\" → il cliente: \"No, è proprio sbagliata, voglio parlare con l'amministrazione.\"" },
                { tag: "Rinnovo", text: "\"Devo rinnovare il contratto ma voglio negoziare le condizioni\" → il bot fornisce i piani standard → il cliente chiede l'operatore per discutere condizioni personalizzate con il commerciale di zona." },
              ]} />

              <div style={{ background: paleOrange, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: "#7a5500", lineHeight: 1.6, borderLeft: `4px solid ${orange}` }}>
                <strong>Le richieste di assistenza tecnica dominano (3.100 casi).</strong> Seguono assistenza software gestionale (900) e stato ordine (700). Spesso il cliente cerca conferma umana per situazioni complesse — non è un fallimento del bot. Il multifunzione A3+ è il prodotto più menzionato in questa categoria (1.100 volte).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 0% GESTITE ═══ */}
          {deepDive === "0" && (
            <div style={{ border: `2px solid ${textLight}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleNavy}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(4496)} conversazioni — operatore al primo turno</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni il cliente ha chiesto immediatamente di parlare con un operatore, senza dare al bot nessuna possibilità di rispondere. Non è un limite del bot — è una scelta del cliente.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(4496)} label="Totale richieste al 1° turno" sub={`${pct(4496, T)}% di tutte le conversazioni`} />
                <Metric value={fmt(Math.round(4496/25))} label="Al giorno" sub="Media su 25 giorni" />
                <Metric value="0 turni" label="Interazione col bot" sub="Nessuna opportunità di risposta" />
              </div>

              <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", marginBottom: "1.25rem", background: white }}>
                <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Operatore al primo turno: perché lo chiedono</div>
                <div style={{ fontSize: "12px", color: textLight, marginBottom: "14px" }}>{fmt(4496)} conversazioni — il cliente non ha interagito col bot</div>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={catImmIntents} layout="vertical" margin={{ left: 10, right: 16 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                    <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={120} axisLine={false} tickLine={false} />
                    <Tooltip content={<CT />} />
                    <Bar dataKey="v" name="Richieste" fill={textLight} radius={[0, 4, 4, 0]} barSize={14} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <ExBlock title="Esempi: richiesta immediata di operatore" items={[
                { tag: "Senza motivo", text: "\"Devo parlare con un operatore.\" — primo e unico messaggio. Il bot risponde: \"Posso aiutarla con ordini consumabili, assistenza tecnica e informazioni sui contratti. Vuole provare?\" Ma il cliente non risponde." },
                { tag: "Tecnico dedicato", text: "\"Voglio parlare con il mio tecnico di riferimento\" — il cliente vuole essere collegato a una persona specifica. Il bot trasferisce subito." },
                { tag: "Commerciale", text: "\"Ho bisogno del signor Rossi dell'area commerciale\" — richiesta di un referente per nome. Il bot: \"Certamente, la metto in contatto con l'area commerciale.\"" },
                { tag: "Urgente", text: "\"Ho un guasto urgente, la linea di produzione è ferma\" — il bot aveva chiesto come aiutare, ma il cliente richiede immediatamente un tecnico per emergenza." },
                { tag: "Ordine", text: "\"Devo fare un ordine importante e voglio parlare con una persona\" — il cliente sa cosa vuole ma preferisce l'interazione umana per un ordine strategico." },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${textLight}` }}>
                <strong>Queste {fmt(4496)} chiamate rappresentano il 24,0% del totale.</strong> Il cliente decide di parlare con un operatore prima ancora di sapere cosa può fare il bot. Migliorare il messaggio di benvenuto e comunicare le capacità del voicebot (ordini consumabili, assistenza tecnica, stato contratti) è il modo più diretto per ridurre questa percentuale.
              </div>
            </div>
          )}

          {/* Insight box */}
          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Lettura chiave:</strong> nelle prime due categorie il bot ha effettivamente lavorato — ha risposto o tentato di rispondere. Questo avviene nel <strong>74,7% delle chiamate</strong> ({fmt(7874 + 6124)} su {fmt(T)}). Nella terza, {fmt(4496)} sono clienti che chiedono l'operatore come prima cosa: non è un limite del bot, è una scelta del cliente.
          </div>

          {/* Abandonment note */}
          <div style={{ display: "flex", gap: "12px", alignItems: "flex-start", marginTop: "12px", padding: "12px 16px", background: white, border: `1px solid ${paleNavy}`, borderRadius: "10px" }}>
            <div style={{ fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", color: textLight, minWidth: "fit-content", marginTop: "1px" }}>1,3%</div>
            <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
              <strong style={{ color: textDark }}>Abbandoni ({fmt(248)} conversazioni):</strong> chiamate in cui il cliente non ha interagito — conversazioni vuote, saluti senza richiesta, interruzioni precoci. Un tasso fisiologico e contenuto, pari all'1,3% del totale.
            </div>
          </div>
        </div>


        {/* ═══ 2. ARGOMENTI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>2. Su quali argomenti il bot è più efficace</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Per ogni tipo di richiesta aziendale, quante vengono gestite interamente dal bot, quante parzialmente (il bot risponde ma il cliente chiede l'operatore) e quante non vengono gestite.</p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "13px" }}>
              <thead>
                <tr style={{ background: navy, color: white }}>
                  <th style={{ textAlign: "left", padding: "12px 16px", fontWeight: 600, fontSize: "12px" }}>Argomento</th>
                  <th style={{ textAlign: "right", padding: "12px 10px", fontWeight: 600, fontSize: "11px" }}>Gestite bot</th>
                  <th style={{ textAlign: "right", padding: "12px 10px", fontWeight: 600, fontSize: "11px" }}>Parziali</th>
                  <th style={{ textAlign: "right", padding: "12px 10px", fontWeight: 600, fontSize: "11px" }}>Non gestite</th>
                  <th style={{ textAlign: "right", padding: "12px 10px", fontWeight: 600, fontSize: "11px" }}>Totale</th>
                  <th style={{ textAlign: "left", padding: "12px 16px", fontWeight: 600, fontSize: "11px", width: "22%" }}>Gestione bot</th>
                </tr>
              </thead>
              <tbody>
                {intents.map((it, i) => (
                  <tr key={i} style={{ background: i % 2 === 0 ? white : paleNavy }}>
                    <td style={{ padding: "10px 16px", fontWeight: 600, color: navy, fontSize: "12px" }}>{it.name}</td>
                    <td style={{ padding: "10px 10px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", color: navy, fontSize: "12px" }}>{fmt(it.full)}</td>
                    <td style={{ padding: "10px 10px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", color: orange, fontSize: "12px" }}>{fmt(it.partial)}</td>
                    <td style={{ padding: "10px 10px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", color: textLight, fontSize: "12px" }}>{fmt(it.none)}</td>
                    <td style={{ padding: "10px 10px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", fontSize: "12px" }}>{fmt(it.tot)}</td>
                    <td style={{ padding: "10px 16px" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                        <div style={{ flex: 1, height: "10px", background: "#e0e8f0", borderRadius: "5px", overflow: "hidden", display: "flex" }}>
                          <div style={{ height: "100%", width: it.pctFull + "%", background: navy, borderRadius: "5px 0 0 5px" }} />
                          <div style={{ height: "100%", width: it.pctPartial + "%", background: orange }} />
                        </div>
                        <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", minWidth: "28px", textAlign: "right", fontWeight: 600, color: navy }}>{it.pctFull}%</span>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem" }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Confronto visivo</div>
            <div style={{ display: "flex", gap: "16px", marginBottom: "14px" }}>
              {[{ c: navy, l: "Gestite interamente" }, { c: orange, l: "Parziali (bot ha risposto)" }, { c: "#c8d8e8", l: "Non gestite" }].map((lg, i) => (
                <div key={i} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                  <div style={{ width: 10, height: 10, borderRadius: "2px", background: lg.c }} />
                  <span style={{ fontSize: "12px", color: textMid }}>{lg.l}</span>
                </div>
              ))}
            </div>
            <ResponsiveContainer width="100%" height={380}>
              <BarChart data={intents} layout="vertical" margin={{ left: 10, right: 16 }}>
                <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 12 }} width={160} axisLine={false} tickLine={false} />
                <Tooltip content={<CT />} />
                <Bar dataKey="full" name="Gestite interamente" stackId="a" fill={navy} barSize={16} />
                <Bar dataKey="partial" name="Parziali" stackId="a" fill={orange} barSize={16} />
                <Bar dataKey="none" name="Non gestite" stackId="a" fill="#c8d8e8" barSize={16} />
              </BarChart>
            </ResponsiveContainer>
          </div>

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${orange}` }}>
            <strong>Il bot gestisce interamente il 61% delle richieste di info prodotto/configurazione, il 60% degli ordini consumabili e il 50% delle richieste di info fatturazione.</strong> Per le richieste di assistenza tecnica il bot risponde nel 78% dei casi (42% interamente + 36% parzialmente), ma il cliente spesso preferisce conferma umana per situazioni complesse.
          </div>
        </div>


        {/* ═══ 3. INCOMPRENSIONI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>3. Cosa significa "incomprensione" in una conversazione con il voicebot</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Un'incomprensione si verifica quando il bot non riesce a capire cosa ha detto il cliente — per esempio un codice modello pronunciato in modo non standard, un nome tecnico abbreviato o una descrizione del problema poco precisa. Non tutte le incomprensioni portano a un trasferimento: in molti casi il bot si riprende e conclude comunque la conversazione.
          </p>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.5rem" }}>
            <Metric value={fmt(2412)} label="Conversazioni con incomprensioni" sub={`${pct(2412, T)}% del totale`} />
            <Metric value={fmt(1318)} label="Gestite comunque dal bot" sub="Il bot si è ripreso" />
            <Metric value={fmt(2412-1318)} label="Trasferite per incomprensione" sub="Il bot non è riuscito" />
            <Metric value={fmt(287)} label="Con 3+ incomprensioni" sub="Trasferimento forzato" />
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "13px" }}>
              <thead>
                <tr style={{ background: navy, color: white }}>
                  <th style={{ textAlign: "left", padding: "12px 16px", fontWeight: 600, fontSize: "12px" }}>Incomprensioni nella conversazione</th>
                  <th style={{ textAlign: "right", padding: "12px 16px", fontWeight: 600, fontSize: "12px" }}>Totale</th>
                  <th style={{ textAlign: "right", padding: "12px 16px", fontWeight: 600, fontSize: "12px", color: "#8bb8e8" }}>Gestite dal bot</th>
                  <th style={{ textAlign: "right", padding: "12px 16px", fontWeight: 600, fontSize: "12px", color: "#f8c8c0" }}>Trasferite</th>
                  <th style={{ textAlign: "left", padding: "12px 16px", fontWeight: 600, fontSize: "12px", width: "28%" }}>Tasso di recupero</th>
                </tr>
              </thead>
              <tbody>
                {[
                  { label: "1 incomprensione", total: 1489, bot: 978, transfer: 511, recovery: 66 },
                  { label: "2 incomprensioni", total: 578, bot: 253, transfer: 325, recovery: 44 },
                  { label: "3 incomprensioni", total: 333, bot: 82, transfer: 251, recovery: 25 },
                  { label: "4+ incomprensioni", total: 12, bot: 5, transfer: 7, recovery: 42 },
                ].map((row, i) => (
                  <tr key={i} style={{ background: i % 2 === 0 ? white : paleNavy }}>
                    <td style={{ padding: "10px 16px", fontWeight: 600, color: navy }}>{row.label}</td>
                    <td style={{ padding: "10px 16px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace" }}>{fmt(row.total)}</td>
                    <td style={{ padding: "10px 16px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", color: navy }}>{fmt(row.bot)}</td>
                    <td style={{ padding: "10px 16px", textAlign: "right", fontFamily: "'JetBrains Mono', monospace", color: red }}>{fmt(row.transfer)}</td>
                    <td style={{ padding: "10px 16px" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: "8px" }}>
                        <div style={{ flex: 1, height: "10px", background: "#e0e8f0", borderRadius: "5px", overflow: "hidden" }}>
                          <div style={{ height: "100%", width: row.recovery + "%", background: row.recovery >= 50 ? navy : row.recovery >= 30 ? orange : red, borderRadius: "5px" }} />
                        </div>
                        <span style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "12px", minWidth: "32px", textAlign: "right", fontWeight: 600, color: row.recovery >= 50 ? navy : row.recovery >= 30 ? orange : red }}>{row.recovery}%</span>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem" }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Esito per numero di incomprensioni</div>
            <div style={{ display: "flex", gap: "16px", marginBottom: "14px" }}>
              {[{ c: navy, l: "Gestite dal bot (recuperate)" }, { c: "#c8d8e8", l: "Trasferite a operatore" }].map((lg, i) => (
                <div key={i} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                  <div style={{ width: 10, height: 10, borderRadius: "2px", background: lg.c }} />
                  <span style={{ fontSize: "12px", color: textMid }}>{lg.l}</span>
                </div>
              ))}
            </div>
            <ResponsiveContainer width="100%" height={140}>
              <BarChart data={[
                { name: "1 incomprensione", bot: 978, transfer: 511 },
                { name: "2 incomprensioni", bot: 253, transfer: 325 },
                { name: "3+", bot: 87, transfer: 258 },
              ]} layout="vertical" margin={{ left: 10, right: 16 }}>
                <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 12 }} width={120} axisLine={false} tickLine={false} />
                <Tooltip content={<CT />} />
                <Bar dataKey="bot" name="Gestite dal bot" stackId="a" fill={navy} barSize={18} />
                <Bar dataKey="transfer" name="Trasferite" stackId="a" fill="#c8d8e8" barSize={18} />
              </BarChart>
            </ResponsiveContainer>
          </div>

          <div style={{ border: `2px solid ${red}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem", background: `${red}08` }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: red, marginBottom: "8px" }}>Focus: 3+ incomprensioni consecutive → trasferimento forzato</div>
            <p style={{ fontSize: "13px", color: textMid, lineHeight: 1.6, margin: "0 0 1rem" }}>
              Quando il bot non riesce a capire il cliente per 3 volte di seguito, la conversazione viene trasferita automaticamente a un operatore. Questo è avvenuto in <strong style={{ color: red }}>{fmt(287)} conversazioni</strong> — l'1,5% del totale. I principali motivi di trasferimento forzato:
            </p>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: "8px" }}>
              {[
                { label: "Codice modello non riconosciuto", v: 82 },
                { label: "Op. senza motivo", v: 67 },
                { label: "Errore tecnico complesso", v: 52 },
                { label: "Altro", v: 46 },
                { label: "Config. software", v: 40 },
              ].map((item, i) => (
                <div key={i} style={{ background: white, borderRadius: "8px", padding: "10px 12px", borderTop: `3px solid ${red}` }}>
                  <div style={{ fontSize: "18px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: red }}>{item.v}</div>
                  <div style={{ fontSize: "11px", color: textMid, marginTop: "4px", lineHeight: 1.4 }}>{item.label}</div>
                </div>
              ))}
            </div>
          </div>

          <ExBlock title="Esempi: 1 incomprensione, il bot si riprende e gestisce" items={[
            { tag: "Modello dispositivo", text: "\"Ho bisogno di aiuto con lo e-estudio duemilacinquecento\" → il bot: \"Intende l'e-STUDIO 2515AC?\" → \"Sì esatto\" → il bot procede con l'assistenza e risolve il problema." },
            { tag: "Tipo contratto", text: "\"Voglio rinnovare il contratto... quello con la copertura totale\" → il bot: \"Intende il piano Full Service?\" → \"Sì quello\" → il bot propone le condizioni di rinnovo." },
            { tag: "Consumabile", text: "\"Devo ordinare il... come si chiama... la cartuccia del tamburo\" → il bot: \"Intende il drum kit?\" → \"Sì, quello\" → il bot verifica la compatibilità con il modello e processa l'ordine." },
          ]} />
          <ExBlock title="Esempi: 2 incomprensioni, esito misto" items={[
            { tag: "Codice prodotto", text: "\"Il mio modello è...\" → il bot non riconosce il codice → l'utente ripete in modo diverso → il bot suggerisce: \"Può trovare il codice modello sull'etichetta del dispositivo\" → l'utente verifica e lo fornisce correttamente." },
            { tag: "Tipo errore", text: "\"Ho quell'errore... quello con le strisce\" → il bot: \"Intende strisce di toner sulla pagina o sul vetro dello scanner?\" → \"Strisce sul foglio\" → il bot: \"Intende bande verticali o orizzontali?\" → \"Verticali\" → il bot fornisce la soluzione." },
          ]} />
          <ExBlock title="Esempi: 3+ incomprensioni → trasferimento forzato" items={[
            { tag: "Modello tecnico", text: "\"Ho bisogno del driver per il mio dispositivo... quello grosso dell'ufficio\" → il bot: \"Può dirmi il modello?\" → \"Non so, è un Toshiba grande\" → il bot chiede la serie → \"Non lo so\" → dopo 3 tentativi trasferimento a tecnico (il cliente non sapeva il modello esatto)." },
            { tag: "Contratto", text: "\"Ho un contratto con voi per... non so come si chiama esattamente\" → il bot chiede il numero di contratto → il cliente non lo ha → chiede la partita IVA → sbagliata → dopo 3+ tentativi: trasferimento a operatore." },
            { tag: "Guasto", text: "\"La mia macchina fa un rumore... come dire... cigola quando stampa\" → il bot: \"Intende un rumore nella zona del fusore?\" → \"Non so dove è il fusore\" → il bot chiede la posizione del rumore → ancora confusione → trasferimento forzato." },
            { tag: "Consumabile", text: "\"Devo ordinare quella cosa per il mio dispositivo... quella che si cambia ogni tot copie\" → il bot suggerisce toner, drum, kit manutenzione → il cliente nega tutti → dopo 3 incomprensioni trasferimento (si trattava dello stapler kit)." },
          ]} />

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Il bot recupera nel 55% dei casi con incomprensioni.</strong> Su {fmt(2412)} conversazioni con almeno un'incomprensione, {fmt(1318)} vengono comunque gestite senza operatore. Le incomprensioni che portano a trasferimento forzato (3+) sono solo {fmt(287)}, l'1,5% del totale. I casi più critici riguardano codici modello dettati a voce e denominazioni tecniche non standard dei dispositivi.
          </div>
        </div>


        {/* ═══ 4. STRATEGIE DI WORKFLOW ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>4. Strategie di workflow</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Il voicebot funziona e risponde ai clienti. Il passo successivo è decidere insieme come gestire tre situazioni specifiche.</p>
          {[
            { letter: "A", q: "Quando il cliente chiede subito l'operatore", ctx: `Succede nel 24,0% delle chiamate (${fmt(4496)}). Il cliente non dà al bot la possibilità di rispondere.`, opt: "Il bot deve trasferire subito? Oppure chiedere prima il motivo della chiamata e provare a rispondere? Esempio: \"Posso aiutarla subito con ordini consumabili, assistenza tecnica, stato contratti e informazioni sui prodotti. Vuole provare?\"", c: navy },
            { letter: "B", q: "Quando il bot risponde ma il cliente vuole comunque l'operatore", ctx: `Succede in ${fmt(3968)} chiamate. Il bot ha dato le informazioni (nel 91% dei casi in modo pertinente), ma il cliente preferisce conferma umana o il proprio referente dedicato.`, opt: "Il bot deve trasferire? Proporre di completare comunque l'ordine e poi confermare via email? Offrire una richiamata dal commerciale di zona?", c: orange },
            { letter: "C", q: "Quando il bot non ha l'informazione richiesta", ctx: `Succede in ${fmt(1562)} chiamate. Il bot capisce la domanda ma non trova la risposta nella knowledge base.`, opt: "Il bot deve trasferire direttamente al supporto tecnico? Suggerire il portale clienti online? Proporre di aprire un ticket di assistenza?", c: red },
          ].map((s, i) => (
            <div key={i} style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "12px", borderLeft: `5px solid ${s.c}` }}>
              <div style={{ display: "flex", gap: "16px" }}>
                <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "22px", fontWeight: 700, color: s.c, minWidth: "32px" }}>{s.letter}</div>
                <div>
                  <div style={{ fontSize: "15px", fontWeight: 600, color: navy, marginBottom: "6px" }}>{s.q}</div>
                  <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6, marginBottom: "10px" }}>{s.ctx}</div>
                  <div style={{ fontSize: "13px", color: textDark, lineHeight: 1.6, fontStyle: "italic", background: paleNavy, padding: "10px 14px", borderRadius: "8px" }}>{s.opt}</div>
                </div>
              </div>
            </div>
          ))}
        </div>


        {/* ═══ 5. STRATEGIE DI INTERVENTO ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>5. Strategie di intervento sul trasferimento</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Per ridurre i trasferimenti non necessari e migliorare l'efficienza del supporto clienti, proponiamo cinque livelli di intervento progressivi — dal più leggero al più incisivo.
          </p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            {[
              { n: "1", tag: "Soft", c: "#2e86c1", t: "Dissuasione gentile del trasferimento", points: [
                "Il bot comunica subito le sue capacità: \"Posso ordinare consumabili, verificare lo stato del contratto, fornire assistenza tecnica di base e darle informazioni sui prodotti\"",
                "Comunica al cliente i possibili tempi di attesa per l'operatore",
                "Suggerisce le alternative: \"Posso aiutarla subito, vuole provare?\"",
                "Impatto atteso: riduzione del 10-15% dei trasferimenti immediati",
              ]},
              { n: "2", tag: "Media", c: orange, t: "Interazione minima obbligatoria", points: [
                "Il cliente non può parlare con un operatore se non dopo almeno 2-3 interazioni col voicebot",
                "Il bot dimostra le sue capacità prima di cedere il controllo",
                "Il cliente con motivo specifico (es. richiesta del tecnico o commerciale di riferimento) viene comunque trasferito, ma dopo aver visto cosa può fare il bot",
                "Impatto atteso: riduzione del 20-30% dei trasferimenti, con aumento della soddisfazione",
              ]},
              { n: "3", tag: "Hard", c: red, t: "Disabilitazione trasferimento diretto", points: [
                "Il trasferimento diretto all'operatore viene disabilitato",
                "Il bot gestisce tutte le richieste, trasferendo solo per limiti oggettivi (KB miss, incomprensioni)",
                "Il cliente viene guidato verso il portale clienti online o il sistema di ticketing",
                "Impatto atteso: drastica riduzione dei trasferimenti, richiede KB molto completa e aggiornata",
              ]},
              { n: "4", tag: "Asincrono", c: navy, t: "Gestione asincrona delle richieste", points: [
                "a) Raccolta richiesta per richiamata: \"Lasci il suo contatto e la richiamiamo per completare l'ordine o l'intervento\"",
                "b) Notifica email: \"Le inviamo una email di conferma con i dettagli del contratto o dell'ordine\"",
                "c) Ticket assistenza: il cliente descrive il problema e il bot apre automaticamente un ticket nel sistema",
                "d) Reindirizzamento portale: \"Può completare l'ordine o la richiesta sul portale clienti dedicato\"",
                "Impatto atteso: elimina le attese, migliora l'esperienza, riduce il carico operativo in tempo reale",
              ]},
              { n: "5", tag: "Strutturale", c: "#1a5276", t: "Supporto clienti centralizzato multicanale", points: [
                "Concentrare la gestione richieste in un unico hub digitale multicanale",
                "Il voicebot diventa il primo livello di triage per tutte le tipologie di richiesta aziendale",
                "Gli operatori gestiscono solo i casi complessi che il bot non può risolvere",
                "Impatto atteso: standardizzazione del servizio, ottimizzazione delle risorse, dati centralizzati",
              ]},
            ].map((item, i) => (
              <div key={i} style={{ padding: "1.25rem", borderTop: i > 0 ? `1px solid ${paleNavy}` : "none", background: i % 2 === 0 ? white : paleNavy }}>
                <div style={{ display: "flex", gap: "16px", alignItems: "flex-start" }}>
                  <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "20px", fontWeight: 700, color: item.c, minWidth: "36px" }}>{item.n}</div>
                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: "10px", marginBottom: "8px", flexWrap: "wrap" }}>
                      <span style={{ fontSize: "14px", fontWeight: 600, color: navy }}>{item.t}</span>
                      <span style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", fontWeight: 600, color: item.c, background: item.c + "18", padding: "3px 10px", borderRadius: "6px" }}>{item.tag}</span>
                    </div>
                    <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                      {item.points.map((p, j) => (
                        <div key={j} style={{ display: "flex", gap: "8px", alignItems: "flex-start", fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                          <span style={{ color: item.c, marginTop: "2px", fontSize: "8px" }}>●</span>
                          <span>{p}</span>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>
            ))}
          </div>

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Consigliamo di partire dal livello 1 (soft) e dal livello 4 (asincrono)</strong>, che insieme offrono il miglior rapporto tra impatto e rischio. I livelli 2 e 3 possono essere attivati progressivamente in base ai risultati ottenuti. Il livello 5 è una decisione strategica a medio termine che coinvolge la direzione aziendale.
          </div>
        </div>


        {/* ═══ 6. STIMA IMPATTO OPERATIVO ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>6. Stima impatto operativo</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Il voicebot interviene in circa 560 chiamate al giorno. L'impatto operativo si divide tra le conversazioni gestite interamente (3 min/chiamata) e quelle dove il bot ha risposto prima del trasferimento (2 min/chiamata).
          </p>

          <div style={{ fontSize: "12px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Proiezione su ~315 chiamate/giorno (basata sul 42,0% di gestione autonoma)</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~315" label="Chiamate/giorno" sub="7.874 in 25 giorni" />
            <Metric value="~945 min" label="Minuti risparmiati/giorno" sub="315 × 3 min" />
            <Metric value="~15,8h" label="Ore risparmiate/giorno" sub="equivalente operatore" />
            <Metric value="~2,0 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ fontSize: "12px", fontWeight: 600, color: orange, marginBottom: "6px" }}>Con le conversazioni parziali (32,7% — bot ha risposto, poi trasferimento)</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~245" label="Chiamate/giorno" sub="6.124 in 25 giorni" />
            <Metric value="~490 min" label="Minuti di interazione bot" sub="245 × 2 min" />
            <Metric value="~8,2h" label="Ore di interazione bot/giorno" sub="tempo gestito dal bot" />
            <Metric value="~1,0 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem", background: paleNavy }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Impatto operativo totale</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px" }}>
              {[
                { v: "~560", l: "Chiamate gestite dal bot/giorno", sub: "315 + 245" },
                { v: "~1.435 min", l: "Minuti totali/giorno", sub: "945 + 490" },
                { v: "~24h", l: "Ore totali/giorno", sub: "15,8h + 8,2h" },
                { v: "~3,0 FTE", l: "Operatori equivalenti totali", sub: "2,0 + 1,0" },
              ].map((m, i) => (
                <div key={i} style={{ background: white, borderRadius: "8px", padding: "12px" }}>
                  <div style={{ fontSize: "20px", fontWeight: 600, fontFamily: "'JetBrains Mono', monospace", color: navy }}>{m.v}</div>
                  <div style={{ fontSize: "12px", color: textMid, marginTop: "4px" }}>{m.l}</div>
                  <div style={{ fontSize: "11px", color: textLight, marginTop: "2px" }}>{m.sub}</div>
                </div>
              ))}
            </div>
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem" }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Proiezione con le strategie di intervento</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "12px" }}>
              {[
                { scenario: "Situazione attuale", calls: "~560", hours: "~24h", fte: "~3,0", c: textLight },
                { scenario: "Con livelli 1+4 (soft + asincrono)", calls: "~640", hours: "~28h", fte: "~3,5", c: orange },
                { scenario: "Con livelli 1-4 combinati", calls: "~700", hours: "~31h", fte: "~3,9", c: navy },
              ].map((s, i) => (
                <div key={i} style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1rem", borderTop: `4px solid ${s.c}` }}>
                  <div style={{ fontSize: "12px", fontWeight: 600, color: s.c, marginBottom: "10px" }}>{s.scenario}</div>
                  <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                    {[
                      { l: "Chiamate/giorno", v: s.calls },
                      { l: "Ore risparmiate", v: s.hours },
                      { l: "FTE equivalenti", v: s.fte },
                    ].map((r, j) => (
                      <div key={j} style={{ display: "flex", justifyContent: "space-between", fontSize: "13px" }}>
                        <span style={{ color: textMid }}>{r.l}</span>
                        <span style={{ fontFamily: "'JetBrains Mono', monospace", fontWeight: 600, color: navy }}>{r.v}</span>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div style={{ background: paleOrange, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: "#7a5500", lineHeight: 1.6, borderLeft: `4px solid ${orange}` }}>
            <strong>Già oggi il voicebot equivale a ~3,0 operatori a tempo pieno.</strong> Con le strategie soft e asincrone (livelli 1+4) il risparmio può salire a 3,5 FTE. Combinando tutti i livelli di intervento si arriva a 3,9 FTE equivalenti, liberando risorse significative per le attività a maggior valore aggiunto del supporto clienti aziendale.
          </div>
        </div>


        {/* ═══ 7. PIANO OPERATIVO ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>7. Piano operativo</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Cinque azioni concrete per migliorare le performance del voicebot nel breve periodo, in ordine di priorità e impatto stimato.
          </p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            {[
              { n: "1", t: "Aggiornamento knowledge base prodotti e servizi", desc: "Integrare nella KB le schede tecniche aggiornate di tutti i modelli MFP, stampanti, POS e software, incluse le FAQ di assistenza più frequenti. Ridurre del 30% i trasferimenti per KB miss (oggi 1.562).", c: navy },
              { n: "2", t: "Ottimizzazione riconoscimento codici modello", desc: "Aggiungere varianti di pronuncia, alias e codici alternativi per tutti i dispositivi (es. \"e-STUDIO\", \"estudio\", \"studio 2515\", sigle abbreviate). Target: ridurre del 40% le incomprensioni legate ai nomi tecnici.", c: "#2e86c1" },
              { n: "3", t: "Gestione autonoma ordini consumabili", desc: "Abilitare il bot a processare ordini di toner, drum e kit di manutenzione con verifica automatica della compatibilità modello e del contratto attivo. Target: gestire autonomamente il 95% degli ordini consumabili.", c: orange },
              { n: "4", t: "Workflow di escalation intelligente", desc: "Definire regole di routing precise: richieste tecniche → tecnico di zona, gestione contratti → commerciale, questioni amministrative → back office. Target: azzerare i trasferimenti errati e ridurre i tempi di attesa.", c: red },
              { n: "5", t: "Integrazione CRM e sistema di ticketing", desc: "Connettere il voicebot al CRM aziendale per accedere in tempo reale a dati contrattuali, storico interventi e stato ordini. Target: eliminare il 60% delle richieste di stato ordine/contratto che arrivano all'operatore.", c: "#1a5276" },
            ].map((item, i) => (
              <div key={i} style={{ padding: "1.25rem", borderTop: i > 0 ? `1px solid ${paleNavy}` : "none", background: i % 2 === 0 ? white : paleNavy }}>
                <div style={{ display: "flex", gap: "16px", alignItems: "flex-start" }}>
                  <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "20px", fontWeight: 700, color: item.c, minWidth: "36px" }}>{item.n}</div>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "6px" }}>{item.t}</div>
                    <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>{item.desc}</div>
                  </div>
                </div>
              </div>
            ))}
          </div>

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Le azioni 1 e 2 hanno il maggior impatto immediato</strong> e possono essere implementate entro 2-4 settimane. Le azioni 3 e 4 richiedono un'integrazione tecnica più strutturata ma portano benefici duraturi sull'autonomia del bot. L'azione 5 è il passo abilitante per trasformare il voicebot in un vero assistente aziendale connesso ai dati in tempo reale.
          </div>
        </div>

        {/* ═══ 8. CATEGORIZZAZIONE ═══ */}
        <CategorizzazioneSection />

      </div>

      {/* ═══ AI CHAT ═══ */}
      <AiChat />

      {/* Footer */}
      <div style={{ textAlign: "center", padding: "2rem 1.5rem 3rem", fontSize: "12px", color: textLight }}>
        Report generato automaticamente · {fmt(T)} conversazioni analizzate · 17 feb – 13 mar 2026 · Ellysse · Divisione AI conversazionale di Maps Group
      </div>
    </div>
  );
}
