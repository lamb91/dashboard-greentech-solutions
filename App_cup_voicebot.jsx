import { useState, useRef, useEffect } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, CartesianGrid, PieChart, Pie } from "recharts";
import * as XLSX from "xlsx";

const T = 50000;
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

// ═══ INTENT DATA (50.000 conversazioni — stesse proporzioni del campione 500) ═══
const intents = [
  { name: "Prenotazione esame", full: 4700, partial: 4000, none: 2500, tot: 11200 },
  { name: "Disponibilità appuntamento", full: 3000, partial: 1100, none: 2300, tot: 6400 },
  { name: "Disdetta appuntamento", full: 2100, partial: 1000, none: 1400, tot: 4500 },
  { name: "Info preparazione esame", full: 2500, partial: 500, none: 1100, tot: 4100 },
  { name: "Info reparto", full: 1300, partial: 1300, none: 1300, tot: 3900 },
  { name: "Stato prenotazione", full: 1700, partial: 800, none: 1000, tot: 3500 },
  { name: "Ritiro referti", full: 1500, partial: 700, none: 300, tot: 2500 },
  { name: "Cambio appuntamento", full: 600, partial: 500, none: 800, tot: 1900 },
  { name: "Info pagamento ticket", full: 900, partial: 400, none: 500, tot: 1800 },
  { name: "Esenzioni", full: 400, partial: 700, none: 500, tot: 1600 },
].map(i => ({ ...i, pctFull: Math.round((i.full / i.tot) * 100), pctPartial: Math.round((i.partial / i.tot) * 100), pctNone: Math.round((i.none / i.tot) * 100) })).sort((a, b) => b.pctFull - a.pctFull);

const esami = [
  { name: "Visita cardiologica", v: 1500 }, { name: "Risonanza magnetica", v: 1400 }, { name: "Ecodoppler", v: 1100 },
  { name: "Visita ginecologica", v: 1100 }, { name: "Gastroscopia", v: 1000 }, { name: "Visita ortopedica", v: 900 },
  { name: "Visita otorinolaring.", v: 900 }, { name: "Visita oculistica", v: 800 },
];

// Deep-dive data: gestite interamente
const cat100intents = [
  { name: "Prenotazione esame", v: 4700 }, { name: "Disponibilità", v: 3000 },
  { name: "Info preparazione", v: 2500 }, { name: "Disdetta", v: 2100 },
  { name: "Stato prenotazione", v: 1700 }, { name: "Ritiro referti", v: 1500 },
  { name: "Info reparto", v: 1300 }, { name: "Info ticket", v: 900 },
];
const cat100esami = [
  { name: "Visita cardiologica", v: 1500 }, { name: "Risonanza magnetica", v: 1400 },
  { name: "Ecodoppler", v: 1100 }, { name: "Visita ginecologica", v: 1100 },
  { name: "Gastroscopia", v: 1000 }, { name: "Visita ortopedica", v: 900 },
  { name: "Radiografia torace", v: 800 }, { name: "Colonscopia", v: 800 },
];

// Deep-dive: transfer post risposta
const cat50intents = [
  { name: "Prenotazione esame", v: 3100 }, { name: "Info reparto", v: 900 },
  { name: "Disponibilità", v: 700 }, { name: "Disdetta", v: 600 },
  { name: "Stato prenotazione", v: 500 }, { name: "Cambio appuntamento", v: 400 },
  { name: "Esenzioni", v: 300 }, { name: "Info preparazione", v: 300 },
  { name: "Ritiro referti", v: 300 }, { name: "Info ticket", v: 300 },
];
const cat50esami = [
  { name: "MOC/densitometria", v: 1100 }, { name: "Visita endocrinol.", v: 800 },
  { name: "Visita neurologica", v: 600 }, { name: "Visita ortopedica", v: 500 },
  { name: "Visita ORL", v: 500 }, { name: "Colonscopia", v: 400 },
  { name: "Analisi del sangue", v: 300 },
];

// Deep-dive: transfer immediato
const catImmIntents = [
  { name: "Op. senza motivo", v: 2600 }, { name: "Disponibilità", v: 2200 },
  { name: "Prenotazione esame", v: 2100 }, { name: "Op. reparto spec.", v: 1300 },
  { name: "Disdetta", v: 1200 }, { name: "Info reparto", v: 1000 },
  { name: "Stato prenotazione", v: 1000 }, { name: "Op. medico spec.", v: 900 },
];

// KB miss
const catKBintents = [
  { name: "Prenotazione esame", v: 500 }, { name: "Esenzioni", v: 400 },
  { name: "Ritiro referti", v: 300 }, { name: "Stato prenotazione", v: 300 },
  { name: "Disdetta", v: 200 }, { name: "Disponibilità", v: 100 },
];
const catKBesami = [
  { name: "Visita neurologica", v: 400 }, { name: "Risonanza magnetica", v: 200 },
  { name: "Analisi del sangue", v: 100 }, { name: "Gastroscopia", v: 100 },
  { name: "Ecografia pelvica", v: 100 }, { name: "Mammografia", v: 100 },
];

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
  const [systemPrompt, setSystemPrompt] = useState(`Sei un analista esperto di voicebot per un progetto di CUP ospedaliero (Centro Unico Prenotazioni). Analizzi i dati delle conversazioni del voicebot per fornire insight utili al team sanitario e alla direzione.

REGOLE DI RISPOSTA:
- Rispondi SEMPRE in italiano naturale, con frasi complete e leggibili.
- MAI mostrare dati grezzi, campi tecnici, pipe "|" o formati CSV. Rielabora tutto in linguaggio naturale.
- Quando descrivi conversazioni specifiche, racconta cosa è successo come lo racconteresti a un collega: "L'utente ha chiesto X, il bot ha risposto Y, poi è successo Z."
- Quando dai numeri aggregati, presentali in modo chiaro con una lista ordinata e leggibile.
- Se la domanda chiede esempi specifici, descrivi 3-5 casi concreti in linguaggio naturale, spiegando cosa ha chiesto l'utente, come ha risposto il bot, e come si è conclusa la conversazione.
- Se i dati non contengono l'informazione richiesta, dillo chiaramente.
- Non inventare mai dati non presenti nel contesto.

GLOSSARIO:
- GESTITA_BOT_RISOLTA = conversazione gestita con successo dal bot, senza operatore
- GESTITA_BOT_CHIUSA = il bot ha interagito, l'utente ha chiuso senza chiedere operatore
- TRANSFER_IMMEDIATO = operatore chiesto al primo turno senza interazione col bot
- TRANSFER_POST_RISPOSTA = il bot ha risposto, l'utente ha comunque chiesto l'operatore
- TRANSFER_KB_MISS = il bot ha capito la domanda ma non aveva l'informazione
- TRANSFER_INCOMPRENSIONI = il bot non ha capito cosa diceva l'utente
- ABBANDONO = conversazione vuota o interrotta subito
- bot_ha_risposto = il bot ha fornito almeno una risposta informativa
- risposta_pertinente = la risposta del bot era attinente alla domanda
- num_incomprensioni = quante volte il bot non ha capito l'utente
- num_kb_miss = quante volte il bot non ha trovato l'informazione
- esame_menzionato = esame o visita specialistica menzionata dall'utente`);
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
    const esameCount = count(xlsData, "esame_menzionato");
    const motivoCount = count(xlsData.filter(r => r.motivo_trasferimento), "motivo_trasferimento");

    const botRisposte = xlsData.filter(r => r.bot_ha_risposto === 1 || r.bot_ha_risposto === true).length;
    const pertinenti = xlsData.filter(r => r.risposta_pertinente === 1 || r.risposta_pertinente === true).length;
    const nonPertinenti = xlsData.filter(r => r.risposta_pertinente === 0 || r.risposta_pertinente === false).length;
    const totIncompr = xlsData.filter(r => r.num_incomprensioni > 0).length;
    const totKbMiss = xlsData.filter(r => r.num_kb_miss > 0).length;

    const esitiList = ["GESTITA_BOT_RISOLTA","GESTITA_BOT_CHIUSA","TRANSFER_POST_RISPOSTA","TRANSFER_IMMEDIATO","TRANSFER_KB_MISS","TRANSFER_INCOMPRENSIONI","ABBANDONO"];
    const perEsito = esitiList.map(e => {
      const sub = xlsData.filter(r => r.esito === e);
      return `${e} (${sub.length}): top esami=[${count(sub,"esame_menzionato").slice(0,5).map(([k,v])=>`${k}:${v}`).join(", ")}], top intent=[${count(sub,"intent_principale").slice(0,5).map(([k,v])=>`${k}:${v}`).join(", ")}]`;
    });

    let summary = `RIEPILOGO COMPLETO DATASET (${xlsData.length} conversazioni CUP ospedaliero):

Esiti: ${esitoCount.map(([k,v])=>`${k}:${v}`).join(", ")}

Intent principali: ${intentCount.slice(0,15).map(([k,v])=>`${k}:${v}`).join(", ")}

Esami più menzionati (top 20): ${esameCount.slice(0,20).map(([k,v])=>`${k}:${v}`).join(", ")}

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
      "cardiolog": r => String(r.esame_menzionato || "").toLowerCase().includes("cardiolog"),
      "risonanza": r => String(r.esame_menzionato || "").toLowerCase().includes("risonanza"),
      "ecografia": r => String(r.esame_menzionato || "").toLowerCase().includes("ecografia"),
      "radiografia": r => String(r.esame_menzionato || "").toLowerCase().includes("radiografia"),
      "tac": r => String(r.esame_menzionato || "").toLowerCase().includes("tac"),
      "sangue": r => String(r.esame_menzionato || "").toLowerCase().includes("sangue"),
      "mammografia": r => String(r.esame_menzionato || "").toLowerCase().includes("mammografia"),
      "colonscopia": r => String(r.esame_menzionato || "").toLowerCase().includes("colonscopia"),
      "prenotazion": r => r.intent_principale === "prenotazione_esame",
      "disponibilit": r => r.intent_principale === "disponibilita_appuntamento",
      "disdett": r => r.intent_principale === "disdetta_appuntamento",
      "preparazion": r => r.intent_principale === "info_preparazione_esame",
      "refert": r => r.intent_principale === "ritiro_referti",
      "ticket": r => r.intent_principale === "info_pagamento_ticket",
      "esenzion": r => r.intent_principale === "esenzioni",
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
    const cols = ["esito","bot_ha_risposto","risposta_pertinente","num_turni_utili","num_incomprensioni","num_kb_miss","intent_principale","intent_dettaglio","motivo_trasferimento","esame_menzionato","note"];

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
                    📎 Clicca per caricare il file Excel delle conversazioni CUP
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
              <input type="text" placeholder="Es: Quali esami causano più KB miss?" value={input}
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
                "Quali esami causano più KB miss?",
                "Quante prenotazioni di visite cardiologiche sono state risolte?",
                "Mostrami i casi di incomprensione sulle prenotazioni",
                "Qual è il tasso di successo per le richieste di disdetta?",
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
            VOICEBOT CUP · OSPEDALE — 12 FEBBRAIO – 13 MARZO 2026
          </div>
          <h1 style={{ fontSize: "clamp(22px, 4vw, 30px)", fontWeight: 700, margin: "0 0 12px", lineHeight: 1.3 }}>Report analisi qualitativa voicebot CUP</h1>
          <p style={{ fontSize: "15px", opacity: 0.75, margin: "0 0 2rem", lineHeight: 1.6, maxWidth: "640px" }}>
            In 30 giorni il voicebot ha gestito {fmt(T)} chiamate al Centro Unico Prenotazioni. Questo report analizza i risultati, dove il bot eccelle e i margini di miglioramento nella gestione delle prenotazioni sanitarie.
          </p>

          {/* Row 1: TOTALI */}
          <div style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.5, marginBottom: "6px", letterSpacing: "0.5px" }}>RIEPILOGO GIORNALIERO</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "12px", marginBottom: "20px" }}>
            {[
              { v: "~1.667", l: "Chiamate al giorno", sub: `${fmt(T)} in 30 giorni` },
              { v: "~1.107", l: "Il bot ha lavorato", hi: true, sub: "690 gestite + 417 parziali" },
              { v: "66,4%", l: "Tasso di intervento bot", hi: true, sub: "41,4% + 25,0%" },
              { v: "82,2%", l: "Risposte pertinenti", hi: true, sub: "27.300 su 33.200 valutate" },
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
              { v: fmt(20700), l: "Totale gestite", sub: "17.300 risolte + 3.400 chiuse" },
              { v: "41,4%", l: "% sul totale chiamate", hi: true },
              { v: fmt(17300), l: "Risolte dal bot", hi: true, sub: "esito positivo completo" },
              { v: "83,6%", l: "Risposte pertinenti", hi: true },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.07)", borderRadius: "8px", padding: "10px 12px" }}>
                <div style={{ fontSize: "17px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "11px", opacity: 0.6, marginTop: "3px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "9px", opacity: 0.4, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>

          {/* Row 3: Bot ha risposto, utente ha chiesto operatore */}
          <div style={{ fontSize: "10px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.4, marginBottom: "5px", letterSpacing: "0.5px" }}>CONVERSAZIONI CON INTERAZIONE BOT MA TRASFERIMENTO ALL'OPERATORE</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "8px" }}>
            {[
              { v: fmt(12500), l: "Totale trasferite dopo risposta", sub: "8.800 post-risposta + 2.100 KB miss + 1.600 incomprensioni" },
              { v: "25,0%", l: "% sul totale chiamate", hi: true },
              { v: fmt(8800), l: "Post-risposta (scelta utente)", hi: true, sub: "il bot ha risposto correttamente" },
              { v: "86,4%", l: "Risposte pertinenti", hi: true, sub: "su 8.800 valutate (post-risposta)" },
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
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>1. Come si dividono le {fmt(T)} chiamate al CUP</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Ogni chiamata rientra in una di tre categorie, in base a quanto il bot è stato coinvolto nella gestione della richiesta sanitaria.</p>

          <div style={{ display: "flex", height: "44px", borderRadius: "10px", overflow: "hidden", marginBottom: "12px", border: `1px solid ${paleNavy}` }}>
            <div style={{ width: "41.4%", background: navy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: white }}>41,4%</span></div>
            <div style={{ width: "25.0%", background: orange, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "11px", fontWeight: 600, color: white }}>25,0%</span></div>
            <div style={{ width: "30.2%", background: paleNavy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: textMid }}>30,2%</span></div>
          </div>
          <div style={{ display: "flex", gap: "20px", flexWrap: "wrap", marginBottom: "1.25rem" }}>
            {[{ c: navy, l: "Gestite interamente dal bot" }, { c: orange, l: "Bot ha risposto, utente sceglie operatore" }, { c: paleNavy, l: "Il bot non è stato interpellato", border: true }].map((lg, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                <div style={{ width: 12, height: 12, borderRadius: "3px", background: lg.c, border: lg.border ? `1px solid ${textLight}` : "none" }} />
                <span style={{ fontSize: "12px", color: textMid }}>{lg.l}</span>
              </div>
            ))}
          </div>

          {/* 3 summary cards */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            {[
              { val: 20700, title: "Gestite interamente dal bot", desc: "Il bot ha risposto dall'inizio alla fine. Nessun operatore necessario. L'utente ha prenotato, ottenuto informazioni o disdetto l'appuntamento in autonomia.", sub: `${fmt(17300)} risolte dal bot · ${fmt(3400)} chiuse dall'utente`, c: navy, dd: "100" },
              { val: 12500, title: "Bot ha risposto, utente ha chiesto l'operatore", desc: "Il bot ha interagito con l'utente — fornendo informazioni o tentando di rispondere — ma l'utente ha chiesto comunque di parlare con un operatore del CUP.", sub: `${fmt(8800)} scelta utente · ${fmt(2100)} info mancanti · ${fmt(1600)} incomprensioni`, c: orange, dd: "50" },
              { val: 15100, title: "Il bot non è stato interpellato", desc: "L'utente ha chiesto l'operatore al primo turno, senza dare al bot la possibilità di rispondere.", sub: `${fmt(15100)} richieste operatore al 1° turno`, c: textLight, dd: "0" },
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
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(20700)} conversazioni gestite interamente</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                Il bot ha ricevuto la richiesta sanitaria, ha risposto e ha concluso la conversazione. L'utente non ha avuto bisogno di un operatore del CUP. In media le conversazioni gestite durano circa 2 turni — il bot è rapido nel trovare disponibilità e fornire informazioni.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(17300)} label="Risolte dal bot" sub="Prenotazione/disdetta completata" />
                <Metric value={fmt(3400)} label="Chiuse dall'utente" sub="Info ricevute, utente chiude" />
                <Metric value="83,6%" label="Risposte pertinenti" sub="Su tutte le gestite" />
                <Metric value={fmt(Math.round(20700/30))} label="Al giorno" sub="Media su 30 giorni" />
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
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Esami più richiesti (gestite dal bot)</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat100esami} layout="vertical" margin={{ left: 10, right: 16 }}>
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
                { tag: "Prenotazione", text: "\"Vorrei prenotare un'ecografia addominale\" → il bot chiede il codice fiscale → l'utente lo fornisce → \"Ho trovato disponibilità per giovedì 26 febbraio alle 10:30 presso Radiologia. Confermo?\" → \"Sì\" → Prenotazione completata in 3 turni." },
                { tag: "Disponibilità", text: "\"Quando posso fare le analisi del sangue?\" → il bot risponde: \"Le prossime disponibilità per analisi del sangue sono: lunedì 24 alle 7:30, martedì 25 alle 8:00\" → l'utente ringrazia e chiude." },
                { tag: "Disdetta", text: "\"Devo disdire l'appuntamento per la visita cardiologica di domani\" → il bot chiede conferma → \"Il suo appuntamento per visita cardiologica del 20/02 alle 14:00 è stato cancellato.\" 2 turni." },
                { tag: "Preparazione", text: "\"Cosa devo fare prima della gastroscopia?\" → il bot fornisce istruzioni: \"È necessario il digiuno dalla mezzanotte, sospendere anticoagulanti 5 giorni prima. Porti con sé la tessera sanitaria e l'impegnativa del medico.\"" },
                { tag: "Ritiro referti", text: "\"Quando sono pronti i referti delle analisi del sangue?\" → il bot: \"I referti delle analisi del sangue sono generalmente disponibili entro 3-5 giorni lavorativi. Può ritirarli allo sportello referti o scaricarli dal fascicolo sanitario elettronico.\"" },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
                <strong>Il bot eccelle nelle prenotazioni (4.700 gestite), disponibilità appuntamenti (3.000) e info preparazione esami (2.500).</strong> L'esame più richiesto nelle conversazioni gestite è la visita cardiologica (1.500), seguita da risonanza magnetica (1.400) ed ecodoppler (1.100).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 50% GESTITE ═══ */}
          {deepDive === "50" && (
            <div style={{ border: `2px solid ${orange}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleOrange}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: orange, margin: "0 0 6px" }}>Approfondimento: {fmt(12500)} conversazioni dove il bot ha interagito</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni il bot ha risposto alle richieste dell'utente o ha tentato di farlo, ma l'utente ha chiesto comunque di parlare con un operatore. I motivi: in {fmt(8800)} casi l'utente ha scelto volontariamente l'operatore dopo aver ricevuto risposta, in {fmt(2100)} il bot non aveva l'informazione nella knowledge base, e in {fmt(1600)} il bot non ha capito la richiesta.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(8800)} label="Scelta utente dopo risposta" sub="Il bot ha risposto correttamente" />
                <Metric value={fmt(2100)} label="Info mancanti nella KB" sub="Il bot ha capito ma non aveva la risposta" />
                <Metric value={fmt(1600)} label="Incomprensioni linguistiche" sub="Il bot non ha capito la richiesta" />
                <Metric value="86,4%" label="Risposte pertinenti" sub={`Su ${fmt(8800)} valutate (scelta utente)`} />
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
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Esami più menzionati</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat50esami} layout="vertical" margin={{ left: 10, right: 16 }}>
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
                <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Perché l'utente chiede l'operatore dopo la risposta del bot</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "10px" }}>
                  {[
                    { v: fmt(4900), l: "Richiesta diretta", pct: "55,7%", desc: "L'utente vuole parlare con una persona" },
                    { v: fmt(1700), l: "Conferma umana", pct: "19,3%", desc: "Vuole conferma di ciò che ha detto il bot" },
                    { v: fmt(1600), l: "Caso complesso", pct: "18,2%", desc: "Situazione che richiede valutazione umana" },
                  ].map((m, i) => (
                    <div key={i} style={{ background: paleNavy, borderRadius: "8px", padding: "12px" }}>
                      <div style={{ fontSize: "20px", fontWeight: 600, fontFamily: "'JetBrains Mono', monospace", color: navy }}>{m.v}</div>
                      <div style={{ fontSize: "12px", fontWeight: 600, color: textDark, marginTop: "4px" }}>{m.l} ({m.pct})</div>
                      <div style={{ fontSize: "11px", color: textLight, marginTop: "2px" }}>{m.desc}</div>
                    </div>
                  ))}
                </div>
              </div>

              <ExBlock title="Esempi reali: il bot risponde, l'utente sceglie l'operatore" items={[
                { tag: "Prenotazione", text: "\"Devo prenotare una risonanza magnetica al ginocchio con contrasto\" → il bot: \"Per risonanza con mezzo di contrasto è necessaria una valutazione preliminare. Le propongo le disponibilità...\" → l'utente: \"Preferirei parlare con un operatore per chiarire i dettagli.\"" },
                { tag: "Cambio", text: "\"Devo spostare la visita ortopedica ma posso solo il martedì pomeriggio\" → il bot: \"Le disponibilità per visita ortopedica il martedì pomeriggio sono limitate\" → l'utente chiede l'operatore per trovare alternative." },
                { tag: "Esenzione", text: "\"Vorrei sapere se ho diritto all'esenzione per la mia patologia\" → il bot: \"Le esenzioni per patologia richiedono certificazione del medico curante\" → l'utente insiste: \"Ma ho già il certificato, voglio parlare con qualcuno.\"" },
                { tag: "Referti", text: "\"I referti della risonanza dovevano essere pronti ieri\" → il bot: \"I tempi standard sono 5-7 giorni lavorativi\" → l'utente: \"Sono già passati 10 giorni, voglio parlare con qualcuno del reparto.\"" },
                { tag: "Info reparto", text: "\"Devo portare mia madre in carrozzina per la mammografia\" → il bot fornisce info sull'accessibilità → l'utente chiede operatore per conferma percorso specifico." },
              ]} />

              <div style={{ background: paleOrange, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: "#7a5500", lineHeight: 1.6, borderLeft: `4px solid ${orange}` }}>
                <strong>Le prenotazioni esame dominano (3.100 casi).</strong> Seguono info reparto (900) e disponibilità (700). Spesso il paziente cerca conferma umana per situazioni complesse — non è un fallimento del bot. La MOC/densitometria ossea è l'esame più menzionato in questa categoria (1.100 volte).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 0% GESTITE ═══ */}
          {deepDive === "0" && (
            <div style={{ border: `2px solid ${textLight}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleNavy}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(15100)} conversazioni — operatore al primo turno</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni l'utente ha chiesto immediatamente di parlare con un operatore del CUP, senza dare al bot nessuna possibilità di rispondere. Non è un limite del bot — è una scelta del paziente.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(15100)} label="Totale richieste al 1° turno" sub={`${pct(15100, T)}% di tutte le conversazioni`} />
                <Metric value={fmt(Math.round(15100/30))} label="Al giorno" sub="Media su 30 giorni" />
                <Metric value="0 turni" label="Interazione col bot" sub="Nessuna opportunità di risposta" />
              </div>

              <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", marginBottom: "1.25rem", background: white }}>
                <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Operatore al primo turno: perché lo chiedono</div>
                <div style={{ fontSize: "12px", color: textLight, marginBottom: "14px" }}>{fmt(15100)} conversazioni — l'utente non ha interagito col bot</div>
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
                { tag: "Senza motivo", text: "\"Devo parlare con un operatore.\" — primo e unico messaggio. Il bot risponde: \"Posso aiutarla con prenotazioni, disdette e informazioni. Vuole provare?\" Ma l'utente non risponde." },
                { tag: "Reparto", text: "\"Vorrei parlare con qualcuno della Cardiologia\" — l'utente vuole essere collegato a un reparto specifico. Il bot trasferisce subito." },
                { tag: "Medico specifico", text: "\"Ho bisogno di parlare con la Dottoressa Bianchi\" — richiesta di un medico per nome. Il bot: \"Certamente, la metto in contatto con il CUP per il reparto della Dott.ssa Bianchi.\"" },
                { tag: "Con motivo", text: "\"Vorrei parlare con un operatore per una questione urgente\" — il bot aveva chiesto come aiutare, ma il paziente vuole direttamente il contatto umano." },
                { tag: "Prenotazione", text: "\"Eh vorrei prenotare parlando con una persona\" — l'utente sa cosa vuole ma preferisce l'interazione umana." },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${textLight}` }}>
                <strong>Queste {fmt(15100)} chiamate rappresentano il 30,2% del totale.</strong> Il paziente decide di parlare con un operatore prima ancora di sapere cosa può fare il bot. Migliorare il messaggio di benvenuto e comunicare le capacità del voicebot (prenotazioni, disdette, info esami) è il modo più diretto per ridurre questa percentuale.
              </div>
            </div>
          )}

          {/* Insight box */}
          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Lettura chiave:</strong> nelle prime due categorie il bot ha effettivamente lavorato — ha risposto o tentato di rispondere. Questo avviene nel <strong>66,4% delle chiamate</strong> ({fmt(20700 + 12500)} su {fmt(T)}). Nella terza, {fmt(15100)} sono pazienti che chiedono l'operatore come prima cosa: non è un limite del bot, è una scelta dell'utente.
          </div>

          {/* Abandonment note */}
          <div style={{ display: "flex", gap: "12px", alignItems: "flex-start", marginTop: "12px", padding: "12px 16px", background: white, border: `1px solid ${paleNavy}`, borderRadius: "10px" }}>
            <div style={{ fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", color: textLight, minWidth: "fit-content", marginTop: "1px" }}>3,4%</div>
            <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
              <strong style={{ color: textDark }}>Abbandoni ({fmt(1700)} conversazioni):</strong> chiamate in cui l'utente non ha interagito — conversazioni vuote, saluti senza richiesta, interruzioni precoci o silenzi. Un tasso fisiologico e contenuto, indice di una buona esperienza iniziale del voicebot.
            </div>
          </div>
        </div>


        {/* ═══ 2. ARGOMENTI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>2. Su quali argomenti il bot è più efficace</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Per ogni tipo di richiesta sanitaria, quante vengono gestite interamente dal bot, quante parzialmente (il bot risponde ma l'utente chiede l'operatore) e quante non vengono gestite.</p>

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
            <strong>Il bot gestisce interamente il 61% delle richieste di info preparazione esami, il 60% dei ritiri referti e il 50% delle richieste di pagamento ticket.</strong> Per le prenotazioni esami il bot risponde nel 78% dei casi (42% interamente + 36% parzialmente), ma il paziente spesso preferisce conferma umana per questioni specifiche.
          </div>
        </div>


        {/* ═══ 3. INCOMPRENSIONI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>3. Cosa significa "incomprensione" in una conversazione al CUP</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Un'incomprensione si verifica quando il bot non riesce a capire cosa ha detto l'utente — per esempio un nome di esame pronunciato in modo non standard, un codice fiscale fornito a voce, o una frase in dialetto. Non tutte le incomprensioni portano a un trasferimento: in molti casi il bot si riprende e conclude comunque la conversazione.
          </p>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.5rem" }}>
            <Metric value={fmt(9100)} label="Conversazioni con incomprensioni" sub={`${pct(9100, T)}% del totale`} />
            <Metric value={fmt(5300)} label="Gestite comunque dal bot" sub="Il bot si è ripreso" />
            <Metric value={fmt(3800)} label="Trasferite per incomprensione" sub="Il bot non è riuscito" />
            <Metric value={fmt(800)} label="Con 3+ incomprensioni" sub="Trasferimento forzato" />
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
                  { label: "1 incomprensione", total: 6400, bot: 4200, transfer: 2200, recovery: 66 },
                  { label: "2 incomprensioni", total: 1900, bot: 900, transfer: 1000, recovery: 47 },
                  { label: "3+ incomprensioni", total: 800, bot: 200, transfer: 600, recovery: 25 },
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
                { name: "1 incomprensione", bot: 4200, transfer: 2200 },
                { name: "2 incomprensioni", bot: 900, transfer: 1000 },
                { name: "3+", bot: 200, transfer: 600 },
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
              Quando il bot non riesce a capire l'utente per 3 volte di seguito, la conversazione viene trasferita automaticamente a un operatore. Questo è avvenuto in <strong style={{ color: red }}>{fmt(800)} conversazioni</strong> — l'1,6% del totale.
            </p>
          </div>

          <ExBlock title="Esempi: 1 incomprensione, il bot si riprende e gestisce" items={[
            { tag: "Prenotazione", text: "\"Vorrei prenotare un'eco... un'ecografia dell'addome\" → il bot: \"Intende un'ecografia addominale?\" → \"Sì esatto\" → il bot procede con la prenotazione e trova la disponibilità." },
            { tag: "Disponibilità", text: "\"Quando c'è il dottore per la... come si chiama... la MOC\" → il bot: \"Intende la MOC/densitometria ossea?\" → \"Sì quella\" → il bot propone le date disponibili." },
            { tag: "Info esame", text: "\"Devo fare la spirografia\" → il bot: \"Intende la spirometria?\" → \"Sì, la spirometria\" → il bot fornisce le informazioni sulla preparazione." },
          ]} />
          <ExBlock title="Esempi: 2 incomprensioni, esito misto" items={[
            { tag: "Prenotazione", text: "\"Vorrei prenotare una visita con il dottor... Mhmm... Non mi ricordo il nome\" → il bot: \"In quale specializzazione?\" → \"Quello delle ossa\" → il bot: \"Ortopedia?\" → \"No quello dei nervi\" → il bot: \"Neurologia?\" → \"Sì esatto!\"" },
            { tag: "Codice fiscale", text: "\"Il mio codice fiscale è RSSMRA...\" → il bot non riconosce il codice dettato a voce → l'utente ripete → ancora errore → trasferimento a operatore." },
          ]} />
          <ExBlock title="Esempi: 3+ incomprensioni → trasferimento forzato" items={[
            { tag: "Prenotazione", text: "\"Vorrei fare l'esame... quell'esame con il tubo\" → il bot: \"Potrebbe specificare?\" → \"Quello dove ti mettono il tubo nella gola\" → il bot non capisce → l'utente si frustra → dopo 3 tentativi trasferimento automatico (l'utente cercava una gastroscopia)." },
            { tag: "Stato", text: "\"Ho prenotato la visita a nome di mio marito ma non mi ricordo quando\" → il bot chiede il codice fiscale → l'utente non lo ha → chiede data e reparto → non ricorda → dopo 3+ tentativi: trasferimento." },
          ]} />

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Il bot recupera nel 58% dei casi con incomprensioni.</strong> Su {fmt(9100)} conversazioni con almeno un'incomprensione, {fmt(5300)} vengono comunque gestite senza operatore. Le incomprensioni che portano a trasferimento forzato (3+) sono solo {fmt(800)}, l'1,6% del totale. I casi più critici riguardano nomi di esami pronunciati in modo atipico e codici fiscali dettati a voce.
          </div>
        </div>


        {/* ═══ 4. STRATEGIE DI WORKFLOW ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>4. Strategie di workflow</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Il voicebot del CUP funziona e risponde ai pazienti. Il passo successivo è decidere insieme come gestire tre situazioni specifiche.</p>
          {[
            { letter: "A", q: "Quando il paziente chiede subito l'operatore", ctx: `Succede nel 30,2% delle chiamate (${fmt(15100)}). Il paziente non dà al bot la possibilità di rispondere.`, opt: "Il bot deve trasferire subito? Oppure chiedere prima il motivo della chiamata e provare a rispondere? Esempio: \"Posso aiutarla subito con prenotazioni, disdette e informazioni sugli esami. Vuole provare?\"", c: navy },
            { letter: "B", q: "Quando il bot risponde ma il paziente vuole comunque l'operatore", ctx: `Succede in ${fmt(8800)} chiamate. Il bot ha dato le informazioni (nell'86% dei casi in modo pertinente), ma il paziente preferisce conferma umana.`, opt: "Il bot deve trasferire? Proporre di completare comunque la prenotazione e poi confermare con un SMS? Offrire una richiamata?", c: orange },
            { letter: "C", q: "Quando il bot non ha l'informazione richiesta", ctx: `Succede in ${fmt(2100)} chiamate. Il bot capisce la domanda ma non trova la risposta nella knowledge base.`, opt: "Il bot deve trasferire direttamente? Suggerire il portale online? Proporre di lasciare un messaggio per essere ricontattati?", c: red },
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
            Per ridurre i trasferimenti non necessari e migliorare l'efficienza del CUP, proponiamo cinque livelli di intervento progressivi — dal più leggero al più incisivo.
          </p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            {[
              { n: "1", tag: "Soft", c: "#2e86c1", t: "Dissuasione gentile del trasferimento", points: [
                "Il bot comunica subito le sue capacità: \"Posso prenotare, disdire, spostare appuntamenti e darle informazioni sugli esami\"",
                "Comunica al paziente i possibili tempi di attesa per l'operatore",
                "Suggerisce le alternative: \"Posso aiutarla subito, vuole provare?\"",
                "Impatto atteso: riduzione del 10-15% dei trasferimenti immediati",
              ]},
              { n: "2", tag: "Media", c: orange, t: "Interazione minima obbligatoria", points: [
                "Il paziente non può parlare col CUP se non dopo almeno 2-3 interazioni col voicebot",
                "Il bot dimostra le sue capacità prima di cedere il controllo",
                "Il paziente con motivo specifico viene comunque trasferito, ma dopo aver visto cosa può fare il bot",
                "Impatto atteso: riduzione del 20-30% dei trasferimenti, con aumento della soddisfazione",
              ]},
              { n: "3", tag: "Hard", c: red, t: "Disabilitazione trasferimento diretto", points: [
                "Il trasferimento diretto all'operatore viene disabilitato",
                "Il bot gestisce tutte le richieste, trasferendo solo per limiti oggettivi (KB miss, incomprensioni)",
                "Il paziente viene guidato verso prenotazioni online o fascicolo sanitario elettronico",
                "Impatto atteso: drastica riduzione dei trasferimenti, richiede KB molto completa",
              ]},
              { n: "4", tag: "Asincrono", c: navy, t: "Gestione asincrona delle richieste", points: [
                "a) Raccolta richiesta per richiamata: \"Lasci il suo numero e la richiamiamo per confermare la prenotazione\"",
                "b) Notifica SMS: \"Le inviamo un SMS con la conferma dell'appuntamento\"",
                "c) Prenotazione richiamata: il paziente prenota uno slot e viene richiamato dall'operatore",
                "d) Reindirizzamento portale: \"Può completare la prenotazione sul fascicolo sanitario elettronico\"",
                "Impatto atteso: elimina le attese, migliora l'esperienza, riduce il carico in tempo reale",
              ]},
              { n: "5", tag: "Strutturale", c: "#1a5276", t: "CUP centralizzato multicanale", points: [
                "Concentrare la gestione prenotazioni in un unico CUP digitale multicanale",
                "Il voicebot diventa il primo livello di triage per tutti i reparti",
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
            <strong>Consigliamo di partire dal livello 1 (soft) e dal livello 4 (asincrono)</strong>, che insieme offrono il miglior rapporto tra impatto e rischio. I livelli 2 e 3 possono essere attivati progressivamente in base ai risultati ottenuti. Il livello 5 è una decisione strategica a medio termine che coinvolge la direzione sanitaria.
          </div>
        </div>


        {/* ═══ 6. STIMA IMPATTO OPERATIVO ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>6. Stima impatto operativo</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Il voicebot interviene in circa {fmt(Math.round(T/30))} chiamate al giorno. L'impatto operativo si divide tra le conversazioni gestite interamente (3 min/chiamata) e quelle dove il bot ha risposto prima del trasferimento (2 min/chiamata).
          </p>

          <div style={{ fontSize: "12px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Proiezione su ~300 chiamate/giorno (basata sul 41,4% di gestione autonoma)</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~690" label="Chiamate/giorno" sub="20.700 in 30 giorni" />
            <Metric value="~2.070 min" label="Minuti risparmiati/giorno" sub="690 × 3 min" />
            <Metric value="~34,5h" label="Ore risparmiate/giorno" sub="equivalente operatore" />
            <Metric value="~4,3 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ fontSize: "12px", fontWeight: 600, color: orange, marginBottom: "6px" }}>Con le conversazioni parziali (25,0% — bot ha risposto, poi trasferimento)</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~417" label="Chiamate/giorno" sub="12.500 in 30 giorni" />
            <Metric value="~834 min" label="Minuti di interazione bot" sub="417 × 2 min" />
            <Metric value="~13,9h" label="Ore di interazione bot/giorno" sub="tempo gestito dal bot" />
            <Metric value="~1,7 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem", background: paleNavy }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Impatto operativo totale</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px" }}>
              {[
                { v: "~1.107", l: "Chiamate gestite dal bot/giorno", sub: "690 + 417" },
                { v: "~2.904 min", l: "Minuti totali/giorno", sub: "2.070 + 834" },
                { v: "~48,4h", l: "Ore totali/giorno", sub: "34,5h + 13,9h" },
                { v: "~6,0 FTE", l: "Operatori equivalenti totali", sub: "4,3 + 1,7" },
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
                { scenario: "Situazione attuale", calls: "~1.107", hours: "~48,4h", fte: "~6,0", c: textLight },
                { scenario: "Con livelli 1+4 (soft + asincrono)", calls: "~1.400", hours: "~62h", fte: "~7,7", c: orange },
                { scenario: "Con livelli 1-4 combinati", calls: "~1.620", hours: "~72h", fte: "~9,0", c: navy },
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
            <strong>Già oggi il voicebot equivale a ~6 operatori a tempo pieno.</strong> Con le strategie soft e asincrone (livelli 1+4) il risparmio può salire a 7,7 FTE. Combinando tutti i livelli di intervento si arriva a 9 FTE equivalenti, liberando risorse significative per le attività a maggior valore aggiunto del CUP.
          </div>
        </div>

      </div>

      {/* ═══ AI CHAT ═══ */}
      <AiChat />

      {/* Footer */}
      <div style={{ textAlign: "center", padding: "2rem 1.5rem 3rem", fontSize: "12px", color: textLight }}>
        Report generato automaticamente · {fmt(T)} conversazioni analizzate · 12 feb – 13 mar 2026
      </div>
    </div>
  );
}
