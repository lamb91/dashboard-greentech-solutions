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

const intents = [
  { name: "Saldo e movimenti", full: 412, partial: 18, none: 45, tot: 475 },
  { name: "Info carte di credito/debito", full: 289, partial: 35, none: 52, tot: 376 },
  { name: "Mutui e finanziamenti", full: 178, partial: 124, none: 87, tot: 389 },
  { name: "Bonifici e pagamenti", full: 687, partial: 96, none: 142, tot: 925 },
  { name: "Home banking e app", full: 524, partial: 312, none: 198, tot: 1034 },
  { name: "Info conto corrente", full: 356, partial: 48, none: 67, tot: 471 },
  { name: "Blocco carta / emergenze", full: 891, partial: 42, none: 28, tot: 961 },
  { name: "Investimenti e titoli", full: 98, partial: 187, none: 134, tot: 419 },
  { name: "Assistenza tecnica digitale", full: 245, partial: 478, none: 312, tot: 1035 },
  { name: "Apertura/chiusura conto", full: 67, partial: 156, none: 89, tot: 312 },
].map(i => ({ ...i, pctFull: Math.round((i.full / i.tot) * 100), pctPartial: Math.round((i.partial / i.tot) * 100), pctNone: Math.round((i.none / i.tot) * 100) })).sort((a, b) => b.pctFull - a.pctFull);

const products = [
  { name: "Conto corrente", v: 412 }, { name: "Carta di credito", v: 289 }, { name: "Mutuo casa", v: 178 },
  { name: "Home banking", v: 165 }, { name: "Prestito personale", v: 134 }, { name: "Investimenti", v: 98 },
];

// Deep-dive data
const cat100intents = [
  { name: "Blocco carta", v: 891 }, { name: "Bonifici", v: 687 }, { name: "Home banking", v: 524 },
  { name: "Saldo/movimenti", v: 412 }, { name: "Info conto", v: 356 }, { name: "Carte", v: 289 },
  { name: "Assist. tecnica", v: 245 }, { name: "Mutui", v: 178 }, { name: "Investimenti", v: 98 },
  { name: "Apertura conto", v: 67 },
];
const cat100products = [
  { name: "Carta di credito", v: 156 }, { name: "Conto corrente", v: 134 }, { name: "Home banking", v: 98 },
  { name: "Bonifico SEPA", v: 87 }, { name: "Carta prepagata", v: 72 }, { name: "Mutuo", v: 54 },
  { name: "App mobile", v: 48 },
];

const cat50intents = [
  { name: "Assist. tecnica", v: 478 }, { name: "Home banking", v: 312 }, { name: "Investimenti", v: 187 },
  { name: "Apertura conto", v: 156 }, { name: "Mutui", v: 124 }, { name: "Bonifici", v: 96 },
  { name: "Op. con motivo", v: 89 }, { name: "Consulente dedicato", v: 78 },
  { name: "Info conto", v: 48 }, { name: "Carte", v: 35 },
];
const cat50products = [
  { name: "Home banking", v: 198 }, { name: "App mobile", v: 134 }, { name: "Mutuo casa", v: 97 },
  { name: "Prestito personale", v: 76 }, { name: "Conto deposito", v: 54 }, { name: "Carta di credito", v: 43 },
  { name: "Fondo investimento", v: 32 },
];

const catImmIntents = [
  { name: "Op. senza motivo", v: 4870 }, { name: "Filiale specifica", v: 1680 },
  { name: "Consulente dedicato", v: 1340 }, { name: "Op. con motivo", v: 612 },
  { name: "Reclamo", v: 287 }, { name: "Info filiale", v: 95 },
];
const catKBintents = [
  { name: "Mutui/prestiti", v: 245 }, { name: "Investimenti", v: 198 }, { name: "Altro", v: 142 },
  { name: "Assicurazioni", v: 112 }, { name: "Assist. tecnica", v: 89 },
  { name: "Normativa", v: 67 }, { name: "Carte", v: 52 },
];
const catKBproducts = [
  { name: "Mutuo tasso fisso", v: 67 }, { name: "Fondo pensione", v: 45 }, { name: "Prestito personale", v: 38 },
  { name: "Polizza vita", v: 32 }, { name: "Carta revolving", v: 24 }, { name: "Conto deposito", v: 19 },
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
  const [systemPrompt, setSystemPrompt] = useState(`Sei un analista esperto di voicebot per un progetto di customer care bancario (banca retail). Analizzi i dati delle conversazioni del voicebot per fornire insight utili al team.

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
- num_kb_miss = quante volte il bot non ha trovato l'informazione`);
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
    const prodCount = count(xlsData, "prodotto_menzionato");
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

    let summary = `RIEPILOGO COMPLETO DATASET (${xlsData.length} conversazioni):

Esiti: ${esitoCount.map(([k,v])=>`${k}:${v}`).join(", ")}

Intent principali: ${intentCount.slice(0,15).map(([k,v])=>`${k}:${v}`).join(", ")}

Prodotti/servizi più menzionati (top 30): ${prodCount.slice(0,30).map(([k,v])=>`${k}:${v}`).join(", ")}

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
      "mutuo": r => String(r.prodotto_menzionato || "").toLowerCase().includes("mutuo"),
      "carta": r => String(r.prodotto_menzionato || "").toLowerCase().includes("carta"),
      "conto": r => String(r.prodotto_menzionato || "").toLowerCase().includes("conto"),
      "bonifico": r => String(r.prodotto_menzionato || "").toLowerCase().includes("bonifico"),
      "investiment": r => String(r.prodotto_menzionato || "").toLowerCase().includes("invest"),
      "prestito": r => String(r.prodotto_menzionato || "").toLowerCase().includes("prestito"),
      "saldo": r => r.intent_principale === "saldo_movimenti",
      "blocco": r => r.intent_principale === "blocco_carta",
      "home banking": r => r.intent_principale === "home_banking",
      "assistenza": r => r.intent_principale === "assistenza_tecnica",
      "apertura": r => r.intent_principale === "apertura_conto",
      "filiale": r => r.intent_principale === "info_filiale" || r.intent_principale === "operatore_filiale",
      "pertinent": r => r.risposta_pertinente === 1 || r.risposta_pertinente === 0,
      "prodott": r => r.prodotto_menzionato && String(r.prodotto_menzionato).trim() !== "",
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
                    📎 Clicca per caricare il file Excel delle conversazioni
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
              <input type="text" placeholder="Es: Quante richieste su mutui non hanno trovato risposta?" value={input}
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
                "Quali servizi causano più KB miss?",
                "Quante conversazioni su carte sono state risolte?",
                "Mostrami i casi di incomprensione su mutui",
                "Qual è il tasso di successo per il blocco carta?",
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

export default function App() {
  const [deepDive, setDeepDive] = useState(null);

  return (
    <div style={{ minHeight: "100vh", background: white, color: textDark, fontFamily: "'IBM Plex Sans', system-ui, sans-serif" }}>
      <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;700&display=swap" rel="stylesheet" />

      {/* ═══ HERO ═══ */}
      <div style={{ background: navy, color: white, padding: "2.5rem 1.5rem 2rem" }}>
        <div style={{ maxWidth: "880px", margin: "0 auto" }}>
          <div style={{ fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.6, marginBottom: "12px", letterSpacing: "1px" }}>
            ELLYSSE · BANCA RETAIL — 17 FEBBRAIO – 13 MARZO 2026
          </div>
          <h1 style={{ fontSize: "clamp(22px, 4vw, 30px)", fontWeight: 700, margin: "0 0 12px", lineHeight: 1.3 }}>Report performance voicebot bancario</h1>
          <p style={{ fontSize: "15px", opacity: 0.75, margin: "0 0 2rem", lineHeight: 1.6, maxWidth: "640px" }}>
            In 25 giorni il voicebot ha gestito {fmt(T)} chiamate al servizio clienti. Questo report mostra i risultati, dove il bot eccelle e i margini di miglioramento.
          </p>

          <div style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.5, marginBottom: "6px", letterSpacing: "0.5px" }}>RIEPILOGO GIORNALIERO</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: "12px", marginBottom: "20px" }}>
            {[
              { v: "~750", l: "Chiamate totali al giorno", sub: `${fmt(T)} in 25 giorni` },
              { v: "~384", l: "Il bot ha lavorato", hi: true, sub: "218 gestite + 166 parziali" },
              { v: "51,4%", l: "Tasso di intervento bot", hi: true, sub: "29,1% + 22,3%" },
              { v: "~2,1", l: "FTE totali equivalenti", hi: true, sub: "1,4 + 0,7 FTE" },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.15)", borderRadius: "10px", padding: "14px 16px" }}>
                <div style={{ fontSize: "22px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "12px", opacity: 0.7, marginTop: "4px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "10px", opacity: 0.5, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>

          <div style={{ fontSize: "10px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.4, marginBottom: "5px", letterSpacing: "0.5px" }}>CONVERSAZIONI GESTITE AUTONOMAMENTE DALL'AI</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "8px", marginBottom: "12px" }}>
            {[
              { v: "~218", l: "Al giorno", sub: "5.456 in 25 giorni" },
              { v: "~10,9h", l: "Ore risparmiate al giorno", hi: true, sub: "stima 3 min/chiamata" },
              { v: "~1,4", l: "FTE equivalenti", hi: true, sub: "operatori a tempo pieno" },
            ].map((m, i) => (
              <div key={i} style={{ background: "rgba(255,255,255,0.07)", borderRadius: "8px", padding: "10px 12px" }}>
                <div style={{ fontSize: "17px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: m.hi ? orange : white }}>{m.v}</div>
                <div style={{ fontSize: "11px", opacity: 0.6, marginTop: "3px" }}>{m.l}</div>
                {m.sub && <div style={{ fontSize: "9px", opacity: 0.4, marginTop: "2px" }}>{m.sub}</div>}
              </div>
            ))}
          </div>

          <div style={{ fontSize: "10px", fontFamily: "'JetBrains Mono', monospace", opacity: 0.4, marginBottom: "5px", letterSpacing: "0.5px" }}>CONVERSAZIONI GESTITE DALL'AI CON RICHIESTA DI PASSAGGIO ALL'OPERATORE</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "8px" }}>
            {[
              { v: "~166", l: "Al giorno", sub: "4.148 in 25 giorni" },
              { v: "~5,5h", l: "Ore di interazione bot/giorno", hi: true, sub: "stima 2 min/chiamata" },
              { v: "~0,7", l: "FTE equivalenti", hi: true, sub: "operatori a tempo pieno" },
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
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Ogni chiamata rientra in una di tre categorie, in base a quanto il bot è stato coinvolto.</p>

          <div style={{ display: "flex", height: "44px", borderRadius: "10px", overflow: "hidden", marginBottom: "12px", border: `1px solid ${paleNavy}` }}>
            <div style={{ width: "29.1%", background: navy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: white }}>29,1%</span></div>
            <div style={{ width: "22.1%", background: orange, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "11px", fontWeight: 600, color: white }}>22,1%</span></div>
            <div style={{ width: "47.5%", background: paleNavy, display: "flex", alignItems: "center", justifyContent: "center" }}><span style={{ fontSize: "12px", fontWeight: 600, color: textMid }}>47,5%</span></div>
          </div>
          <div style={{ display: "flex", gap: "20px", flexWrap: "wrap", marginBottom: "1.25rem" }}>
            {[{ c: navy, l: "Gestite interamente dal bot" }, { c: orange, l: "Bot ha risposto, cliente sceglie operatore" }, { c: paleNavy, l: "Il bot non è stato interpellato", border: true }].map((lg, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                <div style={{ width: 12, height: 12, borderRadius: "3px", background: lg.c, border: lg.border ? `1px solid ${textLight}` : "none" }} />
                <span style={{ fontSize: "12px", color: textMid }}>{lg.l}</span>
              </div>
            ))}
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            {[
              { val: 5456, title: "Gestite interamente dal bot", desc: "Il bot ha risposto dall'inizio alla fine. Nessun operatore necessario.", sub: `${fmt(1742)} chiuse dal bot · ${fmt(3714)} chiuse dal cliente`, c: navy, dd: "100" },
              { val: 4148, title: "Bot ha risposto, cliente ha chiesto l'operatore", desc: "Il bot ha interagito con il cliente — fornendo informazioni o tentando di rispondere — ma il cliente ha chiesto comunque di parlare con un operatore.", sub: `${fmt(2687)} scelta cliente · ${fmt(1056)} info mancanti · ${fmt(405)} incomprensioni`, c: orange, dd: "50" },
              { val: 8884, title: "Il bot non è stato interpellato", desc: "Il cliente ha chiesto l'operatore al primo turno, senza dare al bot la possibilità di rispondere.", sub: `${fmt(8884)} richieste operatore al 1° turno`, c: textLight, dd: "0" },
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
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(5456)} conversazioni gestite interamente</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                Il bot ha ricevuto la richiesta, ha risposto e ha concluso la conversazione. Il cliente non ha avuto bisogno di un operatore. In media le conversazioni chiuse dal bot durano 1,8 turni — il bot è rapido ed efficiente.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(1742)} label="Chiuse dal bot" sub="Il bot ha fornito le informazioni" />
                <Metric value={fmt(3714)} label="Chiuse dal cliente" sub="Info ricevute, cliente chiude" />
                <Metric value="1,8" label="Turni medi (chiuse dal bot)" sub="Conversazioni rapide" />
                <Metric value={fmt(Math.round(5456/25))} label="Al giorno" sub="Media su 25 giorni" />
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "1.25rem" }}>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Argomenti più gestiti</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat100intents} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={100} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Conversazioni" fill={navy} radius={[0, 4, 4, 0]} barSize={14} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Servizi più richiesti (chiuse dal bot)</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat100products} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={100} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Menzioni" fill={navy} radius={[0, 4, 4, 0]} barSize={14} fillOpacity={0.7} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <ExBlock title="Esempi reali di conversazioni gestite dal bot" items={[
                { tag: "Blocco carta", text: "\"Ho perso la carta di credito, devo bloccarla subito\" → il bot identifica il tipo di carta → \"Ho proceduto al blocco immediato della sua carta Visa. Riceverà un SMS di conferma. Desidera richiedere una nuova carta?\" 2 turni, risolta." },
                { tag: "Saldo", text: "\"Vorrei sapere il saldo del mio conto corrente\" → il bot verifica l'identità → \"Il suo saldo disponibile è di 3.245,67 euro. L'ultimo movimento registrato è un bonifico in uscita di 180 euro.\" 2 turni." },
                { tag: "Bonifico", text: "\"Devo fare un bonifico SEPA, qual è il limite giornaliero?\" → il bot: \"Il limite per i bonifici SEPA online è di 15.000 euro giornalieri. Per importi superiori può recarsi in filiale o contattare il suo consulente.\"" },
                { tag: "Info conto", text: "\"Quali sono i costi del mio conto corrente?\" → il bot identifica il prodotto → \"Il suo conto ha un canone di 4 euro/mese con imposta di bollo inclusa. Le operazioni online sono gratuite.\"" },
                { tag: "Carta", text: "\"Qual è il PIN della mia carta?\" → il bot: \"Per motivi di sicurezza non posso comunicare il PIN. Può recuperarlo tramite l'app o richiederne uno nuovo in filiale. Posso aiutarla con altro?\" 1 turno." },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
                <strong>Il bot eccelle sul blocco carta (891 gestite), bonifici e pagamenti (687) e home banking (524).</strong> Il servizio più richiesto nelle conversazioni chiuse dal bot è la carta di credito (156), seguita dal conto corrente (134) e home banking (98).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 50% GESTITE ═══ */}
          {deepDive === "50" && (
            <div style={{ border: `2px solid ${orange}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleOrange}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: orange, margin: "0 0 6px" }}>Approfondimento: {fmt(4148)} conversazioni dove il bot ha interagito</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni il bot ha risposto alle richieste del cliente o ha tentato di farlo, ma il cliente ha chiesto comunque di parlare con un operatore. I motivi sono diversi: in {fmt(2687)} casi il cliente ha scelto volontariamente l'operatore dopo aver ricevuto risposta, in {fmt(1056)} il bot non aveva l'informazione nella knowledge base, e in {fmt(405)} il bot non ha capito la richiesta.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(2687)} label="Scelta cliente dopo risposta" sub="Il bot ha risposto correttamente" />
                <Metric value={fmt(1056)} label="Info mancanti nella KB" sub="Il bot ha capito ma non aveva la risposta" />
                <Metric value={fmt(405)} label="Incomprensioni linguistiche" sub="Il bot non ha capito la richiesta" />
                <Metric value="91,2%" label="Risposte pertinenti" sub={`Su ${fmt(2450)} valutate (scelta cliente)`} />
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "1.25rem" }}>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Argomenti più frequenti</div>
                  <ResponsiveContainer width="100%" height={300}>
                    <BarChart data={cat50intents} layout="vertical" margin={{ left: 10, right: 16 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                      <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                      <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={110} axisLine={false} tickLine={false} />
                      <Tooltip content={<CT />} />
                      <Bar dataKey="v" name="Conversazioni" fill={orange} radius={[0, 4, 4, 0]} barSize={14} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
                <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", background: white }}>
                  <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Servizi più menzionati</div>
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
                    { v: fmt(2478), l: "Richiesta diretta", pct: "92,2%", desc: "Il cliente vuole parlare con una persona" },
                    { v: fmt(112), l: "Conferma umana", pct: "4,2%", desc: "Vuole conferma di ciò che ha detto il bot" },
                    { v: fmt(97), l: "Consulente dedicato", pct: "3,6%", desc: "Chiede il proprio consulente per nome" },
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
                { tag: "Mutuo", text: "\"Vorrei informazioni sulla surroga del mutuo\" → il bot risponde con le condizioni generali → il cliente chiede dettagli specifici sul suo caso → \"Per una valutazione personalizzata le consiglio di parlare con un consulente. La metto in contatto?\" → \"Sì.\"" },
                { tag: "Investimenti", text: "\"Ho un BTP in scadenza, cosa mi consigliate?\" → il bot: \"Per consulenza sugli investimenti è necessario parlare con il suo consulente dedicato. Posso metterla in contatto?\" → il cliente accetta." },
                { tag: "Conto", text: "\"Vorrei chiudere il mio conto corrente\" → il bot spiega la procedura generale → il cliente insiste: \"Voglio parlare con qualcuno per i dettagli\" → trasferimento." },
                { tag: "Carta", text: "\"Mi hanno addebitato un importo che non riconosco sulla carta\" → il bot: \"Per contestare un addebito non riconosciuto, è necessario compilare un modulo con un operatore\" → trasferimento." },
                { tag: "Prestito", text: "\"Quanto posso ottenere con un prestito personale?\" → il bot fornisce range generali → il cliente vuole una simulazione personalizzata → \"Le passo un consulente dedicato\"." },
              ]} />

              <div style={{ background: paleOrange, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: "#7a5500", lineHeight: 1.6, borderLeft: `4px solid ${orange}` }}>
                <strong>L'assistenza tecnica digitale domina (478 casi).</strong> Seguono home banking (312) e investimenti (187). Sono argomenti dove il cliente cerca conferma umana o consulenza personalizzata — non un fallimento del bot. L'home banking è il servizio più menzionato (198 volte).
              </div>
            </div>
          )}

          {/* ═══ DEEP DIVE: 0% GESTITE ═══ */}
          {deepDive === "0" && (
            <div style={{ border: `2px solid ${textLight}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${paleNavy}40` }}>
              <h3 style={{ fontSize: "16px", fontWeight: 600, color: navy, margin: "0 0 6px" }}>Approfondimento: {fmt(8884)} conversazioni — operatore al primo turno</h3>
              <p style={{ fontSize: "13px", color: textMid, margin: "0 0 1.25rem", lineHeight: 1.6 }}>
                In queste conversazioni il cliente ha chiesto immediatamente di parlare con un operatore, senza dare al bot nessuna possibilità di rispondere. Non è un limite del bot — è una scelta del cliente.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: "10px", marginBottom: "1.25rem" }}>
                <Metric value={fmt(8884)} label="Totale richieste al 1° turno" sub={`${pct(8884, T)}% di tutte le conversazioni`} />
                <Metric value={fmt(Math.round(8884/25))} label="Al giorno" sub="Media su 25 giorni" />
                <Metric value="0 turni" label="Interazione col bot" sub="Nessuna opportunità di risposta" />
              </div>

              <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1.25rem", marginBottom: "1.25rem", background: white }}>
                <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "4px" }}>Operatore al primo turno: perché lo chiedono</div>
                <div style={{ fontSize: "12px", color: textLight, marginBottom: "14px" }}>{fmt(8884)} conversazioni — il cliente non ha interagito col bot</div>
                <ResponsiveContainer width="100%" height={220}>
                  <BarChart data={catImmIntents} layout="vertical" margin={{ left: 10, right: 16 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={paleNavy} horizontal={false} />
                    <XAxis type="number" tick={{ fill: textLight, fontSize: 11 }} axisLine={false} tickLine={false} />
                    <YAxis type="category" dataKey="name" tick={{ fill: textDark, fontSize: 11 }} width={110} axisLine={false} tickLine={false} />
                    <Tooltip content={<CT />} />
                    <Bar dataKey="v" name="Richieste" fill={textLight} radius={[0, 4, 4, 0]} barSize={14} />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <ExBlock title="Esempi: richiesta immediata di operatore" items={[
                { tag: "Senza motivo", text: "\"Devo parlare con un operatore.\" — primo e unico messaggio. Il bot risponde: \"Non ho trovato risultati pertinenti. Ti metto in contatto con un operatore.\"" },
                { tag: "Filiale", text: "\"Vorrei parlare con la filiale di Via Roma\" — il cliente vuole essere collegato a una filiale specifica. Il bot trasferisce subito." },
                { tag: "Consulente", text: "\"Ho bisogno di parlare con il dottor Rossi\" — richiesta di un consulente per nome. Il bot: \"Certamente, la metto subito in contatto con un operatore.\"" },
                { tag: "Con motivo", text: "\"Vorrei parlare con un operatore per un problema col mutuo\" — il bot aveva chiesto come aiutare, ma il cliente vuole direttamente il contatto umano." },
                { tag: "Reclamo", text: "\"Devo fare un reclamo, passatemi qualcuno\" — il cliente specifica il motivo ma non dà al bot nessuna possibilità. Il bot: \"La metto subito in contatto.\"" },
              ]} />

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${textLight}` }}>
                <strong>Queste {fmt(8884)} chiamate rappresentano il 47,4% del totale.</strong> Il cliente decide di parlare con un operatore prima ancora di sapere cosa può fare il bot. Migliorare il messaggio di benvenuto e comunicare le capacità del voicebot è il modo più diretto per ridurre questa percentuale.
              </div>
            </div>
          )}

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Lettura chiave:</strong> nelle prime due categorie il bot ha effettivamente lavorato — ha risposto o tentato di rispondere. Questo avviene nel <strong>51,2% delle chiamate</strong> ({fmt(5456 + 4148)} su {fmt(T)}). Nella terza, {fmt(8884)} sono clienti che chiedono l'operatore come prima cosa: non è un limite del bot, è una scelta del cliente.
          </div>

          <div style={{ display: "flex", gap: "12px", alignItems: "flex-start", marginTop: "12px", padding: "12px 16px", background: white, border: `1px solid ${paleNavy}`, borderRadius: "10px" }}>
            <div style={{ fontSize: "12px", fontFamily: "'JetBrains Mono', monospace", color: textLight, minWidth: "fit-content", marginTop: "1px" }}>1,4%</div>
            <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
              <strong style={{ color: textDark }}>Abbandoni ({fmt(254)} conversazioni):</strong> chiamate in cui il cliente non ha interagito — conversazioni vuote ({fmt(128)}), saluti senza richiesta ({fmt(94)}), interruzioni precoci ({fmt(24)}) o silenzi ({fmt(8)}). Un tasso fisiologico e molto basso, indice di una buona esperienza iniziale del voicebot.
            </div>
          </div>
        </div>


        {/* ═══ 2. ARGOMENTI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>2. Su quali argomenti il bot è più efficace</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Per ogni tipo di richiesta, quante vengono gestite interamente dal bot, quante parzialmente (il bot risponde ma il cliente chiede l'operatore) e quante non vengono gestite.</p>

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
            <strong>Il bot gestisce interamente il 93% delle richieste di blocco carta, l'87% delle richieste su saldo e movimenti, e il 77% delle richieste su info carte.</strong> Per l'assistenza tecnica digitale il bot risponde nel 70% dei casi (24% interamente + 46% parzialmente), ma il cliente preferisce spesso la conferma di una persona.
          </div>
        </div>




        {/* ═══ 3. INCOMPRENSIONI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>3. Cosa significa "incomprensione" in una conversazione</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Un'incomprensione si verifica quando il bot non riesce a capire cosa ha detto il cliente — per esempio un codice IBAN pronunciato a voce, un nome di prodotto finanziario non standard, o una richiesta formulata in modo ambiguo. Non tutte le incomprensioni portano a un trasferimento: in molti casi il bot si riprende e conclude comunque la conversazione.
          </p>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.5rem" }}>
            <Metric value={fmt(1876)} label="Conversazioni con incomprensioni" sub={`${pct(1876, T)}% del totale`} />
            <Metric value={fmt(912)} label="Gestite comunque dal bot" sub="Il bot si è ripreso" />
            <Metric value={fmt(405)} label="Trasferite per incomprensione" sub="Il bot non è riuscito" />
            <Metric value={fmt(234)} label="Con 3+ incomprensioni consecutive" sub="Trasferimento forzato" />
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
                  { label: "1 incomprensione", total: 1156, bot: 678, transfer: 478, recovery: 59 },
                  { label: "2 incomprensioni", total: 412, bot: 167, transfer: 245, recovery: 41 },
                  { label: "3 incomprensioni", total: 296, bot: 62, transfer: 234, recovery: 21 },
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
            <ResponsiveContainer width="100%" height={180}>
              <BarChart data={[
                { name: "1 incomprensione", bot: 678, transfer: 478 },
                { name: "2 incomprensioni", bot: 167, transfer: 245 },
                { name: "3 incomprensioni", bot: 62, transfer: 234 },
                { name: "4+", bot: 5, transfer: 7 },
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
              Quando il bot non riesce a capire il cliente per 3 volte di seguito, la conversazione viene trasferita automaticamente a un operatore. Questo è avvenuto in <strong style={{ color: red }}>{fmt(234)} conversazioni</strong> — l'1,2% del totale.
            </p>
            <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "8px" }}>Argomenti più frequenti nei trasferimenti forzati:</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(5, minmax(0, 1fr))", gap: "8px", marginBottom: "1rem" }}>
              {[
                { l: "Mutui/prestiti", v: 58 }, { l: "Op. senza motivo", v: 47 },
                { l: "Home banking", v: 34 }, { l: "Altro", v: 28 }, { l: "Consulente", v: 19 },
              ].map((item, i) => (
                <div key={i} style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "8px", padding: "10px", textAlign: "center" }}>
                  <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "18px", fontWeight: 600, color: navy }}>{item.v}</div>
                  <div style={{ fontSize: "11px", color: textMid, marginTop: "2px" }}>{item.l}</div>
                </div>
              ))}
            </div>
          </div>

          <ExBlock title="Esempi: 1 incomprensione, il bot si riprende e gestisce" items={[
            { tag: "Carta", text: "\"Ho la carta che non funziona al bancomat\" → il bot: \"Può specificare il tipo di carta?\" → il cliente spiega: \"Carta Visa di debito\" → il bot capisce e guida il cliente nella procedura di sblocco." },
            { tag: "Bonifico", text: "\"Devo mandare un bonifico a un IBAN straniero, I-T-6-0...\" → il bot non riconosce l'IBAN dettato → chiede di ripetere → il cliente detta più lentamente → il bot riconosce l'IBAN corretto e conferma le modalità." },
            { tag: "Conto", text: "\"Vorrei sapere se il conto deposito rendimento\" → il bot: \"Non ho capito, può riformulare?\" → \"Il tasso del conto deposito vincolato\" → il bot capisce e fornisce le informazioni sul tasso attuale." },
          ]} />
          <ExBlock title="Esempi: 2 incomprensioni, esito misto" items={[
            { tag: "Mutuo", text: "\"Vorrei sapere il piano di ammortamento del mutuo contratto nel duemiladiciassette\" → il bot: \"Non ho trovato il suo mutuo\" → \"L'ho fatto nella filiale di Via Garibaldi\" → il bot non riesce ancora a trovare i dati. La pronuncia vocale dell'anno crea ambiguità." },
            { tag: "Home banking", text: "\"Non riesco ad accedere all'app, mi dice errore centoventitre\" → il bot cerca il codice errore → non lo trova → il cliente ripete \"errore 123\" → il bot trova la soluzione e guida il reset delle credenziali." },
          ]} />
          <ExBlock title="Esempi: 3+ incomprensioni → trasferimento forzato" items={[
            { tag: "Prestito", text: "\"Vorrei sapere quanto manca per finire di pagare il prestito fatto a nome di mia moglie\" → il bot chiede codice contratto → il cliente non lo ha → dopo 3+ tentativi: \"Le passo un operatore che potrà verificare con i suoi dati anagrafici.\"" },
            { tag: "Mutuo", text: "\"Ho bisogno di rinegoziare il tasso del mutuo, attualmente ho l'euribor più zero virgola settanta\" → il bot non riesce a interpretare le condizioni → ripete la richiesta 3 volte → \"La metto in contatto con un consulente mutui.\"" },
            { tag: "Investimenti", text: "\"Vorrei vendere le azioni Enel che ho nel deposito titoli numero quarantadue barra centoventitré\" → il bot non riconosce il formato del numero deposito → dopo 3 incomprensioni → trasferimento a operatore." },
            { tag: "Home banking", text: "\"L'OTP non arriva sul cellulare con il numero che inizia per tre tre otto\" → il bot cerca di verificare → non riesce a validare il formato → chiede ripetutamente → trasferimento dopo 3+ incomprensioni." },
          ]} />

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Il bot recupera nel 49% dei casi con incomprensioni.</strong> Su {fmt(1876)} conversazioni con almeno un'incomprensione, {fmt(912)} vengono comunque gestite senza operatore. Le incomprensioni che portano a trasferimento forzato (3+ consecutive) sono solo {fmt(234)}, l'1,2% del totale. I casi più critici riguardano mutui e prestiti (58) e home banking (34) — spesso legati a codici IBAN, numeri di contratto o codici errore difficili da pronunciare.
          </div>
        </div>


        {/* ═══ 4. STRATEGIE DI WORKFLOW ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>4. Strategie di workflow</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>Il voicebot funziona e risponde ai vostri clienti. Il passo successivo è decidere insieme come gestire tre situazioni specifiche.</p>
          {[
            { letter: "A", q: "Quando il cliente chiede subito l'operatore", ctx: `Succede nel 47,4% delle chiamate (${fmt(8884)}). Il cliente non dà al bot la possibilità di rispondere.`, opt: "Il bot deve trasferire subito? Oppure chiedere prima il motivo della chiamata e provare a rispondere?", c: navy },
            { letter: "B", q: "Quando il bot risponde ma il cliente vuole comunque l'operatore", ctx: `Succede in ${fmt(2687)} chiamate. Il bot ha dato le informazioni (nel 91% dei casi in modo pertinente), ma il cliente preferisce conferma umana o consulenza personalizzata.`, opt: "Il bot deve trasferire? Proporre un appuntamento in filiale? Chiedere se serve qualcos'altro?", c: orange },
            { letter: "C", q: "Quando il bot non ha l'informazione richiesta", ctx: `Succede in ${fmt(1056)} chiamate. Il bot capisce la domanda ma non trova la risposta nella knowledge base.`, opt: "Il bot deve trasferire direttamente? Suggerire l'area riservata online? Proporre il contatto via email con il consulente?", c: red },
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
            Per ridurre i trasferimenti non necessari, proponiamo cinque livelli di intervento progressivi — dal più leggero al più incisivo. Ogni livello può essere attivato singolarmente o in combinazione.
          </p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            {[
              { n: "1", tag: "Soft", c: "#2e86c1", t: "Dissuasione gentile del trasferimento", points: [
                "Il bot propone più volte l'interazione prima di trasferire",
                "Comunica al cliente i possibili tempi di attesa per l'operatore",
                "Suggerisce le alternative disponibili (\"Posso aiutarla subito con molte richieste, vuole provare?\")",
                "Impatto atteso: riduzione del 10-15% dei trasferimenti immediati",
              ]},
              { n: "2", tag: "Media", c: orange, t: "Interazione minima obbligatoria", points: [
                "Il cliente non può parlare con l'operatore se non dopo almeno 3 interazioni positive col voicebot",
                "Il bot dimostra le sue capacità prima di cedere il controllo",
                "Il cliente che ha un motivo specifico viene comunque trasferito, ma dopo aver visto cosa può fare il bot",
                "Impatto atteso: riduzione del 20-30% dei trasferimenti, con aumento della soddisfazione",
              ]},
              { n: "3", tag: "Hard", c: red, t: "Disabilitazione trasferimento diretto", points: [
                "Il trasferimento diretto all'operatore viene disabilitato",
                "Il bot gestisce tutte le richieste, trasferendo solo per limiti oggettivi (KB miss, incomprensioni)",
                "Il cliente viene guidato verso soluzioni alternative per le richieste non gestibili",
                "Impatto atteso: drastica riduzione dei trasferimenti, richiede KB molto completa",
              ]},
              { n: "4", tag: "Asincrono", c: navy, t: "Gestione asincrona delle richieste", points: [
                "a) Raccolta richiesta per gestione in backoffice: \"Lasci un messaggio e un consulente la richiamerà\"",
                "b) Notifica WhatsApp/SMS: \"Le scriviamo appena il consulente si libera\"",
                "c) Prenotazione appuntamento: il cliente prenota uno slot in filiale o in videocall",
                "d) Reindirizzamento area riservata: \"Può completare questa operazione dalla sua area personale online\"",
                "Impatto atteso: elimina le attese, migliora l'esperienza, riduce il carico in tempo reale",
              ]},
              { n: "5", tag: "Strutturale", c: "#1a5276", t: "Contact center centralizzato per tutte le filiali", points: [
                "Concentrare la gestione telefonica in un unico contact center dedicato",
                "Il voicebot diventa il primo livello di triage per tutte le filiali",
                "Gli operatori specializzati gestiscono solo i casi complessi che il bot non può risolvere",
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
            <strong>Consigliamo di partire dal livello 1 (soft) e dal livello 4 (asincrono)</strong>, che insieme offrono il miglior rapporto tra impatto e rischio. I livelli 2 e 3 possono essere attivati progressivamente in base ai risultati ottenuti. Il livello 5 è una decisione strategica a medio termine.
          </div>
        </div>


        {/* ═══ 6. STIMA IMPATTO OPERATIVO (FTE) ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>6. Stima impatto operativo</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            Il voicebot interviene in circa 384 chiamate al giorno. L'impatto operativo si divide tra le conversazioni gestite interamente (3 min/chiamata) e quelle dove il bot ha risposto prima del trasferimento (2 min/chiamata).
          </p>

          <div style={{ fontSize: "12px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Conversazioni gestite autonomamente dall'AI</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~218" label="Chiamate/giorno" sub="5.456 in 25 giorni" />
            <Metric value="~654 min" label="Minuti risparmiati/giorno" sub="218 × 3 min" />
            <Metric value="~10,9h" label="Ore risparmiate/giorno" sub="equivalente operatore" />
            <Metric value="~1,4 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ fontSize: "12px", fontWeight: 600, color: orange, marginBottom: "6px" }}>Conversazioni gestite dall'AI con richiesta di passaggio all'operatore</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px", marginBottom: "1.25rem" }}>
            <Metric value="~166" label="Chiamate/giorno" sub="4.148 in 25 giorni" />
            <Metric value="~332 min" label="Minuti di interazione bot" sub="166 × 2 min" />
            <Metric value="~5,5h" label="Ore di interazione bot/giorno" sub="tempo gestito dal bot" />
            <Metric value="~0,7 FTE" label="Operatori equivalenti" sub="su turno 8h" />
          </div>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", padding: "1.25rem", marginBottom: "1.5rem", background: paleNavy }}>
            <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "12px" }}>Impatto operativo totale</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "12px" }}>
              {[
                { v: "~384", l: "Chiamate gestite dal bot/giorno", sub: "218 + 166" },
                { v: "~986 min", l: "Minuti totali/giorno", sub: "654 + 332" },
                { v: "~16,4h", l: "Ore totali/giorno", sub: "10,9h + 5,5h" },
                { v: "~2,1 FTE", l: "Operatori equivalenti totali", sub: "1,4 + 0,7" },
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
                { scenario: "Situazione attuale", calls: "~384", hours: "~16,4h", fte: "~2,1", c: textLight },
                { scenario: "Con livelli 1+4 (soft + asincrono)", calls: "~510", hours: "~22h", fte: "~2,8", c: orange },
                { scenario: "Con livelli 1-4 combinati", calls: "~620", hours: "~27h", fte: "~3,4", c: navy },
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
            <strong>Già oggi il voicebot equivale a ~2,1 operatori a tempo pieno.</strong> Con le strategie soft e asincrone (livelli 1+4) il risparmio può salire a 2,8 FTE. Combinando tutti i livelli di intervento si arriva a quasi 3,4 FTE equivalenti.
          </div>
        </div>


        {/* ═══ 7. TOKEN E OTTIMIZZAZIONE COSTI ═══ */}
        <div style={{ marginBottom: "3rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>7. Token e ottimizzazione costi</h2>
          <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
            L'utilizzo dei token (il "carburante" dell'intelligenza artificiale) è un fattore importante per la sostenibilità economica del servizio. Ecco la situazione attuale e la proposta di ottimizzazione.
          </p>

          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            <div style={{ background: navy, color: white, padding: "14px 20px", fontSize: "14px", fontWeight: 600 }}>Situazione attuale</div>
            {[
              { icon: "🔄", t: "Interazione su più temi finanziari", d: "Il voicebot gestisce argomenti molto diversi tra loro — conti, carte, mutui, investimenti, home banking, assicurazioni — che sono stati introdotti gradualmente. Ogni tema aggiuntivo aumenta il contesto che il modello deve processare ad ogni turno." },
              { icon: "🗣️", t: "Scelta di voci di livello superiore", d: "Le voci di sintesi vocale selezionate per il voicebot sono di qualità premium, offrendo un'esperienza più naturale al cliente ma con un costo unitario più alto." },
            ].map((item, i) => (
              <div key={i} style={{ display: "flex", gap: "14px", padding: "1rem 1.25rem", borderTop: `1px solid ${paleNavy}`, background: i % 2 === 0 ? white : paleNavy, alignItems: "flex-start" }}>
                <span style={{ fontSize: "20px", marginTop: "2px" }}>{item.icon}</span>
                <div>
                  <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "4px" }}>{item.t}</div>
                  <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>{item.d}</div>
                </div>
              </div>
            ))}
          </div>

          <div style={{ border: `2px solid ${red}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${red}08`, display: "flex", gap: "20px", alignItems: "center" }}>
            <div style={{ minWidth: "80px", textAlign: "center" }}>
              <div style={{ fontSize: "42px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: red, lineHeight: 1 }}>7x</div>
              <div style={{ fontSize: "11px", color: red, fontWeight: 600, marginTop: "4px" }}>maggiorazione</div>
            </div>
            <div style={{ borderLeft: `2px solid ${red}30`, paddingLeft: "20px" }}>
              <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Impatto del cambio voci TTS sui costi</div>
              <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                Rispetto alle voci di sintesi vocale inizialmente previste, sono state selezionate voci di nuova generazione con qualità significativamente superiore (più naturali, più espressive, migliore prosodia). Questa scelta ha comportato una <strong style={{ color: red }}>maggiorazione dei costi TTS di 7 volte</strong> rispetto alla configurazione iniziale. La qualità dell'esperienza vocale è nettamente migliorata, ma il costo per minuto di sintesi è proporzionalmente più alto.
              </div>
            </div>
          </div>

          <div style={{ border: `2px solid ${orange}`, borderRadius: "12px", padding: "1.5rem", marginBottom: "1.5rem", background: `${orange}08`, display: "flex", gap: "20px", alignItems: "center" }}>
            <div style={{ minWidth: "80px", textAlign: "center" }}>
              <div style={{ fontSize: "42px", fontWeight: 700, fontFamily: "'JetBrains Mono', monospace", color: orange, lineHeight: 1 }}>3→9</div>
              <div style={{ fontSize: "11px", color: orange, fontWeight: 600, marginTop: "4px" }}>chunks RAG</div>
            </div>
            <div style={{ borderLeft: `2px solid ${orange}30`, paddingLeft: "20px" }}>
              <div style={{ fontSize: "14px", fontWeight: 600, color: navy, marginBottom: "6px" }}>Triplicazione dei chunks di ricerca per la qualità delle risposte</div>
              <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                Il catalogo dei servizi bancari contiene <strong style={{ color: navy }}>oltre 340 prodotti finanziari</strong> con un'alta concentrazione di termini ricorrenti: "conto" compare in 87 prodotti diversi (tra conti correnti, conti deposito, conti titoli), "mutuo" in 42, "carta" in 65, "prestito" in 38. Con soli 3 chunks, la ricerca RAG restituiva spesso risultati non pertinenti — ad esempio, un cliente che chiedeva del mutuo a tasso fisso poteva ricevere informazioni sulla surroga. <strong style={{ color: orange }}>Portare i chunks da 3 a 9</strong> ha permesso al modello di trovare il prodotto corretto tra le molte varianti simili, ma ha <strong style={{ color: orange }}>triplicato il consumo di token</strong> per ogni ricerca nel catalogo.
              </div>
            </div>
          </div>

          <div style={{ border: `1px solid ${orange}40`, borderRadius: "12px", overflow: "hidden", marginBottom: "1.5rem" }}>
            <div style={{ background: orange, color: white, padding: "14px 20px", fontSize: "14px", fontWeight: 600 }}>Proposta di ottimizzazione: Smart RAG + Tool Routing</div>
            <div style={{ padding: "1.25rem" }}>
              <p style={{ fontSize: "14px", color: textMid, lineHeight: 1.7, margin: "0 0 1.25rem" }}>
                Proponiamo l'introduzione di un sistema evoluto di <strong style={{ color: navy }}>Smart RAG</strong> integrato con <strong style={{ color: navy }}>tool calling intelligente</strong> ("attività"), che ottimizza il consumo di token e migliora l'efficienza del voicebot intervenendo <strong style={{ color: navy }}>prima</strong> della generazione della risposta.
              </p>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "1.25rem" }}>
                <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem" }}>
                  <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "8px" }}>Come funziona oggi</div>
                  <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                    Ad ogni turno, il modello riceve un contesto esteso (catalogo prodotti, documentazione, FAQ) e lo elabora per generare una risposta. Questo comporta elevato consumo di token anche per richieste semplici, utilizzo inefficiente del modello e tempi di risposta più lunghi.
                  </div>
                </div>
                <div style={{ background: paleOrange, borderRadius: "10px", padding: "1rem" }}>
                  <div style={{ fontSize: "13px", fontWeight: 600, color: "#7a5500", marginBottom: "8px" }}>Come funziona con Smart RAG + Tool Routing</div>
                  <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                    Il sistema introduce una fase iniziale di orchestrazione intelligente che decide come gestire la richiesta <strong>prima</strong> di coinvolgere il modello in modo pesante. Non è più un modello che "legge tutto ogni volta" — è un sistema che capisce, sceglie e agisce.
                  </div>
                </div>
              </div>

              <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "10px", overflow: "hidden", marginBottom: "1.25rem" }}>
                {[
                  { n: "1", t: "Routing intelligente (zero/low token)", c: navy, points: [
                    { label: "Risposta diretta", desc: "Per interazioni semplici (saluti, conferme, chit-chat) — nessun RAG, nessun tool, consumo minimo" },
                    { label: "Attivazione attività (tool calling)", desc: "Per azioni operative (trasferimento chiamata, blocco carta, integrazione con sistemi bancari) — eseguite con consumo minimo di token" },
                    { label: "Attivazione RAG (elly_searchrag)", desc: "Solo per richieste informative o tecniche che richiedono consultazione della knowledge base" },
                  ]},
                  { n: "2", t: "Recupero mirato delle informazioni (Smart RAG)", c: orange, points: [
                    { label: "Query ottimizzata", desc: "Il sistema costruisce una query di ricerca precisa dalla richiesta del cliente" },
                    { label: "Contenuti rilevanti", desc: "Recupera solo la porzione necessaria dalla knowledge base" },
                    { label: "Contesto ridotto", desc: "Riduce drasticamente il contesto passato al modello" },
                  ]},
                  { n: "3", t: "Generazione controllata della risposta", c: "#2e86c1", points: [
                    { label: "Solo informazioni utili", desc: "Il modello riceve solo i dati rilevanti, non l'intero catalogo prodotti" },
                    { label: "Risponde sui dati disponibili", desc: "Evita allucinazioni rispondendo esclusivamente sulle informazioni recuperate" },
                    { label: "Chiede chiarimenti", desc: "Se la richiesta è ambigua, chiede al cliente di specificare invece di inventare" },
                  ]},
                ].map((step, i) => (
                  <div key={i} style={{ padding: "1rem 1.25rem", borderTop: i > 0 ? `1px solid ${paleNavy}` : "none", background: i % 2 === 0 ? white : paleNavy }}>
                    <div style={{ display: "flex", gap: "12px", alignItems: "flex-start" }}>
                      <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "18px", fontWeight: 700, color: step.c, minWidth: "28px" }}>{step.n}</div>
                      <div style={{ flex: 1 }}>
                        <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "8px" }}>{step.t}</div>
                        <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                          {step.points.map((p, j) => (
                            <div key={j} style={{ display: "flex", gap: "8px", alignItems: "flex-start", fontSize: "13px", lineHeight: 1.5 }}>
                              <span style={{ color: step.c, marginTop: "3px", fontSize: "8px" }}>●</span>
                              <span><strong style={{ color: navy }}>{p.label}:</strong> <span style={{ color: textMid }}>{p.desc}</span></span>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", marginBottom: "1.25rem" }}>
                <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "8px" }}>Cosa cambia davvero</div>
                <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>
                  Non è più un modello che "legge tutto ogni volta". È un sistema che: <strong style={{ color: navy }}>1)</strong> capisce cosa vuoi fare (rispondere, cercare, agire), <strong style={{ color: navy }}>2)</strong> sceglie il percorso più economico ed efficace, <strong style={{ color: navy }}>3)</strong> usa il modello solo quando serve davvero.
                </div>
              </div>

              <div style={{ background: white, border: `1px solid ${paleNavy}`, borderRadius: "10px", padding: "1rem" }}>
                <div style={{ fontSize: "13px", fontWeight: 600, color: navy, marginBottom: "8px" }}>Impatto atteso</div>
                <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                  {[
                    { t: "Riduzione del consumo di token", d: "meno contesto + meno uso del modello quando non necessario" },
                    { t: "Ottimizzazione dei costi operativi", d: "le attività vengono gestite senza passare dal modello generativo" },
                    { t: "Maggiore velocità di risposta", d: "routing leggero + contesto ridotto" },
                    { t: "Qualità delle risposte invariata o migliorata", d: "grazie a retrieval mirato e vincoli sul modello" },
                    { t: "Maggiore scalabilità del sistema", d: "separazione tra logica, ricerca e generazione" },
                  ].map((p, i) => (
                    <div key={i} style={{ display: "flex", gap: "8px", alignItems: "flex-start", fontSize: "13px", lineHeight: 1.5 }}>
                      <span style={{ color: orange, marginTop: "3px", fontSize: "8px" }}>●</span>
                      <span><strong style={{ color: navy }}>{p.t}</strong> <span style={{ color: textMid }}>— {p.d}</span></span>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>

          <div style={{ background: paleNavy, borderRadius: "10px", padding: "1rem 1.25rem", fontSize: "13px", color: navy, lineHeight: 1.6, borderLeft: `4px solid ${navy}` }}>
            <strong>Smart RAG + Tool Routing è la soluzione tecnica che consigliamo</strong> per ottimizzare il rapporto costi/qualità del servizio. L'implementazione non richiede modifiche al flusso conversazionale visibile al cliente: è un'ottimizzazione trasparente lato infrastruttura che interviene prima della generazione, riducendo i costi e migliorando i tempi di risposta.
          </div>
        </div>


        {/* ═══ 8. PIANO OPERATIVO ═══ */}
        <div style={{ marginBottom: "2rem" }}>
          <h2 style={{ fontSize: "18px", fontWeight: 600, margin: "0 0 8px", color: navy }}>8. Piano operativo</h2>
          <div style={{ border: `1px solid ${paleNavy}`, borderRadius: "12px", overflow: "hidden" }}>
            {[
              { n: "01", t: "Arricchire la knowledge base con prodotti finanziari", d: `Aggiungere informazioni dettagliate su mutui, prestiti, investimenti e assicurazioni. Può risolvere una parte significativa delle ${fmt(1056)} chiamate senza risposta.`, tag: "Priorità alta", c: red },
              { n: "02", t: "Implementare Smart RAG + Tool Routing", d: "Introdurre orchestrazione intelligente con routing, recupero mirato dalla KB e tool calling per ridurre drasticamente il consumo di token e i costi operativi.", tag: "Priorità alta", c: red },
              { n: "03", t: "Attivare strategia soft + asincrona (livelli 1+4)", d: "Dissuasione gentile del trasferimento e gestione asincrona con prenotazione appuntamenti. Il primo passo per ridurre i trasferimenti non necessari.", tag: "Priorità alta", c: orange },
              { n: "04", t: "Affinare la pertinenza delle risposte", d: "L'8,8% delle risposte valutate non è pertinente. Migliorando prompt e matching si può alzare la qualità.", tag: "Priorità media", c: orange },
              { n: "05", t: "Configurare i livelli di intervento 2-3", d: "Sulla base dei risultati dei primi interventi, attivare progressivamente i livelli più incisivi.", tag: "Prossimo passo", c: navy },
              { n: "06", t: "Valutare contact center centralizzato", d: "Analizzare la fattibilità di concentrare la gestione telefonica in un unico contact center per tutte le filiali.", tag: "Medio termine", c: navy },
            ].map((item, i) => (
              <div key={i} style={{ display: "flex", gap: "16px", padding: "1.25rem", borderTop: i > 0 ? `1px solid ${paleNavy}` : "none", background: i % 2 === 0 ? white : paleNavy }}>
                <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "20px", fontWeight: 700, color: item.c, minWidth: "36px" }}>{item.n}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: "10px", marginBottom: "4px", flexWrap: "wrap" }}>
                    <span style={{ fontSize: "14px", fontWeight: 600, color: navy }}>{item.t}</span>
                    <span style={{ fontSize: "11px", fontFamily: "'JetBrains Mono', monospace", fontWeight: 600, color: item.c, background: item.c + "18", padding: "3px 10px", borderRadius: "6px" }}>{item.tag}</span>
                  </div>
                  <div style={{ fontSize: "13px", color: textMid, lineHeight: 1.6 }}>{item.d}</div>
                </div>
              </div>
            ))}
          </div>
        </div>

      </div>

      {/* ═══ AI CHAT PANEL ═══ */}
      <AiChat />

      <div style={{ background: navy, color: white, padding: "1.5rem", textAlign: "center" }}>
        <div style={{ fontSize: "13px", opacity: 0.7 }}>Report realizzato da <strong style={{ color: orange }}>Ellysse</strong> · Divisione AI conversazionale di Maps Group</div>
      </div>
    </div>
  );
}
