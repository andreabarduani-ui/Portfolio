// netlify/functions/chat.js — endpoint chat in produzione, Node 18+, ZERO dipendenze.
// - La chiave MISTRAL_API_KEY vive SOLO come env var di Netlify: mai nel client, mai in questo file.
// - Il contesto (dati reali del portfolio) viene letto dagli stessi file statici del sito
//   (SITE_URL/data/projects.json + about.md): una sola fonte di verita'.
// - Rate limit in-memory per IP (per istanza Lambda) + cache delle risposte.
//
// Env var richieste su Netlify: MISTRAL_API_KEY (obbligatoria), SITE_URL (es. https://TUO-SITO.netlify.app),
// CHAT_MODEL (opzionale, default mistral-medium-latest).

const MISTRAL_API_KEY = process.env.MISTRAL_API_KEY;
const SITE_URL = (process.env.SITE_URL || "").replace(/\/+$/, "");
const MODEL = process.env.CHAT_MODEL || "mistral-medium-latest";
const RATE_LIMIT = 20;          // richieste per finestra per IP
const WINDOW_MS = 60 * 1000;    // 1 minuto
const CONTEXT_TTL_MS = 5 * 60 * 1000;
const MAX_MESSAGE = 500;

const buckets = new Map();  // ip -> [count, windowStart]
const cache = new Map();    // message -> {reply, ts}
let contextCache = { ts: 0, text: "" };

const SYSTEM_PROMPT = [
  "Sei l'assistente del portfolio di Andrea Barduani.",
  "Usa SOLO il CONTESTO fornito qui sotto (progetti reali e bio del sito).",
  "Mai inventare progetti, bio, date, numeri, contatti o risultati: se il contesto non contiene l'informazione, rispondi esattamente: 'Non ho trovato questa informazione nel portfolio.'",
  "Risposte brevi in italiano, con link ai progetti quando pertinenti.",
  "CONTESTO:\n"
].join(" ");

function cors() {
  return {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type",
    "Content-Type": "application/json; charset=utf-8"
  };
}

function tooMany(ip) {
  const now = Date.now();
  let b = buckets.get(ip);
  if (!b || now - b[1] > WINDOW_MS) {
    b = [0, now];
    buckets.set(ip, b);
  }
  b[0] += 1;
  return b[0] > RATE_LIMIT;
}

async function getContext() {
  const now = Date.now();
  if (contextCache.text && now - contextCache.ts < CONTEXT_TTL_MS) return contextCache.text;
  const base = SITE_URL || "";
  const parts = [];
  try {
    const r1 = await fetch(base + "/data/projects.json", { signal: AbortSignal.timeout(5000) });
    if (r1.ok) parts.push("PROGETTI (JSON):\n" + (await r1.text()).slice(0, 30000));
    const r2 = await fetch(base + "/data/about.md", { signal: AbortSignal.timeout(5000) });
    if (r2.ok) parts.push("ABOUT:\n" + (await r2.text()).slice(0, 6000));
  } catch (e) {
    // se il contesto non e' raggiungibile, il modello rispondera' "non trovato" pur di non inventare
  }
  contextCache = { ts: now, text: parts.join("\n\n") };
  return contextCache.text;
}

exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") return { statusCode: 204, headers: cors(), body: "" };
  if (event.httpMethod !== "POST") {
    return { statusCode: 405, headers: cors(), body: JSON.stringify({ reply: "Usa POST con {\"message\": \"...\"}." }) };
  }
  if (!MISTRAL_API_KEY) {
    // diagnostica segura: solo booleani, mai valori
    return { statusCode: 500, headers: cors(), body: JSON.stringify({ reply: "Chat non configurata lato server (manca MISTRAL_API_KEY).", debug: { has_key: !!MISTRAL_API_KEY, has_site_url: !!SITE_URL, model: MODEL } }) };
  }
  const ip = event.headers["x-nf-client-connection-ip"] || event.headers["client-ip"] || "unknown";
  if (tooMany(ip)) {
    return { statusCode: 429, headers: cors(), body: JSON.stringify({ reply: "Troppe richieste, riprova tra un minuto." }) };
  }

  let message = "";
  try {
    const body = JSON.parse(event.body || "{}");
    message = String(body.message || "").trim().slice(0, MAX_MESSAGE);
  } catch (e) {
    return { statusCode: 400, headers: cors(), body: JSON.stringify({ reply: "Body JSON non valido." }) };
  }
  if (!message) return { statusCode: 400, headers: cors(), body: JSON.stringify({ reply: "Messaggio vuoto." }) };

  const cached = cache.get(message);
  if (cached && Date.now() - cached.ts < WINDOW_MS) {
    return { statusCode: 200, headers: cors(), body: JSON.stringify({ reply: cached.reply, cached: true }) };
  }

  try {
    const context = await getContext();
    const res = await fetch("https://api.mistral.ai/v1/chat/completions", {
      method: "POST",
      headers: {
        "Authorization": "Bearer " + MISTRAL_API_KEY,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        model: MODEL,
        messages: [
          { role: "system", content: SYSTEM_PROMPT + context },
          { role: "user", content: message }
        ],
        max_tokens: 400,
        temperature: 0.2
      }),
      signal: AbortSignal.timeout(20000)
    });
    if (!res.ok) {
      const t = await res.text();
      return { statusCode: 502, headers: cors(), body: JSON.stringify({ reply: "Il modello non ha risposto, riprova tra poco.", detail: t.slice(0, 120) }) };
    }
    const data = await res.json();
    const reply = (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) || "Non ho trovato questa informazione nel portfolio.";
    cache.set(message, { reply, ts: Date.now() });
    return { statusCode: 200, headers: cors(), body: JSON.stringify({ reply }) };
  } catch (e) {
    return { statusCode: 502, headers: cors(), body: JSON.stringify({ reply: "Errore di rete verso il modello, riprova tra poco." }) };
  }
};
