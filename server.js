import "dotenv/config";
import express from "express";
import ExcelJS from "exceljs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const GRAPH = process.env.WA_GRAPH_BASE || "https://graph.facebook.com/v21.0";
const UPLOAD_MIME = process.env.WA_UPLOAD_MIME || "text/plain";
const FORMAT = (process.env.WA_FORMAT || "json").toLowerCase(); // "json" ili "xlsx"
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const TEMPLATE = "prijava_csl_json";
const PORT = Number(process.env.PORT) || 3000;

const missing = ["WA_PHONE_NUMBER_ID", "WA_ACCESS_TOKEN", "CSL_WHATSAPP_NUMBER"].filter((k) => !process.env[k]);
if (missing.length) {
  console.error("Nedostaju varijable okruženja: " + missing.join(", "));
  process.exit(1);
}
const { WA_PHONE_NUMBER_ID, WA_ACCESS_TOKEN } = process.env;
const TO = process.env.CSL_WHATSAPP_NUMBER.replace(/\D/g, "");

const publicDir = path.join(path.dirname(fileURLToPath(import.meta.url)), "public");
const REF_RE = /^PRI-\d{8}-\d{4}-[A-Z0-9]{1,6}$/;

// jedan redak: zaglavlja = nazivi polja prijave, ugniježđeno polje "prijava" se spljošti
function flatten(body) {
  const { prijava, ...row } = body;
  if (prijava && typeof prijava === "object") {
    const { ref, cimbenici, prilozi, ...rest } = prijava;
    Object.assign(row, rest);
    row.cimbenici = Array.isArray(cimbenici) ? cimbenici.join("; ") : "";
    row.prilozi = Array.isArray(prilozi) ? prilozi.map((a) => a.datoteka).join("; ") : "";
  }
  return row;
}

// datoteka nastaje samo u memoriji
async function buildFile(body, ref) {
  if (FORMAT === "xlsx") {
    const row = flatten(body);
    const keys = Object.keys(row);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Prijava");
    ws.addRow(keys);
    ws.addRow(keys.map((k) => (row[k] === null || typeof row[k] === "object" ? JSON.stringify(row[k]) : row[k])));
    ws.getRow(1).font = { bold: true };
    keys.forEach((k, i) => (ws.getColumn(i + 1).width = k === "opis" ? 60 : 22));
    const buf = await wb.xlsx.writeBuffer();
    return { blob: new Blob([buf], { type: XLSX_MIME }), mime: XLSX_MIME, filename: `${ref}.xlsx` };
  }
  const mime = UPLOAD_MIME;
  return { blob: new Blob([Buffer.from(JSON.stringify(body, null, 2), "utf8")], { type: mime }), mime, filename: `${ref}.json` };
}

class WaError extends Error {
  constructor(step, status, code) {
    super(`WhatsApp ${step} nije uspio`);
    this.step = step;
    this.status = status;
    this.code = code;
  }
}

async function waFetch(step, url, init) {
  let r;
  try {
    r = await fetch(url, { ...init, signal: AbortSignal.timeout(20_000) });
  } catch {
    throw new WaError(step, 0, "network");
  }
  const data = await r.json().catch(() => ({}));
  if (!r.ok) throw new WaError(step, r.status, data?.error?.code ?? null);
  return data;
}

const app = express();
app.disable("x-powered-by");
// nema request loggera: ni sadržaj prijave ni IP adrese se ne bilježe
app.use(express.static(publicDir));
app.use("/api", (_req, res, next) => {
  res.set("Cache-Control", "no-store");
  next();
});
app.use(express.json({ limit: "1mb" }));

app.post("/api/posalji-json", async (req, res) => {
  const body = req.body;
  if (!body || typeof body !== "object" || Array.isArray(body) || typeof body.id !== "string" || !REF_RE.test(body.id)) {
    return res.status(400).json({ ok: false });
  }
  try {
    const { blob: file, mime, filename } = await buildFile(body, body.id);
    const form = new FormData();
    form.append("messaging_product", "whatsapp");
    form.append("type", mime);
    form.append("file", file, filename);

    const auth = { Authorization: `Bearer ${WA_ACCESS_TOKEN}` };
    const media = await waFetch("upload", `${GRAPH}/${WA_PHONE_NUMBER_ID}/media`, {
      method: "POST",
      headers: auth,
      body: form,
    });
    if (!media.id) throw new WaError("upload", 200, "no_media_id");

    const docMsg = { messaging_product: "whatsapp", to: TO, type: "document", document: { id: media.id, filename } };
    const tplMsg = {
      messaging_product: "whatsapp",
      to: TO,
      type: "template",
      template: {
        name: TEMPLATE,
        language: { code: "hr" },
        components: [{ type: "header", parameters: [{ type: "document", document: { id: media.id, filename } }] }],
      },
    };
    // WA_MODE=document: obična poruka s dokumentom (za testiranje prije odobrenja predloška)
    await waFetch("poruka", `${GRAPH}/${WA_PHONE_NUMBER_ID}/messages`, {
      method: "POST",
      headers: { ...auth, "Content-Type": "application/json" },
      body: JSON.stringify(process.env.WA_MODE === "document" ? docMsg : tplMsg),
    });

    res.status(200).json({ ok: true });
  } catch (e) {
    // loga se samo korak i kod greške, nikad sadržaj prijave
    if (e instanceof WaError) console.error(`[${e.step}] HTTP ${e.status} kod ${e.code}`);
    else console.error("Neočekivana greška");
    res.status(502).json({ ok: false });
  }
});

// vlastiti error handler: zadani Express ispisuje stack, a poruka o neispravnom JSON-u može sadržavati dio prijave
app.use((err, _req, res, _next) => {
  res.status(err?.status >= 400 && err.status < 500 ? err.status : 500).json({ ok: false });
});

app.listen(PORT, () => console.log(`Poslužitelj radi na portu ${PORT}`));
