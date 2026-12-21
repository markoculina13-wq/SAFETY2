import "dotenv/config";
import express from "express";
import ExcelJS from "exceljs";
import { zipSync, strToU8 } from "fflate";
import path from "node:path";
import { fileURLToPath } from "node:url";

const BREVO_URL = process.env.BREVO_API_URL || "https://api.brevo.com/v3/smtp/email";
const FORMAT = (process.env.FILE_FORMAT || "json").toLowerCase(); // json | zip | xlsx | txt
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const PORT = Number(process.env.PORT) || 3000;
const UNITS = ["A", "B", "C", "D"]; // mora odgovarati popisu u obrascu
const EMAIL_RE = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;
const MAX_FILES = 10;
const MAX_TOTAL = 12 * 1024 * 1024; // Brevo: 20 MB po poruci uključujući base64
const FILE_RE = /^PRI-\d{8}-\d{4}-[A-Z0-9]{1,6}_prilog_\d{2}\.(jpe?g|png|gif|pdf|docx?|xlsx?|pptx?|ods|rtf|txt|csv|mp4|m4v|mov|avi|mkv|mpe?g|wmv)$/i;
const REF_RE = /^PRI-\d{8}-\d{4}-[A-Z0-9]{1,6}$/;

const { BREVO_API_KEY, MAIL_FROM } = process.env;
const FROM_NAME = process.env.MAIL_FROM_NAME || "Prijava događaja";

function die(msg) {
  console.error(msg);
  process.exit(1);
}
if (!BREVO_API_KEY) die("Nedostaje BREVO_API_KEY");
if (!MAIL_FROM || !EMAIL_RE.test(MAIL_FROM)) die("Nedostaje ili je neispravan MAIL_FROM");
if (!["json", "zip", "xlsx", "txt"].includes(FORMAT)) die("FILE_FORMAT mora biti json, zip, xlsx ili txt");

// MAIL_ROUTES: {"A":["a@x.hr","b@x.hr"],"B":"c@x.hr",...}
let ROUTES;
try {
  const raw = JSON.parse(process.env.MAIL_ROUTES || "");
  ROUTES = {};
  for (const u of UNITS) {
    const list = (Array.isArray(raw[u]) ? raw[u] : [raw[u]]).map((x) => String(x ?? "").trim());
    if (!list.length || !list.every((x) => EMAIL_RE.test(x))) throw new Error();
    ROUTES[u] = [...new Set(list)];
  }
} catch {
  die(`MAIL_ROUTES mora biti JSON s ispravnim e-mail adresama za eskadrile: ${UNITS.join(", ")}`);
}

const publicDir = path.join(path.dirname(fileURLToPath(import.meta.url)), "public");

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

// privitak nastaje samo u memoriji
async function buildAttachment(body, ref, extra = []) {
  if (FORMAT === "xlsx") {
    const row = flatten(body);
    const keys = Object.keys(row);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Prijava");
    ws.addRow(keys);
    ws.addRow(keys.map((k) => (row[k] === null || typeof row[k] === "object" ? JSON.stringify(row[k]) : row[k])));
    ws.getRow(1).font = { bold: true };
    keys.forEach((k, i) => (ws.getColumn(i + 1).width = k === "opis" ? 60 : 22));
    return { name: `${ref}.xlsx`, buf: Buffer.from(await wb.xlsx.writeBuffer()) };
  }
  const json = JSON.stringify(body, null, 2);
  if (FORMAT === "zip") {
    // .json i svi prilozi pakiraju se u jedan .zip u memoriji (Brevo odbija .json kao privitak)
    const files = { [`${ref}.json`]: strToU8(json) };
    for (const f of extra) files[f.name] = [new Uint8Array(f.buf), { level: 0 }]; // slike su već sažete
    return { name: `${ref}.zip`, buf: Buffer.from(zipSync(files)), packed: true };
  }
  return { name: `${ref}.${FORMAT}`, buf: Buffer.from(json, "utf8") };
}

// zip sadrži sve u jednom privitku, a ostali formati šalju priloge kao zasebne privitke
async function buildAll(body, extra) {
  const main = await buildAttachment(body, body.id, extra);
  return main.packed ? [main] : [main, ...extra];
}

class MailError extends Error {
  constructor(status, code, detail = null) {
    super("Slanje e-pošte nije uspjelo");
    this.status = status;
    this.code = code;
    this.detail = detail;
  }
}

async function sendMail({ to, subject, text, attachments }) {
  let r;
  try {
    r = await fetch(BREVO_URL, {
      method: "POST",
      headers: { "api-key": BREVO_API_KEY, "Content-Type": "application/json", Accept: "application/json" },
      body: JSON.stringify({
        sender: { name: FROM_NAME, email: MAIL_FROM },
        to: to.map((email) => ({ email })),
        subject,
        textContent: text,
        attachment: attachments.map((a) => ({ name: a.name, content: a.buf.toString("base64") })),
      }),
      signal: AbortSignal.timeout(20_000),
    });
  } catch {
    throw new MailError(0, "network");
  }
  if (!r.ok) {
    const data = await r.json().catch(() => ({}));
    // Brevova poruka greške opisuje problem s računom/ključem, ne sadrži prijavu
    const detail = typeof data.message === "string" ? data.message.slice(0, 200) : null;
    throw new MailError(r.status, typeof data.code === "string" ? data.code : null, detail);
  }
}

const app = express();
app.disable("x-powered-by");
// nema request loggera: ni sadržaj prijave ni IP adrese se ne bilježe
app.use(express.static(publicDir));
app.use("/api", (_req, res, next) => {
  res.set("Cache-Control", "no-store");
  next();
});
app.use(express.json({ limit: "20mb" }));

app.post("/api/posalji-json", async (req, res) => {
  const { privici, ...body } = req.body && typeof req.body === "object" && !Array.isArray(req.body) ? req.body : {};
  if (
    !body || typeof body !== "object" || Array.isArray(body) ||
    typeof body.id !== "string" || !REF_RE.test(body.id) ||
    typeof body.postrojba !== "string" || !Object.hasOwn(ROUTES, body.postrojba)
  ) {
    return res.status(400).json({ ok: false });
  }
  // privici: [{ime, data(base64)}], isključivo u memoriji; nazivi odgovaraju poljima prijava.prilozi[].datoteka
  const extra = [];
  if (privici !== undefined) {
    let total = 0;
    if (!Array.isArray(privici) || privici.length > MAX_FILES) return res.status(400).json({ ok: false });
    for (const p of privici) {
      if (!p || typeof p.ime !== "string" || typeof p.data !== "string" || !FILE_RE.test(p.ime) || !p.ime.startsWith(body.id + "_")) {
        return res.status(400).json({ ok: false });
      }
      const buf = Buffer.from(p.data, "base64");
      total += buf.length;
      if (!buf.length || total > MAX_TOTAL) return res.status(413).json({ ok: false });
      extra.push({ name: p.ime, buf });
    }
  }
  try {
    await sendMail({
      to: ROUTES[body.postrojba],
      subject: `Prijava događaja ${body.id}, eskadrila ${body.postrojba}`,
      text: "U privitku je nova prijava događaja.",
      attachments: await buildAll(body, extra),
    });
    res.status(200).json({ ok: true });
  } catch (e) {
    // loga se samo status i kod greške, nikad sadržaj prijave
    if (e instanceof MailError) console.error(`[mail] HTTP ${e.status} kod ${e.code} poruka: ${e.detail}`);
    else console.error("Neočekivana greška");
    res.status(502).json({ ok: false });
  }
});

// vlastiti error handler: zadani Express ispisuje stack, a poruka o neispravnom JSON-u može sadržavati dio prijave
app.use((err, _req, res, _next) => {
  res.status(err?.status >= 400 && err.status < 500 ? err.status : 500).json({ ok: false });
});

app.listen(PORT, () => console.log(`Poslužitelj radi na portu ${PORT}`));
