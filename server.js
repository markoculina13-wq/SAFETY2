import "dotenv/config";
import express from "express";
import { zipSync, strToU8 } from "fflate";
import path from "node:path";
import { fileURLToPath } from "node:url";

const BREVO_URL = process.env.BREVO_API_URL || "https://api.brevo.com/v3/smtp/email";
const PORT = Number(process.env.PORT) || 3000;
const UNITS = ["A", "B", "C", "D"]; // mora odgovarati popisu u obrascu
const EMAIL_RE = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;
const REF_RE = /^PRI-\d{8}-\d{4}-[A-Z0-9]{1,6}$/;
const MAX_FILES = 10;
const MAX_RAW = 30 * 1024 * 1024; // najviše što server uopće prihvaća od preglednika
// Brevo: 20 MB po poruci, a privitak se u poruci kodira (base64, +33%). Zip veći od ovoga ne šalje se s prilozima
const MAX_ZIP = 13 * 1024 * 1024;
const FILE_RE = /^PRI-\d{8}-\d{4}-[A-Z0-9]{1,6}_prilog_\d{2}\.(jpe?g|png|gif|pdf|docx?|xlsx?|pptx?|ods|rtf|txt|csv|mp4|m4v|mov|avi|mkv|mpe?g|wmv)$/i;

const { BREVO_API_KEY, MAIL_FROM } = process.env;
const FROM_NAME = process.env.MAIL_FROM_NAME || "Prijava događaja";

function die(msg) {
  console.error(msg);
  process.exit(1);
}
if (!BREVO_API_KEY) die("Nedostaje BREVO_API_KEY");
if (!MAIL_FROM || !EMAIL_RE.test(MAIL_FROM)) die("Nedostaje ili je neispravan MAIL_FROM");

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

class MailError extends Error {
  constructor(status, code, detail = null) {
    super("Slanje e-pošte nije uspjelo");
    this.status = status;
    this.code = code;
    this.detail = detail;
  }
}

// cijela prijava (s prilozima) kao jedna datoteka _prijava.txt, zapakirana u .zip; sve samo u memoriji
function buildZip(body) {
  const txt = JSON.stringify(body, null, 2);
  return Buffer.from(zipSync({ [`${body.id}_prijava.txt`]: strToU8(txt) }, { level: 6 }));
}

// isti zapis bez priloga: popis naziva ostaje u prijava.prilozi_izostavljeni
function withoutAttachments(body) {
  const { priloziSadrzaj, ...rest } = body;
  const prijava = { ...(rest.prijava || {}) };
  prijava.prilozi_izostavljeni = Array.isArray(prijava.prilozi) ? prijava.prilozi.map((a) => a?.datoteka).filter(Boolean) : [];
  prijava.prilozi = [];
  return { ...rest, priSlike: false, priIzvjesca: false, priDrugo: "", prijava };
}

async function sendMail({ to, subject, text, attachment }) {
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
        attachment: [{ name: attachment.name, content: attachment.buf.toString("base64") }],
      }),
      signal: AbortSignal.timeout(30_000),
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

// priloziSadrzaj: {naziv: "data:<tip>;base64,<podaci>"}; vraća ukupnu veličinu ili -1 ako je neispravno
function checkAttachments(body) {
  const c = body.priloziSadrzaj;
  if (c === undefined) return 0;
  if (!c || typeof c !== "object" || Array.isArray(c)) return -1;
  const names = Object.keys(c);
  if (names.length > MAX_FILES) return -1;
  let total = 0;
  for (const n of names) {
    const v = c[n];
    if (!FILE_RE.test(n) || !n.startsWith(body.id + "_") || typeof v !== "string") return -1;
    const i = v.indexOf(";base64,");
    if (!v.startsWith("data:") || i < 0) return -1;
    total += Math.floor(((v.length - i - 8) * 3) / 4);
  }
  return total;
}

const app = express();
app.disable("x-powered-by");
// nema request loggera: ni sadržaj prijave ni IP adrese se ne bilježe
app.use(express.static(publicDir));
app.use("/api", (_req, res, next) => {
  res.set("Cache-Control", "no-store");
  next();
});
app.use(express.json({ limit: "45mb" }));

app.post("/api/posalji-json", async (req, res) => {
  const body = req.body;
  if (
    !body || typeof body !== "object" || Array.isArray(body) ||
    typeof body.id !== "string" || !REF_RE.test(body.id) ||
    typeof body.postrojba !== "string" || !Object.hasOwn(ROUTES, body.postrojba)
  ) {
    return res.status(400).json({ ok: false });
  }
  const size = checkAttachments(body);
  if (size < 0) return res.status(400).json({ ok: false });
  if (size > MAX_RAW) return res.status(413).json({ ok: false });

  try {
    let zip = buildZip(body);
    let bezPriloga = false;
    if (zip.length > MAX_ZIP) {
      // prevelik za e-poštu: šalje se samo tekst prijave
      zip = buildZip(withoutAttachments(body));
      bezPriloga = true;
    }
    await sendMail({
      to: ROUTES[body.postrojba],
      subject: `Prijava događaja ${body.id}, eskadrila ${body.postrojba}`,
      text: "U privitku je nova prijava događaja." + (bezPriloga ? " Prilozi nisu poslani jer su preveliki za e-poštu." : ""),
      attachment: { name: `${body.id}.zip`, buf: zip },
    });
    res.status(200).json({ ok: true, bezPriloga });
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
