// VPC AI Valuation v4: reads scanned PDFs (free OCR), fills YOUR Word template (keeps format).
const express = require("express");
const multer = require("multer");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const mammoth = require("mammoth");
const PizZip = require("pizzip");
const Docxtemplater = require("docxtemplater");

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 40 * 1024 * 1024, files: 80 } });
app.get("/health", (req, res) => res.json({ ok: true }));
app.use((req, res, next) => { // optional shared password: APP_PASSWORD in Railway Variables
  const pw = process.env.APP_PASSWORD;
  if (!pw) return next();
  const p = Buffer.from((req.headers.authorization || "").split(" ")[1] || "", "base64").toString().split(":").slice(1).join(":");
  if (p === pw) return next();
  res.set("WWW-Authenticate", 'Basic realm="VPC AI Valuation"').status(401).send("Login required");
});
app.use(express.json({ limit: "5mb" }));
app.use(express.static(path.join(__dirname, "public")));

const DATA = path.join(__dirname, "data");
const UP_TPL = path.join(DATA, "template.docx");
const REPO_TPL = path.join(__dirname, "template", "report-template.docx");
const tplPath = () => (fs.existsSync(UP_TPL) ? UP_TPL : fs.existsSync(REPO_TPL) ? REPO_TPL : null);

// ---------- reading files (text layer first, then free OCR) ----------
let pdfjsP, workerP;
const getPdfjs = () => pdfjsP || (pdfjsP = import("pdfjs-dist/legacy/build/pdf.mjs"));
const getWorker = () => workerP || (workerP = require("tesseract.js").createWorker("eng", 1, { langPath: path.join(__dirname, "tessdata"), gzip: false, cacheMethod: "none" }));
const cache = new Map();
async function readPdf(buf, box) {
  const pdfjs = await getPdfjs();
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buf), useSystemFonts: true, verbosity: 0 }).promise;
  let txt = "";
  for (let i = 1; i <= Math.min(doc.numPages, 40); i++) {
    const c = await (await doc.getPage(i)).getTextContent(); let y = null;
    for (const x of c.items) { const ny = x.transform[5]; if (y !== null) txt += Math.abs(ny - y) > 2 ? "\n" : " "; txt += x.str; y = ny; }
    txt += "\n";
  }
  if (txt.replace(/\s/g, "").length > 150) return { text: txt, ocr: false };
  // scanned: OCR. Big SPA: first page + last 7 pages (cover + Schedule 1); others up to 8 pages
  const n = doc.numPages; let pages = [];
  if (box === "spa" && n > 9) pages = [1, ...Array.from({ length: 7 }, (_, k) => n - 6 + k)]; else pages = Array.from({ length: Math.min(n, 8) }, (_, k) => k + 1);
  const { createCanvas } = require("@napi-rs/canvas"); const w = await getWorker(); let out = "";
  for (const p of pages) {
    const pg = await doc.getPage(p), vp = pg.getViewport({ scale: 2 }), c = createCanvas(vp.width, vp.height);
    await pg.render({ canvasContext: c.getContext("2d"), viewport: vp }).promise;
    out += "\n" + (await w.recognize(c.toBuffer("image/png"))).data.text;
  }
  return { text: out, ocr: true };
}
app.post("/api/read", upload.single("file"), async (req, res) => {
  const f = req.file, box = req.body.box || "other";
  if (!f) return res.status(400).json({ ok: false, note: "No file" });
  try {
    const key = crypto.createHash("sha1").update(f.buffer).digest("hex") + box;
    if (cache.has(key)) return res.json(cache.get(key));
    const n = f.originalname.toLowerCase(); let r;
    if (n.endsWith(".docx")) r = { text: (await mammoth.extractRawText({ buffer: f.buffer })).value, ocr: false };
    else if (n.endsWith(".pdf")) r = await readPdf(f.buffer, box);
    else return res.json({ ok: false, note: "Only PDF or Word files." });
    const ok = r.text.replace(/\s/g, "").length > 40;
    const out = { ok, text: ok ? r.text : "", note: ok ? (r.ocr ? "Read OK (scanned, OCR)" : "Read OK") : "Could not find readable text. Type these details manually." };
    cache.set(key, out); res.json(out);
  } catch (e) { console.error(e); res.json({ ok: false, note: "Could not read this file." }); }
});

// ---------- helpers ----------
const MONTHS = { jan: "January", januari: "January", feb: "February", februari: "February", mar: "March", mac: "March", march: "March", apr: "April", april: "April", mei: "May", may: "May", jun: "June", june: "June", jul: "July", julai: "July", july: "July", ogo: "August", ogos: "August", aug: "August", august: "August", sep: "September", sept: "September", september: "September", okt: "October", oct: "October", october: "October", nov: "November", november: "November", dis: "December", dec: "December", december: "December" };
const MN = ["January","February","March","April","May","June","July","August","September","October","November","December"];
const ord = d => { d = +d; const s = d % 100 >= 11 && d % 100 <= 13 ? "th" : ["th","st","nd","rd"][d % 10 > 3 ? 0 : d % 10]; return d + s; };
const dateFmt = (d, m, y) => { const mm = MONTHS[String(m).toLowerCase()] || (/^\d+$/.test(m) ? MN[+m - 1] : ""); if (!mm || !d) return ""; y = String(y); if (y.length > 4) y = "20" + y.slice(-2); return `${ord(d)} ${mm}, ${y}`; };
const tc = s => (s || "").toLowerCase().replace(/\b[a-z]/g, c => c.toUpperCase()).replace(/\bA\/[lp]\b/gi, m => m.toUpperCase());
const fixName = s => tc(s.replace(/\bA\s*[V\/I|]\s*([LP])\b/g, "A/$1").replace(/\s+/g, " ").trim());
const clean = s => (s || "").replace(/\s+/g, " ").trim();
const m1 = (t, re) => { const m = t.match(re); return m ? clean(m[1] || m[2]) : ""; };
const num = s => (s || "").replace(/\.00$/, "");
const SMALL = ["","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"], TENS = ["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];
function w3(n) { let s = ""; if (n >= 100) { s += SMALL[Math.floor(n / 100)] + " Hundred"; n %= 100; if (n) s += " and "; } if (n >= 20) { s += TENS[Math.floor(n / 10)] + (n % 10 ? " " + SMALL[n % 10] : ""); } else if (n) s += SMALL[n]; return s; }
function words(v) { let n = Math.round(parseFloat(String(v || "").replace(/,/g, ""))); if (!n || n < 0) return ""; const parts = []; for (const [d, name] of [[1e6, "Million"], [1e3, "Thousand"]]) if (n >= d) { parts.push(w3(Math.floor(n / d)) + " " + name); n %= d; } if (n) parts.push((parts.length && n < 100 ? "and " : "") + w3(n)); return parts.join(" ") + " Only"; }

// ---------- extraction ----------
function fromTitle(t) {
  const o = {};
  const ft = t.match(/Hakmilik\s*[:;]\s*\d+([A-Z]{1,3})0*(\d+)\s*\/\s*([A-Z0-9]+)\s*\/\s*(\d+)\s*\/\s*(\d+)/);
  const type = m1(t, /Jenis dan No\.?\s*Hakmilik\s*[:;]\s*([A-Za-z ]+?)\s*\d/), no = m1(t, /Jenis dan No\.?\s*Hakmilik\s*[:;]\s*[A-Za-z ]+?\s*(\d+)/);
  const bld = ft ? ft[3] : m1(t, /Nombor Bangunan\s*[:;]\s*([A-Z0-9]+)/), flr = ft ? ft[4] : m1(t, /Nombor Tingkat\s*[:;]?\s*(\d+)/), lot = ft ? ft[5] : m1(t, /Nombor Petak\s*[:;]\s*(\d+)/);
  if (type && no) o.STRATA_TITLE_NO = `${type} ${no} / ${bld} / ${flr} / ${lot}`.replace(/( \/ )+$/, "");
  if (lot && bld && flr) o.PARCEL_FLOOR_BLDG = `${lot} / ${flr} / ${bld}`;
  o.ACCESSORY_PARCEL = m1(t, /Nombor Petak Aksesori\s*[:;]\s*([A-Z0-9, ]+?)(?:\s+Jumlah|\s*\n|$)/);
  o.LOT_NO = m1(t, /Nombor Lot\s*[:;]\s*Lot\s*(\d+)/i);
  o.MUKIM = tc(m1(t, /(?:Bandar\/Pekan\/Mukim|Mukim)\s*[:;]\s*(?:Mukim\s+)?([A-Za-z' ]+?)(?:\s*\n|\s+Keluasan|$)/));
  o.DISTRICT = tc(m1(t, /Daerah\s*[:;]\s*([A-Za-z ]+?)(?:\s*\n|$)/));
  const sy = m1(t, /Unit Syer Bagi Petak\s*[:;]\s*(\d+)/), js = m1(t, /Jumlah Syer\s*[:;]\s*(\d+)/); if (sy && js) o.SHARE_RATIO = `${sy} / ${js}`;
  o.AREA_SQM = m1(t, /Keluasan\s*[:;]\s*([\d.,]+)\s*Meter/i);
  const plans = (t.match(/PA\s*\(?B\)?\s*\d+-\d+/gi) || []).map(p => p.replace(/PA\s*\(?B\)?\s*/i, "PA (B) ")); if (plans.length) o.PLAN_NO = [...new Set(plans)].join(", ");
  const tar = m1(t, /Taraf Pegangan\s*[:;]\s*([^\n]+?)(?:\s+Tarikh Luput|\n|$)/), ex = t.match(/Tarikh Luput Pajakan\s*[:;]\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
  const yrs = m1(tar, /(\d+)\s*tahun/i);
  if (yrs) o.TENURE_TEXT = `Leasehold interest for ${yrs} years` + (ex ? ` expiring on ${dateFmt(ex[1], ex[2], ex[3])}` : "");
  else if (/selama|bebas/i.test(tar)) o.TENURE_TEXT = "Freehold";
  const ow = m1(t, /Pemilikan dan Alamat[^\n]*\n\s*([^,\n]+?),\s*No\.?\s*KP/i); if (ow) o.OWNER = fixName(ow);
  o.EXPRESS_CONDITION = m1(t, /Syarat Nyata\s*[:;]\s*([^\n.]+)/);
  const rs = m1(t, /Sekatan Kepentingan\s*[:;]\s*([^\n]+\n[^\n]+?)\s*\.?\s*\n/); if (rs) o.RESTRICTION = rs.replace(/\s*\.\s*$/, "");
  const en = t.match(/Gadaian[\s\S]*?kepada\s+([A-Z][A-Za-z0-9 .&'-]+?)\s*(?:,|\n)[\s\S]*?didaftarkan pada\s+(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/); if (en) o.ENCUMBRANCES = `Charged to ${tc(en[1])} on ${dateFmt(en[2], en[3], en[4])}`;
  const tsd = t.match(/Dikeluarkan pada[^\n]*?Tarikh\s*\S?\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/i), dts = [...t.matchAll(/Tarikh\s*\S?\s*(\d{2})\/(\d{2})\/(\d{4})/g)];
  if (tsd) o.TITLE_SEARCH_DATE = dateFmt(tsd[1], tsd[2], tsd[3]); else if (dts.length) { const d = dts[dts.length - 1]; o.TITLE_SEARCH_DATE = dateFmt(d[1], d[2], d[3]); }
  const scheme = m1(t, /Perbadanan Pengurusan\s+([A-Za-z' ]+?)\s*\n/); if (scheme) o.CONDO = tc(scheme);
  if (/Wilayah\s+Persekutuan\s+Kuala\s+Lumpur/i.test(t)) o.STATE = "Wilayah Persekutuan Kuala Lumpur";
  const mg = t.match(/Pejabat Pengurusan,?\s*\n\s*(No\.[^\n]+)\n\s*([^\n]+)\n\s*(\d{5}\s+[A-Za-z ]+?),?\s*\n/i);
  if (mg) o._ADDR = [mg[1], mg[2], mg[3]].map(s => s.replace(/,\s*$/, "")).join(", ");
  return o;
}
function fromSpa(t) {
  const o = {};
  const m = t.match(/Dated this\s*(\d{1,2})\S*\s*day of\s*([A-Za-z]+),?\s*(\d{4})/i) || t.match(/DATE OF AGREEMENT\s*\n?\s*(\d{1,2})\s*([A-Za-z]{3})\w*\s*(\d{4,5})/i);
  if (m) o.SPA_DATE = dateFmt(m[1], m[2], m[3]);
  const pu = m1(t, /PURCHASER.S NAME AND PARTICULARS\s*\n\s*([^\n(]+)/i) || m1(t, /\n\s*([A-Z][A-Z .\/@'-]+?)\s*\n\s*\(NRIC[^)]*\)\s*\n\s*\[The Purchaser\]/);
  if (pu) o.PURCHASER = fixName(pu);
  const ve = m1(t, /VENDOR.S NAME AND PARTICULARS\s*\n\s*([^\n(]+)/i); if (ve) o.VENDOR = fixName(ve);
  const i = t.search(/PART\s+VIII/i), sub = i >= 0 ? t.slice(i) : t;
  const pp = m1(sub, /PURCHASE PRICE[\s\S]{0,120}?\(RM\s*([\d,]+(?:\.\d+)?)\)/i) || m1(t, /Balasan[\s\S]{0,40}?RM\s*([\d,]+(?:\.\d+)?)/i); if (pp) o.PURCHASE_PRICE = num(pp);
  o.UNIT_NO = m1(t, /postal address of\s+([A-Z]{1,2}-\d+-\d+[A-Z]?)/i);
  o.AREA_SQM = m1(t, /measuring approximately\s*([\d.,]+)\s*square/i);
  o.CONDO = tc(m1(t, /housing development known as\s+([A-Za-z' ]+?)\s+and\b/i));
  const st = m1(t, /Negeri\s+(Wilayah[\s\S]{0,30}?Lumpur|Selangor)/i); if (st) o.STATE = tc(st);
  return o;
}
function fromAssessment(t) {
  const o = {};
  o.ASSESSMENT_NO = m1(t, /ACCOUNT NO\.?[\s\S]{0,120}?\b(\d{13})\b/i) || m1(t, /\b(\d{13})\b/);
  return o;
}
const ORDER = ["title", "spa", "assessment", "other"];
app.post("/api/extract", (req, res) => {
  const items = (req.body && req.body.items) || [], F = {};
  for (const box of ORDER) {
    const t = items.filter(i => i.box === box).map(i => i.text || "").join("\n");
    if (!t.trim()) continue;
    const o = box === "title" ? fromTitle(t) : box === "spa" ? fromSpa(t) : box === "assessment" ? fromAssessment(t) : { ...fromTitle(t), ...fromSpa(t) };
    for (const [k, v] of Object.entries(o)) if (v && !F[k]) F[k] = v;
  }
  if (F.AREA_SQM && !F.AREA_SQFT) F.AREA_SQFT = String(Math.round(parseFloat(F.AREA_SQM.replace(/,/g, "")) * 10.7639));
  if (F.PURCHASER && !F.APPLICANT) F.APPLICANT = F.PURCHASER;
  if (F.UNIT_NO) F.PROPERTY_TITLE_LINE = ["UNIT NO. " + F.UNIT_NO, "BLOCK " + F.UNIT_NO.split("-")[0], F.CONDO, F._ADDR].filter(Boolean).join(", ").toUpperCase();
  delete F._ADDR;
  res.json({ fields: F });
});

// ---------- template file ----------
app.get("/api/template-info", (req, res) => res.json({ source: fs.existsSync(UP_TPL) ? "uploaded" : fs.existsSync(REPO_TPL) ? "repo" : "none" }));
app.post("/api/template-file", upload.single("file"), (req, res) => {
  try {
    if (!req.file || !/\.docx$/i.test(req.file.originalname)) return res.status(400).json({ ok: false });
    new PizZip(req.file.buffer); fs.mkdirSync(DATA, { recursive: true }); fs.writeFileSync(UP_TPL, req.file.buffer); res.json({ ok: true });
  } catch { res.status(400).json({ ok: false }); }
});
app.post("/api/template-remove", (req, res) => { try { fs.unlinkSync(UP_TPL); } catch {} res.json({ ok: true }); });

// ---------- fill the Word template ----------
const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function photoXml(zip, photos, caps, dims) {
  let rels = zip.file("word/_rels/document.xml.rels").asText(), ct = zip.file("[Content_Types].xml").asText();
  if (!/Extension="jpg"/i.test(ct)) ct = ct.replace(/<Types([^>]*)>/, '<Types$1><Default Extension="jpg" ContentType="image/jpeg"/>');
  const cell = i => {
    const p = photos[i]; if (!p) return '<w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p/></w:tc>';
    const d = dims[i] || [4, 3], W = 2700000, H = Math.round(W * d[1] / d[0]), id = 9000 + i, rid = "rIdVpcPh" + i;
    zip.file("word/media/vpcph" + i + ".jpg", p.buffer);
    rels = rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/vpcph${i}.jpg"/></Relationships>`);
    return `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${W}" cy="${H}"/><wp:docPr id="${id}" name="Photo ${i + 1}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="p${i}.jpg"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${W}" cy="${H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${esc(caps[i] || "")}</w:t></w:r></w:p></w:tc>`;
  };
  let rows = ""; for (let i = 0; i < photos.length; i += 2) rows += `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(i)}${cell(i + 1)}</w:tr>`;
  zip.file("word/_rels/document.xml.rels", rels); zip.file("[Content_Types].xml", ct);
  return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows}</w:tbl><w:p/>`;
}
function fillTemplate(buf, v, cmp, photos, caps, dims) {
  const zip = new PizZip(buf), n = x => parseFloat(String(x || "").replace(/[^\d.]/g, ""));
  const data = { ...v, VALUE_WORDS: v.VALUE_WORDS || words(v.VALUE), FSV_WORDS: v.FSV_WORDS || words(v.FSV), HAS_SPA: !!(v.SPA_DATE || v.PURCHASE_PRICE) };
  data.comparables = cmp.filter(r => r.some(x => x)).map((r, i) => ({ no: i + 1, address: r[0] || "", condition: r[1] || "", area: r[2] || "", price: r[3] || "", psf: r[4] || (n(r[3]) && n(r[2]) ? Math.round(n(r[3]) / n(r[2])).toLocaleString("en-US") : ""), date: r[5] || "" }));
  const xml = zip.file("word/document.xml").asText();
  if (photos.length) {
    const px = photoXml(zip, photos, caps, dims);
    if (/@PHOTOS/.test(xml.replace(/<[^>]+>/g, ""))) data.PHOTOS = px;
    else { const i = xml.lastIndexOf("<w:sectPr"); zip.file("word/document.xml", i > 0 ? xml.slice(0, i) + px + xml.slice(i) : xml.replace("</w:body>", px + "</w:body>")); }
  } else data.PHOTOS = "";
  const doc = new Docxtemplater(zip, { delimiters: { start: "{{", end: "}}" }, paragraphLoop: true, linebreaks: true, nullGetter: () => "" });
  doc.render(data);
  return doc.getZip().generate({ type: "nodebuffer", compression: "DEFLATE" });
}
app.post("/api/report", upload.array("photos", 60), (req, res) => {
  try {
    const v = JSON.parse(req.body.fields || "{}"), cmp = JSON.parse(req.body.comparables || "[]"), caps = JSON.parse(req.body.captions || "[]"), dims = JSON.parse(req.body.dims || "[]");
    const tp = tplPath(); if (!tp) return res.status(400).json({ error: "No Word template found. Upload one in section 5." });
    const buf = fillTemplate(fs.readFileSync(tp), v, cmp, req.files || [], caps, dims);
    const name = "Valuation_" + String(v.UNIT_NO || "unit").replace(/[^\w-]/g, "_") + ".docx";
    res.setHeader("Content-Disposition", `attachment; filename="${name}"`);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.send(buf);
  } catch (e) {
    console.error(e);
    const m = e && e.properties && e.properties.errors ? e.properties.errors.map(x => x.properties && x.properties.explanation).filter(Boolean).slice(0, 3).join(" | ") : (e.message || "");
    res.status(500).json({ error: "Could not fill the Word template. " + m });
  }
});
app.listen(process.env.PORT || 3000, () => console.log("VPC AI Valuation running"));
