// VPC AI Valuation v2 - free-first (no paid AI). Rule-based extraction + Word report.
const express = require("express");
const multer = require("multer");
const fs = require("fs");
const path = require("path");
const mammoth = require("mammoth");
const pdfjs = require("pdfjs-dist/legacy/build/pdf.js");
const D = require("docx");

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 25 * 1024 * 1024, files: 40 } });
app.use(express.json({ limit: "2mb" }));
app.use(express.static(path.join(__dirname, "public")));

const DATA = path.join(__dirname, "data");
const TPL = path.join(DATA, "template.txt");
const DEFAULT_TPL = `# Basis of Valuation
The valuation is on the basis of Market Value for unit {{UNIT_NO}} at {{CONDO}}.

# Property Description
(Edit this fixed text for your condo: location, facilities, market commentary.)

# Opinion of Value
We are of the opinion that the Market Value of the property is RM {{VALUE}}.`;

// ---------- text reading ----------
async function pdfText(buf) {
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buf), useSystemFonts: true, disableFontFace: true, verbosity: 0 }).promise;
  let t = "";
  for (let i = 1; i <= Math.min(doc.numPages, 40); i++) {
    const c = await (await doc.getPage(i)).getTextContent();
    let y = null;
    for (const x of c.items) {
      const ny = x.transform[5];
      if (y !== null && Math.abs(ny - y) > 2) t += "\n"; else if (y !== null) t += " ";
      t += x.str; y = ny;
    }
    t += "\n";
  }
  return t;
}
async function readText(f) {
  const n = f.originalname.toLowerCase();
  if (n.endsWith(".docx")) return (await mammoth.extractRawText({ buffer: f.buffer })).value;
  if (n.endsWith(".pdf")) return await pdfText(f.buffer);
  return "";
}

// ---------- rule-based extraction ----------
const first = (t, re) => { const m = t.match(re); return m ? m[1].trim().replace(/\s+/g, " ") : ""; };
function docType(t) {
  const s = t.toLowerCase();
  if (/sale and purchase agreement|perjanjian jual beli/.test(s)) return "SPA";
  if (/carian rasmi|title search|hakmilik (strata|sementara|pejabat)|pendaftar hakmilik/.test(s)) return "Title search";
  if (/cukai pintu|cukai taksiran|assessment|bil cukai/.test(s)) return "Assessment bill";
  return "Unidentified";
}
function extract(t) {
  const f = {};
  const lot = first(t, /\b(?:Lot|No\.?\s*Lot)\s*(?:No\.?)?\s*[:\-]?\s*([0-9]{1,7})\b/i);
  const tenure = first(t, /(freehold|pegangan bebas|leasehold[^.\n]{0,40}|pajakan[^.\n]{0,40})/i);
  f.TITLE = [lot && "Lot " + lot, tenure].filter(Boolean).join(", ");
  f.OWNER = first(t, /(?:registered owner|pemilik berdaftar|proprietor|pemilik)\s*[:\-]?\s*([^\n]{3,80})/i);
  f.UNIT_NO = first(t, /(?:unit|parcel|parsel)\s*(?:no\.?|number|bil\.?)?\s*[:\-]?\s*([A-Z0-9][A-Z0-9\-\/]{1,14})/i);
  f.AREA = first(t, /(\d[\d,.]*\s*(?:sq\.?\s*ft\.?|square feet|sq\.?\s*m\.?|square met(?:re|er)s?|meter persegi|kaki persegi))/i);
  f.VALUE = first(t, /(?:purchase price|harga belian)[^\dRM]{0,60}(?:RM|MYR)\s*([\d,]+(?:\.\d+)?)/i);
  f.ASSESSMENT_NO = first(t, /(?:account no\.?|no\.? akaun)\s*[:\-]?\s*([\w\-\/]{4,25})/i);
  f.ASSESSMENT_AMT = first(t, /(?:annual|tahunan|cukai taksiran)[^\dRM]{0,60}RM\s*([\d,]+(?:\.\d+)?)/i);
  return f;
}
app.post("/api/extract", upload.array("files", 40), async (req, res) => {
  const out = { files: [], fields: {} };
  for (const f of req.files || []) {
    try {
      const t = await readText(f);
      if (t.replace(/\s/g, "").length < 40) { out.files.push({ name: f.originalname, type: "No text found (scanned?)", ok: false }); continue; }
      const type = docType(t), ex = extract(t);
      out.files.push({ name: f.originalname, type, ok: true });
      for (const [k, v] of Object.entries(ex)) if (v && !out.fields[k]) out.fields[k] = v;
    } catch (e) { out.files.push({ name: f.originalname, type: "Could not read", ok: false }); }
  }
  res.json(out);
});

app.post("/api/import-text", upload.single("file"), async (req, res) => {
  try { res.json({ text: (await readText(req.file)).trim() }); } catch { res.status(400).json({ text: "" }); }
});

// ---------- shared template ----------
app.get("/api/template", (req, res) => {
  try { res.json({ text: fs.readFileSync(TPL, "utf8") }); } catch { res.json({ text: DEFAULT_TPL }); }
});
app.post("/api/template", (req, res) => {
  try { fs.mkdirSync(DATA, { recursive: true }); fs.writeFileSync(TPL, String(req.body.text || "")); res.json({ ok: true }); }
  catch { res.status(500).json({ ok: false }); }
});

// ---------- Word report ----------
const LABELS = [["REF","Reference no."],["DATE","Report date"],["INSPECTION_DATE","Inspection date"],["CONDO","Condo name"],["UNIT_NO","Unit no."],["OWNER","Owner / borrower"],["TITLE","Title details"],["AREA","Built-up area"],["ASSESSMENT_NO","Assessment account no."],["CONDITION","Condition"],["VALUE","Market value (RM)"]];
app.post("/api/report", upload.array("photos", 60), async (req, res) => {
  try {
    const v = JSON.parse(req.body.fields || "{}"), cmp = JSON.parse(req.body.comparables || "[]"),
      caps = JSON.parse(req.body.captions || "[]"), dims = JSON.parse(req.body.dims || "[]"), tpl = String(req.body.template || "");
    const P = (t, o = {}) => new D.Paragraph({ children: [new D.TextRun({ text: t, ...(o.r || {}) })], ...(o.p || {}) });
    const kids = [P("VALUATION REPORT", { r: { bold: true, size: 32 }, p: { alignment: D.AlignmentType.CENTER } })];
    const cell = (t, b) => new D.TableCell({ children: [P(t, { r: { bold: !!b, size: 20 } })] });
    const rows = LABELS.filter(([k]) => v[k]).map(([k, l]) => new D.TableRow({ children: [cell(l, 1), cell(v[k])] }));
    if (rows.length) kids.push(new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows }));
    tpl.replace(/\{\{(\w+)\}\}/g, (m, k) => v[k] ?? m).split("\n").forEach(l => {
      if (l.startsWith("# ")) kids.push(P(l.slice(2), { r: { bold: true, size: 26 }, p: { spacing: { before: 240 } } }));
      else kids.push(P(l, { p: { spacing: { after: 80 } } }));
    });
    const cr = cmp.filter(r => r.some(x => x));
    if (cr.length) {
      kids.push(P("Comparables", { r: { bold: true, size: 26 }, p: { spacing: { before: 240 } } }));
      const head = ["Address / unit", "Built-up area", "Price (RM)", "Date"];
      kids.push(new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows: [new D.TableRow({ children: head.map(h => cell(h, 1)) }), ...cr.map(r => new D.TableRow({ children: r.map(x => cell(x)) }))] }));
    }
    const ph = req.files || [];
    if (ph.length) {
      kids.push(new D.Paragraph({ children: [new D.PageBreak()] }), P("Appendix: Photographs", { r: { bold: true, size: 26 } }));
      const nb = { style: D.BorderStyle.NONE, size: 0, color: "FFFFFF" }, B = { top: nb, bottom: nb, left: nb, right: nb }, tr = [];
      for (let i = 0; i < ph.length; i += 2) {
        tr.push(new D.TableRow({ children: [0, 1].map(j => {
          const x = ph[i + j]; if (!x) return new D.TableCell({ children: [P("")], borders: B });
          const d = dims[i + j] || [4, 3], w = 280, h = Math.round(w * d[1] / d[0]);
          return new D.TableCell({ borders: B, children: [
            new D.Paragraph({ alignment: D.AlignmentType.CENTER, children: [new D.ImageRun({ data: x.buffer, transformation: { width: w, height: h } })] }),
            P(caps[i + j] || "", { r: { size: 18 }, p: { alignment: D.AlignmentType.CENTER } })] });
        }) }));
      }
      kids.push(new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, borders: { top: nb, bottom: nb, left: nb, right: nb, insideHorizontal: nb, insideVertical: nb }, rows: tr }));
    }
    const buf = await D.Packer.toBuffer(new D.Document({ sections: [{ children: kids }] }));
    const name = "Valuation_" + String(v.UNIT_NO || "unit").replace(/[^\w-]/g, "_") + ".docx";
    res.setHeader("Content-Disposition", `attachment; filename="${name}"`);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.send(buf);
  } catch (e) { console.error(e); res.status(500).json({ error: "Could not build report" }); }
});

app.listen(process.env.PORT || 3000, () => console.log("VPC AI Valuation running"));
