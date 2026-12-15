import express from "express";
import multer from "multer";
import mammoth from "mammoth";
import pdf from "pdf-parse";
import OpenAI from "openai";
import { Document, Packer, Paragraph, HeadingLevel, TextRun } from "docx";

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 25 * 1024 * 1024, files: 30 } });
app.use(express.static("public"));
app.use(express.json({ limit: "2mb" }));

async function readFile(file) {
  const name = file.originalname.toLowerCase();
  if (name.endsWith(".pdf")) return (await pdf(file.buffer)).text || "";
  if (name.endsWith(".docx")) return (await mammoth.extractRawText({ buffer: file.buffer })).value || "";
  if (name.endsWith(".txt") || name.endsWith(".csv")) return file.buffer.toString("utf8");
  return "";
}

app.get("/health", (_req, res) => res.json({ ok: true, app: "VPC AI Valuation interim" }));

app.post("/api/extract", upload.array("documents", 30), async (req, res) => {
  try {
    if (!req.files?.length) return res.status(400).json({ error: "Please select documents." });
    const docs = [];
    for (const file of req.files) {
      const text = (await readFile(file)).replace(/\u0000/g, "").trim();
      docs.push({ filename: file.originalname, text: text.slice(0, 30000), readable: !!text });
    }
    if (!process.env.OPENAI_API_KEY) {
      return res.json({
        mode: "text-only",
        message: "Text was extracted where supported. Configure OPENAI_API_KEY in Railway Variables to enable AI classification and field extraction.",
        documents: docs.map(({ filename, text, readable }) => ({ filename, text, readable }))
      });
    }
    const client = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });
    const source = docs.map(d => `FILE: ${d.filename}\n${d.text}`).join("\n\n---\n\n").slice(0, 85000);
    const result = await client.chat.completions.create({
      model: process.env.OPENAI_MODEL || "gpt-4o-mini",
      response_format: { type: "json_object" },
      messages: [
        { role: "system", content: "You assist Malaysian property valuation executives. Classify each uploaded document and extract only facts explicitly stated. Never guess. Use null for missing or conflicting facts and list them under issues. Return JSON: {documents:[{filename,documentType,summary}],subjectProperty:{clientName,bankName,propertyAddress,propertyType,schemeName,unitOrParcel,titleNumber,lotNumber,tenure,landArea,builtUpArea,shareUnits,spaDate,purchasePrice,assessmentAuthority,assessmentAccount,annualValue,assessmentAmount,assessmentPeriod,arrears,buildingSpecifications,accommodation,floorFinishes},issues:[string]}. Do not draft location/surroundings; those require separate verified research." },
        { role: "user", content: source }
      ]
    });
    const extracted = JSON.parse(result.choices[0].message.content || "{}");
    res.json({ mode: "ai", ...extracted, documentReadability: docs.map(d => ({ filename: d.filename, readable: d.readable })) });
  } catch (err) {
    res.status(500).json({ error: err.message || "Document extraction failed." });
  }
});

app.post("/api/report", async (req, res) => {
  try {
    const { property = {}, narrative = "", appendixNotes = "" } = req.body || {};
    const entries = Object.entries(property).filter(([, value]) => value !== null && value !== undefined && String(value).trim());
    const children = [
      new Paragraph({ text: "VPC VALUATION REPORT – WORKING DRAFT", heading: HeadingLevel.TITLE }),
      new Paragraph({ text: "Subject Property Details", heading: HeadingLevel.HEADING_1 }),
      ...entries.map(([key, value]) => new Paragraph({ children: [
        new TextRun({ text: `${key}: `, bold: true }), new TextRun(String(value))
      ] })),
      new Paragraph({ text: "Location and Surroundings", heading: HeadingLevel.HEADING_1 }),
      new Paragraph(narrative || "To be completed and verified by the valuation executive."),
      new Paragraph({ text: "Appendix", heading: HeadingLevel.HEADING_1 }),
      new Paragraph(appendixNotes || "Appendix items to be inserted and checked by the valuation executive."),
      new Paragraph("Comparable transactions: To be completed by the valuation executive.")
    ];
    const doc = new Document({ sections: [{ children }] });
    const buffer = await Packer.toBuffer(doc);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", 'attachment; filename="VPC_Valuation_Working_Draft.docx"');
    res.send(buffer);
  } catch (err) {
    res.status(500).json({ error: err.message || "Word generation failed." });
  }
});

const port = process.env.PORT || 3000;
app.listen(port, "0.0.0.0", () => console.log(`VPC app listening on ${port}`));
