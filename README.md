# VPC AI Valuation (free-first, v2)

Upload SPA / title search / assessment bill (PDF or Word), check the filled fields,
add comparables and photos, then download an editable Word report.

- No paid AI. Extraction is rule-based, so always check the fields.
- Scanned PDFs are not read yet (OCR is a later step).
- The shared template is saved in `data/template.txt`. On Railway this resets when you redeploy
  unless a Volume is attached to `/app/data`. Keep a copy of your template text.

Run locally: `npm install` then `npm start` (http://localhost:3000)
