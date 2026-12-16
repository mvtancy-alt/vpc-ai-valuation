# VPC AI Valuation (v4)

1. Upload each document in its own box (Title search, SPA, Assessment bill, Other). Scanned PDFs are read with free OCR.
2. Details fill in automatically. Check and edit them, type the inspection details, add comparables and photos.
3. Generate: the report is your VPC Word template (template/report-template.docx) with the placeholders filled in.

## Word template
Placeholders look like `{{UNIT_NO}}`. You can replace the template on the page (section 5), or replace
`template/report-template.docx` in GitHub (this copy survives redeploys). Comparables: one table row starting with
`{{#comparables}}` and ending with `{{/comparables}}`, using `{{no}} {{address}} {{condition}} {{area}} {{price}} {{psf}} {{date}}`.
Photos: `{{@PHOTOS}}`. Paragraphs wrapped in `{{#HAS_SPA}}...{{/HAS_SPA}}` only appear when an SPA was found.

## Optional (Railway Variables)
- `APP_PASSWORD`: asks for a password before the site opens.
