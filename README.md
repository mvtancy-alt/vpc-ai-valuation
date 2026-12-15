# VPC AI Valuation – Interim Starter

## Deploy
1. Upload the contents of this folder to the private GitHub repository `vpc-ai-valuation`.
2. In Railway, create a project and choose Deploy from GitHub Repo.
3. Select `vpc-ai-valuation`. Railway should detect Node.js and run `npm start`.
4. Add `OPENAI_API_KEY` in Railway service Variables to enable AI extraction. Optional: `OPENAI_MODEL` (defaults to `gpt-4o-mini`).
5. Generate a public domain in Railway.

## Important limitations
This is an interim starter, not production-ready. It can extract selectable text from PDF, DOCX, TXT and CSV. Scanned PDF OCR is not included. AI classification/extraction requires an OpenAI API key. Word generation creates a basic working draft; it does not fill an uploaded bank template or preserve its original margins/layout. Appendix files are not embedded or stored. Live location research, JUPEM/Maps integration, authentication, persistent secure storage, shared template library and per-assignment privacy are not implemented.

Do not upload confidential client records until access control, secure storage, retention and privacy protections are implemented and reviewed.
