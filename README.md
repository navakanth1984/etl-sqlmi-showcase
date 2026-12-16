# etl-sqlmi-showcase

Standalone, zero-dependency static architecture showcase for a metadata-driven CSV ETL framework targeting Azure SQL Managed Instance.

## Contents

- [`index.html`](index.html) — Landing page, architecture highlights, 6-layer workflow cards, and CLI overview
- [`presentation.html`](presentation.html) — Interactive 14-slide presentation deck with 6 custom inline SVGs, Dark/Light theme toggle, keyboard navigation, overview grid, speaker notes, and print-to-PDF layout
- [`workflows.html`](workflows.html) — Detailed architecture and step-by-step workflow documentation
- [`vercel.json`](vercel.json) — Static hosting configuration (`cleanUrls` and security headers; no serverless APIs)
- [`scripts/verify_public_site.py`](scripts/verify_public_site.py) — Pre-publish static site validator (HTML, SVG XML, JS syntax, zero external dependencies, zero secrets or private identifiers)

## Local Preview

```bash
python -m http.server 8080
```

Open `http://localhost:8080`.

## Verify Before Publishing

```bash
python scripts/verify_public_site.py
```

## Static Deployment (Vercel)

```bash
npx vercel --prod
```
