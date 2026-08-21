# HAWANA Storefront

A mobile-first shopping MVP for HAWANA, featuring the ALSAMAH and ELKO brands. The storefront includes responsive campaign motion, product filtering, color-aware galleries, pack building, cart management, and a cash-on-delivery checkout flow.

## Run locally

Requirements: Node.js 20 or newer.

```bash
npm install
npm run dev
```

For a production build:

```bash
npm run check
npm run build
npm run preview
```

## Catalogue imports

ALSAMAH products come from `Excel WASSAL 2025.xlsx`; ELKO products come from the
ELKO depot workbook, which carries its photos as floating images anchored to the
MODELE column rather than as URLs. To re-import ELKO after receiving a new file:

```bash
python scripts/import_elko_catalog.py --dry-run   # inspect first
python scripts/import_elko_catalog.py
```

The script extracts each photo, trims and normalises it onto a square canvas in
`public/assets/elko/`, and rewrites only the ELKO rows of `src/data/catalog.json`
(ALSAMAH rows are left untouched, so it is safe to re-run). Data-quality remarks —
low-resolution source photos, missing images, inconsistent prices — are written to
`src/data/elko-import-report.json`.

## Optional campaign generation

Copy `.env.example` to `.env`, add a Kie API key locally, then run:

```bash
npm run assets:plan
npm run assets:videos
```

Secrets and the private source catalogues are intentionally excluded from version control. The generated, web-ready product and campaign media used by the storefront is included under `public/assets`.
