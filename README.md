# Wael Sayed — Multi-Style Resume & Portfolio Hub

A unified resume generation suite and interactive PWA portfolio built around a single JSON source of truth (`src/data/resume_data.json`).

## Deliverables Included
- **4 ATS-Ready DOCX & PDF Variants** (8 files in `output/` and `public/downloads/`):
  - `Wael_Sayed_ATS_Alignerr` (Single-column parser-proof layout for Alignerr, Outlier, Greenhouse, Workday)
  - `Wael_Sayed_Corporate_Executive` (Corporate HR, Operations, Public Health & Excel analytics)
  - `Wael_Sayed_Modern_Tech` (Vibe Coding, React/TypeScript/PWA & live Vercel tooling)
  - `Wael_Sayed_Bilingual_Creative` (Arabic Native / English C1 writing, EdTech & design)
- **Interactive Portfolio Web App** (`src/`): Live visual style switcher, role-track filter, live project showcase, one-click DOCX/PDF downloads, offline QR Share modal, JSON Settings Backup/Import, Changelog, and Embedded User Guide.

## Quick Start
- Run `run.bat` on Windows for an interactive menu, or:
  - `npm install`
  - `npm run dev` (development server)
  - `npm run build` (strict TypeScript check + Vite build)
  - `npm run resumes` (regenerate all DOCX & PDF files from `src/data/resume_data.json`)
