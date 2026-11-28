# Architecture — Wael Sayed Resume & Portfolio Hub

## Overview
This workspace combines a deterministic Python document pipeline with a React 18 + TypeScript + Vite Progressive Web App so that DOCX, PDF, and Web Portfolio views stay synchronized from one structured dataset.

## Directory Layout
- `src/data/resume_data.json`: Single source of truth for identity, role summaries, experience, selected Vercel projects, education, courses, and languages.
- `src/data/catalog.ts`: Typed catalog for visual styles, role tracks, download bundles, and changelog entries.
- `src/config/version.ts`: Centralized `APP_VERSION`, `RELEASE_DATE`, and storage schema constants.
- `src/types/resume.ts`: Strict TypeScript interfaces and `zod` runtime validation schema (`UserPreferencesSchema`).
- `src/utils/storage.ts`: Versioned `localStorage` persistence, backup import validation, and external URL sanitization.
- `src/components/`: Modular UI views (`ResumeView`, `ProjectsView`, `DownloadsView`, `SettingsView`, `ChangelogView`, `UserGuideView`, `ShareModal`, `ConfirmModal`, `ToastStack`, `AboutCard`).
- `src/styles/`: Modular CSS with `:root` theme variables, logical properties, `overflow-x: clip`, multi-style resume sheets, and `@media print` styling.
- `scripts/generate_resumes.py`: Reads `src/data/resume_data.json` and builds 4 `.docx` files (`python-docx`) + 4 `.pdf` files (Playwright Chromium A4 vector PDF) into `output/` and `public/downloads/`.
- `public/`: `manifest.json`, `icon.svg`, `sw.js`, and `downloads/`.
- `docs/`: Architecture, task tracker, developer walkthrough, and user guide.
- `private/`: Non-deployable workspace notes (`DOSSIER.md`), ignored via `.gitignore` and `.vercelignore`.
