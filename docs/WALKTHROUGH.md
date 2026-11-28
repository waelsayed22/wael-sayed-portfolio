# Developer Walkthrough

## Prerequisites
- **Node.js** (v18+ / v24+) & **npm**
- **Python 3.10+** with `python-docx`, `playwright` (Chromium installed), and `pypdf`

## Common Commands
1. Install web dependencies:
   ```bat
   npm install
   ```
2. Regenerate all 8 resume files (4 `.docx` + 4 `.pdf`):
   ```bat
   python scripts/generate_resumes.py
   ```
3. Start development server:
   ```bat
   npm run dev
   ```
4. Typecheck and build production bundle:
   ```bat
   npm run build
   ```
5. Preview production build:
   ```bat
   npm run preview
   ```

## Troubleshooting
- **Missing DOCX/PDF files in web downloads**: Run `python scripts/generate_resumes.py` to populate both `output/` and `public/downloads/`.
- **Stale cached PWA assets**: Bump `APP_VERSION` in `src/config/version.ts` and `CACHE_VERSION` in `public/sw.js` before building.
- **Deployment privacy**: Verify `private/` remains excluded in `.gitignore` and `.vercelignore`.
