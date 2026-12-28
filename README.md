# Edexcel International Advanced Level Mathematics — Interactive Notes & Question Bank (PWA)

**Built by Louis Chu — Your Professional Maths & Science Coach** (`admin@louischu.com`)

An offline-ready Progressive Web App (PWA) covering the complete Pearson Edexcel International Advanced Level syllabus across four modules, with interactive Active Recall practice, custom classroom PDF worksheet printing, SymPy symbolic verification, and native editable Word (`.docx` OMML) exports.

## Syllabus Coverage (27 Chapters · 54 Worked Examples · 810 Graded Practice Questions)

| Module | Chapters | Worked Examples | Practice Questions | Visual Assets |
| :--- | :---: | :---: | :---: | :--- |
| **Further Pure Mathematics 2 (WFM02)** | 7 | 14 | 210 | 3 SVG Polar Sketches |
| **Further Pure Mathematics 3 (WFM03)** | 6 | 12 | 180 | Matrices & Calculus |
| **Mechanics 2 (WME02)** | 6 | 12 | 180 | 44 SVG Mechanics Diagrams |
| **Decision Mathematics 1 (WDM11)** | 8 | 16 | 240 | 45 SVG Graphs + 317 HTML Tables |

Every chapter contains **8 Foundation**, **12 Standard (`(a)(b)`)**, and **10 Past-Paper-Style Challenging (`(a)(b)(c)/(d)`)** practice questions, each with bilingual Traditional Chinese / English explanations, solving hints, common pitfall warnings, authentic Edexcel mark tags (`M1`, `dM1`, `A1`, `B1`), and SymPy verification checks.

## Key Features

- **Interactive Active Recall**: Per-question hint & mark scheme toggles, global Student Practice / Complete Solutions mode switch, Light/Dark mode, Traditional Chinese / English bilingual toggle, and collapsible full-width mode for iPad / classroom projection.
- **Custom Assessment Worksheet Builder**: Tick any combination of practice questions, enter a custom title, and print a clean A4 assessment PDF complete with Name / Date / Score header, Apple Pencil workspace boxes, and brand watermark.
- **Direct Chapter Sharing Links**: URL hash routing (`#<moduleId>/<chapterId>`) with one-click copy for WhatsApp and Google Classroom homework links.
- **Floating Formula Quick Reference**: Instant KaTeX-rendered formula sheet for all four modules.
- **Native Word (`.docx`) Exports**: 8 full-module workbooks + 54 per-chapter worksheets (Student & Complete Solutions editions) with editable Word OMML equations, bordered tables, high-DPI diagrams, and branded headers/footers.

## Adding Questions & Rebuilding Locally

1. Install Python dependencies (one-time setup):
   ```bash
   pip install sympy pypandoc-binary pymupdf
   ```
2. Edit or add chapters in `data/fp2.json`, `data/fp3.json`, `data/m2.json`, or `data/d1.json`.
3. Verify JSON schema, LaTeX delimiters, SVG XML, HTML tables, and run all 816+ SymPy checks:
   ```bash
   python scripts/verify_content.py
   ```
4. Regenerate all Word (`.docx`) exports (both full-module and per-chapter editions using `scripts/reference.docx`):
   ```bash
   python scripts/build_docx.py
   ```
5. Preview locally:
   ```bash
   python -m http.server 8080
   ```

## Deploying to GitHub Pages

1. Initialize a Git repository in `ial-math-notes/` and push to GitHub.
2. In your repository **Settings → Pages**, set **Source** to **Deploy from a branch**, select `main` and `/ (root)`, and save.
3. Because `.nojekyll` and relative paths (`./`) are preconfigured, your PWA and all 62 `.docx` downloads will work immediately on GitHub Pages (including iOS/iPadOS "Add to Home Screen").
