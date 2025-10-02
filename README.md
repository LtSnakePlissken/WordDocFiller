# Template Form → DOCX Generator

A zero-install, browser-only tool that reads your **Template_Form.docx**, builds a friendly web form with human-readable labels, and fills your **Template_Document.docx** by replacing every `*VARIABLE*` token—across runs, tables, headers, footers, notes—then downloads a customized report.

- **No server.** 100% client-side.
- **Table-aware labels.** Combines row & column headers to name fields.
- **Ordering preserved.** Fields appear in the same order as in `Template_Form.docx`.
- **Save/Load progress.** Export/import JSON with sensible file names.
- **Light/Dark theme.** Toggle in the header with preference remembered.

---

## Files

```
/ (repo root)
├── start.html       # entry point (open this)
├── app.js           # main logic
├── jszip.min.js     # dependency (local copy; required)
└── README.md
```

> You supply the two Word templates at runtime via the UI:
> - `Template_Form.docx` – contains the variables and their context/labels
> - `Template_Document.docx` – the document to fill

---

## Quick Start

1. **Clone** or download this repo.
2. Double-click **`start.html`** (no build or server needed).
3. In the app:
   - Upload **Template_Form.docx** and **Template_Document.docx**.
   - Click **Parse Form & Build Fields**.
   - Fill in the generated fields (use **search** to filter).
   - (Optional) Click **Save Progress** to export a JSON of current values.
   - Click **Generate Filled DOCX** to download your report.

---

## How Variables & Labels Work

- Variables must be written in the templates as `*VariableName*` (no spaces).
- For table cells, the app derives the field label using:
  - inline text before the token (if present), otherwise
  - **row header** (left) + **column header** (top) when available, with smart fallbacks.
- Fields appear in the **same document order** as your `Template_Form.docx` (paragraphs and tables in sequence).

---

## Features

- **Cross-run replacements:** Replaces tokens even when Word broke them across multiple `w:t` runs.
- **Headers/Footers & Notes:** Optional replacement inside headers, footers, footnotes, endnotes, comments.
- **Strict mode:** Only replace variables that were discovered in `Template_Form.docx`.
- **Skip empty replacements (default):** Unfilled tokens remain as `*VARIABLE*` so content isn’t wiped accidentally.  
  - You can enable “Replace tokens with empty values” if you deliberately want blanks.
- **Pronoun presets:** Quick presets for `*HeSheThey*` and related fields.
- **Light/Dark mode:** Toggle 🌙/🌞 in the header; the choice is saved in `localStorage`.

---

## File Naming

- **Generated DOCX**  
  `Lastname Firstname Psych Assessment Month Year.docx`  
  Falls back to `Client` if names are missing.
- **Saved Progress (JSON)**  
  `Lastname Firstname Psych Assessment Form Month Year.json`  
  Falls back to `Psych Assessment Form Month Year.json` if names are missing.

> Names are taken from `*LastName*` and `*FirstName*` fields.

---

## Tips & Troubleshooting

- **“Loading libraries…” stuck?** Ensure `jszip.min.js` sits next to `start.html`. Try a private window to avoid cached older builds.
- **Content disappeared in output?** Turn **off** “Replace tokens with empty values” (default is off).
- **Tokens not replaced?** Confirm tokens are exactly like `*MyVariable*` (no smart quotes/spaces).  
- **Order looks off?** Open a build that shows a current **Build:** tag in the header (e.g., **v2.2-theme1** or later).
- **Privacy:** Everything runs locally in your browser. Files never leave your machine.

---

## Browser Support

Modern Chromium browsers (Chrome, Edge) and Firefox. (Safari generally works, but Chromium is recommended.)

---

## License

MIT
