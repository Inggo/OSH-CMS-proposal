# Website Modernization Proposal — "mother" document

Stakeholder business case for revamping the **OSH** and **OVCSA** WordPress sites,
comparing **staying on WordPress** vs. **rebuilding with a Static Site Generator (SSG)**.
The recommendation is an SSG (**Hugo** — a single Go binary, no Node/npm supply chain) + a
git-based CMS (Decap/Sveltia) so non-technical staff keep WordPress-style editing without the
WordPress server. Both run on in-campus infrastructure.

## How it's built

`generate_proposal.py` holds all prose **once** in a content model and renders it to two formats:

- **`.docx`** — the editable Word master (edit this in Word/LibreOffice)
- **`.html`** — rendered to **`.pdf`** by headless Google Chrome

> Why Chrome and not LibreOffice? LibreOffice's headless `--convert-to pdf` crashes on this
> machine (broken 26.2.3.2 dev build). Chrome's print-to-PDF is reliable. If a working
> LibreOffice or `pandoc`+PDF-engine appears later, you could convert the `.docx` directly instead.

## Generate

```bash
.venv/bin/python proposal/generate_proposal.py   # .docx + .html only
./proposal/build_pdf.sh                           # also produces .pdf via Chrome
```

Outputs land in `proposal/dist/`:

| File | What it is |
|------|------------|
| `proposal_master.*`  | the **mother** doc — keeps `{{PLACEHOLDERS}}` + a "how to adapt" box on page 1 |
| `proposal_OVCSA.*`   | pre-filled head-start copy for OVCSA |
| `proposal_OSH.*`     | pre-filled head-start copy for OSH |

## Adapting for an office

**Easiest:** edit the `PROFILES` dict at the bottom of `generate_proposal.py` and re-run —
office-specific facts (name, URL, content summary, author, date) live there.

**By hand in Word:** open `proposal_master.docx` and Find & Replace each token:
`{{OFFICE_FULL_NAME}}`, `{{OFFICE_ABBR}}`, `{{PARENT_ORG}}`, `{{CURRENT_URL}}`,
`{{CONTENT_SUMMARY}}`, `{{AUTHOR}}`, `{{DATE}}`. Passages marked `[TAILOR]` are
office-specific facts worth reviewing before presenting.

To change the **shared analysis** (the WordPress-vs-SSG argument), edit `content()` once —
both offices and both formats stay in sync.

## Setup (already done in this repo)

```bash
python3 -m venv .venv && .venv/bin/pip install python-docx
```
Chrome (`google-chrome`) must be on PATH for PDF generation.
