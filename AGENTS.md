# AGENTS.md

Blankomat fills a parcel-locker placement contract (Ukrainian sole proprietor, "FOP") from the
counterparty's documents: PDF, DOCX, photos and screenshots. It runs locally with a browser UI.
The target machine is a Windows work computer; development happens on Linux.

## Commands

```sh
./run.sh                                              # creates .venv on first run, starts the app
.venv/bin/python -m unittest discover -s tests        # all tests
.venv/bin/python -m unittest tests.test_core.Core.test_fill   # one test
```

Windows users run `install.bat` once, then `start.bat`. Tesseract must be installed; the language
data is bundled in `tessdata/`. `BLANKOMAT_PORT` (default 8765) and `BLANKOMAT_NO_BROWSER=1` help
when starting a second instance. There is no linter or build step.

`test_samples` reads real documents from `~/Documents/scans` (or `BLANKOMAT_SAMPLES`) and is
skipped when that folder is missing.

## Layout

Data flows `extract` → `parse` → user review in the browser → `fill`.

- `blankomat/extract.py`: file → text. Text layers are read directly; images go through Tesseract
  (auto-rotate, shadow removal, deskew, then a Ukrainian pass plus an English pass for email/IBAN).
- `blankomat/parse.py`: text → scored candidates per field, merged across documents.
- `blankomat/fill.py`: renders the Word templates with docxtpl. Real templates are local only
  (git-ignored) in `templates_docx/`: `contract_<type>_<director|rep>.docx`, `act_return.docx`,
  `du_stop.docx`, `du_price.docx`. The FOP contract falls back to `fop_poshtomat.docx`, then
  `demo.docx`. Appendices get the counterparty preamble and requisites from `fill.party_2`.
- `tools/make_demo_template.py`: regenerates the demo template. Fill tests run against every
  template that exists, so keep the two templates' placeholders in step.
- `blankomat/fields.py`: counterparty types (FOP, TOV, individual), their fields, and which of them
  are extracted automatically. Add a field to `auto` only once it is verified on real samples.
- `blankomat/custom.py`: user templates (yellow blanks + JSON mapping) in `templates_user/`,
  git-ignored. It deliberately does not use Jinja, so text from an uploaded file is never executed.
- `blankomat/settings.py`: company requisites and the list of managers, stored in `settings.json`.
- `app.py`: Flask server. `web/index.html`: the whole UI, no build.
- `tools/prepare_templates.py`: converts the working templates (underscore blanks) into the files
  above; run it again after the originals change. `tools/prepare_template.py` did the same for the
  first highlighted-blanks contract.

The core package does not depend on Flask, so a hosted web version can reuse it.

## Rules

- **Never commit personal or company data**: counterparty documents, generated contracts,
  `settings.json`, requisites, people's names, or the real contract template and its text.
  This repository is public. Tests and docs use made-up values only;
  `test_templates_have_no_private_data` guards the templates.
- A new settings key goes into `settings.COMPANY_KEYS` or `MANAGER_KEYS`, `SETTINGS` or `MANAGER`
  in `web/index.html`, `settings.json.example` and both templates.
- A wrong value is worse than an empty one. If a field is not reliably found, leave it blank and
  let the UI say so. IBAN and tax number (RNOKPP) have checksums, names and addresses do not.
- The state registration date and number must come from the *first* registration record, never
  from a record of later changes.
- Counterparty documents are processed in memory and never stored or sent anywhere (templates the
  user adds are stored locally). The server binds
  to 127.0.0.1 and rejects foreign `Host` headers and POSTs without `X-Requested-With`.
- Windows compatibility: pass `encoding="utf-8"` explicitly, keep `*.bat` files ASCII with CRLF,
  and keep the relative `--tessdata-dir` with images sent over stdin (non-ASCII user paths).
- Language: README and UI messages are in Russian, contract field labels and contract text are in
  Ukrainian.
