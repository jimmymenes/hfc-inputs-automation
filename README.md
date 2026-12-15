# HFC Inputs Auto-Populator

A tool that reads a SurveyCTO / ODK XLSForm and auto-populates the six DMS
input sheets used by IPA's high-frequency check (HFC) workflow — **other
specify**, **outliers**, **constraints**, **logic**, **enumstats**, and
**text audits**.

Available as a Streamlit web app (`app.py`) and a command-line script
(`populate_hfc_inputs.py`). Both read the same XLSForm and produce the
same populated `hfc_inputs.xlsm` template.

## Features

- **Survey-agnostic** — works with any SurveyCTO / ODK XLSForm; no
  hardcoded variable names.
- **Column-order-independent** — resolves XLSForm columns by header name,
  so forms authored from different templates all parse correctly.
- **Excludes disabled questions** — rows with `disabled = yes` are skipped.
- **Repeat-group aware** — variables inside a repeat group are marked so
  Stata's wide-format pattern matching picks up every instance:
  - single repeat → variable name suffixed with `*`
  - nested repeat (repeat inside a repeat) → suffixed with `??`
- **Constraint parser** — pulls `hard_min` / `hard_max` directly from the
  form's SurveyCTO `constraint` cell. Handles patterns like
  `.>=0 and .<=100`, `. between 0 and 24`, and paren-nested expressions
  such as `(.>=0 or .=-888 or .=-999) and .<50`. Missing-value codes are
  filtered out automatically.
- **Other-specify matching by relevance** — each "other, specify" text
  field is paired with its select question using the field's `relevance`
  (e.g. `selected(${B1_1_livestock}, '-99')`), so children that are not
  named `<parent>_oth` are still found. Name-suffix matching is the
  fallback.
- **Logic sheet from the form** — builds checks from the form itself:
  cross-field constraints (sums, "cannot exceed" checks, ID matches),
  fixed-length digit fields (phones), and the "None" option in
  `select_multiple` lists. Study-specific rules still need adding by
  hand; anything the tool could not translate is listed for review.
- **`keep` column** — written to the other specify, outliers and logic
  sheets. Type the variables in the app's "Keep variables" box (CLI: set
  `KEEP_VARS`), or leave it blank and the tool detects the household ID,
  up to two location fields, and the supervisor and enumerator fields
  from the form.
- **`combine = yes`** written to `outliers` and `enumstats` for every
  variable inside a repeat group.
- **Broad `other, specify` detection** — matches child-text suffixes
  `_oth`, `_other`, `_specify`, `_oth_r`, `_other_r`, `_specify_r`.

## Requirements

- Python 3.9 or newer
- Dependencies listed in `requirements.txt`:
  - `streamlit` (for the web app)
  - `openpyxl` (for reading and writing `.xlsx` / `.xlsm` files)
  - `google-api-python-client`, `google-auth-httplib2`,
    `google-auth-oauthlib` (optional — only if pulling surveys from
    Google Drive)
  - `boxsdk` (optional — only if syncing outputs to Box)

## Installation

```bash
git clone https://github.com/jimmymenes/hfc-inputs-automation.git
cd hfc-inputs-automation
pip install -r requirements.txt
```

## Usage

### Web app (recommended)

```bash
streamlit run app.py
```

If your shell reports `streamlit: command not found` (common on Windows
when Python's Scripts folder isn't on `PATH`), use the module form
instead — it works regardless of `PATH`:

```bash
python -m streamlit run app.py
```

Then open the URL Streamlit prints (typically `http://localhost:8501`).
The app has two tabs:

1. **Upload Files** — upload the XLSForm directly from your computer.
   Recommended for local use; no cloud credentials required.
2. **Google Drive & Box** — paste a Drive share link (with optional
   Google sign-in for access-restricted files) and a local folder path
   for the output.

The bundled `hfc_inputs.xlsm` is used as the template by default.

### Command line (optional — for automated Drive → Box pipelines)

`populate_hfc_inputs.py` pulls a survey from Google Drive and pushes the
populated file to Box automatically. It requires OAuth setup for both
services. **Most users should use the web app above instead** — the CLI
is only useful when running the tool unattended on a schedule.

Setup steps:

1. **Google Drive credentials** — create a project at
   [Google Cloud Console](https://console.cloud.google.com), enable the
   Drive API, then download an OAuth client credentials JSON and save it
   as `google_credentials.json` in the repo folder.
2. **Box credentials** — create a custom app at
   [developer.box.com](https://developer.box.com), then note its Client
   ID and Client Secret.
3. **Fill in the CONFIG block** at the top of `populate_hfc_inputs.py`
   with your file IDs and Box credentials.
4. Run it:

   ```bash
   python populate_hfc_inputs.py
   ```

On first run, follow the browser prompts to authorize both services.
Tokens are saved locally so subsequent runs are non-interactive.

## How it works

For each numeric, select, text, and group in the form, the populator:

1. Reads the `type`, `name`, `label`, `hint`, `constraint`, and
   `disabled` columns by header name (any column order).
2. Skips rows where `disabled = yes`.
3. Tracks `begin repeat` / `end repeat` nesting depth to tag each
   variable as top-level, single-repeat, or nested-repeat.
4. Writes one row per variable into each relevant DMS sheet:
   - `other specify` — pairs each `select_one` / `select_multiple` with
     its matching `_oth`-style text field.
   - `outliers` — enum-based `sd` × 3 outlier flag with
     `combine = yes` for repeat-group vars.
   - `constraints` — `hard_min` / `hard_max` parsed from the form's
     `constraint` cell. Soft bounds left blank for study-specific tuning.
   - `logic` — checks derived from the form (see above); add
     study-specific rules by hand.
   - `enumstats` — universal defaults with `combine = yes` for
     repeat-group vars.
   - `text audits` — one row per `begin group` in the form.

## Project structure

```
├── app.py                        # Streamlit web app
├── populate_hfc_inputs.py        # CLI script (Google Drive + Box)
├── survey_rules.py               # Form-derived other-specify + logic rules
├── hfc_inputs.xlsm               # HFC inputs template (bundled)
├── requirements.txt              # Python dependencies
├── HOW_TO_RUN.txt                # Quick-start notes
├── farmer_producer_survey.xlsx   # Sample XLSForm (with nested repeats)
└── README.md                     # This file
```

## Author

**Jimmy Jairo** — Innovations for Poverty Action, Tanzania
[jimmymenes@gmail.com](mailto:jimmymenes@gmail.com)

## License

Released under IPA's internal data management tooling guidelines. Contact
the author for reuse outside IPA.
