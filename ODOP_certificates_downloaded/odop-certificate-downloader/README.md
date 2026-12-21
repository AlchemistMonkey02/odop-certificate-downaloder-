# ODOP Certificate Batch Downloader

Downloads PDF certificates from the Rajasthan SWCS ODOP certificate verification page for registration numbers you supply. It does not discover or guess registration numbers.

## Requirements

- Node.js 20 or newer
- Internet access to `swcs.rajasthan.gov.in`

## Run

```bash
npm install
```

By default, the script reads `ODOP_Applications.xlsx` from the parent folder using the `ODOP Certificate No.` column (other columns are ignored). Just run:

```bash
npm run download
```

You can also pass a different `.xlsx` file:

```bash
npm run download -- path/to/ODOP_Applications.xlsx
```

The included sample is `ODOP/2026-27/4700`. Successful PDFs are saved under `output/` with registration-number filenames. Failed lookups are listed in `output/failed.csv`.

Concurrency defaults to 3 (maximum 5), with a 500 ms pause after each lookup. To tune it:

```bash
# Linux/macOS
CONCURRENCY=2 DELAY_MS=1000 npm run download

# Windows PowerShell
$env:CONCURRENCY=2; $env:DELAY_MS=1000; npm run download
```

The script reads the site form and its hidden fields at runtime so that session cookies and request tokens are carried through. If the website changes its form or blocks repeated lookups, it reports the failure instead of fabricating a download.
