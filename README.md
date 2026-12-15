# KhataFolio

Multi-client portfolio, holdings, and cash ledger add-in for **Microsoft Excel**.

## Install in Excel

Open the self-install portal: **[https://rajatkarnani2-commits.github.io/khatafolio-ai/](https://rajatkarnani2-commits.github.io/khatafolio-ai/)**

- **Excel for Web:** Download `manifest.xml` and upload via **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**.
- **Excel Desktop (Windows / Mac):** Follow the Trusted Catalog / `wef` folder steps on the install portal.

## Automatic Updates

`manifest.xml` loads `taskpane.html` directly from GitHub Pages (`https://rajatkarnani2-commits.github.io/khatafolio-ai/taskpane.html`) with versioned assets. Any commit pushed to `main` automatically rolls out to all users on their next Excel open or taskpane reload—no need to re-download `manifest.xml`.

## Features

- **Multi-Client Passbooks:** Auto-maintains `Master_Overview` (with live cash chart) and per-client 3-block ledger sheets (`Summary`, `Holdings`, `Transaction Log`).
- **Multilingual Voice & Text:** Supports English, Hindi (हिन्दी), and Hinglish dictation, replies, spoken readback, and on-demand translation.
- **Screenshot & CSV Import:** Scan broker portfolio screenshots or import tradebook CSVs in bulk.
- **Synced History & Shorthands:** Persists chat history and learned shorthands locally and in Excel `workbook.settings`.
- **Security Hardening:** Strict Content Security Policy (`script-src 'self'`, `style-src 'self'`), Excel formula-injection sanitization, prototype-pollution guards, and local-only API key storage.
