# Literature Nexus v1.0

A Python/Streamlit research retrieval prototype for IL-33 / TSLP, asthma and COPD. No subscription bypass, authentication scraping or paywall circumvention.

## GitHub Codespaces
1. Extract the source ZIP. Upload **the contents** of this directory (including hidden `.devcontainer` and `.streamlit` directories) into a new private GitHub repository. Do not upload downloaded papers or API keys.
2. On GitHub select Code → Codespaces → Create codespace on main. The devcontainer installs all Python dependencies automatically.
3. In the terminal run `python -m pytest -q`, then `python -m streamlit run app.py`.
4. In the Ports tab open port 8501 in browser. Keep port visibility private.

If automatic installation fails, run `python -m pip install -r requirements.txt`. For a local installation use Python 3.11 or 3.12, optionally create a virtual environment, install requirements and use the same launch command.

## Use
- Default keyword query is `(IL33 OR IL-33 OR TSLP) AND (asthma OR COPD)`, no date filter. Search is bounded by the per-source limit, not exhaustive.
- 35 conversation-derived article seeds are preloaded. They are not verified citations. Some titles are abbreviated and some identifiers may be inaccurate. Verify before using them. The separate `reference_resources.csv` contains non-article resources, registries and datasets; these are links for manual review, not automatic article downloads.
- Supply your real research email for Unpaywall. OpenAlex may require an API key; Semantic Scholar and NCBI keys can increase access subject to provider limits. Configure in sidebar or environment variables: NEXUS_EMAIL, NCBI_API_KEY, OPENALEX_API_KEY, SEMANTIC_SCHOLAR_API_KEY. Keys are not written to logs by the app.
- Click Search literature to add matching results. Select a small set first, verify, then download. Search engines have different Boolean support. Unpaywall is a DOI resolver only. Verification uses Crossref or Europe PMC even if not selected as discovery sources.
- PDF retrieval tries provider-reported OA links. Supplements are retrieved as ZIP files from Europe PMC only for confirmed OA PMC articles. Not all articles have supplements or accessible PDFs. A PDF header check is not a DOI/content check; manually verify downloaded documents. Check licences before redistribution.
- Export metadata.xlsx, references.bib, events.jsonl, or prepare a complete research ZIP. ZIP includes PDFs, supplements, metadata and event history. Export before closing session; files persist in workspace but the app does not restore old sessions automatically. Rebuild ZIP after new downloads.

## Reproducibility
The Excel References tab records metadata, identifier verification, sources and OA candidate links. Downloads tab records failures, origin, reported licence, redirect destination, file size and SHA-256. JSONL records query, source, requested limit, result count and errors; exports are not a systematic review. BibTeX is basic article metadata, not a fully formatted bibliography. The file hash verifies identical bytes, not scientific claims. No raw article text or study outcomes are automatically extracted.

## Tests and limitations
`python -m pytest -q` uses mocked API responses, tests deduplication, title matching, download header checks, Europe PMC parsing and export. Live APIs were not tested in the build environment. Provider schemas, credentials, quotas and licences can change. The tool does not implement full pagination, background jobs, persistent library recovery, institutional logins, full PDF identity validation, or automated evidence extraction. Use trusted provider APIs and keep this prototype private; it is not hardened for public multi-user hosting. Dependencies use version ranges; capture `python -m pip freeze > environment-lock.txt` after installation for environment reproducibility.
