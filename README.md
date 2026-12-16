# Purchasing Intelligence

Streamlit supplier-price comparison and annual volume analysis for authorized, anonymized purchasing data.

## Run

```bash
pip install -r requirements.txt
streamlit run app.py
```

## GitHub / Streamlit

1. Create a **private** GitHub repository and commit `app.py`, `engine.py`, `requirements.txt`, `.streamlit/config.toml`, `tests/`, and `README.md`.
2. Do **not** commit real supplier prices, supplier identities, confidential workbooks, emails, credentials, or generated output.
3. From Streamlit Community Cloud, deploy `app.py` from the repository. Check company IT authorization **before uploading any confidential data to cloud hosting**.
4. Upload one or several sources in the application; same-named uploads replace only their own prior import within the current session.

## Supported sources

- Monthly purchase detail `Sayfa1`: Malzeme No / Malzeme Kodu / Malzeme Sınıfı / Firma / Net Alım / Dönem / Yıl.
- Supplier-year pivot: 2015-2026, no double count with `Sayfa1`.
- Sample tracking 2024/2025/2026: DRAWING NR / DESCRIPTION / EAU / SUPPLIER / UNIT PRICE / TOOL COST.
- Price list: Material Code / Material Name / Supplier / Birim / SAP Code / Unit Price € / Unit Price $ / Unit Price TL / Update Date / Effect Date.
- CBD `Piece Price` label/value form: conservative extraction; uncertain cost/identity stays in review.
- Pasted or exported email plain text `.txt` / `.eml`: conservative candidates only; no Outlook mailbox connection.

## Rules

- No implicit material-code joins across different numbering systems.
- Supplier is part of the price identity; price must have explicit currency, PCS unit and non-conflicting effective offer.
- Historical annual volume is not annualized. Current year projection = observed net purchases / completed calendar months * 12, with missing-month warning.
- EAU is a quote forecast, not actual purchase volume.
- User must explicitly select the current supplier for each material.
- FX input is manually approved; default values are illustrative and not live.
- Results are potential, not realized savings. No synthetic company data is bundled.
- Session data is temporary and not persisted to GitHub or server-side database.

## Known limitations

- CBD layouts vary; the parser rejects ambiguous labels rather than guessing.
- HTML emails, attachments, automatic Outlook access and complex multi-line price sentences are not fully supported.
- Similar-looking material names are not auto-merged. Use approved `source_code,canonical_code` mapping CSV.
- Same supplier with multiple valid distinct prices is held for review; date-based contract precedence needs company-specific policy.
- This application is not a substitute for authorized procurement approval or ERP master-data checks.
