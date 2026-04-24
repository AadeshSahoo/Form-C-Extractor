# Form C Exact-Date Puller

This repo includes a script to download SEC Form C filing packages for all companies in the spreadsheet, matched to the **exact date** you choose (`first_filing_date` or `FILING_DATE`).

Main script:

- `pull_formc_exact_date_final_dataset.py`

Spreadsheet expected in repo root:

- `2025-10-29 VTFTC MarketPods - CF - Sample.xlsx`

---

## Quick Start

```powershell
git clone https://github.com/<your-username>/<your-repo>.git
cd "<your-repo>"
python -m pip install requests beautifulsoup4 openpyxl pypdf
$env:SEC_USER_AGENT = "Your Name VTFTC MarketPods your.email@domain.com"
python pull_formc_exact_date_final_dataset.py --spreadsheet ".\2025-10-29 VTFTC MarketPods - CF - Sample.xlsx" --output "C:\Finalized Form C Full Dataset" --anchor-field first_filing_date
```

---

## 1) Clone

```powershell
git clone https://github.com/<your-username>/<your-repo>.git
cd "<your-repo>"
```

## 2) Install dependencies

```powershell
python -m pip install --upgrade pip
python -m pip install requests beautifulsoup4 openpyxl pypdf
```

## 3) Set SEC user-agent (required)

SEC expects a declared automated-tool user-agent.

```powershell
$env:SEC_USER_AGENT = "Your Name VTFTC MarketPods your.email@domain.com"
```

## 4) Run: exact `first_filing_date` pull

```powershell
python pull_formc_exact_date_final_dataset.py --spreadsheet ".\2025-10-29 VTFTC MarketPods - CF - Sample.xlsx" --output "C:\Finalized Form C Full Dataset" --anchor-field first_filing_date
```

This creates:

`C:\Finalized Form C Full Dataset\<CompanyName>_<CIK10>\Form C\<accession>\...`

---

## Common run modes

### A) Faster pull (skip xml/txt/html)

```powershell
python pull_formc_exact_date_final_dataset.py --spreadsheet ".\2025-10-29 VTFTC MarketPods - CF - Sample.xlsx" --output "C:\Finalized Form C Full Dataset" --anchor-field first_filing_date --skip-extensions ".xml,.txt,.html"
```

### B) Backfill only `.htm` files (no deleting, no full re-pull)

```powershell
python pull_formc_exact_date_final_dataset.py --spreadsheet ".\2025-10-29 VTFTC MarketPods - CF - Sample.xlsx" --output "C:\Finalized Form C Full Dataset" --anchor-field first_filing_date --only-extensions ".htm"
```

### C) Force full re-download (slow; deletes accession folders first)

```powershell
python pull_formc_exact_date_final_dataset.py --spreadsheet ".\2025-10-29 VTFTC MarketPods - CF - Sample.xlsx" --output "C:\Finalized Form C Full Dataset" --anchor-field first_filing_date --force
```

---

## Resume after interruption

Run the same command again **without** `--force`.

The script skips accessions already downloaded and continues remaining work.

---

## Output logs and manifest

The script prints progress in terminal and writes:

- `C:\Finalized Form C Full Dataset\exact_date_pull_manifest.csv`

Statuses include `success`, `success_with_errors`, `exists`, `fail`, `error`, `skip`.

---

## Troubleshooting

- **403/429 errors**: verify `SEC_USER_AGENT`, reduce competing traffic, retry.
- **DNS/network errors** (`data.sec.gov` resolve failures): retry when network is stable.
- **Slow run**: large PDF exhibits and SEC rate limiting are the main bottlenecks.

