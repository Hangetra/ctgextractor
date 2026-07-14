# ClinicalTrials.gov Data Extraction Tool

A Python CLI tool for extracting structured study description and results data from the [ClinicalTrials.gov API v2](https://clinicaltrials.gov/data-api/api) for a list of NCT IDs.

---

## Project Structure

```
clinicaltrials_extractor/
├── Inputs/                  # Place your input CSV files here
│   └── example_ncts.csv     # Must have a column called "NCT Number"
├── Outputs/                 # Extracted data is written here (auto-created per run)
├── logs/                    # Per-run extraction logs
├── src/
│   ├── __init__.py
│   ├── api_client.py        # ClinicalTrials.gov API wrapper
│   ├── extractors.py        # Field-level data extractors
│   ├── writer.py            # Excel and JSON output writers
│   └── utils.py             # Shared helpers (fuzzy match, safe get, date normalise)
├── config.json              # Default user-editable config (characteristics, AE terms, etc.)
├── extract.py               # CLI entry point
├── requirements.txt
├── .gitignore
└── README.md
```

---

## Setup

### 1. Requirements

- Python 3.9+
- No API key required — the ClinicalTrials.gov API is public

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

---

## Input Format

Place a `.csv` file in the `Inputs/` folder. The file must contain a column named **`NCT Number`** (matching the standard ClinicalTrials.gov download format). Any additional columns are ignored.

**Example `Inputs/my_studies.csv`:**
```
NCT Number,Title
NCT04568486,Some Study Title
NCT03470961,Another Study
```

---

## Configuration

Edit `config.json` to set your default characteristics and adverse event terms. These can also be overridden at the command line.

```json
{
  "characteristics": [
    "BMI",
    "eGFR",
    "HbA1c",
    "systolic blood pressure",
    "diastolic blood pressure"
  ],
  "adverse_event_terms": [
    "Clear Cell Renal Cell Carcinoma",
    "Metastatic Renal Cell Carcinoma",
    "Renal Cancer",
    "Renal Cancer Metastatic",
    "Renal Cancer Stage I",
    "Renal Cell Carcinoma",
    "Renal Cell Carcinoma Stage Ii",
    "Transitional Cell Cancer of the Renal Pelvis and Ureter",
    "Malignant neoplasm of renal pelvis",
    "Papillary renal cell carcinoma",
    "Papillary tumour of renal pelvis"
  ],
  "output_format": "both",
  "request_delay_seconds": 0.6
}
```

---

## Usage

### Basic run (uses `config.json` defaults)

```bash
python extract.py --csv my_studies.csv
```

### Full options

```bash
python extract.py \
  --csv my_studies.csv \
  --characteristics "BMI" "eGFR" "HbA1c" "systolic blood pressure" \
  --ae-terms "Renal Cell Carcinoma" "Renal Cancer" \
  --output-format excel
```

### All options

| Argument | Description | Default |
|---|---|---|
| `--csv` | CSV filename inside `Inputs/` folder | **required** |
| `--characteristics` | Space-separated list of baseline characteristics to search | from `config.json` |
| `--ae-terms` | Space-separated list of adverse event terms to search | from `config.json` |
| `--output-format` | `excel`, `json`, or `both` | from `config.json` |
| `--config` | Path to alternative config file | `config.json` |

---

## Output

Each run creates a timestamped subfolder under `Outputs/`, e.g. `Outputs/run_20250619_143022/`.

### Excel workbook (`results.xlsx`) — sheets:

| Sheet | Contents |
|---|---|
| **Study_Description** | nctId, aliases, status, dates, sponsor, arm groups, masking |
| **Participant_Flow** | Started N and lost-to-follow-up N per group per study |
| **Baseline_Demographics** | Age (mean ± SD) and sex (F/M n, %) per group |
| **Baseline_Characteristics** | User-specified characteristics (mean, SD, N, unit) per group |
| **Outcome_Measures** | All outcomes (primary + secondary) with value/events per group |
| **Adverse_Events** | User-specified AE terms: numAffected and numAtRisk per group |
| **Extraction_Log** | Fetch status, hasResults flag, and missing-data notes per study |

### JSON file (`results.json`)

One record per NCT ID containing all of the above in nested form.

### Log file (`logs/run_TIMESTAMP.log`)

Detailed per-study log: HTTP status, fields not found, fuzzy matches made, and any errors.

---

## Missing Data Handling

The tool is designed to be robust to incomplete registry entries:

- **No results posted** (`hasResults: false`): all results fields are marked `"Not reported (no results posted)"`
- **Field absent in JSON**: returns `None` / blank Excel cell
- **Characteristic not matched**: returns `"Not found in baseline measures"`
- **AE term not matched**: returns `"0 matched events"`
- **Non-standard date formats**: stored as-is (ClinicalTrials.gov sometimes returns `"January 2024"` instead of `"2024-01-01"`)
- **Fuzzy matches**: logged in extraction log with the original portal term alongside

---

## Rate Limiting

The tool respects the ClinicalTrials.gov rate limit of ~50 requests/minute by inserting a configurable delay between requests (default: 0.6 seconds). On HTTP 429, it backs off exponentially up to 5 retries before marking a study as failed.

---

## Notes

- The tool does **not** require authentication
- Results data is only available for studies that have posted results to the registry
- Baseline characteristic matching is case-insensitive and uses substring search — "HbA1c", "Hemoglobin A1c", and "HBA1C" all match the input term "HbA1c"
- AE term matching is also case-insensitive substring search against the reported event term and organ system
