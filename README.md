# DBAASP Peptide Scraper

Scrapes antimicrobial peptide data from the [DBAASP v4 API](https://dbaasp.org) — fetches peptide sequences, MIC values (E. coli ATCC 25922, S. aureus ATCC 25923), hemolysis (RBC), net charge, and secondary structure images from molecular dynamics models.

## Setup

```bash
python3 -m pip install --user --break-system-packages openpyxl Pillow requests
```

## Usage

Set `LIMIT` in `scrape_dbaasp.py` to the number of peptides to fetch.

```bash
python3 scrape_dbaasp.py
```

The script resumes from `checkpoint.json` if interrupted.

## Output

| File | Description |
|------|-------------|
| `dbaasp_results.xlsx` | Excel with ID, Sequence, MIC E. coli (µg/ml), MIC S. aureus (µg/ml), RBC (µg/ml), Net Charge, Length, Secondary Structure (HYPERLINK to image) |
| `report.html` | Self-contained HTML report with embedded images |
| `images/{id}.png` | Secondary structure PNGs downloaded from presigned S3 URLs |
| `checkpoint.json` | Progress tracker for resuming interrupted runs |

Values from non-standard units are shown in red.

## File layout

```
dbaasp/
├── README.md
├── AGENTS.md            # AI agent project instructions
├── checkpoint.json      # Scrape progress state
├── dbaasp_results.xlsx  # Main spreadsheet output
├── report.html          # HTML report
├── images/              # Peptide structure PNGs
│   └── {id}.png
├── images.zip           # Archived images
└── scrape_dbaasp.py     # Scraper script
```

## API details

See DBAASP API v4 docs at `https://dbaasp.org` or refer to `AGENTS.md` for the full query specification.
