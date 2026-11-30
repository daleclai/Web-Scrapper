# Texas Comptroller Web Scraper

A Python tool that collects Texas local bond and tax-rate election data from the Texas Comptroller's HB 1103 transparency database and organizes it into an Excel workbook.

The tool automates repetitive data collection for the JURI Benchmark and Election Benchmark processes by retrieving official CSV data, collecting unique record IDs, downloading detailed election records, and identifying records that may need additional review.

## Features

- **Official CSV download:** Retrieves the Comptroller's published election dataset.
- **Record collection:** Retrieves the full list of available records and their unique IDs (`bondId`).
- **Detailed record extraction:** Downloads ballot language, vote totals, tax-rate information, estimated debt service, and other available fields.
- **Incremental updates:** Identifies new, changed, and removed records.
- **Resumable downloads:** Saves downloaded records so interrupted runs can continue without repeating completed requests.
- **Quality checks:** Flags records with missing or inconsistent information.
- **Excel export:** Produces a workbook with separate Details and Flags tabs.
- **Request management:** Spaces out requests and records failed downloads to reduce unnecessary repeated requests.

## Data Sources

The scraper uses three layers of data from the Comptroller's database:

| Source | Information |
|---|---|
| Official CSV | Entity name and type, county, election type, result, purpose, date, and authorized amount |
| List feed | Full list of records and their unique `bondId` identifiers |
| Detailed records | Ballot language, votes for and against, tax-rate fields, estimated debt service, VATRE information, status, and last-updated date |

The detailed records provide information not included in the official CSV.

## Requirements

- Python 3.10 or newer
- Internet connection
- Approximately 1 GB of free disk space for a full historical download

## Installation

Clone the repository:

```bash
git clone https://github.com/YOUR-USERNAME/comptroller-web-scraper.git
cd comptroller-web-scraper
```

Install dependencies:

```bash
pip install requests pandas openpyxl
```

### Configure Contact Email

The scraper includes a contact email in requests so the Comptroller can identify and contact the person running it.

Set the `CONTACT_EMAIL` environment variable using an email address that someone monitors.

**Windows PowerShell:**

```powershell
$env:CONTACT_EMAIL = "your-work-email@example.com"
```

**Windows Command Prompt:**

```cmd
set CONTACT_EMAIL=your-work-email@example.com
```

**Mac / Linux:**

```bash
export CONTACT_EMAIL="your-work-email@example.com"
```

This setting lasts only for the current terminal session. Set it again when opening a new terminal.

## Usage

Run the commands individually the first time:

### 1. Download the Official CSV

```bash
python comptroller_hb1103.py csv
```

Downloads the official CSV and saves a dated copy.

### 2. Collect the Full Record List

```bash
python comptroller_hb1103.py list
```

Retrieves the list of records and their unique IDs.

### 3. Download Detailed Records

For ISD elections on or after November 1, 2025:

```bash
python comptroller_hb1103.py build --since 2025-11-01 --types ISD
```

This downloads the detailed records matching the selected filters, runs quality checks, compares records against the official CSV, and generates the Excel workbook.

### Common Commands

| Command | Description |
|---|---|
| `csv` | Downloads the official CSV |
| `list` | Retrieves the full list of record IDs |
| `details` | Downloads detailed records matching selected filters |
| `build` | Downloads details, checks records, and generates the workbook |
| `all` | Runs CSV, list, and build in sequence |

To collect all entity types and years:

```bash
python comptroller_hb1103.py build --types
```

The `--since` and `--types` options control which records receive the slower detailed download. The CSV and list steps still cover the full dataset.

## Output Structure

The script creates a `data/` directory next to the Python file:

```text
data/
├── snapshots/
│   ├── Dated CSV downloads
│   ├── Saved record lists
│   └── Change-tracking state
├── raw/
│   └── details/
│       └── Saved JSON records by bondId
└── output/
    ├── Excel workbooks
    ├── Change logs
    └── Failure logs
```

The Excel workbook contains two tabs:

### Details

Contains one row per ballot proposition, including:

- Unique record ID
- Entity name and standardized entity name
- Entity type and county
- Election date and type
- Ballot purpose and language
- Requested amount extracted from ballot language
- Reported authorized amount
- Votes for and against
- Election result
- Tax-rate and estimated debt-service information
- Record status and last-updated date

### Flags

Identifies records that may need human review, including:

- Missing detailed records
- Past elections without results
- Carried bonds without reported amounts
- Defeated bonds with reported amounts
- Differences between the reported amount and ballot-text amount
- Records missing from the official CSV

Flags are review prompts, not necessarily errors. The underlying information is self-reported by local governments and is not independently verified by the Comptroller.

## Performance and Resuming Downloads

The initial record-list collection takes approximately 5–10 minutes for roughly 7,300 records.

Detailed downloads take approximately 1–2 seconds per record. A full historical collection of roughly 7,000 records can take several hours.

The scraper saves completed downloads locally. If a run is interrupted, it can be restarted without downloading records that have already been saved. Failed records are logged so they can be investigated and retried.

## Limitations and Considerations

- **Undocumented data feeds:** The list and detail feeds are used by the Comptroller's website but are not published, supported interfaces. Website changes could break the scraper.
- **Self-reported data:** Local governments report the underlying information, and the Comptroller does not independently verify it.
- **Record matching:** The official CSV does not include unique IDs. Matching relies on entity names and election dates.
- **Incomplete information:** Some records may lack detailed information or contain inconsistent reported amounts.
- **Tax-rate calculations:** Tax rates are generally reported per election rather than per proposition. Additional calculations are needed for proposition-level tax impact.
- **Refreshes:** Previously saved detailed records are not automatically re-downloaded. Periodic refreshes are necessary to capture changes to existing records.

## Responsible Use

The scraper accesses a public state-agency resource. Keep the built-in request delay, use a contact email, avoid running multiple copies simultaneously, and filter by date and entity type when possible.

Before large-scale or scheduled use, review the Comptroller's terms of use and consider contacting the agency about an official bulk export containing the detailed fields.

## Project Context

Developed to support Decisive Campaigns' JURI Benchmark and Election Benchmark workflows by reducing manual searching, copying, and organizing of Texas bond and tax election data.

## License

Add a license before redistributing or reusing this project.
