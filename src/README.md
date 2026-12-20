# Social Media Audience Data Extraction Automation

A Python-based browser automation project developed to streamline the weekly collection of publicly displayed social media follower and subscriber counts across 16 media channels.

The script visits account URLs supplied in an Excel workbook, attempts to extract audience counts from each page, standardizes abbreviated figures, and consolidates the results into a structured Excel report.

## Project overview

Collecting audience figures across multiple social media accounts can involve repetitive manual visits to individual pages and copying figures into spreadsheets.

This project automates that workflow. In one execution, it processes the channel records in an input Excel workbook and checks the supplied account URLs across five platforms:

- YouTube
- TikTok
- Facebook
- X
- Instagram

The project was designed for a weekly reporting workflow covering 16 media channels.

## Objectives

- Automate repetitive collection of publicly displayed audience figures.
- Consolidate results from multiple platforms into one Excel workbook.
- Convert abbreviated audience figures (such as `1.2K` and `2.4M`) into numeric values.
- Record extraction outcomes and error details for review.
- Include timestamps to indicate when the results were collected.

## How it works

1. **Read the input workbook:** The script reads channel names and platform URLs from `Socials Accounts.xlsx`.
2. **Validate the workbook structure:** It checks for the required `Channel`, `Youtube`, `Tiktok`, `Facebook`, `X`, and `Instagram` column headings.
3. **Visit account pages:** Playwright launches Chromium and navigates to each supplied account URL.
4. **Extract audience figures:** The script reads visible page text and uses regular expressions to look for follower or subscriber counts.
5. **Standardize figures:** Abbreviated values such as `1.2K`, `2.4M`, and `1.5B` are converted into integers.
6. **Track outcomes:** Each channel is assigned a processing status, and extraction errors are recorded where applicable.
7. **Generate a report:** Results are written to a new Excel workbook.

## Workflow

```text
Input Excel workbook
        |
        v
Read channel names and account URLs
        |
        v
Validate required columns
        |
        v
Launch Playwright / Chromium
        |
        v
Visit supplied social media account pages
        |
        v
Read visible page text and extract audience counts
        |
        v
Normalize abbreviated numbers
        |
        v
Record results, status, errors and timestamp
        |
        v
Output Excel workbook
```

## Technologies used

| Technology | Purpose |
|---|---|
| Python | Main programming language |
| Playwright | Browser automation and page interaction |
| openpyxl | Reading input and generating output Excel workbooks |
| Regular expressions (`re`) | Identifying audience figures in page text |
| `datetime` | Recording extraction timestamps |
| `random` and `time` | Introducing pauses between account visits |

## Repository structure

```text
rms-social-media-follower-extractor/
│
├── README.md
├── requirements.txt
│
└── src/
    └── follower_extractor.py
```

## Input workbook

The script expects an Excel workbook named:

`Socials Accounts.xlsx`

By default, it reads the first worksheet (`SHEET_INDEX = 0`).

The expected layout is:

- Row 2 contains the column headings.
- Data begins on row 3.
- A `Channel` column identifies each media channel.
- The other five columns contain the corresponding platform account URLs.

Required headings:

```text
Channel | Youtube | Tiktok | Facebook | X | Instagram
```

The workbook and its account URLs are not included in this repository. Use an appropriately authorized workbook when running the script.

## Installation and setup

### 1. Clone the repository

```bash
git clone https://github.com/Beka822/rms-social-media-follower-extractor.git
cd rms-social-media-follower-extractor
```

### 2. Create and activate a virtual environment (recommended)

Windows:

```bash
python -m venv venv
venv\Scripts\activate
```

macOS / Linux:

```bash
python3 -m venv venv
source venv/bin/activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Install the Playwright Chromium browser

```bash
playwright install chromium
```

### 5. Add the input workbook

Place the authorized `Socials Accounts.xlsx` workbook in the project's root directory, alongside `README.md` and `requirements.txt`.

### 6. Run the script

```bash
python src/follower_extractor.py
```

The browser is configured to run in headed mode (`headless=False`), so a Chromium browser window will open during execution.

## Output

The script generates:

`social_channels_followers.xlsx`

The output workbook contains the following columns:

| Column | Description |
|---|---|
| Channel | Media channel name |
| Youtube | Extracted subscriber count |
| Tiktok | Extracted follower count |
| Facebook | Extracted follower count |
| X | Extracted follower count |
| Instagram | Extracted follower count |
| Status | Overall processing status for the channel |
| Error Detail | Details of unsuccessful platform extractions |
| Timestamp | Date and time recorded for the channel's processing |

### Processing statuses

| Status | Meaning |
|---|---|
| `Success` | All supplied platform URLs for the channel returned an audience count |
| `Partial` | At least one count was extracted, but one or more attempted extractions failed |
| `Failed` | Platform URLs were supplied, but none returned an audience count |
| `No URLs` | No platform URLs were supplied for the channel |

Blank platform cells indicate that no count was extracted for that platform. An empty cell may also occur when no URL was provided.

## Number normalization

The script converts abbreviated audience figures into integers.

| Displayed value | Converted value |
|---|---:|
| 1.2K | 1,200 |
| 2.4M | 2,400,000 |
| 1.5B | 1,500,000,000 |
| 2,450,000 | 2,450,000 |

This makes the resulting figures easier to store and use in subsequent spreadsheet analysis.

## Error handling and operational considerations

The implementation includes:

- A 30-second page navigation timeout.
- A timeout for reading visible page text.
- Handling for Playwright timeout errors and other extraction exceptions.
- Random pauses of 3–7 seconds between account visits.
- Per-channel processing status and error details.

The script saves the output workbook after all channel records have been processed. If execution is interrupted before the final save, results from that run may not be written to the output file.

## Limitations

- Extraction depends on audience figures appearing in the page's visible text.
- Social media platforms may change their page layouts, labels, or rendering behavior.
- Dynamic content, authentication requirements, rate limits, access restrictions, and bot-detection mechanisms may prevent extraction.
- The regular-expression patterns may not recognize every number format or language.
- The script does not use official platform APIs and does not guarantee successful extraction from every supplied account.
- The output is saved at the end of the run rather than incrementally.

Use the script only with account pages and data that you are authorized to access, and respect the relevant platform terms and applicable policies.

## Development acknowledgement

The project was implemented in Python with assistance from ChatGPT during development. The resulting code was reviewed and used as part of a weekly social media audience-data collection workflow.

## Future improvement opportunities

Potential future enhancements include:

- Incremental saving and recovery after interrupted runs.
- More robust platform-specific extraction strategies.
- Automated validation of account URLs.
- Historical audience tracking and week-on-week growth analysis.
- Integration with Power BI for audience-performance reporting.
- More detailed execution logs and automated tests.

## Author

**Beka Eli**

GitHub: [@Beka822](https://github.com/Beka822)
