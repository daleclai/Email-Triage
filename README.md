# Email Triage Tool

A Python automation tool that processes Google Alerts for Texas school district bond, voter-approval tax rate (VATRE), and finance attendance credit elections. It classifies incoming emails, extracts relevant election information, and organizes the results into Google Sheets and CSV files.

The goal is to reduce the manual effort of reviewing election alerts and entering information into a Proposition Analysis spreadsheet.

## Features

- **Email classification:** Scores and sorts emails into Relevant, Review, and Irrelevant categories.
- **Configurable scoring:** Uses 18 scoring rules, including election-related terms, Texas-specific terms, and negative signals.
- **Instant rejection:** Filters criminal stories that use the word "bond" in an unrelated context.
- **Election detail extraction:** Identifies school district, county, election date, proposition number, requested amount, election type, and tax impact when available.
- **Google Sheets integration:** Adds extracted election information to an existing spreadsheet.
- **CSV exports:** Produces CSV backups containing email classifications and extracted election rows.
- **Duplicate detection:** Prevents previously processed emails and election rows from being added again.
- **Optional Gmail labels:** Labels emails according to their classification.
- **Optional article extraction:** Attempts to read linked articles when the alert snippet does not contain enough information.

## How It Works

1. **Retrieve:** Searches Gmail for configured Texas school district election alerts.
2. **Clean:** Converts email content to plain text and extracts article links.
3. **Reject:** Immediately rejects emails matching specified unrelated criminal "bond" terms.
4. **Score:** Applies positive and negative scoring rules to determine relevance.
5. **Classify:** Places emails into Relevant, Review, or Irrelevant categories.
6. **Extract:** Pulls election information from Relevant and Review emails.
7. **Export:** Writes results to CSV files and, optionally, Google Sheets.

An article covering multiple school districts can generate a separate row for each election.

## Requirements

- Python 3.9 or newer
- A Google account receiving the election alerts
- A Google Cloud project with the Gmail API enabled
- Google Sheets API enabled if spreadsheet output is desired

## Installation

Clone the repository:

```bash
git clone https://github.com/YOUR-USERNAME/email-triage-tool.git
cd email-triage-tool
```

Install the required packages:

```bash
pip install google-api-python-client google-auth-oauthlib
```

For optional linked-article extraction:

```bash
pip install requests beautifulsoup4
```

## Google API Setup

The tool uses OAuth 2.0 to access Gmail and Google Sheets.

1. Open the [Google Cloud Console](https://console.cloud.google.com/).
2. Create a Google Cloud project.
3. Enable the Gmail API.
4. Enable the Google Sheets API if spreadsheet output is needed.
5. Configure the OAuth consent screen.
6. Add your Google account as a test user while the application is in Testing mode.
7. Create an OAuth client ID using the Desktop app application type.
8. Download the credentials JSON file and rename it `credentials.json`.
9. Place `credentials.json` in the same directory as the Python script.

**Important:** Keep `credentials.json` and the generated `token.json` private. Never commit these files to GitHub. Each user must create their own Google Cloud credentials.

## Usage

Run a small test first:

```bash
python automation_1_email_sorting.py --source gmail --days 7 --limit 5
```

The first run opens a browser window for Google authentication. After authorization, the tool saves a local `token.json` file for subsequent runs.

### Common Commands

Process the last 30 days and export CSV files:

```bash
python automation_1_email_sorting.py --source gmail --days 30
```

Export results to Google Sheets:

```bash
python automation_1_email_sorting.py --source gmail --days 30 --sheet-id YOUR_SHEET_ID
```

Apply Gmail labels:

```bash
python automation_1_email_sorting.py --source gmail --days 30 --sheet-id YOUR_SHEET_ID --apply-labels
```

Attempt to read linked articles:

```bash
python automation_1_email_sorting.py --source gmail --fetch-links
```

Test using a saved MBOX email file:

```bash
python automation_1_email_sorting.py --source mbox --mbox test.mbox
```

### Available Options

| Option | Description |
|---|---|
| `--source` | Select Gmail or MBOX as the email source |
| `--mbox` | Path to a saved MBOX file |
| `--days` | Number of days of email to search |
| `--limit` | Maximum number of emails to process |
| `--fetch-links` | Attempt to read linked articles |
| `--apply-labels` | Apply classification labels in Gmail |
| `--out` | Set the CSV output folder |
| `--sheet-id` | Google Sheets spreadsheet ID |
| `--sheet-tab-all` | Name of the full email results tab |
| `--sheet-tab-props` | Name of the election results tab |

## Output

The tool produces two primary CSV files:

- `triage_all.csv`: Contains every processed email, its classification, score, sender, subject, explanation, article link, and Gmail message ID.
- `proposition_analysis_rows.csv`: Contains extracted election information for Relevant and Review emails.

When Google Sheets integration is enabled, the same information is written to separate spreadsheet tabs.

The election output follows an existing Proposition Analysis layout. The tool fills available information automatically while leaving post-election results, vote counts, comments, and PROP ID for human completion.

## Configuration

Scoring rules and search settings can be adjusted in the `CONFIG` block near the top of the script.

Configurable settings include:

- Gmail search phrases
- Lookback period
- Classification score thresholds
- Election and Texas keywords
- Negative scoring terms
- Other-state names
- Old-article penalties
- Recognized election dates

The `why` column in `triage_all.csv` explains which terms affected an email's score.

## Limitations

- Classification uses keyword and pattern matching rather than semantic understanding.
- Relevant emails should be spot-checked, and Review emails require human judgment.
- Google Alert snippets may omit information available in the linked article.
- Paywalled articles may not be accessible.
- Special election dates outside recognized Texas uniform election dates may not be extracted.
- County extraction can occasionally be affected by newspaper names or other misleading text.
- Tax impact is extracted only when stated in recognizable formats.
- The scoring rules and election-date logic are designed for Texas school district elections.

## Testing

The tool was tested using nine fictional but realistic Google Alert emails:

- 4 Relevant
- 1 Review
- 4 Irrelevant

Testing identified and corrected issues involving county extraction, election dates, tentative election announcements, and old articles.

## Security and Privacy

This project requires access to a Gmail account through Google OAuth. Users should create their own credentials, keep authentication files private, and review the permissions requested before running the tool.

The tool is designed to read emails and add spreadsheet rows. It does not delete, move, or edit existing emails or spreadsheet rows.

## License

Add a license before redistributing or reusing this project.

**Google API Authentication**

The automation requires Google OAuth credentials to access Gmail and Google Sheets. For security purposes, the project's `credentials.json` and `token.json` files are excluded from the GitHub repository and are not shared with the source code.

Each person setting up the automation must configure their own Google Cloud project, enable the Gmail and Google Sheets APIs, create OAuth credentials, and authorize access using their own Google account. Their credentials are stored locally on their computer.

This allows multiple team members to use the automation with their respective Google accounts without sharing authentication credentials.
