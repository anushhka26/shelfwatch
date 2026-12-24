# Shelfwatch

Shelfwatch reads FMCG news and builds a ranked list of brands that are expanding, for sales and growth teams looking for companies to contact.

**Live results:** [Google Sheet](https://docs.google.com/spreadsheets/d/1_XTkEqXQ6tze1GrrGIHrWTdpcj52fRnuHneVEnH2YDs/edit?usp=sharing) (view only)

## Features

- Collects stories from six F&B News RSS feeds
- Extracts the company, growth signal and reason to contact using the Gemini API
- Filters out repeated leads and companies that don't sell through shops
- Scores each lead from 1 to 5 using fixed rules
- Drafts an outreach email for leads scoring 4 or 5 (nothing is sent)
- Runs on demand or on a daily schedule

## Tech stack

- Google Apps Script (JavaScript)
- Gemini API with structured JSON output
- Google Sheets

## Setup

1. Create a Google Sheet and open **Extensions > Apps Script**.
2. Replace the contents of `Code.gs` with the file in this repository.
3. Create an API key in [Google AI Studio](https://aistudio.google.com).
4. In **Project Settings > Script Properties**, add the key as `GEMINI_API_KEY`.
5. Reload the Sheet and select **Shelfwatch > 1. Set up sheets**.

## Usage

| Menu item | Action |
|---|---|
| 2. Run now | Fetches new stories and updates the leads |
| 3. Turn on daily run | Runs every morning at around 8 AM |
| Turn off daily run | Stops the schedule |

Results are written to four tabs:

| Tab | Contents |
|---|---|
| Leads | Ranked companies, reasons and email drafts |
| News | Every story collected and its status |
| Log | Result of each step, including errors |
| Dashboard | Totals by signal and share of leads marked good |

## Scoring

| Signal | Points |
|---|---|
| New region or rural push | 3 |
| More distributors or stores | 3 |
| New CEO or sales head | 2 |
| Acquisition or merger | 2 |
| Funding | 2 |
| New factory or capacity | 2 |
| New product launch | 1 |
| Other growth | 1 |

One point is added if the company is active in India, and one if it sells through shops or distributors.

## Configuration

Settings are in `CONFIG` at the top of `Code.gs`.

| Setting | Default | Description |
|---|---|---|
| `FEEDS` | Six F&B News feeds | RSS feeds to read |
| `MAX_AGE_DAYS` | 120 | Ignores older stories |
| `MODEL` | `gemini-3.5-flash-lite` | Gemini model |
| `DRAFT_FROM_SCORE` | 4 | Lowest score that gets an email draft |

## Limitations

- Uses a single news source
- Reads headlines and summaries, not full articles
- Some cafés and ingredient makers may still pass the filter, so leads need a manual check
