# job-tracker

A single-file Python CLI for tracking job applications in a local Excel spreadsheet.

## Features

- Fetch a job posting URL and auto-extract company + role
- Stores applications in a formatted `.xlsx` file with bold headers, alternating row shading, and auto-column widths
- Falls back to Claude AI when HTML extraction is ambiguous
- Supports Greenhouse, Lever, Ashby, LinkedIn, Indeed, and Workday job boards out of the box

## Setup

```bash
pip install requests beautifulsoup4 openpyxl anthropic
```

Set your Anthropic API key (only needed for AI fallback extraction):

```bash
export ANTHROPIC_API_KEY=your-key-here
```

## Usage

### Add a job application
```bash
python track.py https://boards.greenhouse.io/stripe/jobs/12345
```
Output:
```
Fetching https://boards.greenhouse.io/stripe/jobs/12345 ...
  Extracted → Company: 'Stripe'  |  Role: 'Software Engineer'

✓ Added: Stripe — Software Engineer (Applied: 2026-03-11)
```

### List all applications
```bash
python track.py --list
```

### Update status
```bash
python track.py --status 3 "Interview"
```
Valid statuses: `Applied`, `Phone Screen`, `Interview`, `Take-Home`, `Offer`, `Rejected`, `Withdrawn`

### Export to CSV
```bash
python track.py --export csv
```
Writes to `job_tracker.csv` in the current directory.

## Spreadsheet columns

| Column | Description |
|---|---|
| Company | Employer name |
| Role | Job title |
| Date Applied | Auto-filled as today (YYYY-MM-DD) |
| URL | Original job posting link |
| Status | Defaults to `Applied` |
| Notes | Blank — fill in manually |

## Extraction logic

Company and role are extracted in this priority order:

1. **JSON-LD** structured data (`@type: JobPosting`)
2. **Board-specific parsers** — Greenhouse, Lever, Ashby, LinkedIn, Indeed, Workday
3. **og:title** meta tag
4. **`<title>` tag** heuristics (splits on `at`, `-`, `|`, `–`)
5. **Claude AI fallback** — sends cleaned page text to `claude-sonnet-4-20250514` and parses the JSON response
