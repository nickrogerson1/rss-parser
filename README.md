# RSS / Google Alerts Parser

A Rust CLI that fetches a list of RSS/Atom feeds (e.g. Google Alerts feeds),
cleans up and deduplicates the entries, and writes a highlighted Excel report.

## What it does

- Reads feed URLs from `rss_urls.txt` (one URL per line; lines starting with
  `#` are treated as comments and skipped).
- Fetches every feed concurrently and parses it with `feed-rs` (supports both
  RSS and Atom).
- For each entry, extracts the title, link, published date, and content,
  stripping HTML tags and decoding HTML entities from the content.
- Cleans up **Google redirect links** — for `google.*` URLs, it pulls the real
  destination out of the `url`/`q` query parameters so you get the actual
  article link instead of a Google tracking redirect.
- Deduplicates entries by link and sorts the result newest-first.
- Writes an `.xlsx` report with columns: **Published, Link, Alert Name, Title,
  Content**.
- Rows whose link matches a configurable list of "key domains" (set via
  `KEY_DOMAINS` in `.env`) are highlighted so high-value sources stand out at
  a glance.

## Output

By default the report is written to `google_alerts_YYYY-MM-DD.xlsx` (today's
date). You can override the output path by passing it as a CLI argument.

## Usage

```bash
# Create rss_urls.txt with one feed URL per line
cargo run --release

# Or specify a custom output path
cargo run --release -- my_report.xlsx
```

## Setup

No credentials required. Create an `rss_urls.txt` file listing the feeds to
pull, e.g.:

```
# Google Alerts – guitar pedals
https://www.google.com/alerts/feeds/.../...
```

Create a `.env` file in the project root:

```env
KEY_DOMAINS=independent.co.uk,dailymail.com
```

`rss_urls.txt`, `.env`, and the generated `google_alerts_*.xlsx` files are
git-ignored since they're per-user/per-project data.

## Tech stack

Rust, Tokio, `feed-rs`, `reqwest`, `regex`, `html-escape`, `rust_xlsxwriter`,
`chrono`.
