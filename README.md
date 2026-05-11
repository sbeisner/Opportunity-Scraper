# Opportunity Scraper

Surfaces SAM.gov contract opportunities that fit a specific R&D / commercial
solutions skill set — knowledge graphs, semantic web, ontologies, data science,
Spring, OSGi, and software engineering — while filtering out work that requires
active clearances.

Outputs three things on every run:

- `data/opportunities.json` — full structured data, machine-readable
- `data/opportunities.xlsx` — Excel workbook with auto-filter, color-coded by fit tier
- `dashboard.html` — interactive single-page dashboard with live filtering and sorting

## Quick start

```bash
# 1. (one-time) install dependencies
pip3 install -r requirements.txt

# 2. (one-time) try the demo data — no API key needed
python3 scraper.py --demo

# 3. open the dashboard
open dashboard.html
```

That gives you a working dashboard built from six synthetic opportunities so
you can see the pipeline end-to-end.

## Setting up the real scrape

Get a free SAM.gov API key (takes ~2 minutes):

1. Sign in at https://sam.gov (register if you don't have an account)
2. Profile menu → **Account Details**
3. Re-enter your password
4. Click **Generate API Key**
5. Copy the key, then in this directory:

```bash
cp .env.example .env
# open .env and paste the key after SAM_API_KEY=
```

Then run:

```bash
python3 scraper.py
```

The first full scrape over a 60-day window across all configured NAICS codes
takes a few minutes — most of that is fetching the long-form description for
each notice (descriptions are what the keyword scorer actually reads).

## Tuning

The tool is designed to be tuned without editing Python. The two files that
matter:

### `config/keywords.yaml`

This is the scoring brain. Each section maps a category name to a weight and
a list of terms.

- **`core_competencies`** — high weight. Hits here push an opp up the list.
- **`platform_strengths`** — medium weight. Tech stack matches.
- **`general_engineering`** — low weight. Generic software signals.
- **`domain_bonuses`** — small boost for adjacent domains.
- **`hard_excludes`** — anything matching gets dropped entirely. The clearance
  filter lives here.
- **`soft_negatives`** — penalize (don't exclude). E.g. janitorial, lawncare.
- **`naics_codes`** — used at the API level to pre-filter results. Adding codes
  broadens the pull; removing them narrows it.

Common things you'll want to adjust:

| You want to... | Do this |
| --- | --- |
| Boost a niche capability | Add terms under `core_competencies` with weight 10 |
| Catch a recurring noise pattern | Add the phrase under `soft_negatives` |
| Pull in adjacent NAICS codes | Append to `naics_codes` |
| Try unclassified DoD work | Make sure your `hard_excludes` clearance terms are intact (they are by default) |

After editing, just re-run `python3 scraper.py`.

### `config/settings.yaml`

Runtime knobs: lookback window, page size, whether to fetch descriptions,
effort buckets, and the type→ROI proxy table.

## CLI flags

```
python3 scraper.py --check-key           # 1-request self-test of your API key
python3 scraper.py --demo                # use synthetic data (no API call)
python3 scraper.py --lookback-days 30    # override the lookback window
python3 scraper.py --no-descriptions     # title-only scoring; much faster
python3 scraper.py --keep-low-fit        # keep even low-scoring opps (dashboard can filter)
```

## How scoring works (one paragraph)

For every opportunity, the scraper concatenates the title and the long-form
description and counts keyword hits. Each hit adds `weight * count` to a raw
score. Title hits are multiplied by 3 (early signal). Hits across many
categories also push the score up because each category contributes
independently. At the end, raw scores are normalized to 0–100 against the
top-scoring opportunity in the run, and each opp gets a tier: Strong (≥70),
Good (≥45), Possible (≥20), Weak (<20). The dashboard defaults to showing
Strong + Good + Possible.

## Dashboard filters

- Full-text search (matches title, agency, matched keywords, and description)
- Fit tier (multi-select chips)
- Min fit score (0–100 slider)
- Effort bucket (multi-select chips)
- Procurement type
- Agency (substring match)
- Days-to-deadline range
- Estimated value range
- Set-aside type

All filters compose. Click any column header to sort.

## Files

```
Opportunity Scraper/
├── scraper.py                  ← main entry point
├── dashboard_template.html     ← dashboard UI (data injected on each run)
├── dashboard.html              ← generated, open this in a browser
├── config/
│   ├── keywords.yaml           ← scoring config (tune this)
│   └── settings.yaml           ← runtime config
├── data/
│   ├── opportunities.json      ← latest scrape
│   ├── opportunities.xlsx      ← Excel export
│   └── last_run.log
├── requirements.txt
├── .env.example                ← copy to .env and add your key
└── README.md
```

## Scheduling

The scraper is a single-command Python script — easy to schedule. Two options:

**macOS / Linux (cron):**

```bash
crontab -e
# Run every weekday at 7 AM
0 7 * * 1-5 cd "/path/to/Opportunity Scraper" && /usr/bin/python3 scraper.py
```

**Cowork scheduled task:** Ask the assistant to "schedule this scraper to run
every weekday morning and notify me when there are new Strong-fit
opportunities." A scheduled task can be set up that runs the script and
summarizes deltas since the last run.

## Roadmap (potential next steps)

- Diff against the previous run, surface only new opps in a "What's new" view
- Add a second source (SBIR/STTR or Grants.gov) behind the same scorer
- Optional LLM second-pass on the top N to produce a one-sentence "why this fits"
- Commercial RFP boards (RFPdb, etc.) once you decide which to target
