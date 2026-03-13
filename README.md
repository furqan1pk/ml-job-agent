# 🤖 ML Job Search Agent

> Apify scrapes → Claude batch-scores → Excel output

Finds ML/AI jobs from LinkedIn, Indeed, Greenhouse & Lever posted in the last 24h,
scores each against your resume using Claude AI in batches, and outputs a
color-coded Excel with fit scores, tailoring flags, and a top-10 apply-first list.

## Quickstart

```bash
pip install -r requirements.txt
cp .env.example .env        # add your API keys
python src/agent.py
# Output: output/ML_Jobs_YYYY-MM-DD.xlsx
```

## Configuration

Edit **`config.py`** only — `src/agent.py` stays untouched.

```python
BATCH_SIZE     = 8     # JDs per Claude API call (8x fewer calls vs one-by-one)
LINKEDIN_COUNT = 25
INDEED_COUNT   = 20
MAX_JOBS       = 50
RESUME_TEXT    = "..."  # paste your resume here
```

## CLI flags

```bash
python src/agent.py --batch-size 10 --max-jobs 60 --output-dir ./results
```

## Excel Output (3 sheets)

| Sheet | Contents |
|-------|----------|
| All Jobs | Every scored job, color-coded, auto-filter |
| Top 10 Apply Now | Best picks with apply links |
| Stats | Sources, score distribution, API call count |

### Score tiers
| Score | Tailoring |
|-------|-----------|
| >= 85 | No tailoring needed |
| 70-84 | Light (1-2 bullets) |
| < 70  | Strong rewrite |
| 0     | Skip (excluded) |

## Why batch scoring?

40 jobs = **5 API calls** (batch=8) vs 40 calls one-by-one. 8x faster, 8x cheaper.

## Apify Actors

| Source | Actor |
|--------|-------|
| LinkedIn | `curious_coder/linkedin-jobs-scraper` |
| Indeed | `valig/indeed-jobs-scraper` |
| Greenhouse/Lever | `apify/rag-web-browser` |

## Daily automation

Add `ANTHROPIC_API_KEY` and `APIFY_API_TOKEN` as GitHub repo secrets.
The included workflow (`.github/workflows/daily_run.yml`) runs every weekday
at 8 AM ET and uploads the Excel as a downloadable artifact.

## License
MIT
