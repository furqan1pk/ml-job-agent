"""
ML Job Search Agent
Scrapes ML/DS job listings via Apify, scores them with Claude AI,
and saves results to an Excel file.
"""

import os
import json
import time
from datetime import datetime
from apify_client import ApifyClient
import anthropic
import pandas as pd

# ── Configuration ──────────────────────────────────────────────────────────────
APIFY_TOKEN = os.environ["APIFY_API_TOKEN"]
ANTHROPIC_KEY = os.environ["ANTHROPIC_API_KEY"]

SEARCH_QUERIES = [
    "machine learning engineer",
    "data scientist",
    "ML engineer",
    "deep learning engineer",
    "AI engineer",
]

LOCATIONS = ["United States", "Remote"]

# Your profile — edit to customize scoring
CANDIDATE_PROFILE = """
- MS/PhD level ML engineer
- Skills: Python, PyTorch, TensorFlow, scikit-learn, SQL, AWS, GCP
- Experience: model training, MLOps, data pipelines, NLP, computer vision
- Prefers: remote-friendly, 0-5 years exp required, mid/senior level
- Avoid: pure data analyst roles, requires 10+ years
"""

OUTPUT_FILE = "ml_jobs.xlsx"
MAX_JOBS = 200  # cap to control API costs


# ── Apify scraping ─────────────────────────────────────────────────────────────
def scrape_jobs() -> list[dict]:
    """Use Apify LinkedIn Jobs Scraper to pull listings."""
    client = ApifyClient(APIFY_TOKEN)
    all_jobs = []

    for query in SEARCH_QUERIES[:2]:  # limit queries to stay within budget
        print(f"Scraping: {query} ...")
        run_input = {
            "searchKeywords": query,
            "location": "United States",
            "dateSincePosted": "past week",
            "jobType": "full-time",
            "maxResults": 50,
        }
        try:
            run = client.actor("hKByXkMQaC5Qt9UMN").call(run_input=run_input)
            for item in client.dataset(run["defaultDatasetId"]).iterate_items():
                all_jobs.append(item)
                if len(all_jobs) >= MAX_JOBS:
                    return all_jobs
        except Exception as e:
            print(f"  Apify error for '{query}': {e}")

    return all_jobs


# ── Claude batch scoring ───────────────────────────────────────────────────────
def build_scoring_prompt(jobs: list[dict]) -> str:
    """Build a single prompt to score up to 20 jobs at once."""
    jobs_text = ""
    for i, job in enumerate(jobs):
        title = job.get("title", "N/A")
        company = job.get("companyName", "N/A")
        location = job.get("location", "N/A")
        description = (job.get("description") or "")[:600]
        jobs_text += f"\n[{i+1}] {title} @ {company} | {location}\n{description}\n"

    return f"""You are a job fit evaluator. Given this candidate profile:
{CANDIDATE_PROFILE}

Score each job 1-10 for fit (10 = perfect match). Reply ONLY with a JSON array like:
[{{"id":1,"score":8,"reason":"Strong ML focus, remote ok"}}, ...]

Jobs to score:
{jobs_text}
"""


def score_jobs_batch(jobs: list[dict]) -> list[dict]:
    """Score jobs using Claude in batches of 20."""
    client = anthropic.Anthropic(api_key=ANTHROPIC_KEY)
    scored = []
    batch_size = 20

    for i in range(0, len(jobs), batch_size):
        batch = jobs[i : i + batch_size]
        print(f"Scoring jobs {i+1}–{i+len(batch)} with Claude...")
        prompt = build_scoring_prompt(batch)

        try:
            response = client.messages.create(
                model="claude-opus-4-5",
                max_tokens=1024,
                messages=[{"role": "user", "content": prompt}],
            )
            raw = response.content[0].text.strip()
            # Extract JSON array from response
            start = raw.find("[")
            end = raw.rfind("]") + 1
            scores = json.loads(raw[start:end])
            for s in scores:
                idx = i + s["id"] - 1
                if idx < len(jobs):
                    jobs[idx]["claude_score"] = s.get("score", 0)
                    jobs[idx]["claude_reason"] = s.get("reason", "")
            scored.extend(batch)
        except Exception as e:
            print(f"  Scoring error: {e}")
            for job in batch:
                job["claude_score"] = 0
                job["claude_reason"] = "scoring failed"
            scored.extend(batch)

        time.sleep(1)  # small delay between batches

    return scored


# ── Excel export ───────────────────────────────────────────────────────────────
def save_to_excel(jobs: list[dict], filename: str):
    """Save scored jobs to Excel, sorted by score descending."""
    rows = []
    for job in jobs:
        rows.append({
            "Score": job.get("claude_score", 0),
            "Reason": job.get("claude_reason", ""),
            "Title": job.get("title", ""),
            "Company": job.get("companyName", ""),
            "Location": job.get("location", ""),
            "Job Type": job.get("jobType", ""),
            "Posted": job.get("postedAt", ""),
            "URL": job.get("jobUrl", ""),
            "Description": (job.get("description") or "")[:300],
            "Scraped At": datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC"),
        })

    df = pd.DataFrame(rows).sort_values("Score", ascending=False)

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Jobs")
        ws = writer.sheets["Jobs"]
        # Auto-size columns
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)

    print(f"Saved {len(df)} jobs to {filename}")


# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    print(f"=== ML Job Search Agent — {datetime.utcnow().strftime('%Y-%m-%d')} ===")

    print("\n[1/3] Scraping jobs via Apify...")
    jobs = scrape_jobs()
    print(f"  Found {len(jobs)} jobs")

    if not jobs:
        print("No jobs found. Exiting.")
        return

    print("\n[2/3] Scoring with Claude...")
    jobs = score_jobs_batch(jobs)

    print("\n[3/3] Saving to Excel...")
    save_to_excel(jobs, OUTPUT_FILE)

    # Print top 5
    top = sorted(jobs, key=lambda x: x.get("claude_score", 0), reverse=True)[:5]
    print("\n🏆 Top 5 matches:")
    for j in top:
        print(f"  {j.get('claude_score',0)}/10 — {j.get('title','')} @ {j.get('companyName','')} ({j.get('location','')})")


if __name__ == "__main__":
    main()
