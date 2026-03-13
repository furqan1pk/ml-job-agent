"""
ml-job-agent — src/agent.py
Apify scrape -> Claude BATCH scoring -> Excel output

Usage:
    python src/agent.py
    python src/agent.py --batch-size 10 --max-jobs 60
"""

import os, sys, json, re, time, math, datetime, argparse, requests
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

sys.path.insert(0, str(Path(__file__).parent.parent))
from config import (
    BATCH_SIZE, LINKEDIN_COUNT, INDEED_COUNT, MAX_JOBS,
    LINKEDIN_URL, RESUME_TEXT, SCORING_RUBRIC, TAILOR_THRESHOLDS
)

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
APIFY_API_TOKEN   = os.environ.get("APIFY_API_TOKEN", "")
APIFY_BASE        = "https://api.apify.com/v2"

SYSTEM_PROMPT = f"""You are a precise, honest job-fit analyst.
You receive a candidate resume and MULTIPLE job descriptions in one request.
Score EACH job independently. Do NOT inflate scores.

CANDIDATE RESUME:
{RESUME_TEXT}

SCORING RUBRIC (100 pts total):
  Title & scope fit          {SCORING_RUBRIC['title_scope_fit']} pts
  Skill overlap              {SCORING_RUBRIC['skill_overlap']} pts
  Seniority fit              {SCORING_RUBRIC['seniority_fit']} pts  (IC, 3-6 YOE, NOT manager)
  MS + research alignment    {SCORING_RUBRIC['ms_research_alignment']} pts
  Production/product impact  {SCORING_RUBRIC['production_impact']} pts
  Location / remote          {SCORING_RUBRIC['location_remote']} pts

TAILORING:
  >= {TAILOR_THRESHOLDS['no_tailor']}  -> "No"
  {TAILOR_THRESHOLDS['light_tailor']}-{TAILOR_THRESHOLDS['no_tailor']-1}  -> "Yes - light"
  < {TAILOR_THRESHOLDS['light_tailor']}   -> "Yes - strong"

HARD EXCLUSIONS (score=0, tailor="Skip"):
  Internship/co-op, Manager/Director/VP, Pure analyst/BI/SQL-only,
  ML < 20% of role, Strict PhD requirement

OUTPUT: Return ONLY a valid JSON array, one object per job, in input order.
No markdown fences. No preamble. No trailing text.
[
  {{
    "job_index": <int 0-based>,
    "score": <int 0-100>,
    "tailor": "<No|Yes - light|Yes - strong|Skip>",
    "missing_keywords": "<comma-separated gaps>",
    "why_it_fits": "<1-2 sentences citing actual experience>",
    "jd_snapshot": "<3-5 must-have requirements>",
    "company_type": "<Startup|Scale-up|Big Tech|Enterprise|Research Lab|Other>",
    "inferred_yoe": "<e.g. 3-5 years>",
    "top_role": <true if score>=80>
  }}
]""".strip()


# ── Scrapers ───────────────────────────────────────────────────────────────────
def apify_run(actor, body, timeout=180):
    url = f"{APIFY_BASE}/acts/{actor}/run-sync-get-dataset-items"
    params = {"token": APIFY_API_TOKEN, "timeout": timeout, "memory": 512}
    print(f"  ▶  {actor}")
    try:
        r = requests.post(url, json=body, params=params, timeout=timeout+30)
        if r.status_code != 200:
            print(f"  ✗  HTTP {r.status_code}"); return []
        data = r.json()
        items = data if isinstance(data, list) else data.get("items", [])
        print(f"  ✓  {len(items)} items")
        return items
    except Exception as e:
        print(f"  ✗  {e}"); return []

def scrape_linkedin():
    items = apify_run("curious_coder~linkedin-jobs-scraper",
                      {"urls": [LINKEDIN_URL], "count": LINKEDIN_COUNT, "scrapeCompany": False})
    jobs = []
    for it in items:
        desc = it.get("descriptionText","") or ""
        if len(desc) < 100: continue
        sal = it.get("salary") or ""
        if not sal and it.get("salaryInfo"): sal = it["salaryInfo"][0]
        jobs.append({"source":"LinkedIn","title":it.get("title",""),
                     "company":it.get("companyName",""),"location":it.get("location",""),
                     "posted_date":str(it.get("postedAt",""))[:10],
                     "salary":sal or "Not listed",
                     "link":it.get("applyUrl") or it.get("link",""),
                     "jd_text":desc[:4000]})
    return jobs

def scrape_indeed():
    items = apify_run("valig~indeed-jobs-scraper",
                      {"title":"machine learning scientist OR applied scientist OR LLM engineer OR generative AI",
                       "location":"United States","country":"us","limit":INDEED_COUNT,"datePosted":"1"})
    jobs = []
    for it in items:
        desc = (it.get("description") or {}).get("text","") or ""
        if len(desc) < 100: continue
        sal = it.get("baseSalary") or {}
        lo,hi,unit = sal.get("min"),sal.get("max"),sal.get("unitOfWork","YEAR")
        sal_str = (f"${lo:,.0f}-${hi:,.0f}" if hi else f"${lo:,.0f}+") if lo and unit=="YEAR" \
                  else (f"${lo}-${hi}/hr" if lo else "Not listed")
        loc = it.get("location") or {}
        loc_str = f"{loc.get('city','')}, {loc.get('admin1Code','')}".strip(", ") or "US"
        jobs.append({"source":"Indeed","title":it.get("title",""),
                     "company":(it.get("employer") or {}).get("name",""),
                     "location":loc_str,"posted_date":str(it.get("datePublished",""))[:10],
                     "salary":sal_str,"link":it.get("url",""),"jd_text":desc[:4000]})
    return jobs

def scrape_boards():
    queries = [
        "machine learning scientist OR applied scientist generative AI LLM site:greenhouse.io 2026",
        "applied scientist LLM engineer multimodal site:lever.co 2026",
    ]
    jobs = []
    rag = f"{APIFY_BASE}/acts/apify~rag-web-browser/run-sync-get-dataset-items"
    for q in queries:
        try:
            r = requests.post(rag, json={"query":q,"maxResults":3,"outputFormats":["markdown"]},
                              params={"token":APIFY_API_TOKEN,"timeout":60,"memory":256}, timeout=90)
            if r.status_code != 200: continue
            for item in (r.json() if isinstance(r.json(),list) else []):
                md,url = item.get("markdown",""),item.get("url","")
                if len(md)<200: continue
                if not any(x in url for x in ["greenhouse","lever","wellfound","ashby","/jobs/","/careers/"]): continue
                tm = re.search(r'^#{1,2}\s+(.+)',md,re.M)
                title = tm.group(1).strip()[:120] if tm else "ML/AI Role"
                co = re.sub(r'(boards\.|\.greenhouse\.io|\.lever\.co)','',url.split("/")[2]).title()
                jobs.append({"source":"Greenhouse/Lever","title":title,"company":co,
                             "location":"See listing","posted_date":"Recent",
                             "salary":"Not listed","link":url,"jd_text":md[:4000]})
        except Exception as e:
            print(f"  ✗  {e}")
    print(f"  ✓  {len(jobs)} from boards")
    return jobs

def deduplicate(jobs):
    seen,out = set(),[]
    for j in jobs:
        key = (j["company"].lower()[:30], j["title"].lower()[:40])
        if key not in seen: seen.add(key); out.append(j)
    print(f"  ✓  {len(out)} unique (removed {len(jobs)-len(out)} dupes)")
    return out

# ── Batch Scoring ──────────────────────────────────────────────────────────────
def build_batch_prompt(batch):
    lines = [f"Score the following {len(batch)} job(s). Return JSON array with {len(batch)} objects.\n\n"]
    for i, job in enumerate(batch):
        lines.append(f"{'='*50}\nJOB INDEX : {i}\nTitle     : {job['title']}\n"
                     f"Company   : {job['company']}\nLocation  : {job['location']}\n"
                     f"Salary    : {job['salary']}\nSource    : {job['source']}\n\n"
                     f"JOB DESCRIPTION:\n{job['jd_text']}\n\n")
    lines.append("Return ONLY the JSON array.")
    return "".join(lines)

def score_batch(batch):
    def fallback(i,job):
        return {"job_index":i,"score":0,"tailor":"Unknown",
                "missing_keywords":"Scoring failed","why_it_fits":"Could not score",
                "jd_snapshot":(job.get("jd_text") or "")[:200],
                "company_type":"Unknown","inferred_yoe":"Unknown","top_role":False}
    headers = {"x-api-key":ANTHROPIC_API_KEY,"anthropic-version":"2023-06-01",
               "content-type":"application/json"}
    body = {"model":"claude-sonnet-4-20250514","max_tokens":320*len(batch),
            "system":SYSTEM_PROMPT,"messages":[{"role":"user","content":build_batch_prompt(batch)}]}
    for attempt in range(3):
        try:
            r = requests.post("https://api.anthropic.com/v1/messages",
                              headers=headers,json=body,timeout=120)
            if r.status_code == 200:
                raw = r.json()["content"][0]["text"].strip()
                raw = re.sub(r"^```(?:json)?\s*|\s*```$","",raw,flags=re.M).strip()
                results = json.loads(raw)
                if isinstance(results,list) and len(results)==len(batch): return results
                out = []
                for i,job in enumerate(batch):
                    matched = next((x for x in results if x.get("job_index")==i),None)
                    out.append(matched if matched else fallback(i,job))
                return out
            elif r.status_code in (429,529):
                wait=10*(attempt+1); print(f"    ⏳  Rate limit, waiting {wait}s..."); time.sleep(wait)
            else:
                print(f"    ✗  HTTP {r.status_code}"); break
        except Exception as e:
            print(f"    ✗  ({attempt+1}/3): {e}"); time.sleep(5)
    return [fallback(i,job) for i,job in enumerate(batch)]

def score_all(jobs, batch_size):
    total = math.ceil(len(jobs)/batch_size)
    print(f"  -> {len(jobs)} jobs | {total} API calls (saved {len(jobs)-total} vs one-by-one)")
    for b in range(total):
        start,end = b*batch_size, min((b+1)*batch_size,len(jobs))
        batch = jobs[start:end]
        print(f"\n  Batch {b+1}/{total}  (jobs {start+1}-{end})")
        for j in batch: print(f"      * {j['company'][:26]:26s}  {j['title'][:42]}")
        results = score_batch(batch)
        for job,sc in zip(batch,results):
            job["scoring"] = sc
            t = "GREEN" if sc["score"]>=85 else ("YELLOW" if sc["score"]>=70 else "RED")
            print(f"      [{sc['score']:3d}] {t}  {job['company'][:26]:26s}  {sc['tailor']}")
        if b < total-1: time.sleep(1.5)
    return jobs

# ── Excel Builder ──────────────────────────────────────────────────────────────
NAVY="0D1B2A"; BLUE="1565C0"; LTBLUE="BBDEFB"; GREEN="1B5E20"; LTGRN="C8E6C9"
ORANGE="E65100"; LTORN="FFE0B2"; RED="B71C1C"; LTRED="FFCDD2"
WHITE="FFFFFF"; GOLD="F57F17"; BC="B0BEC5"

def bdr():
    s=Side(style="thin",color=BC); return Border(left=s,right=s,top=s,bottom=s)
def fl(h): return PatternFill("solid",fgColor=h)
def fn(bold=False,sz=9,color="212121",name="Calibri"):
    return Font(name=name,bold=bold,size=sz,color=color)
def al(h="left",v="center",wrap=True):
    return Alignment(horizontal=h,vertical=v,wrap_text=wrap)
def sc_colors(s):
    return (LTGRN,GREEN) if s>=85 else (LTBLUE,BLUE) if s>=70 else (LTORN,ORANGE) if s>0 else (LTRED,RED)
def hrow(ws,row,hdrs,wids,bg=BLUE,fg=WHITE,ht=22):
    ws.row_dimensions[row].height=ht
    for ci,(h,w) in enumerate(zip(hdrs,wids),1):
        c=ws.cell(row=row,column=ci,value=h)
        c.font=fn(bold=True,sz=9,color=fg); c.fill=fl(bg)
        c.alignment=al("center",wrap=False); c.border=bdr()
        ws.column_dimensions[get_column_letter(ci)].width=w

def build_excel(jobs, outpath):
    jobs.sort(key=lambda x:(not x.get("scoring",{}).get("top_role",False),
                             -(x.get("scoring",{}).get("score") or 0)))
    wb = Workbook()
    ws=wb.active; ws.title="All Jobs"; ws.sheet_view.showGridLines=False
    ws.merge_cells("A1:R1")
    c=ws["A1"]
    c.value=f"ML Job Search Agent | Batch-Scored by Claude | {datetime.date.today()} | {len(jobs)} jobs"
    c.font=fn(bold=True,sz=11,color=WHITE); c.fill=fl(NAVY)
    c.alignment=al("center",wrap=False); ws.row_dimensions[1].height=28
    ws.merge_cells("A2:R2")
    leg=ws["A2"]
    leg.value="GREEN >=85 (no tailoring)   YELLOW 70-84 (light tailoring)   RED <70 (skip/strong tailoring)   * = Top roles"
    leg.font=fn(sz=8,color=WHITE); leg.fill=fl(BLUE)
    leg.alignment=al("center",wrap=False); ws.row_dimensions[2].height=14
    HDRS=["#","Top","Score","Fit","Tailor?","Company","Title","Location","Salary",
          "YOE","Co.Type","Posted","Source","Missing Keywords","Why It Fits","JD Must-Haves","Applied?","Link"]
    WIDS=[4,4,10,15,15,24,42,20,18,12,13,12,14,36,40,42,10,55]
    hrow(ws,3,HDRS,WIDS)
    top_c=0
    for ri,job in enumerate(jobs,4):
        sc=job.get("scoring",{}); score=sc.get("score",0) or 0
        tailor=sc.get("tailor","Unknown")
        is_top=sc.get("top_role",False) and top_c<10
        if is_top: top_c+=1
        bg,fg=sc_colors(score); ws.row_dimensions[ri].height=52
        vals=[ri-3,"*" if is_top else "",score,
              "Strong" if score>=85 else "Good" if score>=70 else "Weak" if score>0 else "Skip",
              tailor,job.get("company",""),job.get("title",""),job.get("location",""),
              job.get("salary","Not listed"),sc.get("inferred_yoe",""),sc.get("company_type",""),
              str(job.get("posted_date",""))[:10],job.get("source",""),
              sc.get("missing_keywords",""),sc.get("why_it_fits",""),sc.get("jd_snapshot",""),
              "No",job.get("link","")]
        CENTER={1,2,3,4,5,10,11,12,13,17}
        for ci,val in enumerate(vals,1):
            cell=ws.cell(row=ri,column=ci,value=val)
            cell.fill=fl(bg); cell.border=bdr()
            cell.alignment=al("center" if ci in CENTER else "left"); cell.font=fn(sz=9)
            if ci==1:  cell.font=fn(bold=True,sz=9,color=BLUE)
            elif ci==2 and is_top: cell.fill=fl(GOLD); cell.font=fn(bold=True,sz=10,color=WHITE)
            elif ci==3: cell.font=fn(bold=True,sz=11,color=fg)
            elif ci==5:
                tb,tf={"No":(LTGRN,GREEN),"Yes - light":(LTBLUE,BLUE),
                       "Yes - strong":(LTORN,ORANGE),"Skip":(LTRED,RED)}.get(tailor,(WHITE,"212121"))
                cell.fill=fl(tb); cell.font=fn(bold=True,sz=8,color=tf)
            elif ci==6: cell.font=fn(bold=True,sz=9)
            elif ci==7: cell.font=fn(bold=True,sz=9,color=NAVY)
            elif ci==18:
                cell.font=Font(name="Calibri",size=8,color=BLUE,underline="single")
                if val: cell.hyperlink=val
    ws.freeze_panes="A4"
    ws.auto_filter.ref=f"A3:{get_column_letter(len(HDRS))}3"

    # Top 10 sheet
    ws2=wb.create_sheet("Top 10 Apply Now"); ws2.sheet_view.showGridLines=False
    ws2.merge_cells("A1:H1")
    t=ws2["A1"]; t.value="TOP ROLES — Apply These First (Score >= 80)"
    t.font=fn(bold=True,sz=12,color=WHITE); t.fill=fl(GOLD)
    t.alignment=al("center",wrap=False); ws2.row_dimensions[1].height=28
    hrow(ws2,2,["Rank","Company","Title","Score","Tailor?","Gaps","Why It Fits","Link"],
         [6,24,42,10,14,40,44,55],bg=NAVY)
    top_jobs=[j for j in jobs if j.get("scoring",{}).get("top_role")][:10]
    for ri,job in enumerate(top_jobs,3):
        sc=job.get("scoring",{}); score=sc.get("score",0) or 0
        bg=LTGRN if score>=85 else LTBLUE; ws2.row_dimensions[ri].height=52
        row=[ri-2,job.get("company",""),job.get("title",""),score,sc.get("tailor",""),
             sc.get("missing_keywords",""),sc.get("why_it_fits",""),job.get("link","")]
        for ci,val in enumerate(row,1):
            cell=ws2.cell(row=ri,column=ci,value=val)
            cell.fill=fl(bg); cell.border=bdr(); cell.font=fn(sz=9)
            cell.alignment=al("center" if ci in {1,4,5} else "left")
            if ci==2: cell.font=fn(bold=True,sz=9)
            if ci==3: cell.font=fn(bold=True,sz=9,color=NAVY)
            if ci==4: cell.font=fn(bold=True,sz=11,color=GREEN)
            if ci==8:
                cell.font=Font(name="Calibri",size=8,color=BLUE,underline="single")
                if val: cell.hyperlink=val

    # Stats sheet
    ws4=wb.create_sheet("Stats"); ws4.sheet_view.showGridLines=False
    ws4.merge_cells("A1:C1")
    t4=ws4["A1"]; t4.value="Job Search Stats"
    t4.font=fn(bold=True,sz=13,color=WHITE); t4.fill=fl(NAVY)
    t4.alignment=al("center",wrap=False); ws4.row_dimensions[1].height=30
    scores=[j.get("scoring",{}).get("score",0) or 0 for j in jobs]
    by_src={}
    for j in jobs: s=j.get("source","Unknown"); by_src[s]=by_src.get(s,0)+1
    stat_rows=[
        ("Metric","Value","Notes"),
        ("Run Date",str(datetime.date.today()),""),
        ("Total Scored",len(jobs),"After dedup"),
        ("Batch Size",BATCH_SIZE,f"{math.ceil(len(jobs)/max(BATCH_SIZE,1))} total API calls"),
        ("Top Roles (>=80)",sum(1 for s in scores if s>=80),"Apply first"),
        ("Strong Fit (>=85)",sum(1 for s in scores if s>=85),"No tailoring"),
        ("Good Fit (70-84)",sum(1 for s in scores if 70<=s<85),"Light tailoring"),
        ("Weak Fit (<70)",sum(1 for s in scores if 0<s<70),"Strong tailoring"),
        ("Skipped",sum(1 for j in jobs if j.get("scoring",{}).get("tailor")=="Skip"),"Filtered"),
        ("Avg Score",f"{sum(scores)/max(len(scores),1):.1f}","All scored"),
        ("LinkedIn",by_src.get("LinkedIn",0),"curious_coder/linkedin-jobs-scraper"),
        ("Indeed",by_src.get("Indeed",0),"valig/indeed-jobs-scraper"),
        ("Greenhouse/Lever",by_src.get("Greenhouse/Lever",0),"apify/rag-web-browser"),
    ]
    for ri,row in enumerate(stat_rows,2):
        ws4.row_dimensions[ri].height=22
        for ci,val in enumerate(row,1):
            cell=ws4.cell(row=ri,column=ci,value=val)
            cell.border=bdr(); cell.alignment=al("center" if ci==2 else "left",wrap=False)
            if ri==2:
                cell.font=fn(bold=True,sz=10,color=WHITE); cell.fill=fl(BLUE)
            else:
                cell.fill=fl(LTBLUE if ri%2==0 else WHITE); cell.font=fn(bold=(ci==1),sz=10)
    ws4.column_dimensions["A"].width=30; ws4.column_dimensions["B"].width=18
    ws4.column_dimensions["C"].width=42

    Path(outpath).parent.mkdir(parents=True, exist_ok=True)
    wb.save(outpath)
    print(f"\n  Excel saved -> {outpath}")


# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--batch-size", type=int, default=BATCH_SIZE)
    parser.add_argument("--max-jobs",   type=int, default=MAX_JOBS)
    parser.add_argument("--output-dir", type=str, default="output")
    args = parser.parse_args()

    print("\n" + "="*68)
    print("  ML JOB SEARCH AGENT  —  Batch Scoring Mode")
    print("="*68)

    if not ANTHROPIC_API_KEY: print("ERROR: Set ANTHROPIC_API_KEY in .env"); sys.exit(1)
    if not APIFY_API_TOKEN:   print("ERROR: Set APIFY_API_TOKEN in .env");   sys.exit(1)

    print("\n-- STEP 1: Crawl --")
    jobs  = scrape_linkedin()
    jobs += scrape_indeed()
    jobs += scrape_boards()
    print(f"  Raw total: {len(jobs)}")

    print("\n-- STEP 2: Deduplicate --")
    jobs = deduplicate(jobs)[:args.max_jobs]

    print(f"\n-- STEP 3: Batch Score --")
    jobs = score_all(jobs, batch_size=args.batch_size)

    print("\n-- STEP 4: Build Excel --")
    date_str = datetime.date.today().strftime("%Y-%m-%d")
    outpath  = f"{args.output_dir}/ML_Jobs_{date_str}.xlsx"
    build_excel(jobs, outpath)

    top10 = sorted(jobs, key=lambda x:-(x.get("scoring",{}).get("score",0) or 0))[:10]
    print("\n" + "="*68)
    print("  TOP 10 — Apply These First")
    print("="*68)
    for i,job in enumerate(top10,1):
        sc=job.get("scoring",{})
        print(f"  {i:2d}. [{sc.get('score',0):3d}]  {job['company'][:22]:22s}  {job['title'][:38]}")
        print(f"        -> {sc.get('why_it_fits','')[:74]}")
    print("="*68+"\n")

if __name__=="__main__":
    main()
