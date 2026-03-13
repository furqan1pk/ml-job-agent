"""
config.py — Edit this to customize for your profile.
agent.py stays untouched.
"""

# ── Search Settings ────────────────────────────────────────────────────────────
BATCH_SIZE     = 8     # JDs per Claude API call (sweet spot: 6-10)
LINKEDIN_COUNT = 25    # Max jobs from LinkedIn
INDEED_COUNT   = 20    # Max jobs from Indeed
MAX_JOBS       = 50    # Hard cap before scoring
DAYS_BACK      = 1     # Only jobs posted in last N days

LINKEDIN_URL = (
    "https://www.linkedin.com/jobs/search/"
    "?keywords=machine+learning+scientist+OR+applied+scientist+OR+"
    "LLM+engineer+OR+generative+AI+engineer+OR+research+scientist+ML"
    "&location=United+States"
    "&f_TPR=r86400"
    "&f_E=3%2C4"
    "&sortBy=DD"
)

# ── Your Resume ────────────────────────────────────────────────────────────────
RESUME_TEXT = """
FURQAN ARSHAD | furqaan.arshad@gmail.com | linkedin.com/in/furqaanarshad

EXPERIENCE
Machine Learning Scientist II — Wayfair LLC, MA (Oct 2024-Present)
- Re-architected GenAI product-tag validation: 96% cost reduction ($288K saved/1M products). Won hackathon.
- GenAI image-eval pipeline: +6% accuracy, 70% inference cost reduction via 50-image batching.
- Productionized image representation checker: +~10% precision, ~40% offshore cost savings, LLMaaJ eval.
- FastAPI migration, Kafka->BigQuery logging, Arize dashboards.

Machine Learning Scientist — Moxon Neurorobotics Lab, UC Davis (Jul 2023-Sep 2024)
- Python neural data pipelines: preprocessing, feature extraction, PCA, PSTH, 100+ recording conditions.

Graduate Student Researcher — UC Davis (Sep 2022-Jun 2023)
- High-throughput signal processing pipeline -> 99% experiment validation accuracy.

Research Scientist — Facebook Innovation Lab, Lahore (Oct 2019-Aug 2021)
- Multimodal ML: wearable + context signals for health prediction.
- LSTM migraine forecasting: 86% accuracy, 24-hour horizon.

EDUCATION
MS CS — UC Davis (GPA 3.88/4.0)
MS CS — LUMS | BS EE — UMT

SKILLS
LLMs, GenAI, Multimodal, RAG, Agents, Diffusion/Foundation Models,
Computer Vision, NLP, Fine-tuning, Prompt Optimization, Inference Optimization,
LLMaaJ, PyTorch, TensorFlow, FastAPI, Kafka, BigQuery, Docker, Google Cloud, Arize, Python, SQL
"""

# ── Scoring Rubric ─────────────────────────────────────────────────────────────
SCORING_RUBRIC = {
    "title_scope_fit":        30,
    "skill_overlap":          25,
    "seniority_fit":          20,
    "ms_research_alignment":  10,
    "production_impact":      10,
    "location_remote":         5,
}

# ── Tailoring thresholds ──────────────────────────────────────────────────────
TAILOR_THRESHOLDS = {
    "no_tailor":    85,
    "light_tailor": 70,
}
