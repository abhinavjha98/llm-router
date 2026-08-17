#!/usr/bin/env python3
"""
UK Visa Sponsorship Job Tracker — Aug 10-17, 2026
Abhinav Jha | AI Solution Engineer Lead | ML Architect | LLM Systems Specialist
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Colour palette ──────────────────────────────────────────────────────────
HDR_FILL    = PatternFill("solid", fgColor="1F4E79")
GREEN_FILL  = PatternFill("solid", fgColor="C6EFCE")   # CONFIRMED
BLUE_FILL   = PatternFill("solid", fgColor="D9E1F2")   # LIKELY
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")   # CHECK JD
ORANGE_FILL = PatternFill("solid", fgColor="FFD7AA")   # Needs Account
RED_FILL    = PatternFill("solid", fgColor="FFC7CE")   # Excluded
GREY_ALT    = PatternFill("solid", fgColor="F5F5F5")

HDR_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="Calibri", size=9)
BOLD_FONT = Font(name="Calibri", bold=True, size=9)
LINK_FONT = Font(name="Calibri", color="0563C1", underline="single", size=8)
TITLE_FONT= Font(name="Calibri", bold=True, size=14, color="1F4E79")

BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)
WRAP   = Alignment(wrap_text=True, vertical="center")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ─── Column definitions ───────────────────────────────────────────────────────
HEADERS = [
    "#",
    "Job Title",
    "Company",
    "Location",
    "Posted Date",
    "Salary",
    "Sponsorship Status",
    "Source / Platform",
    "Resume Match Rating",
    "Full Apply URL",
    "Key Skills Match",
    "Resume Rating Notes",
    "Job Notes / Warnings",
]
COL_WIDTHS = [4, 38, 28, 20, 13, 18, 20, 14, 16, 60, 42, 50, 40]

# ─── Abhinav's profile summary (for rating logic) ────────────────────────────
ABHINAV = {
    "name": "Abhinav Jha",
    "title": "AI Solution Engineer Lead | ML Architect | LLM Systems Specialist",
    "location": "Bradford, UK",
    "visa": "Skilled Worker Visa (valid to 2029)",
    "experience_yrs": 8,
    "skills": [
        "LLM", "RAG", "LangChain", "LangGraph", "Azure OpenAI", "FAISS",
        "Multi-Agent AI", "LLM Evaluation", "LLM-as-a-Judge", "Semantic Search",
        "Python", "PyTorch", "TensorFlow", "Django", "Flask", "Docker",
        "CI/CD", "MLOps", "GDPR-compliant AI", "Computer Vision", "NLP",
        "Agentic AI", "Prompt Engineering", "Vector Databases",
    ],
    "domains": ["healthcare", "legal-tech", "fashion-tech", "cybersecurity", "SaaS"],
    "current_role": "AI Solution Engineer Lead, MedBrief UK (Jun 2024–Present)",
    "award": "Best Employee of the Year 2025",
    "education": "MSc Data Science & Analytics, University of Leeds (2022-23)",
}

# ─── Jobs Aug 10-17, 2026 ────────────────────────────────────────────────────
JOBS_AUG10_17 = [
    {
        "title": "Senior AI Engineer – Agentic & Generative AI",
        "company": "The Portfolio Group (on behalf of international SaaS client)",
        "location": "Manchester (Office-based)",
        "posted": "13 Aug 2026",
        "salary": "Not disclosed",
        "status": "LIKELY",
        "source": "Indeed",
        "match_rating": "★★★★★  98 / 100",
        "url": "https://to.indeed.com/aajdkrtxtr6x",
        "skills": "LangGraph ✓ | LangChain ✓ | Azure OpenAI ✓ | Azure AI Foundry ✓ | Agentic AI ✓ | RAG ✓ | LLM eval ✓ | Multi-agent ✓ | Python ✓",
        "rating_notes": (
            "PERFECT MATCH. Every required skill maps directly to Abhinav's toolkit: "
            "LangGraph (listed in resume), LangChain (core skill), Azure OpenAI (daily use at MedBrief), "
            "Agentic AI + Multi-agent pipelines (key expertise), RAG + LLM evaluation (speciality). "
            "8 yrs experience exceeds the seniority ask. SaaS domain aligns with past work."
        ),
        "notes": "Recruitment agency post — ask The Portfolio Group directly whether end-client holds UK sponsor licence. Apply ASAP.",
    },
    {
        "title": "Head of AI",
        "company": "The Portfolio Group (on behalf of subscription services company)",
        "location": "Manchester (Office-based)",
        "posted": "13 Aug 2026",
        "salary": "£90,000 + benefits",
        "status": "LIKELY",
        "source": "Indeed",
        "match_rating": "★★★★★  95 / 100",
        "url": "https://to.indeed.com/aafpvn8zmfrk",
        "skills": "RAG ✓ | Semantic search ✓ | LLM/GenAI ✓ | Azure/AWS/GCP ✓ | Python ✓ | PyTorch/TF ✓ | NLP ✓ | ML prod. ✓ | Leadership ✓",
        "rating_notes": (
            "EXCELLENT MATCH. Reports to CEO — Abhinav's current Lead role at MedBrief directly mirrors this. "
            "Salary £90k is well above the £54,700 SW visa going rate. "
            "RAG + semantic search + text embeddings = Abhinav's speciality with FAISS. "
            "Slight gap: no explicit mention of fashion-tech/subscription domain but transferable leadership + AI strategy fits."
        ),
        "notes": "High-impact leadership role. Salary confirms company can sponsor. Confirm end-client sponsor status via agency.",
    },
    {
        "title": "Senior MLOps Engineer – Edge",
        "company": "Hudl",
        "location": "London (Hybrid / Remote UK)",
        "posted": "17 Aug 2026",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Indeed",
        "match_rating": "★★★★☆  78 / 100",
        "url": "https://to.indeed.com/aa6j78f8w46c",
        "skills": "MLOps ✓ | CI/CD ✓ | Docker ✓ | Python ✓ | TensorRT ~ | NVIDIA Jetson ~ | Edge inference ~ | IaC ~ | Linux ✓",
        "rating_notes": (
            "GOOD MATCH on MLOps/DevOps side. Abhinav has CI/CD, Docker, Python, MLOps in resume. "
            "Gap: role is hardware/edge-AI focused (TensorRT, NVIDIA Jetson, edge deployment) — not Abhinav's primary domain. "
            "Strength: Hudl is CONFIRMED Skilled Worker visa sponsor. "
            "Recommend applying but highlighting MLOps pipeline and production deployment experience."
        ),
        "notes": "CONFIRMED SPONSOR (Hudl UK Ltd). Edge AI focus is a stretch — tailor CV to emphasise MLOps/CI/CD over LLM work.",
    },
    {
        "title": "AI/ML-NLP-MLOps Engineer",
        "company": "w3global",
        "location": "Sheffield",
        "posted": "11 Aug 2026",
        "salary": "Not disclosed (contract)",
        "status": "CHECK JD",
        "source": "Indeed",
        "match_rating": "★★★★☆  84 / 100",
        "url": "https://to.indeed.com/aazlm4k8k2h2",
        "skills": "LLM ✓ | MLOps ✓ | Python ✓ | Agentic AI ✓ | Prompt engineering ✓ | LangSmith ✓ | Java/Spring Boot ~ | Kubernetes ✓ | AWS/GCP/Azure ✓",
        "rating_notes": (
            "STRONG MATCH on AI/NLP side. Prompt engineering, LLM agentic workflows, MLOps, Python are all Abhinav's strengths. "
            "Gap: Java/Spring Boot listed as mandatory — Abhinav's stack is Python-first (Django/Flask). "
            "NLP and MLOps skills align well. Fixed-term contract — confirm sponsor intent and duration before applying."
        ),
        "notes": "Fixed term contract (not permanent). Confirm w3global holds UK sponsor licence. Java Spring Boot is a gap — address in cover letter.",
    },
    {
        "title": "Gen AI Engineer",
        "company": "Capgemini",
        "location": "London",
        "posted": "Recent (verify exact date)",
        "salary": "~£85,000–£150,000 (market est.)",
        "status": "CONFIRMED",
        "source": "Hunt UK Visa Sponsors / Google",
        "match_rating": "★★★★☆  88 / 100",
        "url": "https://huntukvisasponsors.com/job/gen-ai-engineer-at-capgemini-2i3neaadmxgy",
        "skills": "GenAI pipelines ✓ | Azure OpenAI ✓ | Anthropic APIs ✓ | RAG ✓ | FAISS ✓ | Pinecone ~ | Azure AI Search ✓ | Python ✓ | LLMs ✓",
        "rating_notes": (
            "EXCELLENT MATCH technically. Abhinav's LLM/RAG/FAISS/Azure OpenAI skills match perfectly. "
            "Gap: role prefers 8+ yrs specifically in financial services (banking/insurance/fintech) — Abhinav's 8 yrs spans healthcare/legal/SaaS. "
            "Legal-tech experience (regulatory AI) is transferable to compliance automation use case. "
            "Capgemini is A-rated UK sponsor — strongest confirmed sponsor in this list."
        ),
        "notes": "CONFIRMED A-rated UK sponsor. Check exact post date. Financial services domain is preferred not required — legal-tech background bridges the gap.",
    },
    {
        "title": "AI Consultant – LLM / RAG Specialist",
        "company": "Undisclosed client (via Reed.co.uk)",
        "location": "Sheffield",
        "posted": "~10–11 Aug 2026 (posted ~1 week ago)",
        "salary": "Not disclosed",
        "status": "CHECK JD",
        "source": "Reed.co.uk",
        "match_rating": "★★★★★  90 / 100",
        "url": "https://www.reed.co.uk/jobs/ai-consultant/57208990",
        "skills": "Vector databases ✓ | Embeddings ✓ | RAG ✓ | LLM orchestration ✓ | Semantic search ✓",
        "rating_notes": (
            "HIGH MATCH — RAG, vector databases, embeddings, and LLM orchestration are Abhinav's core specialism at MedBrief. "
            "Full JD not retrievable but keywords are perfect match. "
            "Consultant title suits 8 yrs of cross-domain AI delivery experience. "
            "Must check Reed listing directly for sponsorship status and salary."
        ),
        "notes": "Visit reed.co.uk/jobs/ai-consultant/57208990 for full JD. Confirm sponsorship availability with employer before applying.",
    },
    {
        "title": "Machine Learning & AI Engineer (LLMs & Generative AI)",
        "company": "Get Swarms Limited",
        "location": "Remote (UK)",
        "posted": "11 Aug 2026",
        "salary": "Not disclosed",
        "status": "CHECK JD",
        "source": "Gov.uk – FindAJob (DWP)",
        "match_rating": "★★★★☆  86 / 100",
        "url": "https://findajob.dwp.gov.uk/details/16978629",
        "skills": "LLMs ✓ | Generative AI ✓ | Production ML deployment ✓ | NLP ✓ | Python ✓",
        "rating_notes": (
            "STRONG MATCH. LLMs + GenAI + production deployment = Abhinav's daily work at MedBrief. "
            "Remote-only — very convenient from Bradford. "
            "Permanent role is a positive. Gap: company is small/unknown; sponsorship not confirmed. "
            "Posted on official Gov.uk job board which tends to list legitimate employers."
        ),
        "notes": "Fully remote, permanent. Posted on official UK Gov FindAJob portal. Email/call employer to confirm Skilled Worker visa sponsorship before applying.",
    },
    {
        "title": "Data Scientist",
        "company": "Link Scheme Ltd (LINK ATM Network – UK not-for-profit)",
        "location": "Harrogate, North Yorkshire (Hybrid – 1 day/wk office)",
        "posted": "11 Aug 2026",
        "salary": "£39,000–£49,000",
        "status": "CHECK JD",
        "source": "Indeed",
        "match_rating": "★★★☆☆  62 / 100",
        "url": "https://to.indeed.com/aahjsknnbmx4",
        "skills": "Python ✓ | Statistical ML ✓ | SQL ✓ | Data visualisation ✓ | ArcGIS ~ | Spatial analytics ~",
        "rating_notes": (
            "PARTIAL MATCH. Abhinav is significantly over-qualified for this junior/mid data science role. "
            "Skills match (Python, ML, SQL) but the work is traditional data analysis + GIS — not LLM/GenAI territory. "
            "⚠️ SALARY WARNING: £39k–£49k. Minimum for SW visa is £41,700 and going rate for SOC 2134 is £54,700. "
            "Starting salary of £39k is BELOW threshold — must negotiate £41,700+ before applying. "
            "Harrogate is 45 min from Bradford — commute feasible. Application form asks about visa sponsorship need."
        ),
        "notes": "⚠️ Apply only if agreed salary ≥ £41,700. Confirm sponsorship before investing time. Role is below Abhinav's seniority level.",
    },
]

# ─── History extras (outside Aug 10-17 but confirmed sponsorship) ─────────────
JOBS_HISTORY_EXTRA = [
    {
        "title": "AI Agent & Machine Learning Engineer",
        "company": "Investigo (recruiting for client)",
        "location": "United Kingdom (Remote)",
        "posted": "17 Jul 2026",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Jaabz",
        "match_rating": "★★★★☆  88 / 100",
        "url": "https://jaabz.com/jobs/249859-artificial-intelligence-engineer",
        "skills": "AI agents ✓ | LLM frameworks ✓ | Agentic workflows ✓ | Python ✓ | Production ML ✓",
        "rating_notes": "Jaabz specialist visa board = confirmed sponsorship on all listings. LLM/agentic skills are Abhinav's speciality. Posted July — worth applying as likely still open.",
        "notes": "Outside Aug 10-17 window but still active. Jaabz = confirmed sponsor. Apply.",
    },
    {
        "title": "AI Engineer – Agentic Workflows, LLM, LangGraph",
        "company": "Opus Recruitment Solutions (EdTech AI platform)",
        "location": "United Kingdom (Remote)",
        "posted": "19 May 2026",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Jaabz",
        "match_rating": "★★★★★  96 / 100",
        "url": "https://jaabz.com/jobs/216074-artificial-intelligence-engineer",
        "skills": "LangGraph ✓ | LangChain ✓ | LangSmith ✓ | Multi-agent (22-agent platform) ✓ | Prompt engineering ✓ | Tool-calling ✓",
        "rating_notes": "NEAR PERFECT MATCH — 22-agent LangGraph platform exactly mirrors Abhinav's multi-agent AI expertise. All skills confirmed in Abhinav's profile. May post — check if still open.",
        "notes": "Posted May — confirm vacancy still open. Jaabz = confirmed sponsorship. EdTech domain (new to Abhinav but tech skills are exact match).",
    },
    {
        "title": "Senior ML Engineer – Fintech",
        "company": "Undisclosed (via Passion Project recruiter — UK sponsor confirmed)",
        "location": "London",
        "posted": "2026 (date TBC)",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Google / Passion Project",
        "match_rating": "★★★★☆  80 / 100",
        "url": "https://www.passion-project.co.uk/jobs/269702",
        "skills": "ML ✓ | Python ✓ | Fintech domain ~ | Production ML ✓",
        "rating_notes": "Recruiter lists as UK sponsor-confirmed. ML skills align. Fintech is not Abhinav's primary domain but legal-tech/regulatory AI is transferable. Check full JD on site.",
        "notes": "Confirm posting date and full JD. Contact recruiter at Passion Project to verify current status.",
    },
]

# ─── Helpers ──────────────────────────────────────────────────────────────────
def status_fill(status):
    return {
        "CONFIRMED":     GREEN_FILL,
        "LIKELY":        BLUE_FILL,
        "CHECK JD":      YELLOW_FILL,
        "NEEDS ACCOUNT": ORANGE_FILL,
        "EXCLUDED":      RED_FILL,
    }.get(status, GREY_ALT)

def add_title_banner(ws, title_text):
    ws.merge_cells("A1:M1")
    cell = ws["A1"]
    cell.value = title_text
    cell.font = TITLE_FONT
    cell.fill = PatternFill("solid", fgColor="EBF3FB")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = Border(bottom=Side(style="medium", color="1F4E79"))
    ws.row_dimensions[1].height = 34

def add_candidate_row(ws, row_num):
    ws.merge_cells(f"A{row_num}:M{row_num}")
    c = ws.cell(row=row_num, column=1,
        value=("Candidate: Abhinav Jha  |  AI Solution Engineer Lead | ML Architect | LLM Systems Specialist  |  "
               "Bradford, UK  |  Skilled Worker Visa valid 2029  |  8+ yrs: LLM/RAG/LangChain/LangGraph/Azure OpenAI/"
               "FAISS/Multi-Agent AI/MLOps/Python/PyTorch/TF/NLP/Computer Vision  |  "
               "Award: Best Employee of the Year 2025 @ MedBrief UK  |  "
               "MSc Data Science & Analytics, University of Leeds"))
    c.font = Font(name="Calibri", italic=True, size=8, color="444444")
    c.fill = PatternFill("solid", fgColor="F0F4FA")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row_num].height = 28

def add_header_row(ws, row_num):
    for c, (h, w) in enumerate(zip(HEADERS, COL_WIDTHS), 1):
        cell = ws.cell(row=row_num, column=c, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = CENTER
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[row_num].height = 30

def write_job_row(ws, row_num, idx, job):
    fill = status_fill(job["status"])
    values = [
        idx,
        job["title"],
        job["company"],
        job["location"],
        job["posted"],
        job["salary"],
        job["status"],
        job["source"],
        job["match_rating"],
        job["url"],          # column 10 — full URL as plain text + hyperlink
        job["skills"],
        job["rating_notes"],
        job["notes"],
    ]
    for c_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=c_idx, value=val)
        cell.fill  = fill
        cell.border = BORDER
        cell.alignment = WRAP

        if c_idx == 10:  # URL column — show full URL AND make it clickable
            cell.font = LINK_FONT
            cell.hyperlink = val   # clicking the URL opens it
            cell.value = val       # full URL visible as text
        elif c_idx == 7:  # Status
            cell.font = BOLD_FONT
            cell.alignment = CENTER
        elif c_idx in (1, 8):
            cell.font = BODY_FONT
            cell.alignment = CENTER
        elif c_idx == 9:  # Rating
            cell.font = BOLD_FONT
            cell.alignment = CENTER
        else:
            cell.font = BODY_FONT
    ws.row_dimensions[row_num].height = 62

def add_legend(ws, start_row):
    legends = [
        ("✅  CONFIRMED",    GREEN_FILL,  "Company is a registered UK Skilled Worker Visa sponsor"),
        ("🔵  LIKELY",       BLUE_FILL,   "Strong indicator of sponsorship — confirm with employer/agency"),
        ("🟡  CHECK JD",     YELLOW_FILL, "Sponsorship status unconfirmed — check job description or contact employer"),
        ("🟠  NEEDS ACCOUNT",ORANGE_FILL, "Platform requires account creation — waiting for user to register"),
    ]
    r = start_row
    ws.merge_cells(f"A{r}:M{r}")
    lh = ws.cell(row=r, column=1, value="LEGEND — Sponsorship Status Colour Codes")
    lh.font = BOLD_FONT
    lh.fill = PatternFill("solid", fgColor="DDDDDD")
    lh.alignment = Alignment(indent=1, vertical="center")
    ws.row_dimensions[r].height = 18
    r += 1
    for lbl, lfill, ldesc in legends:
        ws.merge_cells(f"A{r}:C{r}")
        lc = ws.cell(row=r, column=1, value=f"  {lbl}")
        lc.fill = lfill
        lc.font = BOLD_FONT
        lc.alignment = Alignment(vertical="center")
        ws.merge_cells(f"D{r}:M{r}")
        dc = ws.cell(row=r, column=4, value=ldesc)
        dc.fill = lfill
        dc.font = BODY_FONT
        dc.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 18
        r += 1
    return r

# ─── Build workbook ───────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 1 — Aug 10-17 Main
# ════════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "Aug 10-17 (Main)"
ws1.sheet_view.showGridLines = False

add_title_banner(ws1, "🇬🇧  UK Visa Sponsorship Jobs — Aug 10–17, 2026  |  Searched: Indeed · Google · Reed · LinkedIn · Glassdoor · Jaabz · Gov.uk · Hunt UK Sponsors · IT Jobs Watch")
add_candidate_row(ws1, 2)
add_header_row(ws1, 3)

for i, job in enumerate(JOBS_AUG10_17, 1):
    write_job_row(ws1, 3 + i, i, job)

# Stats row
sr = 3 + len(JOBS_AUG10_17) + 2
ws1.merge_cells(f"A{sr}:M{sr}")
ws1.cell(row=sr, column=1,
    value=(f"TOTAL JOBS (Aug 10-17): {len(JOBS_AUG10_17)}   |   "
           f"✅ CONFIRMED sponsor: {sum(1 for j in JOBS_AUG10_17 if j['status']=='CONFIRMED')}   |   "
           f"🔵 LIKELY: {sum(1 for j in JOBS_AUG10_17 if j['status']=='LIKELY')}   |   "
           f"🟡 CHECK JD: {sum(1 for j in JOBS_AUG10_17 if j['status']=='CHECK JD')}   |   "
           f"Top match: Senior AI Engineer – Agentic & GenAI (98/100)   |   "
           f"Generated: 17 Aug 2026")
).font = Font(name="Calibri", bold=True, size=9, color="1F4E79")
ws1.row_dimensions[sr].height = 18

add_legend(ws1, sr + 2)

ws1.freeze_panes = "B4"
ws1.auto_filter.ref = f"A3:M{3 + len(JOBS_AUG10_17)}"

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 2 — All Jobs History
# ════════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("All Jobs History")
ws2.sheet_view.showGridLines = False
add_title_banner(ws2, "📋  All Jobs History — UK Visa Sponsorship AI/ML Roles (All dates)")
add_candidate_row(ws2, 2)
add_header_row(ws2, 3)

ALL_JOBS = JOBS_AUG10_17 + JOBS_HISTORY_EXTRA
for i, job in enumerate(ALL_JOBS, 1):
    write_job_row(ws2, 3 + i, i, job)

ws2.freeze_panes = "B4"
ws2.auto_filter.ref = f"A3:M{3 + len(ALL_JOBS)}"
for c, w in enumerate(COL_WIDTHS, 1):
    ws2.column_dimensions[get_column_letter(c)].width = w

sr2 = 3 + len(ALL_JOBS) + 2
ws2.merge_cells(f"A{sr2}:M{sr2}")
ws2.cell(row=sr2, column=1,
    value=f"TOTAL ALL HISTORY: {len(ALL_JOBS)} jobs   |   Confirmed: {sum(1 for j in ALL_JOBS if j['status']=='CONFIRMED')}   |   Likely: {sum(1 for j in ALL_JOBS if j['status']=='LIKELY')}   |   Check JD: {sum(1 for j in ALL_JOBS if j['status']=='CHECK JD')}"
).font = Font(name="Calibri", bold=True, size=9, color="1F4E79")
ws2.row_dimensions[sr2].height = 18
add_legend(ws2, sr2 + 2)

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 3 — Resume Ratings Summary
# ════════════════════════════════════════════════════════════════════════════════
ws_rr = wb.create_sheet("Resume Ratings")
ws_rr.sheet_view.showGridLines = False
add_title_banner(ws_rr, "🎯  Abhinav Jha — Resume Match Ratings  |  AI Solution Engineer Lead | ML Architect | LLM Specialist")

# Profile summary box
ws_rr.merge_cells("A2:M2")
prof = ws_rr.cell(row=2, column=1,
    value="CANDIDATE PROFILE SUMMARY — Abhinav Jha | Bradford, UK | Skilled Worker Visa (valid 2029) | 8+ yrs exp")
prof.font = BOLD_FONT
prof.fill = PatternFill("solid", fgColor="1F4E79")
prof.alignment = Alignment(horizontal="left", indent=1, vertical="center")
prof.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
ws_rr.row_dimensions[2].height = 22

profile_rows = [
    ("Current Role", "AI Solution Engineer Lead, MedBrief UK (Jun 2024–Present)  |  Best Employee of the Year 2025"),
    ("Past Roles", "Lead Developer/Data Scientist @ Angel Commerce Ltd  |  Data Scientist/ML Engineer @ Intechhub Solutions"),
    ("Education", "MSc Data Science & Analytics, University of Leeds (2022-23)"),
    ("Core AI/ML Skills", "LLM · RAG · LangChain · LangGraph · Azure OpenAI · FAISS · Multi-Agent AI · LLM-as-a-Judge · Semantic Search · Agentic AI · Prompt Engineering"),
    ("Engineering Skills", "Python · PyTorch · TensorFlow · Django · Flask · Docker · CI/CD · MLOps · Kubernetes · Git · REST APIs"),
    ("Domains", "Healthcare AI · Legal-Tech · Fashion-Tech · Cybersecurity · SaaS · GDPR-compliant AI · Computer Vision · NLP"),
    ("Strengths for Sponsorship", "Already on Skilled Worker Visa (2029) — employer needs Cert of Sponsorship only (no new visa application). Lower burden on employer."),
]
for pr_idx, (k, v) in enumerate(profile_rows, 3):
    ws_rr.merge_cells(f"A{pr_idx}:B{pr_idx}")
    lc = ws_rr.cell(row=pr_idx, column=1, value=k)
    lc.font = BOLD_FONT
    lc.fill = PatternFill("solid", fgColor="EBF3FB")
    lc.border = BORDER
    lc.alignment = Alignment(vertical="center", indent=1)
    ws_rr.merge_cells(f"C{pr_idx}:M{pr_idx}")
    vc = ws_rr.cell(row=pr_idx, column=3, value=v)
    vc.font = BODY_FONT
    vc.fill = PatternFill("solid", fgColor="F9FBFF")
    vc.border = BORDER
    vc.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    ws_rr.row_dimensions[pr_idx].height = 22

# Ratings table header
rr_hdr_row = len(profile_rows) + 4
rr_headers = ["#", "Job Title", "Company", "Rating Score", "Stars", "Strengths", "Gaps / Risks", "Verdict"]
rr_widths   = [4,    42,          30,         14,             10,       50,           40,              30]
for c, (h, w) in enumerate(zip(rr_headers, rr_widths), 1):
    cell = ws_rr.cell(row=rr_hdr_row, column=c, value=h)
    cell.font = HDR_FONT
    cell.fill = HDR_FILL
    cell.alignment = CENTER
    cell.border = BORDER
    ws_rr.column_dimensions[get_column_letter(c)].width = w
ws_rr.row_dimensions[rr_hdr_row].height = 28

ratings_data = [
    {
        "title": "Senior AI Engineer – Agentic & GenAI",
        "company": "The Portfolio Group / SaaS client",
        "score": "98 / 100",
        "stars": "★★★★★",
        "strengths": "LangGraph, LangChain, Azure OpenAI, Agentic AI, RAG, LLM eval — ALL in resume. 8 yrs exp matches seniority. SaaS domain aligns.",
        "gaps": "End-client identity unknown. Confirm agency can confirm sponsor status. No salary listed.",
        "verdict": "APPLY IMMEDIATELY — Best fit in the entire list",
    },
    {
        "title": "Head of AI",
        "company": "The Portfolio Group / subscription company",
        "score": "95 / 100",
        "stars": "★★★★★",
        "strengths": "Strategic AI leadership matches current Lead role. RAG + semantic search + LLM/GenAI + Python/PyTorch/TF = exact match. £90k salary.",
        "gaps": "Subscription/content domain is new but non-technical. Need to confirm end-client is registered UK sponsor.",
        "verdict": "APPLY — Strong leadership + technical fit. Salary confirms visa viability.",
    },
    {
        "title": "Gen AI Engineer",
        "company": "Capgemini",
        "score": "88 / 100",
        "stars": "★★★★☆",
        "strengths": "LLMs/Azure OpenAI/RAG/FAISS/Anthropic APIs all in resume. Capgemini A-rated sponsor. Legal-tech AI relevant to compliance use case.",
        "gaps": "Financial services domain preferred (banking/insurance). Abhinav's background is healthcare/legal not FinServ.",
        "verdict": "APPLY — Strong tech match + confirmed sponsor. Frame legal-tech as regulatory AI experience.",
    },
    {
        "title": "AI Consultant – LLM/RAG",
        "company": "Undisclosed via Reed.co.uk",
        "score": "90 / 100",
        "stars": "★★★★★",
        "strengths": "RAG, vector DB, embeddings, LLM orchestration = Abhinav's daily specialism at MedBrief. Consultant level suits 8 yrs exp.",
        "gaps": "Full JD unavailable (Reed blocked). Sponsorship status unconfirmed. Must check reed.co.uk directly.",
        "verdict": "APPLY if sponsor confirmed — Perfect skills match.",
    },
    {
        "title": "ML & AI Engineer (LLMs & GenAI)",
        "company": "Get Swarms Limited",
        "score": "86 / 100",
        "stars": "★★★★☆",
        "strengths": "LLMs + GenAI + production deployment = core of Abhinav's MedBrief work. Remote from Bradford. Permanent role.",
        "gaps": "Small/unknown company — sponsorship not confirmed. Must contact employer directly.",
        "verdict": "APPLY after confirming sponsor status — Remote + permanent is ideal.",
    },
    {
        "title": "AI/ML-NLP-MLOps Engineer",
        "company": "w3global",
        "score": "84 / 100",
        "stars": "★★★★☆",
        "strengths": "LLM, MLOps, Python, Agentic AI, Prompt Engineering are all core skills. Kubernetes + CI/CD match.",
        "gaps": "Java/Spring Boot listed mandatory — Abhinav is Python-first. Fixed-term contract, not permanent. Sponsorship unconfirmed.",
        "verdict": "APPLY but address Java gap in cover letter. Confirm sponsor + contract length.",
    },
    {
        "title": "Senior MLOps Engineer – Edge",
        "company": "Hudl",
        "score": "78 / 100",
        "stars": "★★★★☆",
        "strengths": "MLOps, CI/CD, Docker, Python confirmed in resume. CONFIRMED visa sponsor. Hybrid/remote-friendly.",
        "gaps": "Role is hardware/edge AI (TensorRT, NVIDIA Jetson) — very different to LLM focus. Significant domain stretch.",
        "verdict": "APPLY for sponsorship certainty — tailor CV to MLOps pipeline experience, de-emphasise LLM work.",
    },
    {
        "title": "Data Scientist",
        "company": "Link Scheme Ltd",
        "score": "62 / 100",
        "stars": "★★★☆☆",
        "strengths": "Python, ML, SQL match. 45-min commute from Bradford. Sponsorship question in application form.",
        "gaps": "⚠️ Salary £39k–£49k is BELOW £41,700 SW visa threshold. Role is traditional data analysis/GIS, not LLM/GenAI. Over-qualified.",
        "verdict": "LOW PRIORITY — Apply only if negotiated salary ≥ £41,700. Below Abhinav's level.",
    },
]

for ri, rd in enumerate(ratings_data, 1):
    r = rr_hdr_row + ri
    score_num = int(rd["score"].split("/")[0].strip())
    if score_num >= 90:
        rfill = GREEN_FILL
    elif score_num >= 80:
        rfill = BLUE_FILL
    elif score_num >= 70:
        rfill = YELLOW_FILL
    else:
        rfill = RED_FILL

    cells_vals = [ri, rd["title"], rd["company"], rd["score"], rd["stars"],
                  rd["strengths"], rd["gaps"], rd["verdict"]]
    for c_i, val in enumerate(cells_vals, 1):
        cell = ws_rr.cell(row=r, column=c_i, value=val)
        cell.fill = rfill
        cell.border = BORDER
        cell.alignment = WRAP
        if c_i in (1, 4, 5):
            cell.font = BOLD_FONT
            cell.alignment = CENTER
        elif c_i == 8:
            cell.font = Font(name="Calibri", bold=True, size=9)
        else:
            cell.font = BODY_FONT
    ws_rr.row_dimensions[r].height = 58

ws_rr.merge_cells("A2:M2")
ws_rr.freeze_panes = f"A{rr_hdr_row + 1}"

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 4 — Search Links
# ════════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Search Links")
ws4.sheet_view.showGridLines = False
add_title_banner(ws4, "🔍  Job Board Search Links — UK Sponsorship AI/ML Roles")

links = [
    ("Platform", "Full URL", "Description"),
    ("Indeed UK — AI Visa Sponsor", "https://uk.indeed.com/q-ai-engineer-uk-visa-sponsorship-jobs.html", "AI Engineer UK Visa Sponsorship jobs — Indeed"),
    ("Indeed UK — ML Visa Sponsor", "https://uk.indeed.com/q-machine-learning-visa-sponsor-jobs.html", "Machine Learning Visa Sponsor — Indeed UK"),
    ("Indeed UK — LLM Visa Sponsor", "https://uk.indeed.com/q-sponsorship-visa-ai-ml-jobs.html", "Sponsorship Visa AI ML Jobs — Indeed UK"),
    ("Glassdoor UK — AI London", "https://www.glassdoor.co.uk/Job/london-ai-engineer-visa-sponsorship-jobs-SRCH_IL.0,6_IC2671300_KO7,35.htm", "179 AI Engineer Visa Sponsorship Jobs — London Aug 2026"),
    ("Glassdoor UK — AI UK All", "https://www.glassdoor.co.uk/Job/united-kingdom-ai-engineer-visa-sponsorship-jobs-SRCH_IL.0,14_IN2_KO15,43.htm", "351 AI Engineer Visa Sponsorship — UK Aug 2026"),
    ("Glassdoor UK — ML Sponsor", "https://www.glassdoor.co.uk/Job/united-kingdom-machine-learning-uk-visa-sponsorship-engineering-jobs-SRCH_IL.0,14_IN2_KO15,63.htm", "ML UK Visa Sponsorship Engineering Jobs — Glassdoor"),
    ("Hunt UK Visa Sponsors — AI", "https://huntukvisasponsors.com/jobs/role/ai-engineer", "AI Engineer — Confirmed UK sponsors only"),
    ("Hunt UK Visa Sponsors — ML", "https://huntukvisasponsors.com/jobs/role/machine-learning-engineer", "ML Engineer — Confirmed UK sponsors only"),
    ("Jaabz — AI/ML Visa", "https://jaabz.com/jobs/category/machine-learning", "AI/ML with Visa Sponsorship — all confirmed"),
    ("Jaabz — ML Visa Filter", "https://jaabz.com/jobs/machine-learning/visasponsorship", "ML Jobs Visa Sponsorship Confirmed — Jaabz"),
    ("Reed — Visa Sponsorship", "https://www.reed.co.uk/jobs/visa-sponsorship-jobs", "Reed.co.uk All Visa Sponsorship Jobs"),
    ("Reed — AI London", "https://www.reed.co.uk/jobs/ai-engineer-jobs-in-london", "Reed AI Engineer Jobs — London"),
    ("Reed — ML UK", "https://www.reed.co.uk/jobs/machine-learning-engineer-jobs-in-united-kingdom", "Reed Machine Learning Engineer — UK"),
    ("TotalJobs — AI UK", "https://www.totaljobs.com/jobs/ai-engineer", "TotalJobs AI Engineer UK"),
    ("LinkedIn — AI Visa UK", "https://uk.linkedin.com/jobs/search?keywords=AI+engineer+visa+sponsorship&location=United+Kingdom", "LinkedIn AI Engineer + Visa Sponsorship — UK"),
    ("LinkedIn — LLM UK", "https://uk.linkedin.com/jobs/search?keywords=LLM+engineer+United+Kingdom&f_TPR=r604800", "LinkedIn LLM Engineer UK — Last 7 days"),
    ("FindAJob Gov.uk", "https://findajob.dwp.gov.uk/search?q=machine+learning+AI+engineer&loc=United+Kingdom&pp=25&s=date", "UK Official Gov Job Board — AI/ML by date"),
    ("IT Jobs Watch — AI UK", "https://www.itjobswatch.co.uk/find/Artificial-Intelligence-Engineer-jobs-in-UK", "IT Jobs Watch AI Engineer UK — 54 live jobs"),
    ("IT Jobs Watch — LLM UK", "https://www.itjobswatch.co.uk/find/LLM-jobs-in-England", "IT Jobs Watch LLM Jobs England"),
    ("Sponsor Companies UK", "https://sponsorcompanies.co.uk/resources/uk-data-science-and-ai-sponsor-companies-market-opportunities", "1200+ Data Science & AI UK Sponsor Companies"),
    ("JobVisa.co.uk — AI", "https://jobvisa.co.uk/job-category/ai/", "JobVisa — AI Jobs with UK Sponsorship"),
    ("Jooble UK ML", "https://uk.jooble.org/jobs-machine-learning-visa-sponsorship", "Jooble UK Machine Learning Visa Sponsorship"),
    ("UK Visa Jobs Guide", "https://ukvisajobs.com/resources/how-to-find-jobs-in-ai-and-machine-learning-with-visa-sponsorship-in-the-uk-in-2025-2026-1765830636", "How to Find AI/ML Visa Jobs UK 2026 — Guide"),
    ("Sponsor List UK IT", "https://sponsorlist.co.uk/it-companies-in-uk-with-visa-sponsorship-2026-guide/", "IT Companies in UK with Visa Sponsorship 2026"),
]

ws4.column_dimensions["A"].width = 30
ws4.column_dimensions["B"].width = 80
ws4.column_dimensions["C"].width = 52

for r, (plat, url, desc) in enumerate(links, 2):
    is_header = r == 2
    row_fill = HDR_FILL if is_header else (GREY_ALT if r % 2 == 0 else PatternFill("solid", fgColor="FFFFFF"))

    pa = ws4.cell(row=r, column=1, value=plat)
    pa.font = HDR_FONT if is_header else BOLD_FONT
    pa.fill = row_fill
    pa.border = BORDER
    pa.alignment = Alignment(vertical="center", wrap_text=True, indent=1)

    ub = ws4.cell(row=r, column=2, value=url if is_header else url)
    if not is_header:
        ub.hyperlink = url
        ub.font = LINK_FONT
    else:
        ub.font = HDR_FONT
    ub.fill = row_fill
    ub.border = BORDER
    ub.alignment = Alignment(vertical="center", wrap_text=True)

    dc = ws4.cell(row=r, column=3, value=desc)
    dc.font = HDR_FONT if is_header else BODY_FONT
    dc.fill = row_fill
    dc.border = BORDER
    dc.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    ws4.row_dimensions[r].height = 20

ws4.freeze_panes = "A3"

# ─── Save ─────────────────────────────────────────────────────────────────────
OUTPUT = "uk_sponsorship_jobs_abhinav.xlsx"
wb.save(OUTPUT)
print(f"✅  Saved: {OUTPUT}")
print(f"   Sheet 1 — Aug 10-17 Main:    {len(JOBS_AUG10_17)} jobs")
print(f"   Sheet 2 — All History:       {len(ALL_JOBS)} jobs")
print(f"   Sheet 3 — Resume Ratings:    {len(ratings_data)} rated jobs")
print(f"   Sheet 4 — Search Links:      {len(links)-1} links")
print()
print("📊 Aug 10-17 Sponsorship breakdown:")
for s in ["CONFIRMED","LIKELY","CHECK JD"]:
    n = sum(1 for j in JOBS_AUG10_17 if j["status"]==s)
    print(f"   {s}: {n}")
print()
print("🎯 Top 3 by resume rating:")
sorted_jobs = sorted(JOBS_AUG10_17, key=lambda x: int(x["match_rating"].split()[1].split("/")[0]), reverse=True)
for j in sorted_jobs[:3]:
    print(f"   {j['match_rating']} — {j['title']} @ {j['company']}")
