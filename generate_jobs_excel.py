#!/usr/bin/env python3
"""
UK Visa Sponsorship Job Tracker — Aug 10-17, 2026
Abhinav Jha | AI Solution Engineer Lead | ML Architect | LLM Systems Specialist
Sources: Greenhouse · Lever · amazon.jobs · Company Career Pages · Gov.uk · Reed · Hunt UK Sponsors
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Colour palette ──────────────────────────────────────────────────────────
def green():   return PatternFill("solid", fgColor="C6EFCE")   # CONFIRMED
def blue():    return PatternFill("solid", fgColor="D9E1F2")   # LIKELY
def yellow():  return PatternFill("solid", fgColor="FFEB9C")   # CHECK JD
def orange():  return PatternFill("solid", fgColor="FFD7AA")   # Needs Account
def red():     return PatternFill("solid", fgColor="FFC7CE")   # Excluded
def grey():    return PatternFill("solid", fgColor="F5F5F5")
def white():   return PatternFill("solid", fgColor="FFFFFF")
def hdr():     return PatternFill("solid", fgColor="1F4E79")
def light_blue(): return PatternFill("solid", fgColor="EBF3FB")
def ice():     return PatternFill("solid", fgColor="F0F4FA")
def soft():    return PatternFill("solid", fgColor="F9FBFF")
def dark_hdr():   return PatternFill("solid", fgColor="1F4E79")
def pale_grey():  return PatternFill("solid", fgColor="DDDDDD")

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
COL_WIDTHS = [4, 38, 28, 20, 13, 18, 20, 18, 16, 62, 42, 50, 40]

# ─── Jobs Aug 10-17, 2026 — Direct Company / ATS Only ────────────────────────
# Sources: Greenhouse · Lever · amazon.jobs · Company Career Pages
# NOT from Indeed or LinkedIn (user preference)
JOBS_AUG10_17 = [
    {
        "title": "Applied AI Product Engineer (UK)",
        "company": "Anthropic",
        "location": "London, UK (Hybrid)",
        "posted": "Aug 2026 (active)",
        "salary": "£160,000 – £225,000",
        "status": "CONFIRMED",
        "source": "Greenhouse ATS",
        "match_rating": "★★★★★  92 / 100",
        "url": "https://boards.greenhouse.io/anthropic/jobs/4133168008",
        "skills": "LLM product engineering ✓ | Anthropic APIs ✓ | Python ✓ | RAG ✓ | Multi-Agent AI ✓ | Customer AI ✓ | 2+ yrs LLM exp ✓",
        "rating_notes": (
            "EXCELLENT MATCH. Role focuses on deploying LLM-powered products for enterprise customers — "
            "Abhinav does exactly this at MedBrief UK (LLM/RAG pipelines for healthcare AI). "
            "Key skills: Python, RAG, Multi-Agent AI, LLM evaluation all in resume. "
            "Gap: Anthropic seeks product-engineering mindset alongside deep ML research awareness. "
            "Salary £160k-£225k is well above any visa threshold. CONFIRMED sponsor — retains immigration lawyers."
        ),
        "notes": "CONFIRMED SPONSOR. Anthropic explicitly states: 'We sponsor visas and retain immigration lawyers.' Apply via Greenhouse directly.",
    },
    {
        "title": "Applied AI, UK Public Sector",
        "company": "Anthropic",
        "location": "London, UK",
        "posted": "Aug 2026 (active)",
        "salary": "£160,000 – £225,000",
        "status": "CONFIRMED",
        "source": "Greenhouse ATS",
        "match_rating": "★★★★☆  85 / 100",
        "url": "https://boards.greenhouse.io/anthropic/jobs/4534518008",
        "skills": "LLM deployment in government ✓ | Compliance/GDPR AI ✓ | Python ✓ | RAG ✓ | Stakeholder engagement ✓",
        "rating_notes": (
            "STRONG MATCH on technical skills — LLM, RAG, GDPR-compliant AI from Abhinav's healthcare AI work at MedBrief. "
            "Gap: UK Government / Public Sector domain is new; requires DV clearance familiarity. "
            "Legal-tech + GDPR compliance background from MedBrief is transferable to public sector regulatory AI. "
            "Salary at £160k-£225k confirms strong employer. CONFIRMED sponsor."
        ),
        "notes": "CONFIRMED SPONSOR. UK Gov sector exp. gap but GDPR/compliance AI work at MedBrief bridges it. Apply via Greenhouse.",
    },
    {
        "title": "Research Engineer / Scientist, Alignment Science",
        "company": "Anthropic",
        "location": "London, UK",
        "posted": "Aug 2026 (active)",
        "salary": "Competitive (not disclosed)",
        "status": "CONFIRMED",
        "source": "Greenhouse ATS",
        "match_rating": "★★★☆☆  72 / 100",
        "url": "https://boards.greenhouse.io/anthropic/jobs/4020297008",
        "skills": "Python ✓ | ML research ~ | LLM alignment ~ | PyTorch ✓ | AI safety research ~ | LLM internals ~",
        "rating_notes": (
            "PARTIAL MATCH. Abhinav has strong LLM engineering skills (Python, PyTorch, TensorFlow) but this is a research role "
            "requiring ML alignment/safety research background, typically PhD-level. "
            "MedBrief work is applied engineering, not fundamental research. "
            "Gap: academic publications, ML alignment theory, PhD preferred. "
            "Strength: CONFIRMED sponsor, London office, LLM Evaluation (LLM-as-a-Judge) skill is adjacent to alignment evaluation."
        ),
        "notes": "CONFIRMED SPONSOR but research-heavy. Apply only if you can position MedBrief LLM evaluation work as alignment-relevant.",
    },
    {
        "title": "Applied AI Forward Deployed ML Engineer (EMEA)",
        "company": "Mistral AI",
        "location": "London, UK",
        "posted": "Aug 2026 (active)",
        "salary": "Competitive + equity + £90/mo transport + £200/mo meals",
        "status": "CONFIRMED",
        "source": "Lever ATS",
        "match_rating": "★★★★★  95 / 100",
        "url": "https://jobs.lever.co/mistral/77f6fd1b-65cf-45d8-9b68-594c62732f62",
        "skills": "LLM fine-tuning ✓ | RAG ✓ | Agentic pipelines ✓ | LangChain ✓ | Python ✓ | Customer deployments ✓ | LLM evaluation ✓",
        "rating_notes": (
            "NEAR PERFECT MATCH. This is a customer-facing LLM deployment role — "
            "exactly what Abhinav does at MedBrief (deploying RAG + agentic LLM pipelines for healthcare clients). "
            "Mistral seeks: fine-tuning, RAG, agentic workflows, LLM orchestration, customer engagement — all in resume. "
            "CONFIRMED sponsor (explicitly states visa sponsorship available). "
            "Equity + transport/meal allowances make total comp strong. Top priority application."
        ),
        "notes": "CONFIRMED SPONSOR. Perfect role match. Mistral is Europe's leading LLM company. Apply via Lever — TOP PRIORITY.",
    },
    {
        "title": "Applied AI Senior/Staff Forward Deployed ML Engineer (EMEA)",
        "company": "Mistral AI",
        "location": "London, UK",
        "posted": "Aug 2026 (active)",
        "salary": "Competitive + equity",
        "status": "CONFIRMED",
        "source": "Lever ATS",
        "match_rating": "★★★★★  90 / 100",
        "url": "https://jobs.lever.co/mistral/fbd01aee-5831-48f0-984d-abbce728a2c5",
        "skills": "LLM deployment ✓ | RAG ✓ | Agentic AI ✓ | Customer architecture ✓ | Python ✓ | LangChain ✓ | Senior leadership ✓",
        "rating_notes": (
            "EXCELLENT MATCH. Senior/Staff level aligns with Abhinav's 8+ yrs and current Lead title at MedBrief. "
            "Same technical requirements as the above Mistral role but elevated expectations for architecture design and team leadership. "
            "Best Employee of the Year 2025 shows the leadership dimension. "
            "CONFIRMED sponsor. Equity compensation + strong benefits package. Apply alongside the junior posting."
        ),
        "notes": "CONFIRMED SPONSOR. Senior/Staff equivalent of the previous Mistral role. Apply to both simultaneously via Lever.",
    },
    {
        "title": "Applied Scientist – Alexa International Tech",
        "company": "Amazon",
        "location": "London, UK",
        "posted": "Aug 2026 (active)",
        "salary": "Competitive (Amazon bands)",
        "status": "CONFIRMED",
        "source": "amazon.jobs",
        "match_rating": "★★★★☆  80 / 100",
        "url": "https://www.amazon.jobs/en-gb/jobs/10438451/applied-scientist-alexa-international-tech",
        "skills": "GenAI ✓ | Multi-modal AI ✓ | NLP ✓ | Python ✓ | LLMs ✓ | Speech AI ~ | Alexa ASR ~ | PhD preferred ~",
        "rating_notes": (
            "GOOD MATCH on GenAI/NLP/multi-modal side. Abhinav's RAG + LLM + NLP + Python/PyTorch/TF skills are solid. "
            "Gap: role is Alexa-focused (speech/ASR/multi-modal) and leans toward research scientist profile (PhD preferred). "
            "Applied Scientist title suggests experimental/publication work beyond Abhinav's applied engineering background. "
            "CONFIRMED sponsor: Amazon UK Services Ltd holds a registered Skilled Worker Visa sponsor licence. "
            "Large company + high compensation + confirmed sponsor makes this worth applying despite stretch."
        ),
        "notes": "CONFIRMED SPONSOR (Amazon UK Services Ltd). Speech AI is a stretch — apply and emphasise NLP + multi-modal AI experience.",
    },
    {
        "title": "Machine Learning Engineer",
        "company": "Seldon",
        "location": "London / Cambridge (Hybrid)",
        "posted": "Aug 2026 (active)",
        "salary": "Not disclosed",
        "status": "LIKELY",
        "source": "Greenhouse ATS",
        "match_rating": "★★★★☆  82 / 100",
        "url": "https://boards.greenhouse.io/seldon/jobs/4576886003",
        "skills": "MLOps ✓ | Python ✓ | Docker ✓ | Kubernetes ✓ | ML model deployment ✓ | CI/CD ✓ | LLM serving ~ | Seldon Core ~",
        "rating_notes": (
            "STRONG MATCH on MLOps/production ML deployment. Abhinav's Docker, Kubernetes, CI/CD, Python, "
            "MLOps skills are directly relevant. Seldon specialises in ML model serving (Seldon Core, MLServer). "
            "Gap: platform-specific knowledge (Seldon Core) not in resume — learnable. "
            "LLM serving experience at MedBrief is highly relevant. "
            "JD states visa sponsorship is available — classify as LIKELY until confirmed directly."
        ),
        "notes": "Visa sponsorship stated in JD (LIKELY). Seldon is an ML deployment platform startup. London + Cambridge offices.",
    },
    {
        "title": "Gen AI Engineer",
        "company": "Capgemini",
        "location": "London",
        "posted": "Aug 2026 (active)",
        "salary": "~£85,000 – £150,000 (est.)",
        "status": "CONFIRMED",
        "source": "Hunt UK Visa Sponsors",
        "match_rating": "★★★★☆  88 / 100",
        "url": "https://huntukvisasponsors.com/job/gen-ai-engineer-at-capgemini-2i3neaadmxgy",
        "skills": "GenAI pipelines ✓ | Azure OpenAI ✓ | Anthropic APIs ✓ | RAG ✓ | FAISS ✓ | Azure AI Search ✓ | Python ✓ | LLMs ✓",
        "rating_notes": (
            "EXCELLENT MATCH technically. LLM/RAG/FAISS/Azure OpenAI/Anthropic APIs all in Abhinav's resume. "
            "Gap: role prefers 8+ yrs in financial services (banking/insurance/fintech). "
            "Abhinav's 8 yrs spans healthcare/legal/SaaS — legal-tech AI is transferable to compliance automation. "
            "Capgemini is A-RATED UK sponsor (top tier). Listed on Hunt UK Visa Sponsors — confirmed. "
            "Enterprise consulting experience aligns with large client delivery."
        ),
        "notes": "A-RATED CONFIRMED UK SPONSOR. Financial services domain is preferred not mandatory. Frame legal-tech AI as regulatory/compliance AI.",
    },
    {
        "title": "Senior MLOps Engineer – Edge",
        "company": "Hudl",
        "location": "London (Hybrid / Remote UK)",
        "posted": "17 Aug 2026",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Hudl Careers (Direct)",
        "match_rating": "★★★★☆  78 / 100",
        "url": "https://www.hudl.com/jobs",
        "skills": "MLOps ✓ | CI/CD ✓ | Docker ✓ | Python ✓ | TensorRT ~ | NVIDIA Jetson ~ | Edge inference ~ | IaC ~ | Linux ✓",
        "rating_notes": (
            "GOOD MATCH on MLOps/DevOps side. Abhinav has CI/CD, Docker, Python, MLOps in resume. "
            "Gap: role is hardware/edge-AI focused (TensorRT, NVIDIA Jetson, edge neural network deployment) — not Abhinav's primary domain. "
            "Strength: Hudl UK Ltd is a CONFIRMED Skilled Worker visa sponsor. "
            "Recommend applying and highlighting MLOps pipeline + production AI deployment experience."
        ),
        "notes": "CONFIRMED SPONSOR (Hudl UK Limited — registered Skilled Worker Visa sponsor). Visit hudl.com/jobs and search 'MLOps'. Edge AI is a stretch — tailor CV.",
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
        "skills": "LLMs ✓ | Generative AI ✓ | Production ML deployment ✓ | NLP ✓ | Python ✓ | Agentic AI ✓",
        "rating_notes": (
            "STRONG MATCH. LLMs + GenAI + production deployment = Abhinav's daily work at MedBrief. "
            "Remote-only is convenient from Bradford. Permanent role is a positive. "
            "Gap: Get Swarms is a small/unknown company — sponsorship not confirmed on the listing. "
            "Posted on official Gov.uk FindAJob (DWP) portal, which tends to list legitimate employers. "
            "Email/call employer to confirm Skilled Worker visa sponsorship before applying."
        ),
        "notes": "Listed on official UK Gov FindAJob portal. Remote + permanent. Must confirm sponsorship directly with employer before applying.",
    },
    {
        "title": "AI Consultant – LLM / RAG Specialist",
        "company": "Undisclosed client (via Reed.co.uk)",
        "location": "Sheffield",
        "posted": "~10–11 Aug 2026",
        "salary": "Not disclosed",
        "status": "CHECK JD",
        "source": "Reed.co.uk",
        "match_rating": "★★★★★  90 / 100",
        "url": "https://www.reed.co.uk/jobs/ai-consultant/57208990",
        "skills": "Vector databases ✓ | Embeddings ✓ | RAG ✓ | LLM orchestration ✓ | Semantic search ✓ | LangChain ✓",
        "rating_notes": (
            "HIGH MATCH — RAG, vector databases, embeddings, LLM orchestration are Abhinav's core specialism at MedBrief. "
            "Consultant title suits 8 yrs of cross-domain AI delivery experience. Sheffield is commutable from Bradford. "
            "Full JD not retrievable (Reed access restricted) but skill keywords are a perfect match. "
            "Must confirm sponsorship directly with employer before applying."
        ),
        "notes": "Visit reed.co.uk/jobs/ai-consultant/57208990 for full JD. Confirm sponsorship availability with employer. Sheffield = commutable from Bradford.",
    },
]

# ─── History extras ───────────────────────────────────────────────────────────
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
        "rating_notes": "Jaabz specialist visa board = confirmed sponsorship on all listings. LLM/agentic skills are Abhinav's speciality. Posted July — likely still open.",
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
        "rating_notes": "NEAR PERFECT MATCH — 22-agent LangGraph platform exactly mirrors Abhinav's multi-agent AI expertise. All skills confirmed in resume. May post — check if still open.",
        "notes": "Posted May — confirm vacancy still open. Jaabz = confirmed sponsorship. EdTech domain — tech skills are exact match.",
    },
    {
        "title": "Senior ML Engineer – Fintech",
        "company": "Undisclosed (via Passion Project — UK sponsor confirmed)",
        "location": "London",
        "posted": "2026 (date TBC)",
        "salary": "Not disclosed",
        "status": "CONFIRMED",
        "source": "Google / Passion Project",
        "match_rating": "★★★★☆  80 / 100",
        "url": "https://www.passion-project.co.uk/jobs/269702",
        "skills": "ML ✓ | Python ✓ | Fintech domain ~ | Production ML ✓",
        "rating_notes": "Recruiter lists as UK sponsor-confirmed. ML skills align. Fintech is not Abhinav's primary domain but legal-tech/regulatory AI is transferable.",
        "notes": "Confirm posting date and full JD. Contact recruiter at Passion Project to verify current status.",
    },
]

# ─── Helpers ──────────────────────────────────────────────────────────────────
def status_fill(status):
    m = {
        "CONFIRMED":     green,
        "LIKELY":        blue,
        "CHECK JD":      yellow,
        "NEEDS ACCOUNT": orange,
        "EXCLUDED":      red,
    }
    return m.get(status, grey)()

def add_title_banner(ws, title_text):
    ws.merge_cells("A1:M1")
    cell = ws["A1"]
    cell.value = title_text
    cell.font = TITLE_FONT
    cell.fill = light_blue()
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
    c.fill = ice()
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row_num].height = 28

def add_header_row(ws, row_num):
    for c, (h, w) in enumerate(zip(HEADERS, COL_WIDTHS), 1):
        cell = ws.cell(row=row_num, column=c, value=h)
        cell.font = HDR_FONT
        cell.fill = hdr()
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
        job["url"],
        job["skills"],
        job["rating_notes"],
        job["notes"],
    ]
    for c_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=c_idx, value=val)
        cell.fill  = status_fill(job["status"])
        cell.border = BORDER
        cell.alignment = WRAP

        if c_idx == 10:  # URL — full text + hyperlink
            cell.font = LINK_FONT
            cell.hyperlink = val
            cell.value = val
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
        ("✅  CONFIRMED",     green,  "Company is a registered UK Skilled Worker Visa sponsor"),
        ("🔵  LIKELY",        blue,   "Strong indicator of sponsorship — confirm with employer"),
        ("🟡  CHECK JD",      yellow, "Sponsorship status unconfirmed — check JD or contact employer"),
        ("🟠  NEEDS ACCOUNT", orange, "Platform requires account creation — waiting for user to register"),
    ]
    r = start_row
    ws.merge_cells(f"A{r}:M{r}")
    lh = ws.cell(row=r, column=1, value="LEGEND — Sponsorship Status Colour Codes")
    lh.font = BOLD_FONT
    lh.fill = pale_grey()
    lh.alignment = Alignment(indent=1, vertical="center")
    ws.row_dimensions[r].height = 18
    r += 1
    for lbl, fill_fn, ldesc in legends:
        ws.merge_cells(f"A{r}:C{r}")
        lc = ws.cell(row=r, column=1, value=f"  {lbl}")
        lc.fill = fill_fn()
        lc.font = BOLD_FONT
        lc.alignment = Alignment(vertical="center")
        ws.merge_cells(f"D{r}:M{r}")
        dc = ws.cell(row=r, column=4, value=ldesc)
        dc.fill = fill_fn()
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

add_title_banner(ws1,
    "🇬🇧  UK Visa Sponsorship Jobs — Aug 10–17, 2026  |  "
    "Direct Sources: Greenhouse · Lever · amazon.jobs · Company Careers · Reed · Gov.uk · Hunt UK Sponsors")
add_candidate_row(ws1, 2)
add_header_row(ws1, 3)

for i, job in enumerate(JOBS_AUG10_17, 1):
    write_job_row(ws1, 3 + i, i, job)

confirmed_ct = sum(1 for j in JOBS_AUG10_17 if j["status"] == "CONFIRMED")
likely_ct    = sum(1 for j in JOBS_AUG10_17 if j["status"] == "LIKELY")
check_ct     = sum(1 for j in JOBS_AUG10_17 if j["status"] == "CHECK JD")

sr = 3 + len(JOBS_AUG10_17) + 2
ws1.merge_cells(f"A{sr}:M{sr}")
ws1.cell(row=sr, column=1,
    value=(f"TOTAL JOBS (Aug 10-17): {len(JOBS_AUG10_17)}   |   "
           f"✅ CONFIRMED sponsor: {confirmed_ct}   |   "
           f"🔵 LIKELY: {likely_ct}   |   "
           f"🟡 CHECK JD: {check_ct}   |   "
           f"Top match: Mistral AI Forward Deployed ML Engineer (95/100)   |   "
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
add_title_banner(ws2, "📋  All Jobs History — UK Visa Sponsorship AI/ML Roles (All Dates)")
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
    value=(f"TOTAL ALL HISTORY: {len(ALL_JOBS)} jobs   |   "
           f"Confirmed: {sum(1 for j in ALL_JOBS if j['status']=='CONFIRMED')}   |   "
           f"Likely: {sum(1 for j in ALL_JOBS if j['status']=='LIKELY')}   |   "
           f"Check JD: {sum(1 for j in ALL_JOBS if j['status']=='CHECK JD')}")
).font = Font(name="Calibri", bold=True, size=9, color="1F4E79")
ws2.row_dimensions[sr2].height = 18
add_legend(ws2, sr2 + 2)

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 3 — Resume Ratings Summary
# ════════════════════════════════════════════════════════════════════════════════
ws_rr = wb.create_sheet("Resume Ratings")
ws_rr.sheet_view.showGridLines = False
add_title_banner(ws_rr, "🎯  Abhinav Jha — Resume Match Ratings  |  AI Solution Engineer Lead | ML Architect | LLM Specialist")

ws_rr.merge_cells("A2:M2")
prof = ws_rr.cell(row=2, column=1,
    value="CANDIDATE PROFILE SUMMARY — Abhinav Jha | Bradford, UK | Skilled Worker Visa (valid 2029) | 8+ yrs exp")
prof.fill = hdr()
prof.alignment = Alignment(horizontal="left", indent=1, vertical="center")
prof.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
ws_rr.row_dimensions[2].height = 22

profile_rows = [
    ("Current Role",   "AI Solution Engineer Lead, MedBrief UK (Jun 2024–Present)  |  Best Employee of the Year 2025"),
    ("Past Roles",     "Lead Developer/Data Scientist @ Angel Commerce Ltd  |  Data Scientist/ML Engineer @ Intechhub Solutions"),
    ("Education",      "MSc Data Science & Analytics, University of Leeds (2022-23)"),
    ("Core AI/ML",     "LLM · RAG · LangChain · LangGraph · Azure OpenAI · FAISS · Multi-Agent AI · LLM-as-a-Judge · Semantic Search · Agentic AI · Prompt Engineering"),
    ("Engineering",    "Python · PyTorch · TensorFlow · Django · Flask · Docker · CI/CD · MLOps · Kubernetes · Git · REST APIs"),
    ("Domains",        "Healthcare AI · Legal-Tech · Fashion-Tech · Cybersecurity · SaaS · GDPR-compliant AI · Computer Vision · NLP"),
    ("Visa Advantage", "Already on Skilled Worker Visa (valid 2029) — employer needs Certificate of Sponsorship only. Lower burden/cost for employer vs. new visa application."),
]
for pr_idx, (k, v) in enumerate(profile_rows, 3):
    ws_rr.merge_cells(f"A{pr_idx}:B{pr_idx}")
    lc = ws_rr.cell(row=pr_idx, column=1, value=k)
    lc.font = BOLD_FONT
    lc.fill = light_blue()
    lc.border = BORDER
    lc.alignment = Alignment(vertical="center", indent=1)
    ws_rr.merge_cells(f"C{pr_idx}:M{pr_idx}")
    vc = ws_rr.cell(row=pr_idx, column=3, value=v)
    vc.font = BODY_FONT
    vc.fill = soft()
    vc.border = BORDER
    vc.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    ws_rr.row_dimensions[pr_idx].height = 22

rr_hdr_row = len(profile_rows) + 4
rr_headers = ["#", "Job Title", "Company", "Score", "Stars", "Strengths", "Gaps / Risks", "Verdict"]
rr_widths   = [4,   42,          30,         12,      8,        54,           42,              32]
for c, (h, w) in enumerate(zip(rr_headers, rr_widths), 1):
    cell = ws_rr.cell(row=rr_hdr_row, column=c, value=h)
    cell.font = HDR_FONT
    cell.fill = hdr()
    cell.alignment = CENTER
    cell.border = BORDER
    ws_rr.column_dimensions[get_column_letter(c)].width = w
ws_rr.row_dimensions[rr_hdr_row].height = 28

ratings_data = [
    {
        "title": "Applied AI Forward Deployed ML Engineer (EMEA)",
        "company": "Mistral AI",
        "score": "95 / 100",
        "stars": "★★★★★",
        "strengths": "LLM fine-tuning, RAG, agentic pipelines, LangChain, Python, customer deployments — ALL in Abhinav's resume and daily MedBrief work. CONFIRMED sponsor.",
        "gaps": "Mistral-specific model knowledge (learnable). Competitive applicant pool at frontier AI lab.",
        "verdict": "TOP PRIORITY — Apply immediately. Perfect skill alignment + confirmed sponsor.",
    },
    {
        "title": "Applied AI Senior/Staff Forward Deployed ML Engineer (EMEA)",
        "company": "Mistral AI",
        "score": "90 / 100",
        "stars": "★★★★★",
        "strengths": "Same as above + Senior/Staff level matches Abhinav's Lead title + 8 yrs exp. Best Employee of Year 2025 shows leadership. CONFIRMED sponsor.",
        "gaps": "Staff level bar is high — may need to demonstrate architectural decisions at scale.",
        "verdict": "TOP PRIORITY — Apply simultaneously with junior role above.",
    },
    {
        "title": "AI Consultant – LLM / RAG Specialist",
        "company": "Reed.co.uk client",
        "score": "90 / 100",
        "stars": "★★★★★",
        "strengths": "RAG, vector DB, embeddings, LLM orchestration = Abhinav's daily specialism. Consultant suits 8 yrs exp. Sheffield commutable from Bradford.",
        "gaps": "Full JD unavailable. Sponsorship unconfirmed — must verify directly.",
        "verdict": "APPLY after sponsorship confirmed — perfect skills match.",
    },
    {
        "title": "Applied AI Product Engineer (UK)",
        "company": "Anthropic",
        "score": "92 / 100",
        "stars": "★★★★★",
        "strengths": "LLM/RAG/Multi-Agent AI/Python/LLM evaluation all in resume. MedBrief enterprise LLM deployments = direct match. CONFIRMED sponsor + immigration lawyers retained. £160k-£225k.",
        "gaps": "Anthropic's bar is elite — expect rigorous technical interviews. Product engineering mindset tested alongside ML depth.",
        "verdict": "APPLY — CONFIRMED sponsor + excellent match. Prepare for intense interviews.",
    },
    {
        "title": "Applied AI, UK Public Sector",
        "company": "Anthropic",
        "score": "85 / 100",
        "stars": "★★★★☆",
        "strengths": "GDPR/compliance AI from MedBrief bridges to gov sector. LLM, RAG, Python confirmed. CONFIRMED sponsor. £160k-£225k.",
        "gaps": "UK Government sector experience gap. May require SC/DV clearance eligibility.",
        "verdict": "APPLY — frame GDPR-compliant healthcare AI as regulatory AI for government.",
    },
    {
        "title": "Gen AI Engineer",
        "company": "Capgemini",
        "score": "88 / 100",
        "stars": "★★★★☆",
        "strengths": "GenAI/Azure OpenAI/RAG/FAISS/Anthropic APIs match. A-rated sponsor (top tier). Large enterprise consulting aligns with delivery experience.",
        "gaps": "Financial services domain preferred. Abhinav's background is healthcare/legal — transferable but not direct.",
        "verdict": "APPLY — A-rated confirmed sponsor + strong technical match. Frame legal-tech as regulatory AI.",
    },
    {
        "title": "ML & AI Engineer (LLMs & Generative AI)",
        "company": "Get Swarms Limited",
        "score": "86 / 100",
        "stars": "★★★★☆",
        "strengths": "LLMs + GenAI + production deployment = core of MedBrief work. Remote from Bradford. Permanent role. Gov.uk posting.",
        "gaps": "Small/unknown company — sponsorship not confirmed. Must contact employer directly.",
        "verdict": "APPLY after confirming sponsorship — remote + permanent is ideal.",
    },
    {
        "title": "Machine Learning Engineer",
        "company": "Seldon",
        "score": "82 / 100",
        "stars": "★★★★☆",
        "strengths": "MLOps, Docker, Kubernetes, CI/CD, Python, production ML deployment all in resume. LLM serving experience relevant. Visa sponsorship stated in JD.",
        "gaps": "Seldon Core/MLServer platform-specific knowledge gap. Startup risk — confirm funding stage.",
        "verdict": "APPLY — strong MLOps match and visa sponsorship stated in JD.",
    },
    {
        "title": "Applied Scientist – Alexa International Tech",
        "company": "Amazon",
        "score": "80 / 100",
        "stars": "★★★★☆",
        "strengths": "GenAI, NLP, Python, PyTorch, TensorFlow, multi-modal all match. CONFIRMED sponsor (Amazon UK Services Ltd). Prestigious company + strong comp.",
        "gaps": "Applied Scientist = research-leaning role. PhD preferred. Speech AI (Alexa ASR) not Abhinav's area.",
        "verdict": "APPLY — confirmed sponsor + comp justifies the stretch. Emphasise NLP + multi-modal AI.",
    },
    {
        "title": "Senior MLOps Engineer – Edge",
        "company": "Hudl",
        "score": "78 / 100",
        "stars": "★★★★☆",
        "strengths": "MLOps, CI/CD, Docker, Python confirmed. Hudl UK Limited is CONFIRMED Skilled Worker visa sponsor.",
        "gaps": "Edge AI (TensorRT, NVIDIA Jetson) is significantly different from LLM/cloud ML. Hardware deployment is a stretch.",
        "verdict": "APPLY for sponsor certainty — tailor CV to MLOps pipeline, de-emphasise LLM focus.",
    },
    {
        "title": "Research Engineer, Alignment Science",
        "company": "Anthropic",
        "score": "72 / 100",
        "stars": "★★★☆☆",
        "strengths": "Python, PyTorch, TF in resume. LLM Evaluation (LLM-as-a-Judge) adjacent to alignment evaluation. CONFIRMED sponsor.",
        "gaps": "Research role — PhD preferred, academic publications expected. Abhinav's background is applied engineering not safety research.",
        "verdict": "LOW PRIORITY — consider only if you have strong LLM alignment project examples to cite.",
    },
]

for ri, rd in enumerate(ratings_data, 1):
    r = rr_hdr_row + ri
    score_num = int(rd["score"].split("/")[0].strip())
    if score_num >= 90:
        rfill = green()
    elif score_num >= 80:
        rfill = blue()
    elif score_num >= 70:
        rfill = yellow()
    else:
        rfill = red()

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

ws_rr.freeze_panes = f"A{rr_hdr_row + 1}"

# ════════════════════════════════════════════════════════════════════════════════
# Sheet 4 — ATS & Direct Company Search Links
# ════════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("ATS & Search Links")
ws4.sheet_view.showGridLines = False
add_title_banner(ws4, "🔍  ATS & Direct Company Career Links — UK Sponsorship AI/ML Roles")

links = [
    ("Platform / Company", "Full URL", "Description"),
    # ── Direct Company ATS (Greenhouse) ──────────────────────────────────────
    ("Anthropic – Greenhouse Jobs",   "https://boards.greenhouse.io/anthropic",               "All Anthropic open roles (CONFIRMED UK sponsor)"),
    ("Anthropic – Applied AI Product Eng", "https://boards.greenhouse.io/anthropic/jobs/4133168008", "Applied AI Product Engineer UK — £160k-£225k"),
    ("Anthropic – UK Public Sector",  "https://boards.greenhouse.io/anthropic/jobs/4534518008","Applied AI UK Public Sector — £160k-£225k"),
    ("Anthropic – Alignment Science", "https://boards.greenhouse.io/anthropic/jobs/4020297008","Research Engineer / Scientist — Alignment Science"),
    ("Seldon – ML Engineer",          "https://boards.greenhouse.io/seldon/jobs/4576886003",  "ML Engineer — London/Cambridge hybrid (visa stated)"),
    ("Hudl – All Greenhouse Jobs",    "https://boards.greenhouse.io/hudl",                    "All Hudl open roles via Greenhouse ATS (CONFIRMED sponsor)"),
    # ── Direct Company ATS (Lever) ────────────────────────────────────────────
    ("Mistral AI – Lever Jobs",       "https://jobs.lever.co/mistral",                        "All Mistral AI open roles (CONFIRMED UK sponsor)"),
    ("Mistral AI – Fwd Deploy ML Eng","https://jobs.lever.co/mistral/77f6fd1b-65cf-45d8-9b68-594c62732f62", "Applied AI Forward Deployed ML Engineer EMEA"),
    ("Mistral AI – Sr/Staff ML Eng",  "https://jobs.lever.co/mistral/fbd01aee-5831-48f0-984d-abbce728a2c5", "Applied AI Senior/Staff Fwd Deployed ML Engineer EMEA"),
    # ── amazon.jobs ──────────────────────────────────────────────────────────
    ("Amazon – Applied Sci Alexa",    "https://www.amazon.jobs/en-gb/jobs/10438451/applied-scientist-alexa-international-tech", "Applied Scientist Alexa International Tech — London"),
    ("Amazon UK – AI/ML Jobs",        "https://www.amazon.jobs/en-gb/search?base_query=machine+learning&loc_query=United+Kingdom", "Amazon UK ML job search — all UK roles"),
    # ── Company Career Pages ──────────────────────────────────────────────────
    ("Hudl – Career Page",            "https://www.hudl.com/jobs",                            "Hudl direct careers (CONFIRMED Skilled Worker sponsor)"),
    ("Capgemini – Careers",           "https://www.capgemini.com/gb-en/careers/",             "Capgemini UK careers (A-rated sponsor)"),
    # ── Visa-Confirmed Sponsor Lists ──────────────────────────────────────────
    ("Hunt UK Visa Sponsors – AI",    "https://huntukvisasponsors.com/jobs/role/ai-engineer", "AI Engineer — Confirmed UK sponsors only"),
    ("Hunt UK Visa Sponsors – ML",    "https://huntukvisasponsors.com/jobs/role/machine-learning-engineer", "ML Engineer — Confirmed UK sponsors only"),
    ("Capgemini via Hunt Sponsors",   "https://huntukvisasponsors.com/job/gen-ai-engineer-at-capgemini-2i3neaadmxgy", "Gen AI Engineer at Capgemini — A-rated sponsor"),
    ("Jaabz – AI/ML Visa",            "https://jaabz.com/jobs/category/machine-learning",     "AI/ML with Visa Sponsorship — all confirmed"),
    ("Jaabz – ML Visa Filter",        "https://jaabz.com/jobs/machine-learning/visasponsorship","ML Jobs Visa Sponsorship Confirmed — Jaabz"),
    # ── Other Direct/Useful Boards ────────────────────────────────────────────
    ("Gov.uk FindAJob – ML AI",       "https://findajob.dwp.gov.uk/search?q=machine+learning+AI+engineer&loc=United+Kingdom&pp=25&s=date", "Official UK Gov Job Board — AI/ML by date"),
    ("Reed – AI Consultant Sheffield","https://www.reed.co.uk/jobs/ai-consultant/57208990",   "AI Consultant (LLM/RAG) — Sheffield via Reed"),
    ("Reed – AI London",              "https://www.reed.co.uk/jobs/ai-engineer-jobs-in-london","Reed AI Engineer Jobs — London"),
    ("Get Swarms – ML AI Eng",        "https://findajob.dwp.gov.uk/details/16978629",         "ML & AI Engineer LLMs/GenAI — Remote UK (Get Swarms Ltd)"),
    # ── Broader Searches ─────────────────────────────────────────────────────
    ("Greenhouse – AI UK 2026",       "https://boards.greenhouse.io/index?q=ai+engineer+united+kingdom", "Greenhouse job board search — AI engineer UK"),
    ("Lever – AI UK 2026",            "https://jobs.lever.co/?search=ai+engineer&location=london", "Lever job board search — AI engineer London"),
    ("Workday – AI ML Jobs UK",       "https://www.myworkdayjobs.com/en-US/ExternalCareers?q=machine+learning&locationCountry=826", "Workday — Machine Learning UK jobs"),
    ("Sponsor Companies – AI/DS",     "https://sponsorcompanies.co.uk/resources/uk-data-science-and-ai-sponsor-companies-market-opportunities", "1200+ Data Science & AI UK Sponsor Companies"),
]

ws4.column_dimensions["A"].width = 34
ws4.column_dimensions["B"].width = 85
ws4.column_dimensions["C"].width = 52

for r_idx, (plat, url, desc) in enumerate(links, 2):
    is_header = r_idx == 2
    row_fill_fn = (lambda: hdr()) if is_header else ((lambda: grey()) if r_idx % 2 == 0 else (lambda: white()))

    pa = ws4.cell(row=r_idx, column=1, value=plat)
    pa.font = HDR_FONT if is_header else BOLD_FONT
    pa.fill = row_fill_fn()
    pa.border = BORDER
    pa.alignment = Alignment(vertical="center", wrap_text=True, indent=1)

    ub = ws4.cell(row=r_idx, column=2, value=url)
    if not is_header:
        ub.hyperlink = url
        ub.font = LINK_FONT
    else:
        ub.font = HDR_FONT
    ub.fill = row_fill_fn()
    ub.border = BORDER
    ub.alignment = Alignment(vertical="center", wrap_text=True)

    dc = ws4.cell(row=r_idx, column=3, value=desc)
    dc.font = HDR_FONT if is_header else BODY_FONT
    dc.fill = row_fill_fn()
    dc.border = BORDER
    dc.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    ws4.row_dimensions[r_idx].height = 20

ws4.freeze_panes = "A3"

# ─── Save ─────────────────────────────────────────────────────────────────────
OUTPUT = "uk_sponsorship_jobs_abhinav.xlsx"
wb.save(OUTPUT)
print(f"✅  Saved: {OUTPUT}")
print(f"   Sheet 1 — Aug 10-17 Main:    {len(JOBS_AUG10_17)} jobs (direct company / ATS only)")
print(f"   Sheet 2 — All History:       {len(ALL_JOBS)} jobs")
print(f"   Sheet 3 — Resume Ratings:    {len(ratings_data)} rated jobs")
print(f"   Sheet 4 — ATS Search Links:  {len(links)-1} links")
print()
print("📊 Aug 10-17 Sponsorship breakdown:")
for s in ["CONFIRMED", "LIKELY", "CHECK JD"]:
    n = sum(1 for j in JOBS_AUG10_17 if j["status"] == s)
    print(f"   {s}: {n}")
print()
print("🎯 Top 3 by resume rating:")
rated = [(int(j["match_rating"].split()[1].split("/")[0]), idx, j) for idx, j in enumerate(JOBS_AUG10_17)]
for score, _, j in sorted(rated, reverse=True)[:3]:
    print(f"   {score}/100 — {j['title']} @ {j['company']}")
print()
print("🏢 Sources used (direct company / ATS):")
srcs = {}
for j in JOBS_AUG10_17:
    srcs[j["source"]] = srcs.get(j["source"], 0) + 1
for src, cnt in sorted(srcs.items()):
    print(f"   {src}: {cnt} job(s)")
