#!/usr/bin/env python3
"""
UK Visa Sponsorship Job Tracker — Aug 10-17, 2026
Abhinav Jha | AI Solution Engineer Lead | ML Architect | LLM Systems Specialist
"""

import openpyxl
import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# ─── Colour palette ──────────────────────────────────────────────────────────
HDR_FILL    = PatternFill("solid", fgColor="1F4E79")   # deep navy header
GREEN_FILL  = PatternFill("solid", fgColor="C6EFCE")   # CONFIRMED sponsorship
BLUE_FILL   = PatternFill("solid", fgColor="D9E1F2")   # LIKELY sponsorship
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")   # CHECK JD
ORANGE_FILL = PatternFill("solid", fgColor="FFD7AA")   # Needs Account
RED_FILL    = PatternFill("solid", fgColor="FFC7CE")   # Excluded / No sponsor
GREY_FILL   = PatternFill("solid", fgColor="F2F2F2")   # Alternate row

HDR_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(name="Calibri", bold=True, size=16, color="1F4E79")
LINK_FONT  = Font(name="Calibri", color="0563C1", underline="single", size=9)
BODY_FONT  = Font(name="Calibri", size=9)
BOLD_FONT  = Font(name="Calibri", bold=True, size=9)

BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)
WRAP = Alignment(wrap_text=True, vertical="center")

HEADERS = [
    "#", "Job Title", "Company", "Location", "Posted Date",
    "Salary", "Sponsorship Status", "Source", "Match %",
    "Apply Link", "Key Skills Match", "Notes"
]
COL_WIDTHS = [4, 38, 26, 20, 13, 16, 22, 10, 9, 42, 45, 38]

# ─── Job Data ─────────────────────────────────────────────────────────────────
# Status values: CONFIRMED | LIKELY | CHECK JD | NEEDS ACCOUNT | EXCLUDED
# Source: Indeed | Reed | LinkedIn | Glassdoor | TotalJobs | Google | Gov.uk

JOBS_AUG10_17 = [
    {
        "title": "Senior AI Engineer – Agentic & Generative AI",
        "company": "The Portfolio Group (SaaS Client)",
        "location": "Manchester (Office)",
        "posted": "August 13, 2026",
        "salary": "Not listed",
        "status": "LIKELY",
        "source": "Indeed",
        "match": "98%",
        "url": "https://to.indeed.com/aajdkrtxtr6x",
        "skills": "LangGraph, LangChain, Azure OpenAI, Azure AI Foundry, RAG, Agentic AI, LLM eval, multi-agent, Python",
        "notes": "Fast-growing SaaS. Recruitment agency post – contact agency to confirm sponsor status. Perfect skills match.",
    },
    {
        "title": "Head of AI",
        "company": "The Portfolio Group (Client Unnamed)",
        "location": "Manchester (Office)",
        "posted": "August 13, 2026",
        "salary": "£90,000 + benefits",
        "status": "LIKELY",
        "source": "Indeed",
        "match": "95%",
        "url": "https://to.indeed.com/aafpvn8zmfrk",
        "skills": "RAG, semantic search, LLM/GenAI, Azure/AWS/GCP, Python, PyTorch/TF, NLP, ML production, leadership",
        "notes": "Reports to CEO. Salary well above SW visa threshold. Recruitment agency – confirm end-client sponsor status.",
    },
    {
        "title": "Senior MLOps Engineer – Edge",
        "company": "Hudl",
        "location": "London (Hybrid/Remote UK)",
        "posted": "August 17, 2026",
        "salary": "Not listed",
        "status": "CONFIRMED",
        "source": "Indeed",
        "match": "80%",
        "url": "https://to.indeed.com/aa6j78f8w46c",
        "skills": "MLOps, CI/CD, Docker, Python, TensorRT, NVIDIA Jetson, edge inference, IaC, Kubernetes",
        "notes": "Hudl UK Limited CONFIRMED Skilled Worker Visa sponsor. Sports-tech, edge AI focus. MLOps skills fully align.",
    },
    {
        "title": "AI/ML-NLP-MLOps Engineer",
        "company": "w3global",
        "location": "Sheffield",
        "posted": "August 11, 2026",
        "salary": "Not listed (contract)",
        "status": "CHECK JD",
        "source": "Indeed",
        "match": "85%",
        "url": "https://to.indeed.com/aazlm4k8k2h2",
        "skills": "LLM, MLOps, Python, Agentic AI, prompt engineering, LangSmith, Java/Spring Boot, Kubernetes, AWS/GCP/Azure",
        "notes": "Fixed term contract. No explicit sponsorship stated. Confirm w3global sponsor status. Strong tech match.",
    },
    {
        "title": "Gen AI Engineer",
        "company": "Capgemini",
        "location": "London",
        "posted": "Recent (date TBC)",
        "salary": "£85,000–£150,000 (est.)",
        "status": "CONFIRMED",
        "source": "Google",
        "match": "90%",
        "url": "https://huntukvisasponsors.com/job/gen-ai-engineer-at-capgemini-2i3neaadmxgy",
        "skills": "GenAI pipelines, OpenAI/Azure OpenAI/Anthropic, RAG, FAISS/Pinecone/Azure AI Search, Python, LLMs, financial services",
        "notes": "Capgemini A-rated UK visa sponsor (confirmed). 8+ yrs exp preferred. Fintech/banking context. Check exact post date.",
    },
    {
        "title": "AI Consultant (LLM/RAG Specialist)",
        "company": "Undisclosed (via Reed)",
        "location": "Sheffield",
        "posted": "~Aug 10–11, 2026",
        "salary": "Not listed",
        "status": "CHECK JD",
        "source": "Reed",
        "match": "85%",
        "url": "https://www.reed.co.uk/jobs/ai-consultant/57208990",
        "skills": "Vector databases, embeddings, RAG, LLM orchestration frameworks",
        "notes": "Posted ~1 week ago from Aug 17. Full JD blocked. Check sponsorship on Reed listing. Strong LLM/RAG match.",
    },
    {
        "title": "Machine Learning & AI Engineer (LLMs & GenAI)",
        "company": "Get Swarms Limited",
        "location": "Remote (UK)",
        "posted": "August 11, 2026",
        "salary": "Not listed",
        "status": "CHECK JD",
        "source": "Gov.uk (FindAJob)",
        "match": "88%",
        "url": "https://findajob.dwp.gov.uk/details/16978629",
        "skills": "LLMs, Generative AI, production ML deployment, NLP",
        "notes": "Fully remote, permanent. Posted on official UK Gov FindAJob. Confirm sponsor status with company directly.",
    },
    {
        "title": "Data Scientist",
        "company": "Link Scheme Ltd (LINK ATM Network)",
        "location": "Harrogate (Hybrid)",
        "posted": "August 11, 2026",
        "salary": "£39,000–£49,000",
        "status": "CHECK JD",
        "source": "Indeed",
        "match": "68%",
        "url": "https://to.indeed.com/aahjsknnbmx4",
        "skills": "Python, R, SQL, ML models, statistical analysis, ArcGIS/GIS, data visualisation, reporting",
        "notes": "⚠️ Salary starts £39k (below £41,700 SW visa threshold). Application form asks about sponsorship – confirm before applying.",
    },
]

# Additional sponsored jobs found outside Aug 10-17 (for history sheet)
JOBS_HISTORY_EXTRA = [
    {
        "title": "AI Agent & Machine Learning Engineer",
        "company": "Investigo",
        "location": "United Kingdom (Remote)",
        "posted": "July 17, 2026",
        "salary": "Not listed",
        "status": "CONFIRMED",
        "source": "Jaabz",
        "match": "88%",
        "url": "https://jaabz.com/jobs/249859-artificial-intelligence-engineer",
        "skills": "AI agents, LLM frameworks, agentic workflows, Python, production ML",
        "notes": "Jaabz = specialist visa sponsorship board (all listings confirmed). July post – outside Aug 10-17 window.",
    },
    {
        "title": "AI Engineer (Agentic Workflows, LLM, LangGraph)",
        "company": "Opus Recruitment Solutions (EdTech Client)",
        "location": "United Kingdom (Remote)",
        "posted": "May 19, 2026",
        "salary": "Not listed",
        "status": "CONFIRMED",
        "source": "Jaabz",
        "match": "95%",
        "url": "https://jaabz.com/jobs/216074-artificial-intelligence-engineer",
        "skills": "LangGraph (22-agent platform), LangChain, LangSmith, multi-agent AI, prompt engineering, tool-calling",
        "notes": "All Jaabz listings = confirmed sponsorship. May post – outside Aug 10-17, still worth applying.",
    },
    {
        "title": "Senior ML Engineer – Fintech",
        "company": "Undisclosed (UK Sponsor via Passion Project)",
        "location": "London",
        "posted": "2026",
        "salary": "Not listed",
        "status": "CONFIRMED",
        "source": "Google",
        "match": "82%",
        "url": "https://www.passion-project.co.uk/jobs/269702",
        "skills": "Machine learning, Python, fintech domain, production ML",
        "notes": "Listed via UK sponsor recruiter. Date uncertain. Confirm posting date on site.",
    },
]

# ─── Helpers ──────────────────────────────────────────────────────────────────
def status_fill(status):
    return {
        "CONFIRMED": GREEN_FILL,
        "LIKELY":    BLUE_FILL,
        "CHECK JD":  YELLOW_FILL,
        "NEEDS ACCOUNT": ORANGE_FILL,
        "EXCLUDED":  RED_FILL,
    }.get(status, GREY_FILL)

def add_header_row(ws, row_num=2):
    for c, (h, w) in enumerate(zip(HEADERS, COL_WIDTHS), 1):
        cell = ws.cell(row=row_num, column=c, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[row_num].height = 28

def write_job_row(ws, row_num, idx, job, alt=False):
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
        job["match"],
        job["url"],
        job["skills"],
        job["notes"],
    ]
    for c, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=c, value=val)
        cell.fill = fill
        cell.border = BORDER
        cell.alignment = WRAP
        if c == 10:  # URL column
            cell.font = LINK_FONT
            cell.hyperlink = val
            cell.value = "🔗 Apply Here"
        elif c == 7:  # Status
            cell.font = BOLD_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c in (1, 8, 9):
            cell.font = BODY_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.font = BODY_FONT
    ws.row_dimensions[row_num].height = 52

def add_title_banner(ws, title_text, subtitle):
    ws.merge_cells("A1:L1")
    cell = ws["A1"]
    cell.value = title_text
    cell.font = TITLE_FONT
    cell.fill = PatternFill("solid", fgColor="EBF3FB")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cell.border = Border(bottom=Side(style="medium", color="1F4E79"))
    ws.row_dimensions[1].height = 36

def add_legend(ws, start_row):
    legends = [
        ("CONFIRMED", GREEN_FILL, "Company is registered UK Skilled Worker Visa sponsor"),
        ("LIKELY",    BLUE_FILL,  "Strong indicator of sponsorship (salary, company size, recruiter note)"),
        ("CHECK JD",  YELLOW_FILL,"Sponsorship status not confirmed — check job description / contact employer"),
        ("NEEDS ACCOUNT", ORANGE_FILL, "Platform requires new account creation — waiting for user"),
    ]
    r = start_row
    ws.cell(row=r, column=1, value="LEGEND").font = BOLD_FONT
    ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor="DDDDDD")
    r += 1
    for status, fill, desc in legends:
        ws.merge_cells(f"A{r}:C{r}")
        c = ws.cell(row=r, column=1, value=f"  {status}")
        c.fill = fill
        c.font = Font(name="Calibri", bold=True, size=9)
        c.alignment = Alignment(vertical="center")
        ws.merge_cells(f"D{r}:L{r}")
        d = ws.cell(row=r, column=4, value=desc)
        d.font = Font(name="Calibri", size=9)
        d.fill = fill
        d.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 18
        r += 1
    return r


# ─── Build workbook ───────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

# ── Sheet 1: Aug 10-17 Jobs ──────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Aug 10-17 (Main)"
ws1.sheet_view.showGridLines = False

add_title_banner(ws1,
    "🇬🇧 UK Visa Sponsorship Jobs — Aug 10–17, 2026",
    "Abhinav Jha | AI Solution Engineer Lead | ML Architect | LLM Systems Specialist"
)

# Sub-header info row
ws1.merge_cells("A2:L2")
info = ws1["A2"]
info.value = ("Candidate: Abhinav Jha  |  Bradford, UK  |  Skilled Worker Visa (valid to 2029)  |  "
              "8+ yrs: LLM/RAG/LangChain/LangGraph, Azure OpenAI, FAISS, Multi-Agent AI, MLOps, Python, PyTorch/TF  |  "
              "Date range: 10 Aug – 17 Aug 2026  |  Generated: 17 Aug 2026")
info.font = Font(name="Calibri", italic=True, size=8, color="595959")
info.fill = PatternFill("solid", fgColor="F5F5F5")
info.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
ws1.row_dimensions[2].height = 24

add_header_row(ws1, row_num=3)

for i, job in enumerate(JOBS_AUG10_17, 1):
    write_job_row(ws1, 3 + i, i, job)

# Summary stats
sr = 3 + len(JOBS_AUG10_17) + 2
ws1.merge_cells(f"A{sr}:L{sr}")
ws1.cell(row=sr, column=1, value=f"Total jobs found (Aug 10–17): {len(JOBS_AUG10_17)}  |  "
         f"Confirmed Sponsorship: {sum(1 for j in JOBS_AUG10_17 if j['status']=='CONFIRMED')}  |  "
         f"Likely: {sum(1 for j in JOBS_AUG10_17 if j['status']=='LIKELY')}  |  "
         f"Check JD: {sum(1 for j in JOBS_AUG10_17 if j['status']=='CHECK JD')}"
).font = Font(name="Calibri", bold=True, size=9, color="1F4E79")
ws1.row_dimensions[sr].height = 18

add_legend(ws1, sr + 2)

ws1.freeze_panes = "B4"
ws1.auto_filter.ref = f"A3:L{3+len(JOBS_AUG10_17)}"

# ── Sheet 2: All Jobs History ─────────────────────────────────────────────────
ws2 = wb.create_sheet("All Jobs History")
ws2.sheet_view.showGridLines = False
add_title_banner(ws2, "📋 All Jobs History — UK Visa Sponsorship AI/ML Roles", "")
add_header_row(ws2, row_num=2)

ALL_JOBS = JOBS_AUG10_17 + JOBS_HISTORY_EXTRA
for i, job in enumerate(ALL_JOBS, 1):
    write_job_row(ws2, 2 + i, i, job)

ws2.freeze_panes = "B3"
ws2.auto_filter.ref = f"A2:L{2+len(ALL_JOBS)}"
for c, w in enumerate(COL_WIDTHS, 1):
    ws2.column_dimensions[get_column_letter(c)].width = w

# ── Sheet 3: Search Links ─────────────────────────────────────────────────────
ws3 = wb.create_sheet("Search Links")
ws3.sheet_view.showGridLines = False
add_title_banner(ws3, "🔍 Job Board Search Links — UK Sponsorship AI/ML Roles", "")

links = [
    ("Platform", "Search URL", "Description"),
    ("Indeed UK", "https://uk.indeed.com/q-ai-engineer-uk-visa-sponsorship-jobs.html", "AI Engineer Visa Sponsorship — Indeed UK"),
    ("Indeed UK", "https://uk.indeed.com/q-machine-learning-visa-sponsor-jobs.html", "Machine Learning Visa Sponsor — Indeed UK"),
    ("Glassdoor UK (London)", "https://www.glassdoor.co.uk/Job/london-ai-engineer-visa-sponsorship-jobs-SRCH_IL.0,6_IC2671300_KO7,35.htm", "179 AI Engineer Visa Sponsorship Jobs — London"),
    ("Glassdoor UK (All)", "https://www.glassdoor.co.uk/Job/united-kingdom-ai-engineer-visa-sponsorship-jobs-SRCH_IL.0,14_IN2_KO15,43.htm", "351 AI Engineer Visa Sponsorship — UK"),
    ("Hunt UK Visa Sponsors", "https://huntukvisasponsors.com/jobs/role/ai-engineer", "AI Engineer Jobs (confirmed UK sponsors only)"),
    ("Hunt UK Visa Sponsors ML", "https://huntukvisasponsors.com/jobs/role/machine-learning-engineer", "ML Engineer Jobs (confirmed UK sponsors only)"),
    ("Jaabz — AI/ML", "https://jaabz.com/jobs/category/machine-learning", "AI/ML with Visa Sponsorship + Relocation"),
    ("Jaabz — Visa ML", "https://jaabz.com/jobs/machine-learning/visasponsorship", "ML Jobs — Visa Sponsorship Confirmed"),
    ("Reed — Visa Sponsorship", "https://www.reed.co.uk/jobs/visa-sponsorship-jobs", "Reed.co.uk All Visa Sponsorship Jobs"),
    ("Reed — ML London", "https://www.reed.co.uk/jobs/machine-learning-engineer-jobs-in-london", "Reed ML Engineer Jobs in London"),
    ("TotalJobs — AI UK", "https://www.totaljobs.com/jobs/ai-engineer", "TotalJobs AI Engineer UK"),
    ("LinkedIn — AI Visa UK", "https://uk.linkedin.com/jobs/search?keywords=AI+engineer+visa+sponsorship&location=United+Kingdom", "LinkedIn AI Engineer UK with Visa"),
    ("FindAJob Gov.uk", "https://findajob.dwp.gov.uk/search?q=machine+learning+AI+engineer&loc=United+Kingdom&pp=25&s=date", "UK Gov official job board — AI/ML"),
    ("IT Jobs Watch — AI UK", "https://www.itjobswatch.co.uk/find/Artificial-Intelligence-Engineer-jobs-in-UK", "IT Jobs Watch — AI Engineer UK"),
    ("IT Jobs Watch — LLM", "https://www.itjobswatch.co.uk/find/LLM-jobs-in-England", "IT Jobs Watch — LLM Jobs England"),
    ("Sponsor Companies UK", "https://sponsorcompanies.co.uk/resources/uk-data-science-and-ai-sponsor-companies-market-opportunities", "1200+ Data Science & AI Sponsor Companies UK"),
    ("JobVisa.co.uk — AI", "https://jobvisa.co.uk/job-category/ai/", "JobVisa — AI Jobs with UK Sponsorship"),
    ("Jooble UK ML Sponsor", "https://uk.jooble.org/jobs-machine-learning-visa-sponsorship", "Jooble ML Visa Sponsorship UK"),
    ("UK Visa Jobs — Guide", "https://ukvisajobs.com/resources/how-to-find-jobs-in-ai-and-machine-learning-with-visa-sponsorship-in-the-uk-in-2025-2026-1765830636", "How to Find AI/ML Jobs with Visa Sponsorship UK 2026"),
]

ws3.column_dimensions["A"].width = 24
ws3.column_dimensions["B"].width = 72
ws3.column_dimensions["C"].width = 48

for r, (plat, url, desc) in enumerate(links, 2):
    row_fill = PatternFill("solid", fgColor="EBF3FB") if r == 2 else (GREY_FILL if r % 2 == 0 else PatternFill("solid", fgColor="FFFFFF"))

    pa = ws3.cell(row=r, column=1, value=plat)
    pa.font = BOLD_FONT if r > 2 else HDR_FONT
    pa.fill = row_fill if r > 2 else HDR_FILL
    pa.border = BORDER
    pa.alignment = Alignment(vertical="center", wrap_text=True)

    ub = ws3.cell(row=r, column=2)
    if r > 2:
        ub.value = "🔗 " + url[:65] + ("…" if len(url) > 65 else "")
        ub.hyperlink = url
        ub.font = LINK_FONT
        ub.fill = row_fill
    else:
        ub.value = "Search URL"
        ub.font = HDR_FONT
        ub.fill = HDR_FILL
    ub.border = BORDER
    ub.alignment = Alignment(vertical="center", wrap_text=True)

    dc = ws3.cell(row=r, column=3, value=desc if r > 2 else "Description")
    dc.font = BODY_FONT if r > 2 else HDR_FONT
    dc.fill = row_fill if r > 2 else HDR_FILL
    dc.border = BORDER
    dc.alignment = Alignment(vertical="center", wrap_text=True)
    ws3.row_dimensions[r].height = 20

ws3.freeze_panes = "A3"

# ── Save ──────────────────────────────────────────────────────────────────────
OUTPUT = "uk_sponsorship_jobs_abhinav.xlsx"
wb.save(OUTPUT)
print(f"✅ Saved: {OUTPUT}")
print(f"   Sheet 1 (Aug 10-17): {len(JOBS_AUG10_17)} jobs")
print(f"   Sheet 2 (All History): {len(ALL_JOBS)} jobs")
print(f"   Sheet 3: {len(links)-1} search links")
print(f"\n📊 Sponsorship breakdown (Aug 10-17):")
for s in ["CONFIRMED","LIKELY","CHECK JD"]:
    n = sum(1 for j in JOBS_AUG10_17 if j["status"]==s)
    print(f"   {s}: {n}")
