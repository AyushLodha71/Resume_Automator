#!/usr/bin/env python3
"""
Automated Resume Generator
By: Ayush Lodha
Uses Gemini 2.0 Flash to score job fit and generate tailored resumes
"""

import os
import re
import sys
import json
import requests
from datetime import datetime
from bs4 import BeautifulSoup
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
GEMINI_API_KEY = "YOUR_GEMINI_API_KEY_HERE"  # Replace with your key
SCORE_THRESHOLD = 7  # Minimum score to generate resume
OUTPUT_DIR = os.path.expanduser("~/Desktop/Resume/Automated")

# ─────────────────────────────────────────────
# CANDIDATE PROFILE (Master Resume Data)
# ─────────────────────────────────────────────
CANDIDATE_PROFILE = """
NAME: Your Name
PHONE: Your Phone Number
EMAIL: your.email@gmail.com
LINKEDIN: linkedin.com/in/your-profile
GITHUB: github.com/your-username

EDUCATION:
- University of Waterloo | Bachelor of Mathematics (Honours), Co-operative Program | Sep 2025 – Apr 2030 | Cumulative GPA: 85.30/100 | President's Scholarship (2026)

EXPERIENCE:
1. Technical Lead | Riipen Labs x 2nd Nature Safety | Mar 2026 | Remote
   - Led technical planning for a client-facing customer acquisition project, defining implementation roadmaps for website redesign and AI chatbot integration for a Canadian health & safety small business under time pressure.
   - Researched and compared 10+ developer platforms with live-scraped pricing data, building a tiered cost-benefit framework ($500–$5,000+) across three implementation levels to guide vendor selection decisions.
   - Evaluated AI chatbot adoption trends and Ottawa market competitive landscape, identifying a first-mover differentiation opportunity as no local competitor had implemented AI customer service tools.
   - Delivered structured vendor recommendations with cost estimates, timelines, and risk trade-offs to support client hiring and implementation decisions.

2. Associate Team Lead – Communications | Council of India Societies of Edmonton – Youth Wing | Oct 2024 – Jul 2025 | Edmonton, Canada
   - Led and coordinated a cross-functional team of ~7 members across 5+ organizational events, managing planning, stakeholder communication, and execution in a client-facing environment.
   - Automated an emailing workflow by integrating Google Docs with Gmail, eliminating ~2 hours of manual work per use.
   - Maintained clear documentation and communication standards across all initiatives, ensuring accountability and knowledge-sharing.

PROJECTS:
1. FraudGraph | Python, Pandas, NetworkX, Matplotlib, Cryptography | May 2026
   - Built a graph-based financial fraud detection system on the real IEEE-CIS dataset (590,540 labeled credit card transactions), implementing multi-dimensional Z-score anomaly scoring across 15 features (TransactionAmt + C1–C14) with vectorized pandas for performance.
   - Implemented a cryptographic audit trail using SHA-256 tamper detection and ECDSA digital signatures to authenticate investigation reports, with output structured to FINTRAC compliance standards.
   - Made independent design decisions including: minimum 20-transaction baseline threshold (excludes 8.6% of transactions for statistical reliability), C1–C14 feature selection over V columns after empirical F1 testing, and vectorized pandas over row-by-row apply() after identifying performance bottleneck.

2. AGAMI-AI | Python, Gemini API, OpenAI API | Oct – Dec 2024
   - Built a local AI agent that captures voice commands, routes them to Gemini API, and autonomously executes system-level actions — opening apps, running searches, reading/writing files, and executing dynamically generated Python scripts.
   - Implemented screen-awareness by capturing screenshots and passing them to Gemini's vision API, enabling the assistant to read on-screen content and provide context-aware responses and OS-level automation.
   - Designed the architecture to support cross-platform compatibility with minimal prompt-level adjustments, keeping the codebase modular and extensible.

3. Google Docs Clone | Python, FastAPI, MySQL, Redis, WebSocket, Quill.js, Gemini AI | Dec 2025 – Jan 2026
   - Built a real-time collaborative document editor with FastAPI, MySQL, Redis-backed WebSocket sync, and Quill.js frontend, integrating Gemini AI for intelligent document editing via natural language commands.
   - Designed and enforced a role-based permissions system governing document access and editing rights across a distributed system.
   - Leveraged Redis caching for real-time collaboration and integrated third-party AI and cloud components, gaining exposure to data security, third-party risk, and system availability trade-offs.

4. Splitwise Mobile | Java, Spring Boot, MySQL, REST API, Android Studio | Mar – Dec 2025
   - Designed and built a RESTful API using Spring Boot to manage complex relational data and many-to-many user relationships, with an automated expense-splitting engine.
   - Implemented secure authentication and persistent data storage via MySQL on cPanel shared hosting, and orchestrated cloud deployment on Render for 24/7 API availability.

5. OverTheWire: Bandit | Bash, Linux, Network Security, Git | Feb 2026
   - Completed 34 levels of a gamified Linux security environment, analyzing OS-level access controls, file permissions (rwx), and ownership structures — directly relevant to IT General Controls (ITGC).
   - Used SSH, OpenSSL, Ncat, and Telnet to troubleshoot network security issues; wrote Bash scripts to automate control-testing tasks and documented all solutions in a GitHub repository.

6. JPMorgan Chase Virtual Job Simulation | Java, Spring Boot, Apache Kafka, REST API, H2 | Nov – Dec 2025
   - Built and configured a Spring Boot backend to process high-volume financial transaction data, integrating Apache Kafka to handle real-time data streams.
   - Developed REST APIs and integrated an external Incentive API using H2 database for persistent storage.

7. System Recovery & OS Administration | Kali Linux, Windows, BIOS/UEFI | Apr 2025
   - Executed emergency system recovery using Live-Boot environments to bypass authentication on locked workstations.
   - Configured BIOS/UEFI boot priorities and managed filesystem mounting to perform offline OS repairs.

8. Malware Remediation | Windows, Sysinternals, Task Manager | May 2025
   - Identified and neutralized malicious software by analyzing system resource usage and terminating rogue process trees.
   - Audited startup applications and services to prevent malware from re-establishing persistence.

TECHNICAL SKILLS:
- Languages: Java, Python, Bash Scripting, SQL (MySQL, MongoDB), Visual Basic, Racket
- Frameworks & Technologies: Spring Boot, FastAPI, REST APIs, Apache Kafka, Redis, WebSocket
- AI & Data: Gemini API, OpenAI API, Scikit-learn, Pandas, NumPy, Matplotlib, Jupyter Notebooks
- Cryptography & Security: SHA-256, ECDSA, FINTRAC Compliance, Linux (Advanced CLI), SSH, OpenSSL, Nmap, Ncat, TCP/IP, System Recovery, BIOS/UEFI, Malware Remediation
- Developer Tools & Cloud: Git, GitHub, Docker, Postman, Maven, VS Code, IntelliJ, Android Studio, Render
- Databases: MySQL, MongoDB, Redis, H2

CERTIFICATIONS:
- JPMorgan Chase Advanced Software Engineering Virtual Job Simulation – The Forage (Nov–Dec 2025)
- MongoDB Basics Certificate (Oct 2025)
"""

# ─────────────────────────────────────────────
# COLORS & STYLING
# ─────────────────────────────────────────────
DARK = RGBColor(0x1F, 0x2D, 0x3D)
ACCENT = RGBColor(0x1A, 0x52, 0x76)
GRAY = RGBColor(0x55, 0x55, 0x55)

def setup_gemini():
    """Initialize Gemini API"""
    genai.configure(api_key=GEMINI_API_KEY)
    return genai.GenerativeModel("models/gemini-2.5-flash")

def scrape_job(url):
    """Scrape job description from URL"""
    print(f"\n🔍 Scraping job posting from: {url}")
    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }
    try:
        response = requests.get(url, headers=headers, timeout=15)
        response.raise_for_status()
        soup = BeautifulSoup(response.text, "html.parser")

        # Remove noise
        for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
            tag.decompose()

        text = soup.get_text(separator="\n")
        # Clean up whitespace
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        text = "\n".join(lines)

        # Limit to 4000 chars to avoid token overflow
        if len(text) > 4000:
            text = text[:4000] + "...[truncated]"

        print(f"✅ Successfully scraped {len(text)} characters")
        return text

    except Exception as e:
        print(f"❌ Failed to scrape URL: {e}")
        print("💡 Tip: Some job boards block scrapers. Try pasting the job description manually.")
        manual = input("\nPaste the job description here (press Enter twice when done):\n")
        lines = []
        while True:
            line = input()
            if line == "":
                break
            lines.append(line)
        return manual + "\n".join(lines)

def score_job(model, job_text):
    """Score candidate fit for the job using Gemini"""
    print("\n🤖 Analyzing job fit with Gemini...")

    prompt = f"""You are an expert career advisor and resume screener.

Below is a candidate's full profile and a job description.
Your task is to score how well the candidate fits the job on a scale of 1-10.

CANDIDATE PROFILE:
{CANDIDATE_PROFILE}

JOB DESCRIPTION:
{job_text}

Respond ONLY in this exact JSON format (no markdown, no extra text):
{{
  "score": <number 1-10, can be decimal like 7.5>,
  "company": "<company name, max 20 chars, no spaces use underscores>",
  "role": "<job title, max 25 chars, no spaces use underscores>",
  "strengths": ["<strength in plain English with spaces, not underscores>", "<strength 2>", "<strength 3>"],
  "gaps": ["<gap in plain English with spaces, not underscores>", "<gap 2>"],
  "recommendation": "<one sentence on whether to apply and why>"
}}"""

    response = model.generate_content(prompt)
    raw = response.text.strip()

    # Strip markdown if present
    raw = re.sub(r"```json|```", "", raw).strip()

    try:
        result = json.loads(raw)
        return result
    except json.JSONDecodeError:
        # Try to extract JSON from response
        match = re.search(r'\{.*\}', raw, re.DOTALL)
        if match:
            return json.loads(match.group())
        raise ValueError(f"Could not parse Gemini response: {raw}")

def generate_resume_content(model, job_text, score_data):
    """Generate tailored resume content using Gemini"""
    print("\n✍️  Generating tailored resume content...")

    prompt = f"""You are an expert resume writer. Create a tailored 1-page resume for the candidate below, optimized for the specific job description.

CANDIDATE PROFILE:
{CANDIDATE_PROFILE}

JOB DESCRIPTION:
{job_text}

STRICT INSTRUCTIONS:
- Select EXACTLY 3 projects maximum — pick the most relevant ones only
- Each project gets EXACTLY 2-3 bullet points, no more
- Each experience role gets EXACTLY 2 bullet points, no more
- Keep bullets concise but substantive — aim for 20-35 words, never exceed 40 words
- Every bullet must include specific technical details, numbers, or outcomes — no vague generic statements
- NEVER mention the company name anywhere inside bullet points
- NEVER use phrases like "aligning with [company]" or "as required by [company]" inside bullets
- Use keywords from the job description naturally but only where genuinely applicable
- Select only the most relevant skills — keep skills section tight
- Do NOT invent or exaggerate experience
- Do NOT include projects or skills not in the candidate profile
- Do NOT include NetworkX, Dijkstra, Knapsack, Community Detection — these are not complete yet

Respond ONLY in this exact JSON format (no markdown, no extra text):
{{
  "summary_not_needed": true,
  "experience": [
    {{
      "title": "<job title>",
      "org": "<organization>",
      "date": "<date range>",
      "location": "<location>",
      "bullets": ["<bullet 1, specific and substantive>", "<bullet 2, specific and substantive>"]
    }}
  ],
  "projects": [
    {{
      "name": "<project name>",
      "tech": "<tech stack, remove NetworkX if present>",
      "date": "<date>",
      "bullets": ["<bullet 1, specific with technical details>", "<bullet 2, specific with technical details>", "<bullet 3, specific with technical details>"]
    }}
  ],
  "skills": {{
    "Languages": "<comma separated>",
    "Frameworks & AI": "<comma separated>",
    "Tools & Security": "<comma separated>",
    "Databases": "<comma separated>"
  }},
  "certifications": ["<cert 1>", "<cert 2>"]
}}"""

    response = model.generate_content(prompt)
    raw = response.text.strip()
    raw = re.sub(r"```json|```", "", raw).strip()

    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        match = re.search(r'\{.*\}', raw, re.DOTALL)
        if match:
            return json.loads(match.group())
        raise ValueError(f"Could not parse resume content: {raw}")

def calculate_spacing(resume_data):
    """
    Calculate optimal spacing based on content volume to fit exactly 1 page.
    More content = tighter spacing. Less content = looser spacing.
    """
    # Count total bullet points
    exp_bullets = sum(len(e.get("bullets", [])) for e in resume_data.get("experience", []))
    proj_bullets = sum(len(p.get("bullets", [])) for p in resume_data.get("projects", []))
    num_projects = len(resume_data.get("projects", []))
    num_exp = len(resume_data.get("experience", []))
    num_skills = len(resume_data.get("skills", {}))
    total_bullets = exp_bullets + proj_bullets

    # Estimate total lines (rough)
    total_lines = (
        2 +           # name + contact
        3 +           # education header + 2 lines
        num_exp * 2 + # experience headers
        num_projects * 2 +  # project headers
        total_bullets +     # bullet lines (some wrap)
        num_skills + 2      # skills lines
    )

    # Calibrate spacing based on content density
    if total_lines >= 38:
        # Very dense — tight spacing
        return {
            "section_before": 100, "section_after": 35,
            "role_before": 60, "role_after": 6,
            "sub_after": 16, "bullet_after": 18,
            "skill_before": 26
        }
    elif total_lines >= 32:
        # Dense — moderate spacing
        return {
            "section_before": 130, "section_after": 45,
            "role_before": 75, "role_after": 8,
            "sub_after": 20, "bullet_after": 24,
            "skill_before": 32
        }
    elif total_lines >= 26:
        # Medium — comfortable spacing
        return {
            "section_before": 160, "section_after": 55,
            "role_before": 90, "role_after": 10,
            "sub_after": 26, "bullet_after": 32,
            "skill_before": 40
        }
    else:
        # Light — generous spacing to fill page
        return {
            "section_before": 200, "section_after": 65,
            "role_before": 110, "role_after": 12,
            "sub_after": 32, "bullet_after": 42,
            "skill_before": 52
        }


def add_horizontal_line(paragraph):
    """Add a horizontal line under a paragraph"""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '1A5276')
    pBdr.append(bottom)
    pPr.append(pBdr)

def set_paragraph_spacing(paragraph, before=0, after=0):
    """Set spacing before and after paragraph"""
    pPr = paragraph._p.get_or_add_pPr()
    pSpacing = OxmlElement('w:spacing')
    pSpacing.set(qn('w:before'), str(before))
    pSpacing.set(qn('w:after'), str(after))
    pPr.append(pSpacing)

def add_section_header(doc, title):
    """Add a styled section header with underline"""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=160, after=50)
    add_horizontal_line(p)
    run = p.add_run(title.upper())
    run.bold = True
    run.font.size = Pt(10.5)
    run.font.color.rgb = ACCENT
    run.font.name = "Arial"
    return p

def add_role_header(doc, left, right):
    """Add role title with date on right"""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=80, after=8)
    run_left = p.add_run(left)
    run_left.bold = True
    run_left.font.size = Pt(10)
    run_left.font.color.rgb = DARK
    run_left.font.name = "Arial"

    # Tab to right align date
    p.add_run("\t")
    run_right = p.add_run(right)
    run_right.font.size = Pt(9.5)
    run_right.font.color.rgb = GRAY
    run_right.font.name = "Arial"

    # Set tab stop at right margin
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement('w:tabs')
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:pos'), '9360')
    tabs.append(tab)
    pPr.append(tabs)
    return p

def add_sub_line(doc, left, right=""):
    """Add italic subtitle line"""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=0, after=22)
    run_left = p.add_run(left)
    run_left.italic = True
    run_left.font.size = Pt(9.5)
    run_left.font.color.rgb = GRAY
    run_left.font.name = "Arial"
    if right:
        p.add_run("\t")
        run_right = p.add_run(right)
        run_right.italic = True
        run_right.font.size = Pt(9.5)
        run_right.font.color.rgb = GRAY
        run_right.font.name = "Arial"

        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        pPr = p._p.get_or_add_pPr()
        tabs = OxmlElement('w:tabs')
        tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'right')
        tab.set(qn('w:pos'), '9360')
        tabs.append(tab)
        pPr.append(tabs)
    return p

def add_bullet(doc, text):
    """Add a bullet point"""
    p = doc.add_paragraph(style='List Bullet')
    set_paragraph_spacing(p, before=0, after=28)
    run = p.add_run(text)
    run.font.size = Pt(9.5)
    run.font.color.rgb = DARK
    run.font.name = "Arial"
    return p

def add_skill_line(doc, label, value):
    """Add a skill line with bold label"""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=36, after=0)
    run_label = p.add_run(f"{label}: ")
    run_label.bold = True
    run_label.font.size = Pt(9.5)
    run_label.font.color.rgb = DARK
    run_label.font.name = "Arial"
    run_value = p.add_run(value)
    run_value.font.size = Pt(9.5)
    run_value.font.color.rgb = DARK
    run_value.font.name = "Arial"
    return p

def build_resume_docx(resume_data, output_path):
    """Build the actual .docx resume file"""
    doc = Document()

    # Calculate optimal spacing for this content
    sp = calculate_spacing(resume_data)

    # Page margins
    section = doc.sections[0]
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    # Remove default paragraph spacing
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(9.5)

    # ── NAME ──
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(name_para, before=0, after=30)
    name_run = name_para.add_run("Ayush Lodha")
    name_run.bold = True
    name_run.font.size = Pt(20)
    name_run.font.color.rgb = DARK
    name_run.font.name = "Arial"

    # ── CONTACT ──
    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(contact_para, before=0, after=0)
    contact_run = contact_para.add_run(
        "Your Phone  |  your.email@gmail.com  |  linkedin.com/in/your-profile  |  github.com/your-username"
    )
    contact_run.font.size = Pt(9)
    contact_run.font.color.rgb = GRAY
    contact_run.font.name = "Arial"

    # ── EDUCATION ──
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=sp["section_before"], after=sp["section_after"])
    add_horizontal_line(p)
    r = p.add_run("EDUCATION")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = ACCENT; r.font.name = "Arial"

    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=sp["role_before"], after=sp["role_after"])
    p._p.get_or_add_pPr()
    tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right'); tab.set(qn('w:pos'), '9360')
    tabs.append(tab); p._p.get_or_add_pPr().append(tabs)
    rl = p.add_run("University of Waterloo"); rl.bold = True; rl.font.size = Pt(10); rl.font.color.rgb = DARK; rl.font.name = "Arial"
    p.add_run("\t")
    rr = p.add_run("Waterloo, Canada"); rr.font.size = Pt(9.5); rr.font.color.rgb = GRAY; rr.font.name = "Arial"

    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=0, after=sp["sub_after"])
    rl = p.add_run("Bachelor of Mathematics (Honours)  |  Cumulative GPA: 85.30/100  |  President's Scholarship (2026)")
    rl.italic = True; rl.font.size = Pt(9.5); rl.font.color.rgb = GRAY; rl.font.name = "Arial"
    p.add_run("\t")
    rr = p.add_run("Sep. 2025 – April 2030"); rr.italic = True; rr.font.size = Pt(9.5); rr.font.color.rgb = GRAY; rr.font.name = "Arial"
    tabs2 = OxmlElement('w:tabs'); tab2 = OxmlElement('w:tab')
    tab2.set(qn('w:val'), 'right'); tab2.set(qn('w:pos'), '9360')
    tabs2.append(tab2); p._p.get_or_add_pPr().append(tabs2)

    # ── EXPERIENCE ──
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=sp["section_before"], after=sp["section_after"])
    add_horizontal_line(p)
    r = p.add_run("EXPERIENCE")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = ACCENT; r.font.name = "Arial"

    for exp in resume_data.get("experience", []):
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=sp["role_before"], after=sp["role_after"])
        tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'right'); tab.set(qn('w:pos'), '9360')
        tabs.append(tab); p._p.get_or_add_pPr().append(tabs)
        rl = p.add_run(exp["title"]); rl.bold = True; rl.font.size = Pt(10); rl.font.color.rgb = DARK; rl.font.name = "Arial"
        p.add_run("\t")
        rr = p.add_run(exp.get("date", "")); rr.font.size = Pt(9.5); rr.font.color.rgb = GRAY; rr.font.name = "Arial"

        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=0, after=sp["sub_after"])
        rl = p.add_run(exp["org"]); rl.italic = True; rl.font.size = Pt(9.5); rl.font.color.rgb = GRAY; rl.font.name = "Arial"
        if exp.get("location"):
            p.add_run("\t")
            rr = p.add_run(exp["location"]); rr.italic = True; rr.font.size = Pt(9.5); rr.font.color.rgb = GRAY; rr.font.name = "Arial"
            tabs2 = OxmlElement('w:tabs'); tab2 = OxmlElement('w:tab')
            tab2.set(qn('w:val'), 'right'); tab2.set(qn('w:pos'), '9360')
            tabs2.append(tab2); p._p.get_or_add_pPr().append(tabs2)

        for b in exp.get("bullets", []):
            p = doc.add_paragraph(style='List Bullet')
            set_paragraph_spacing(p, before=0, after=sp["bullet_after"])
            r = p.add_run(b); r.font.size = Pt(9.5); r.font.color.rgb = DARK; r.font.name = "Arial"

    # ── PROJECTS ──
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=sp["section_before"], after=sp["section_after"])
    add_horizontal_line(p)
    r = p.add_run("PROJECTS")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = ACCENT; r.font.name = "Arial"

    for proj in resume_data.get("projects", []):
        proj_title = f"{proj['name']}  |  {proj['tech']}"
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=sp["role_before"], after=sp["role_after"])
        tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'right'); tab.set(qn('w:pos'), '9360')
        tabs.append(tab); p._p.get_or_add_pPr().append(tabs)
        rl = p.add_run(proj_title); rl.bold = True; rl.font.size = Pt(10); rl.font.color.rgb = DARK; rl.font.name = "Arial"
        p.add_run("\t")
        rr = p.add_run(proj.get("date", "")); rr.font.size = Pt(9.5); rr.font.color.rgb = GRAY; rr.font.name = "Arial"

        for b in proj.get("bullets", []):
            p = doc.add_paragraph(style='List Bullet')
            set_paragraph_spacing(p, before=0, after=sp["bullet_after"])
            r = p.add_run(b); r.font.size = Pt(9.5); r.font.color.rgb = DARK; r.font.name = "Arial"

    # ── SKILLS ──
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=sp["section_before"], after=sp["section_after"])
    add_horizontal_line(p)
    r = p.add_run("TECHNICAL SKILLS")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = ACCENT; r.font.name = "Arial"

    skills = resume_data.get("skills", {})
    for label, value in skills.items():
        if value:
            p = doc.add_paragraph()
            set_paragraph_spacing(p, before=sp["skill_before"], after=0)
            rl = p.add_run(f"{label}: "); rl.bold = True; rl.font.size = Pt(9.5); rl.font.color.rgb = DARK; rl.font.name = "Arial"
            rr = p.add_run(value); rr.font.size = Pt(9.5); rr.font.color.rgb = DARK; rr.font.name = "Arial"

    # ── CERTIFICATIONS ──
    certs = resume_data.get("certifications", [])
    if certs:
        cert_line = "  |  ".join(certs)
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=sp["skill_before"], after=0)
        rl = p.add_run("Certifications: "); rl.bold = True; rl.font.size = Pt(9.5); rl.font.color.rgb = DARK; rl.font.name = "Arial"
        rr = p.add_run(cert_line); rr.font.size = Pt(9.5); rr.font.color.rgb = DARK; rr.font.name = "Arial"

    doc.save(output_path)
    print(f"📄 Resume saved ✅")

def generate_filename(score_data, score):
    """Generate a descriptive filename"""
    company = score_data.get("company", "Company").replace(" ", "_")[:20]
    role = score_data.get("role", "Role").replace(" ", "_")[:25]
    date = datetime.now().strftime("%Y-%m-%d")
    score_str = str(score).replace(".", "_")
    filename = f"Ayush_Lodha_{company}_{role}_{date}_Score{score_str}.docx"
    filename = re.sub(r'[^\w\-_\.]', '', filename)
    return filename

def print_score_report(score_data, score):
    """Print a nicely formatted score report"""
    print("\n" + "="*55)
    print(f"  JOB FIT ANALYSIS")
    print("="*55)
    print(f"  Company : {score_data.get('company', 'N/A').replace('_', ' ')}")
    print(f"  Role    : {score_data.get('role', 'N/A').replace('_', ' ')}")
    print(f"  Score   : {score}/10")
    print(f"  Verdict : {'✅ GENERATING RESUME' if score >= SCORE_THRESHOLD else '❌ BELOW THRESHOLD — SKIPPING'}")
    print("-"*55)
    print("  STRENGTHS:")
    for s in score_data.get("strengths", []):
        print(f"    + {s}")
    print("\n  GAPS:")
    for g in score_data.get("gaps", []):
        print(f"    - {g}")
    print("\n  RECOMMENDATION:")
    print(f"    {score_data.get('recommendation', '')}")
    print("="*55)

def main():
    print("\n" + "="*55)
    print("  AYUSH LODHA — AUTOMATED RESUME GENERATOR")
    print("  Powered by Gemini 2.0 Flash")
    print("="*55)

    # Check API key
    if GEMINI_API_KEY == "YOUR_GEMINI_API_KEY_HERE":
        print("\n❌ Please add your Gemini API key to the script first!")
        print("   Open resume_generator.py and replace YOUR_GEMINI_API_KEY_HERE")
        sys.exit(1)

    # Setup output directory
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Setup Gemini
    model = setup_gemini()

    while True:
        print("\n" + "-"*55)
        url = input("📋 Paste job URL (or 'quit' to exit): ").strip()

        if url.lower() in ['quit', 'exit', 'q']:
            print("\n👋 Goodbye!")
            break

        if not url:
            print("⚠️  Please enter a valid URL")
            continue

        try:
            # Step 1: Scrape job
            job_text = scrape_job(url)

            # Step 2: Score fit
            score_data = score_job(model, job_text)
            score = score_data.get("score", 0)

            # Step 3: Print report
            print_score_report(score_data, score)

            # Step 4: Generate resume if above threshold
            if score >= SCORE_THRESHOLD:
                resume_data = generate_resume_content(model, job_text, score_data)

                # Build filename and path
                filename = generate_filename(score_data, score)
                output_path = os.path.join(OUTPUT_DIR, filename)

                # Build docx
                build_resume_docx(resume_data, output_path)

                print(f"\n✅ Resume saved to:")
                print(f"   {output_path}")
            else:
                print(f"\n⏭️  Score {score}/10 is below threshold ({SCORE_THRESHOLD}/10). No resume generated.")

        except Exception as e:
            print(f"\n❌ Error: {e}")
            print("   Please try again with a different URL or paste the job description manually.")

        cont = input("\n🔄 Analyze another job? (y/n): ").strip().lower()
        if cont != 'y':
            print("\n👋 Goodbye!")
            break

if __name__ == "__main__":
    main()
