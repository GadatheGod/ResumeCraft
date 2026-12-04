#!/usr/bin/env python3
"""Generate 16 additional resume templates to reach 25 total."""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import os

OUTPUT_DIR = "/home/praveen/Desktop/General/resume-store/templates"
os.makedirs(OUTPUT_DIR, exist_ok=True)

DARK = RGBColor(0x1F, 0x29, 0x37)
GRAY = RGBColor(0x4B, 0x55, 0x63)
LIGHT = RGBColor(0x6B, 0x72, 0x80)
ACCENT = RGBColor(0x7C, 0x3A, 0xED)
TEAL = RGBColor(0x0D, 0x94, 0x88)
MAROON = RGBColor(0x92, 0x33, 0x52)
BLUE = RGBColor(0x25, 0x63, 0xEB)
GREEN = RGBColor(0x16, 0xA3, 0x4A)
AMBER = RGBColor(0xD9, 0x77, 0x06)
ROSE = RGBColor(0xE1, 0x1D, 0x48)
INDIGO = RGBColor(0x4F, 0x46, 0xE5)
CYAN = RGBColor(0x08, 0x91, 0xB2)
PURPLE = RGBColor(0x7C, 0x3A, 0xED)
EMERALD = RGBColor(0x05, 0x96, 0x69)
ORANGE = RGBColor(0xEA, 0x58, 0x0C)
SKY = RGBColor(0x02, 0x84, 0xC7)


def font(run, size=10, bold=False, color=DARK, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.italic = italic


def section(doc, text, color=ACCENT):
    p = doc.add_paragraph()
    r = p.add_run(text.upper())
    font(r, size=12, bold=True, color=color)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)


def bullet(doc, text, size=10):
    p = doc.add_paragraph(style='List Bullet')
    p.clear()
    r = p.add_run(text)
    font(r, size=size)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)


def job_title(doc, title, company, location, dates, color=DARK):
    p = doc.add_paragraph()
    r = p.add_run(title)
    font(r, size=10, bold=True, color=color)
    p.paragraph_format.space_after = Pt(0)
    p2 = doc.add_paragraph()
    r2 = p2.add_run(f"{company}  •  {location}  •  {dates}")
    font(r2, size=9, color=GRAY)
    p2.paragraph_format.space_after = Pt(3)


def line(doc, color=ACCENT):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr = p._element.get_or_add_pPr()
    pBdr = pPr.makeelement(qn('w:pBdr'), {})
    hex_c = f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    bottom = pBdr.makeelement(qn('w:bottom'), {
        qn('w:val'): 'single', qn('w:sz'): '6', qn('w:space'): '1', qn('w:color'): hex_c
    })
    pBdr.append(bottom)
    pPr.append(pBdr)
    p.add_run().text = ''


# ============================================================
# 10. Software Engineer
# ============================================================
def resume_swe():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("DAVID ZHANG")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Software Engineer — Backend & Infrastructure")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("david.zhang@email.com  •  (555) 111-2233  •  San Jose, CA  •  github.com/davidzhang")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, BLUE)

    section(doc, "SUMMARY", BLUE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Backend engineer with 8+ years building high-throughput distributed systems. "
        "Specialized in Go, Python, and cloud-native architectures. Previously at Stripe and AWS. "
        "Passionate about developer tooling, API design, and system reliability."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", BLUE)
    job_title(doc, "Senior Software Engineer", "Stripe", "San Francisco, CA", "2021 – Present", BLUE)
    for b in [
        "Led backend migration of payment processing to Go microservices, handling $2B+ daily volume",
        "Designed gRPC-based internal API serving 50K+ requests/sec with <10ms p99 latency",
        "Built event-driven architecture using Kafka, processing 10M+ events daily",
        "Reduced infrastructure costs by 35% through right-sizing and spot instance optimization",
    ]:
        bullet(doc, b)

    job_title(doc, "Software Engineer II", "Amazon Web Services", "Seattle, WA", "2018 – 2021", BLUE)
    for b in [
        "Developed Lambda runtime improvements reducing cold start time by 60%",
        "Built monitoring dashboard for 100K+ Lambda functions using CloudWatch and custom metrics",
        "Contributed to ECS scheduling algorithm, improving resource utilization by 25%",
    ]:
        bullet(doc, b)

    job_title(doc, "Junior Developer", "Digital Ocean", "New York, NY", "2016 – 2018", BLUE)
    for b in [
        "Built RESTful APIs for cloud infrastructure management using Python and Django",
        "Implemented CI/CD pipelines reducing deployment time from 30min to 5min",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", BLUE)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Computer Science | Carnegie Mellon University | 2016")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "TECHNICAL SKILLS", BLUE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Go  •  Python  •  Rust  •  gRPC  •  Kafka  •  Kubernetes  •  Docker  •  AWS  •  "
        "PostgreSQL  •  Redis  •  Terraform  •  Prometheus  •  GraphQL"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Software-Engineer.docx"))
    print("Created: Software-Engineer.docx")


# ============================================================
# 11. Data Scientist
# ============================================================
def resume_ds():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("PRIYA SHARMA")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Lead Data Scientist — ML & Analytics")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("priya.sharma@email.com  •  (555) 222-3344  •  Seattle, WA  •  kaggle.com/priyasharma")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, TEAL)

    section(doc, "SUMMARY", TEAL)
    p = doc.add_paragraph()
    r = p.add_run(
        "Data scientist with 7+ years turning complex data into actionable insights. "
        "Expert in machine learning, statistical modeling, and A/B testing. "
        "Built ML models serving 100M+ predictions daily. PhD in Statistics from Stanford."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", TEAL)
    job_title(doc, "Lead Data Scientist", "Netflix", "Los Gatos, CA", "2021 – Present", TEAL)
    for b in [
        "Lead team of 6 data scientists building recommendation algorithms for 230M+ global users",
        "Developed deep learning model improving content engagement by 18%",
        "Designed A/B testing framework adopted org-wide, reducing experiment time by 50%",
        "Published research on causal inference in Nature Machine Intelligence",
    ]:
        bullet(doc, b)

    job_title(doc, "Senior Data Scientist", "Spotify", "New York, NY", "2019 – 2021", TEAL)
    for b in [
        "Built user segmentation models driving personalization for 400M+ users",
        "Developed churn prediction model reducing subscriber churn by 12%",
        "Created real-time feature pipeline processing 1B+ events daily",
    ]:
        bullet(doc, b)

    job_title(doc, "Data Scientist", "Uber", "San Francisco, CA", "2017 – 2019", TEAL)
    for b in [
        "Built dynamic pricing models optimizing surge pricing across 10K+ cities",
        "Developed ETAs using gradient boosting, improving accuracy by 25%",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", TEAL)
    p = doc.add_paragraph()
    r = p.add_run("Ph.D. Statistics | Stanford University | 2017")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Mathematics, Summa Cum Laude | UC Berkeley | 2012")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS & TOOLS", TEAL)
    p = doc.add_paragraph()
    r = p.add_run(
        "Python  •  R  •  TensorFlow  •  PyTorch  •  Scikit-learn  •  SQL  •  Spark  •  "
        "BigQuery  •  Airflow  •  A/B Testing  •  Causal Inference  •  NLP  •  Computer Vision"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Data-Scientist.docx"))
    print("Created: Data-Scientist.docx")


# ============================================================
# 12. UX Designer
# ============================================================
def resume_ux():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("MIA JOHNSON")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior UX Designer — Product & Design Systems")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("mia.j@email.com  •  (555) 333-4455  •  Portland, OR  •  dribbble.com/miajohnson")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, PURPLE)

    section(doc, "ABOUT", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run(
        "UX designer with 9+ years crafting intuitive digital experiences. Specialized in design systems, "
        "user research, and accessibility. Led redesigns that increased user satisfaction scores by 40%. "
        "Advocate for inclusive design and design thinking."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", PURPLE)
    job_title(doc, "Senior UX Designer", "Figma", "San Francisco, CA", "2021 – Present", PURPLE)
    for b in [
        "Lead UX design for Figma's editor, serving 4M+ designers worldwide",
        "Redesigned component library increasing design consistency by 60%",
        "Conducted usability studies with 200+ users, informing 15+ product improvements",
        "Built and maintained design system used by 500+ internal designers",
    ]:
        bullet(doc, b)

    job_title(doc, "UX Designer", "Airbnb", "San Francisco, CA", "2018 – 2021", PURPLE)
    for b in [
        "Designed host onboarding flow increasing completion rates by 35%",
        "Created accessibility audit framework achieving WCAG 2.1 AA compliance",
        "Led design sprints for new feature development, reducing time-to-market by 40%",
    ]:
        bullet(doc, b)

    job_title(doc, "Junior UX Designer", "Dropbox", "San Francisco, CA", "2015 – 2018", PURPLE)
    for b in [
        "Designed file sharing interface used by 600M+ users",
        "Created wireframes and prototypes for mobile app redesign",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run("MFA, Interaction Design | School of Visual Arts, NYC | 2015")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "TOOLS & SKILLS", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Figma  •  Sketch  •  Adobe XD  •  Prototyping  •  User Research  •  Accessibility (WCAG)  •  "
        "Design Systems  •  Information Architecture  •  HTML/CSS  •  Design Thinking  •  A/B Testing"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "UX-Designer.docx"))
    print("Created: UX-Designer.docx")


# ============================================================
# 13. Financial Analyst
# ============================================================
def resume_fin():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("JAMES ANDERSON")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Financial Analyst")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("j.anderson@email.com  •  (555) 444-5566  •  New York, NY  •  linkedin.com/in/jamesanderson")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, AMBER)

    section(doc, "SUMMARY", AMBER)
    p = doc.add_paragraph()
    r = p.add_run(
        "Detail-oriented financial analyst with 6+ years in investment banking and corporate finance. "
        "Expert in financial modeling, valuation, and due diligence. CFA Level III candidate. "
        "Proven track record of supporting $5B+ in M&A transactions."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", AMBER)
    job_title(doc, "Senior Financial Analyst", "Morgan Stanley", "New York, NY", "2021 – Present", AMBER)
    for b in [
        "Built DCF and LBO models for 15+ M&A transactions totaling $8B in deal value",
        "Prepared investor presentations and pitch books for C-suite and board members",
        "Conducted industry analysis and competitive benchmarking for tech sector coverage",
        "Reduced financial close period from 10 to 5 days through process automation",
    ]:
        bullet(doc, b)

    job_title(doc, "Financial Analyst", "Deloitte", "New York, NY", "2019 – 2021", AMBER)
    for b in [
        "Performed financial due diligence for private equity transactions",
        "Built 3-statement financial models for 20+ clients across healthcare and technology",
        "Analyzed financial statements and prepared valuation reports",
    ]:
        bullet(doc, b)

    job_title(doc, "Junior Analyst", "PwC", "New York, NY", "2018 – 2019", AMBER)
    for b in [
        "Assisted in audit engagements for Fortune 500 companies",
        "Prepared financial statements and supporting schedules",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", AMBER)
    p = doc.add_paragraph()
    r = p.add_run("B.B.A. Finance | New York University Stern School of Business | 2018")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", AMBER)
    p = doc.add_paragraph()
    r = p.add_run(
        "Financial Modeling  •  DCF  •  LBO  •  M&A  •  Excel (Advanced)  •  PowerPoint  •  "
        "Bloomberg  •  Capital IQ  •  SQL  •  ERP Systems  •  GAAP  •  SEC Reporting"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Financial-Analyst.docx"))
    print("Created: Financial-Analyst.docx")


# ============================================================
# 14. Project Manager
# ============================================================
def resume_pm():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("ROBERT CHEN")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Project Manager — PMP, CSM")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("r.chen@email.com  •  (555) 555-6677  •  Austin, TX  •  linkedin.com/in/robertchen")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, GREEN)

    section(doc, "SUMMARY", GREEN)
    p = doc.add_paragraph()
    r = p.add_run(
        "PMP-certified project manager with 10+ years delivering complex technology projects. "
        "Managed portfolios worth $50M+, leading cross-functional teams of 30+ across multiple time zones. "
        "Expert in Agile, Scrum, and Waterfall methodologies. Delivered 20+ projects on time and under budget."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", GREEN)
    job_title(doc, "Senior Project Manager", "Microsoft", "Redmond, WA", "2020 – Present", GREEN)
    for b in [
        "Manage portfolio of 5 enterprise software projects with combined budget of $25M",
        "Led migration of 500+ employees to Microsoft Teams, completing 2 months ahead of schedule",
        "Implemented Agile transformation across 3 departments, improving delivery velocity by 40%",
        "Reduced project risk exposure by 30% through proactive stakeholder management",
    ]:
        bullet(doc, b)

    job_title(doc, "Project Manager", "Deloitte", "Dallas, TX", "2017 – 2020", GREEN)
    for b in [
        "Managed $15M digital transformation project for Fortune 100 client",
        "Coordinated cross-functional team of 25 across 4 countries",
        "Delivered ERP implementation 3 weeks ahead of deadline and 5% under budget",
    ]:
        bullet(doc, b)

    job_title(doc, "Associate Project Manager", "Accenture", "Austin, TX", "2014 – 2017", GREEN)
    for b in [
        "Supported delivery of 8 technology projects valued at $10M combined",
        "Created project documentation and status reports for executive stakeholders",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", GREEN)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Information Systems | University of Texas at Austin | 2014")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "CERTIFICATIONS & SKILLS", GREEN)
    p = doc.add_paragraph()
    r = p.add_run(
        "PMP  •  CSM  •  SAFe 5  •  Agile/Scrum  •  Waterfall  •  Jira  •  Confluence  •  "
        "MS Project  •  Risk Management  •  Stakeholder Management  •  Budget Management ($50M+)  •  "
        "Vendor Management  •  Change Management"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Project-Manager.docx"))
    print("Created: Project-Manager.docx")


# ============================================================
# 15. Sales Manager
# ============================================================
def resume_sales():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("LISA MARTINEZ")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Regional Sales Director — Enterprise SaaS")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("l.martinez@email.com  •  (555) 666-7788  •  Chicago, IL  •  linkedin.com/in/lisamartinez")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, ROSE)

    section(doc, "SUMMARY", ROSE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Top-performing sales leader with 12+ years in enterprise SaaS. Consistently exceeded "
        "quota by 120%+. Built and managed teams of 40+ reps generating $100M+ in annual revenue. "
        "Expert in enterprise sales, account-based selling, and sales operations."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", ROSE)
    job_title(doc, "Regional Sales Director", "Salesforce", "Chicago, IL", "2020 – Present", ROSE)
    for b in [
        "Lead team of 40 sales reps across Midwest region, generating $120M in annual revenue",
        "Exceeded quota by 135% in FY2023, ranking #1 among 15 regions globally",
        "Built sales playbook reducing sales cycle from 6 to 4 months",
        "Mentored 8 reps promoted to managerial roles within 2 years",
    ]:
        bullet(doc, b)

    job_title(doc, "Senior Account Executive", "HubSpot", "Chicago, IL", "2017 – 2020", ROSE)
    for b in [
        "Closed $15M+ in annual recurring revenue over 3 years",
        "Consistently ranked in top 5% of global sales organization",
        "Developed strategic partnerships generating $3M in referral revenue",
    ]:
        bullet(doc, b)

    job_title(doc, "Account Executive", "Oracle", "Chicago, IL", "2014 – 2017", ROSE)
    for b in [
        "Managed portfolio of 50+ enterprise accounts with $5M+ ARR",
        "Achieved 110% of quota for 4 consecutive years",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", ROSE)
    p = doc.add_paragraph()
    r = p.add_run("B.A. Business Administration | Northwestern University | 2014")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", ROSE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Enterprise Sales  •  SaaS  •  Account-Based Selling  •  Salesforce  •  HubSpot  •  "
        "Salesforce CPQ  •  Negotiation  •  Pipeline Management  •  Team Leadership  •  "
        "CRM  •  Forecasting  •  Contract Negotiation  •  Executive Presentations"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Sales-Manager.docx"))
    print("Created: Sales-Manager.docx")


# ============================================================
# 16. Registered Nurse
# ============================================================
def resume_nurse():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("JENNIFER WILLIAMS, RN, BSN")
    font(r, size=20, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Registered Nurse — Critical Care & Emergency")
    font(r, size=11, color=TEAL)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("j.williams@healthcare.org  •  (555) 777-8899  •  Denver, CO  •  NPI: 9876543210")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(6)
    line(doc, TEAL)

    section(doc, "PROFESSIONAL SUMMARY", TEAL)
    p = doc.add_paragraph()
    r = p.add_run(
        "Compassionate and skilled Registered Nurse with 8+ years of experience in critical care, "
        "emergency, and telemetry. Expert in patient assessment, medication administration, and "
        "emergency response. Recognized for maintaining 98% patient satisfaction scores. "
        "BLS, ACLS, and PALS certified."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "LICENSES & CERTIFICATIONS", TEAL)
    for item in [
        "Registered Nurse (RN) — State of Colorado, License #RN-2016-12345",
        "Bachelor of Science in Nursing (BSN)",
        "Advanced Cardiac Life Support (ACLS) — American Heart Association",
        "Basic Life Support (BLS) — American Heart Association",
        "Pediatric Advanced Life Support (PALS)",
    ]:
        bullet(doc, item)

    section(doc, "EXPERIENCE", TEAL)
    job_title(doc, "Registered Nurse — Critical Care", "Denver Health Medical Center", "Denver, CO", "2020 – Present", TEAL)
    for b in [
        "Provide care to 4–5 critically ill patients per shift in 20-bed ICU",
        "Manage ventilators, central lines, arterial lines, and continuous dialysis",
        "Precept 6 new graduate nurses and 4 travel nurses annually",
        "Recognized as Nurse of the Quarter (3 times) for clinical excellence",
    ]:
        bullet(doc, b)

    job_title(doc, "Registered Nurse — Emergency Department", "UCHealth", "Aurora, CO", "2017 – 2020", TEAL)
    for b in [
        "Treated 200+ patients annually in Level I Trauma Center ED",
        "Rapidly assessed and prioritized patients using ESI triage system",
        "Performed emergency procedures including intubation, chest tubes, and central line placement",
    ]:
        bullet(doc, b)

    job_title(doc, "Staff Nurse — Telemetry", "SCL Health", "Lakewood, CO", "2016 – 2017", TEAL)
    for b in [
        "Monitored cardiac rhythms and managed telemetry for 6–8 patients per shift",
        "Administered cardiac medications and titrated IV drips per protocol",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", TEAL)
    p = doc.add_paragraph()
    r = p.add_run("B.S.N. Nursing | University of Colorado Denver | 2016")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", TEAL)
    p = doc.add_paragraph()
    r = p.add_run(
        "Critical Care  •  Emergency Nursing  •  Telemetry  •  Ventilator Management  •  "
        "Central Line Care  •  Wound Care  •  Phlebotomy  •  Epic EHR  •  Meds Administration  •  "
        "Patient Education  •  Interdisciplinary Collaboration"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Nurse-RN.docx"))
    print("Created: Nurse-RN.docx")


# ============================================================
# 17. Teacher / Educator
# ============================================================
def resume_teacher():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("KAREN THOMPSON, M.Ed.")
    font(r, size=20, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("High School English Teacher — National Board Certified")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("k.thompson@schools.edu  •  (555) 888-9900  •  Portland, OR  •  linkedin.com/in/karenthompson")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(6)
    line(doc, GREEN)

    section(doc, "PROFESSIONAL SUMMARY", GREEN)
    p = doc.add_paragraph()
    r = p.add_run(
        "Dedicated National Board Certified English teacher with 10+ years of experience creating "
        "engaging, inclusive classrooms. Improved student standardized test scores by 25% through "
        "innovative teaching methods and differentiated instruction. Passionate about literacy, "
        "diverse literature, and student-centered learning."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "CERTIFICATIONS", GREEN)
    for item in [
        "National Board Certification — English Language Arts (2019)",
        "Teaching License — State of Oregon (Professional)",
        "Google Certified Educator Level 2",
    ]:
        bullet(doc, item)

    section(doc, "EXPERIENCE", GREEN)
    job_title(doc, "English Teacher — Grade 11 & 12", "Lincoln High School", "Portland, OR", "2019 – Present", GREEN)
    for b in [
        "Teach Advanced Placement English Literature to 150+ students annually",
        "Improved AP pass rate from 55% to 82% through targeted test preparation",
        "Founded school newspaper, mentoring 20+ students in journalism and writing",
        "Integrated technology into curriculum using Google Classroom and Canvas LMS",
        "Mentor 3 new teachers through district induction program",
    ]:
        bullet(doc, b)

    job_title(doc, "English Teacher — Grade 9 & 10", "Roosevelt Middle School", "Beaverton, OR", "2016 – 2019", GREEN)
    for b in [
        "Taught Honors and regular English to 180+ students across 6 periods",
        "Increased reading comprehension scores by 25% district-wide",
        "Organized annual poetry slam and literary magazine",
    ]:
        bullet(doc, b)

    job_title(doc, "Student Teacher", "West Portland High School", "Portland, OR", "2015 – 2016", GREEN)
    for b in [
        "Completed 16-week student teaching placement in AP English",
        "Developed unit plans aligned to Common Core State Standards",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", GREEN)
    p = doc.add_paragraph()
    r = p.add_run("M.Ed. in Curriculum & Instruction | Portland State University | 2016")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("B.A. English Literature | University of Oregon | 2015")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", GREEN)
    p = doc.add_paragraph()
    r = p.add_run(
        "AP English Literature  •  Common Core Standards  •  Differentiated Instruction  •  "
        "Google Classroom  •  Canvas LMS  •  Classroom Management  •  Student Assessment  •  "
        "Literacy Intervention  •  IEP Collaboration  •  Parent Communication  •  Project-Based Learning"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Teacher.docx"))
    print("Created: Teacher.docx")


# ============================================================
# 18. Entrepreneur / Startup Founder
# ============================================================
def resume_founder():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("ALEX RIVERA")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Founder & CEO — EdTech Startup")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("alex.rivera@email.com  •  (555) 999-0011  •  San Francisco, CA  •  alexrivera.com")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, ORANGE)

    section(doc, "EXECUTIVE SUMMARY", ORANGE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Serial entrepreneur with 8+ years building and scaling technology companies. Founded and "
        "raised $12M across two startups. Expert in product-market fit, fundraising, and team building. "
        "MBA from Stanford GSB. Passionate about education technology and accessibility."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", ORANGE)
    job_title(doc, "Founder & CEO", "LearnFlow (EdTech)", "San Francisco, CA", "2021 – Present", ORANGE)
    for b in [
        "Founded and raised $8M Series A from prominent Silicon Valley VCs",
        "Built team of 25 across engineering, design, and operations",
        "Reached 50,000+ active users and $1M ARR within 18 months",
        "Secured partnerships with 200+ K-12 schools across California",
    ]:
        bullet(doc, b)

    job_title(doc, "Co-Founder & CTO", "CodeKids (EdTech)", "Palo Alto, CA", "2018 – 2021", ORANGE)
    for b in [
        "Co-founded coding platform for children ages 8–14, growing to 30,000+ users",
        "Sold company to larger EdTech platform for undisclosed amount (2021)",
        "Built and managed engineering team of 10 developers",
    ]:
        bullet(doc, b)

    job_title(doc, "Product Manager", "Google", "Mountain View, CA", "2015 – 2018", ORANGE)
    for b in [
        "Led product development for Google Classroom, serving 150M+ users",
        "Launched features adopted by 50,000+ schools worldwide",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", ORANGE)
    p = doc.add_paragraph()
    r = p.add_run("MBA | Stanford Graduate School of Business | 2015")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Computer Science | MIT | 2013")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", ORANGE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Product Strategy  •  Fundraising  •  Team Building  •  Go-to-Market  •  "
        "Agile Development  •  User Research  •  Data Analytics  •  SQL  •  Figma  •  "
        "P&L Management  •  Investor Relations  •  Public Speaking"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Entrepreneur.docx"))
    print("Created: Entrepreneur.docx")


# ============================================================
# 19. Graphic Designer
# ============================================================
def resume_graphic():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("SOPHIA NGUYEN")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Graphic Designer — Brand & Visual Identity")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("s.nguyen@email.com  •  (555) 111-2244  •  Los Angeles, CA  •  behance.net/sophianguyen")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, PURPLE)

    section(doc, "ABOUT", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Award-winning graphic designer with 8+ years creating compelling visual identities "
        "for brands across tech, fashion, and lifestyle. Expert in brand strategy, typography, "
        "and digital design. Previously at Pentagram and independent studio."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", PURPLE)
    job_title(doc, "Senior Graphic Designer", "Apple", "Cupertino, CA", "2021 – Present", PURPLE)
    for b in [
        "Lead visual design for Apple's marketing campaigns across digital and print",
        "Created brand guidelines for product launches serving 500M+ users globally",
        "Collaborate with cross-functional teams including engineering, marketing, and retail",
    ]:
        bullet(doc, b)

    job_title(doc, "Graphic Designer", "Pentagram", "Los Angeles, CA", "2018 – 2021", PURPLE)
    for b in [
        "Designed brand identities for 15+ clients including startups and Fortune 500",
        "Created packaging designs for consumer products sold in 50+ countries",
        "Won 3 international design awards for branding projects",
    ]:
        bullet(doc, b)

    job_title(doc, "Junior Designer", "Independent Studio", "San Francisco, CA", "2016 – 2018", PURPLE)
    for b in [
        "Designed logos, websites, and marketing materials for 20+ small businesses",
        "Managed projects from concept to final delivery",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run("B.F.A. Graphic Design | Rhode Island School of Design (RISD) | 2016")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "TOOLS & SKILLS", PURPLE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Adobe Creative Suite  •  Figma  •  Brand Identity  •  Typography  •  Packaging  •  "
        "Illustration  •  Motion Graphics  •  Print Design  •  Web Design  •  User Interface  •  "
        "Design Systems"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Graphic-Designer.docx"))
    print("Created: Graphic-Designer.docx")


# ============================================================
# 20. Civil Engineer
# ============================================================
def resume_civil():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("MICHAEL O'BRIEN, P.E.")
    font(r, size=20, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Civil Engineer — Infrastructure & Structural")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("m.obrien@eng.com  •  (555) 222-3355  •  Houston, TX  •  linkedin.com/in/michaelobrien")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, AMBER)

    section(doc, "SUMMARY", AMBER)
    p = doc.add_paragraph()
    r = p.add_run(
        "Licensed Professional Engineer with 12+ years designing infrastructure projects "
        "valued at $500M+. Expert in structural analysis, bridge design, and transportation. "
        "PE in Texas and California. Led teams of 15+ engineers on major highway and bridge projects."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", AMBER)
    job_title(doc, "Senior Civil Engineer", "AECOM", "Houston, TX", "2019 – Present", AMBER)
    for b in [
        "Lead structural design for $200M highway expansion project across 3 counties",
        "Performed complex structural analysis using SAP2000 and ETABS for 10+ bridge designs",
        "Managed team of 12 engineers and 5 technicians on multi-disciplinary projects",
        "Secured $50M in federal funding through grant writing and stakeholder presentations",
    ]:
        bullet(doc, b)

    job_title(doc, "Civil Engineer", "Jacobs Engineering", "Dallas, TX", "2015 – 2019", AMBER)
    for b in [
        "Designed stormwater management systems for 15+ commercial developments",
        "Prepared geotechnical reports and foundation design recommendations",
        "Conducted site inspections and quality assurance for construction projects",
    ]:
        bullet(doc, b)

    job_title(doc, "Junior Engineer", "WSP USA", "Houston, TX", "2012 – 2015", AMBER)
    for b in [
        "Assisted in design of retaining walls, culverts, and drainage systems",
        "Created construction drawings using AutoCAD and Civil 3D",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", AMBER)
    p = doc.add_paragraph()
    r = p.add_run("M.S. Civil Engineering | University of Texas at Austin | 2012")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Civil Engineering | Texas A&M University | 2010")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "LICENSES & SKILLS", AMBER)
    p = doc.add_paragraph()
    r = p.add_run(
        "Professional Engineer (PE) — Texas & California  •  AutoCAD  •  Civil 3D  •  "
        "SAP2000  •  ETABS  •  Bridge Design  •  Structural Analysis  •  Stormwater Management  •  "
        "LEED AP  •  OSHA 30  •  Project Management"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Civil-Engineer.docx"))
    print("Created: Civil-Engineer.docx")


# ============================================================
# 21. HR Manager
# ============================================================
def resume_hr():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("AMANDA FOSTER, SHRM-SCP")
    font(r, size=20, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Human Resources Manager")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("a.foster@email.com  •  (555) 333-4466  •  Atlanta, GA  •  linkedin.com/in/amandafoster")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, INDIGO)

    section(doc, "SUMMARY", INDIGO)
    p = doc.add_paragraph()
    r = p.add_run(
        "Strategic HR leader with 10+ years managing full-cycle HR operations for organizations "
        "of 500+ employees. Expert in talent acquisition, employee relations, compensation & benefits, "
        "and organizational development. Reduced turnover by 30% through targeted retention programs."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", INDIGO)
    job_title(doc, "Senior HR Manager", "Coca-Cola", "Atlanta, GA", "2020 – Present", INDIGO)
    for b in [
        "Manage HR operations for 800+ employees across 3 locations",
        "Reduced employee turnover from 22% to 15% through engagement initiatives",
        "Led compensation review resulting in 95% pay equity across gender and ethnicity",
        "Implemented new HRIS system (Workday) serving 800+ users",
        "Managed annual performance review cycle for 500+ employees",
    ]:
        bullet(doc, b)

    job_title(doc, "HR Business Partner", "NCR Corporation", "Atlanta, GA", "2017 – 2020", INDIGO)
    for b in [
        "Partnered with senior leadership to align HR strategy with business objectives",
        "Reduced time-to-hire from 45 to 28 days through process optimization",
        "Designed and delivered leadership development program for 50+ managers",
    ]:
        bullet(doc, b)

    job_title(doc, "HR Generalist", "Delta Air Lines", "Atlanta, GA", "2014 – 2017", INDIGO)
    for b in [
        "Managed full-cycle recruitment for 200+ annual hires across multiple departments",
        "Processed 1,000+ employee relations cases with 95% resolution rate",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", INDIGO)
    p = doc.add_paragraph()
    r = p.add_run("B.A. Human Resources Management | Georgia State University | 2014")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "CERTIFICATIONS & SKILLS", INDIGO)
    p = doc.add_paragraph()
    r = p.add_run(
        "SHRM-SCP  •  Workday HRIS  •  Talent Acquisition  •  Employee Relations  •  "
        "Compensation & Benefits  •  Performance Management  •  Organizational Development  •  "
        "DEI Strategy  •  Labor Relations  •  Onboarding  •  Succession Planning  •  HR Analytics"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "HR-Manager.docx"))
    print("Created: HR-Manager.docx")


# ============================================================
# 22. Content Writer / Copywriter
# ============================================================
def resume_writer():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("EMMA WILSON")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Content Strategist & Copywriter")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("emma.w@email.com  •  (555) 444-5577  •  Nashville, TN  •  emmawilson.com")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, ROSE)

    section(doc, "ABOUT", ROSE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Award-winning content strategist and copywriter with 7+ years crafting compelling narratives "
        "for brands. Specialized in B2B SaaS, fintech, and healthcare. Increased organic traffic by "
        "300% and conversion rates by 45% through strategic content programs."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", ROSE)
    job_title(doc, "Senior Content Strategist", "Mailchimp", "Atlanta, GA", "2021 – Present", ROSE)
    for b in [
        "Lead content strategy for blog serving 2M+ monthly visitors",
        "Created content framework increasing organic traffic by 200% in 12 months",
        "Managed editorial calendar for 50+ contributors across 8 content pillars",
        "Wrote and edited 200+ pieces of content including guides, case studies, and whitepapers",
    ]:
        bullet(doc, b)

    job_title(doc, "Content Writer", "HubSpot", "Boston, MA", "2019 – 2021", ROSE)
    for b in [
        "Produced 100+ SEO-optimized articles driving 500K+ monthly page views",
        "Developed content templates and style guide adopted org-wide",
        "Collaborated with product marketing to create launch content for 10+ features",
    ]:
        bullet(doc, b)

    job_title(doc, "Freelance Copywriter", "Various Clients", "Remote", "2017 – 2019", ROSE)
    for b in [
        "Wrote web copy, email sequences, and ad campaigns for 20+ clients",
        "Increased client email open rates by average of 35%",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", ROSE)
    p = doc.add_paragraph()
    r = p.add_run("B.A. English Literature | Vanderbilt University | 2017")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", ROSE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Content Strategy  •  SEO Writing  •  Copywriting  •  Editorial  •  Blogging  •  "
        "Email Marketing  •  Social Media  •  WordPress  •  Google Analytics  •  SEMrush  •  "
        "Ahrefs  •  Brand Voice Development  •  Content Marketing"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Content-Writer.docx"))
    print("Created: Content-Writer.docx")


# ============================================================
# 23. Product Manager
# ============================================================
def resume_product():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("NINA PATEL")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Product Manager — Consumer Apps")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("n.patel@email.com  •  (555) 555-6688  •  San Francisco, CA  •  linkedin.com/in/ninapatel")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, BLUE)

    section(doc, "SUMMARY", BLUE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Product manager with 6+ years building consumer apps used by 10M+ people. "
        "Expert in user research, data-driven decision making, and cross-functional leadership. "
        "Increased user engagement by 40% and revenue by $5M through strategic product initiatives."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", BLUE)
    job_title(doc, "Senior Product Manager", "Spotify", "San Francisco, CA", "2021 – Present", BLUE)
    for b in [
        "Lead product for Spotify's Discovery feature, used by 200M+ monthly active users",
        "Increased user engagement by 40% through personalized playlist recommendations",
        "Managed cross-functional team of 15 engineers, designers, and data scientists",
        "Launched feature generating $2M in additional annual revenue",
    ]:
        bullet(doc, b)

    job_title(doc, "Product Manager", "Airbnb", "San Francisco, CA", "2019 – 2021", BLUE)
    for b in [
        "Led redesign of host dashboard increasing host retention by 25%",
        "Conducted 100+ user interviews to inform product roadmap",
        "Drove $3M in revenue through optimized booking flow",
    ]:
        bullet(doc, b)

    job_title(doc, "Associate Product Manager", "Uber", "San Francisco, CA", "2017 – 2019", BLUE)
    for b in [
        "Built A/B testing framework for rider experience improvements",
        "Launched in-app messaging feature adopted by 50M+ users",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", BLUE)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Computer Science | University of Michigan | 2017")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", BLUE)
    p = doc.add_paragraph()
    r = p.add_run(
        "Product Strategy  •  User Research  •  A/B Testing  •  Data Analysis  •  SQL  •  "
        "Figma  •  Jira  •  Agile/Scrum  •  Roadmapping  •  KPI Design  •  Stakeholder Management  •  "
        "Growth Product Management"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Product-Manager.docx"))
    print("Created: Product-Manager.docx")


# ============================================================
# 24. Cybersecurity Analyst
# ============================================================
def resume_cyber():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("JASON LEE")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Senior Cybersecurity Analyst — CISSP, CISM")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("j.lee@email.com  •  (555) 666-7799  •  Washington, D.C.  •  linkedin.com/in/jasonlee")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, DARK)

    section(doc, "SUMMARY", DARK)
    p = doc.add_paragraph()
    r = p.add_run(
        "Cybersecurity professional with 8+ years protecting enterprise networks and cloud infrastructure. "
        "Expert in threat detection, incident response, and security architecture. CISSP and CISM certified. "
        "Led security operations for Fortune 500 companies with 10,000+ endpoints."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", DARK)
    job_title(doc, "Senior Cybersecurity Analyst", "Palo Alto Networks", "Washington, D.C.", "2021 – Present", DARK)
    for b in [
        "Lead SOC team of 8 analysts monitoring 10,000+ endpoints across 50+ countries",
        "Reduced mean time to detect (MTTD) from 4 hours to 30 minutes through SIEM optimization",
        "Conducted 50+ penetration testing engagements for enterprise clients",
        "Developed incident response playbooks adopted org-wide",
    ]:
        bullet(doc, b)

    job_title(doc, "Cybersecurity Analyst", "Deloitte", "Washington, D.C.", "2018 – 2021", DARK)
    for b in [
        "Performed vulnerability assessments and security audits for 20+ clients",
        "Implemented zero-trust architecture for financial services client",
        "Led red team exercises identifying 15+ critical security vulnerabilities",
    ]:
        bullet(doc, b)

    job_title(doc, "Security Operations Analyst", "Booz Allen Hamilton", "Arlington, VA", "2016 – 2018", DARK)
    for b in [
        "Monitored and analyzed security events using Splunk and QRadar",
        "Responded to 200+ security incidents with 95% resolution rate",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", DARK)
    p = doc.add_paragraph()
    r = p.add_run("B.S. Cybersecurity | George Mason University | 2016")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "CERTIFICATIONS & SKILLS", DARK)
    p = doc.add_paragraph()
    r = p.add_run(
        "CISSP  •  CISM  •  CEH  •  Splunk  •  QRadar  •  Wireshark  •  Nmap  •  "
        "Burp Suite  •  Python  •  Bash  •  AWS Security  •  Azure Security  •  "
        "Zero Trust  •  SIEM/SOAR  •  Incident Response  •  Penetration Testing"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Cybersecurity.docx"))
    print("Created: Cybersecurity.docx")


# ============================================================
# 25. Social Media Manager
# ============================================================
def resume_social():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("CHLOE BROWN")
    font(r, size=22, bold=True, color=DARK)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run("Social Media Director — Brand & Community")
    font(r, size=11, color=GRAY)
    p.paragraph_format.space_after = Pt(4)
    p = doc.add_paragraph()
    r = p.add_run("c.brown@email.com  •  (555) 777-8800  •  Los Angeles, CA  •  linkedin.com/in/chloebrown")
    font(r, size=9, color=LIGHT)
    p.paragraph_format.space_after = Pt(8)
    line(doc, CYAN)

    section(doc, "SUMMARY", CYAN)
    p = doc.add_paragraph()
    r = p.add_run(
        "Creative social media leader with 7+ years building communities and driving brand awareness. "
        "Grew social following from 10K to 2M+ across platforms. Expert in content strategy, influencer "
        "marketing, and paid social. Increased brand engagement by 500% through data-driven campaigns."
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "EXPERIENCE", CYAN)
    job_title(doc, "Social Media Director", "Nike", "Portland, OR", "2021 – Present", CYAN)
    for b in [
        "Lead social media strategy for Nike's global brand across 15+ platforms",
        "Grew Instagram following from 500K to 2M+ with 500% increase in engagement",
        "Managed $5M annual social media budget with 4x ROAS",
        "Launched influencer program with 200+ creators generating 100M+ impressions",
    ]:
        bullet(doc, b)

    job_title(doc, "Social Media Manager", "Glossier", "New York, NY", "2019 – 2021", CYAN)
    for b in [
        "Built social strategy from scratch, growing community to 500K+ followers",
        "Created viral TikTok campaign reaching 50M+ views",
        "Managed paid social campaigns generating $10M+ in direct revenue",
    ]:
        bullet(doc, b)

    job_title(doc, "Social Media Coordinator", "Refinery29", "New York, NY", "2017 – 2019", CYAN)
    for b in [
        "Created content calendars and managed publishing across all platforms",
        "Increased YouTube subscribers by 300% through strategic content planning",
    ]:
        bullet(doc, b)

    section(doc, "EDUCATION", CYAN)
    p = doc.add_paragraph()
    r = p.add_run("B.A. Communications | University of Southern California | 2017")
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    section(doc, "SKILLS", CYAN)
    p = doc.add_paragraph()
    r = p.add_run(
        "Social Media Strategy  •  Content Creation  •  Instagram  •  TikTok  •  Twitter/X  •  "
        "LinkedIn  •  YouTube  •  Facebook Ads  •  Google Ads  •  Influencer Marketing  •  "
        "Community Management  •  Hootsuite  •  Sprout Social  •  Google Analytics  •  "
        "Canva  •  Adobe Creative Suite  •  Paid Social  •  Analytics & Reporting"
    )
    font(r, size=10, color=DARK)
    p.paragraph_format.space_after = Pt(6)

    doc.save(os.path.join(OUTPUT_DIR, "Social-Media.docx"))
    print("Created: Social-Media.docx")


# ============================================================
# Run all templates
# ============================================================
if __name__ == "__main__":
    templates = [
        ("Software Engineer", resume_swe),
        ("Data Scientist", resume_ds),
        ("UX Designer", resume_ux),
        ("Financial Analyst", resume_fin),
        ("Project Manager", resume_pm),
        ("Sales Manager", resume_sales),
        ("Nurse RN", resume_nurse),
        ("Teacher", resume_teacher),
        ("Entrepreneur", resume_founder),
        ("Graphic Designer", resume_graphic),
        ("Civil Engineer", resume_civil),
        ("HR Manager", resume_hr),
        ("Content Writer", resume_writer),
        ("Product Manager", resume_product),
        ("Cybersecurity", resume_cyber),
        ("Social Media", resume_social),
    ]

    for name, func in templates:
        func()

    print(f"\nAll 16 additional templates created!")
    print(f"Total templates: 25")
