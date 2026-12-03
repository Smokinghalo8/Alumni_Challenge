"""
Generates data/NorthStar_Mock_Data.xlsx - the mock data source for the
NorthStar AI Governance Dashboard MVP.

All values are FICTIONAL and for the Alumni Challenge 2026 only.
Office names, headcounts and the device table come from the RFP; everything
else (agents, costs, training, shadow AI) is invented but internally consistent.

Run:  python3 tools/generate_mock_data.py
Needs: openpyxl  (pip install openpyxl)
You do NOT need to run this to use the dashboard - the .xlsx is already included.
Edit the workbook directly in Excel instead, then type "reload" in the chatbot.
"""
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

random.seed(2026)
OUT = Path(__file__).resolve().parent.parent / "data" / "NorthStar_Mock_Data.xlsx"

# --------------------------------------------------------------------------- offices (from RFP)
OFFICES = [
    # id, name, city, country, region, employees, function
    ("HOU", "Global HQ", "Houston, TX", "United States", "North America", 3500, "Corp Services, Risk and Compliance"),
    ("ALB", "North America Operations", "Alberta", "Canada", "North America", 2800, "Operations, Engineering, Area Mgmt"),
    ("DEN", "US Trading and Commercial Hub", "Denver, CO", "United States", "North America", 2200, "Energy Trading, Commercial Ops, Market Analytics"),
    ("CHI", "Digital Technology Center", "Chicago, IL", "United States", "North America", 2500, "Data and AI, Security, Enterprise Platforms"),
    ("LON", "European Regional HQ", "London", "United Kingdom", "Europe", 4000, "Trading, Corp Development, Sustainability"),
    ("SIN", "APAC Regional HQ", "Singapore", "Singapore", "APAC", 2500, "Regional Leadership, Supply Chain, Business Ops"),
    ("CBR", "Australian Operations", "Canberra", "Australia", "Australia", 6000, "Field Operations, Engineering, Logistics"),
    ("BLR", "Global Capability Center", "Bengaluru", "India", "APAC", 6500, "Software Eng, AI Development, Service Ops, DEX"),
]

# role mix per office (shares must sum to 1)
ROLE_MIX = {
    "HOU": {"Corporate & Risk": .55, "Engineering": .10, "IT & Data": .10, "Call Center": .25},
    "ALB": {"Field Operations": .50, "Engineering": .35, "Corporate & Risk": .15},
    "DEN": {"Trading & Commercial": .70, "IT & Data": .10, "Corporate & Risk": .20},
    "CHI": {"IT & Data": .80, "Engineering": .10, "Corporate & Risk": .10},
    "LON": {"Trading & Commercial": .55, "Corporate & Risk": .35, "IT & Data": .10},
    "SIN": {"Corporate & Risk": .45, "Supply Chain": .40, "IT & Data": .15},
    "CBR": {"Field Operations": .65, "Engineering": .25, "Supply Chain": .10},
    "BLR": {"IT & Data": .60, "Call Center": .30, "Corporate & Risk": .10},
}
# base completion propensity by role (field/call-centre staff are harder to reach)
ROLE_RATE = {"Corporate & Risk": .82, "IT & Data": .88, "Engineering": .70, "Trading & Commercial": .66,
             "Field Operations": .38, "Call Center": .58, "Supply Chain": .60}
REGION_ADJ = {"North America": 0.0, "Europe": -0.06, "APAC": +0.04, "Australia": -0.05}

# --------------------------------------------------------------------------- AI models / platforms (from RFP)
MODELS = [
    # name, vendor, deployment, status, licensed, cost/user/mo, one-time impl, annual platform, hrs saved/wk,
    # loaded $/hr, realization, annual risk cost estimate, final MAU, notes
    ("Microsoft 365 Copilot", "Microsoft", "Cloud SaaS (M365 tenant)", "Sanctioned", 24000, 30, 1200000, 0, 1.0, 62, 0.35, 900000, 15600,
     "Primary enterprise assistant. MAU from M365 admin usage reports (mock)."),
    ("Copilot+ PC on-device AI", "Microsoft / OEMs", "On-device (NPU)", "Pilot", 9000, 7, 600000, 150000, 0.4, 58, 0.35, 650000, 5200,
     "Cost = ~$250 AI-PC premium amortized over 36 months. Local AI for low-connectivity field sites."),
    ("Claude (Anthropic)", "Anthropic", "Cloud SaaS", "Sanctioned - limited", 400, 60, 80000, 0, 2.0, 85, 0.35, 120000, 340,
     "Small expert user group (engineering, AI development)."),
    ("Azure AI Foundry custom agents", "Microsoft Azure", "Custom agents (Azure)", "Sanctioned - governance gap", 6000, 0, 2400000, 1800000, 1.5, 60, 0.35, 2600000, 4100,
     "Operational agents built by BU dev teams. Highest data-access risk."),
    ("Copilot Studio agents", "Microsoft", "Low-code agents (Power Platform)", "Partially governed", 3500, 0, 300000, 900000, 0.8, 55, 0.35, 1400000, 2600,
     "Citizen-built assistants & workflows; most orphaned agents live here."),
    ("Shadow AI (unsanctioned tools)", "Various public tools", "Unsanctioned web / extensions", "Unsanctioned", 0, 0, 0, 0, 0.8, 55, 0.25, 3800000, 4800,
     "Detected via Defender for Cloud Apps (mock). Value unmeasured; shown for risk exposure only."),
]
MONTHS = [date(2026, m, 1) for m in range(1, 12)]  # Jan-Nov 2026

def ramp(start, end, n, curve=1.0, noise=0.03):
    out = []
    for i in range(n):
        t = (i / (n - 1)) ** curve
        v = start + (end - start) * t
        if 0 < i < n - 1:
            v *= 1 + random.uniform(-noise, noise)
        out.append(round(v))
    return out

USAGE_START = {"Microsoft 365 Copilot": 4000, "Copilot+ PC on-device AI": 300, "Claude (Anthropic)": 120,
               "Azure AI Foundry custom agents": 800, "Copilot Studio agents": 400}

# --------------------------------------------------------------------------- helpers
HEADER_FILL = PatternFill("solid", fgColor="0E3D7E")
HEADER_FONT = Font(bold=True, color="FFFFFF")

def write_sheet(wb, title, headers, rows, widths=None, note=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for r in rows:
        ws.append(list(r))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, h in enumerate(headers, start=1):
        w = (widths or {}).get(h) or max(12, min(40, len(str(h)) + 4))
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws

# --------------------------------------------------------------------------- build
wb = Workbook()
wb.remove(wb.active)

# README sheet
ws = wb.create_sheet("README")
readme = [
    "NorthStar Resources - AI Governance Dashboard MVP - MOCK DATA",
    "Fictional data for the Alumni Challenge 2026 (NorthStar is a fictitious company).",
    "",
    "The Java dashboard reads every sheet in this workbook by sheet name and column header.",
    "You can edit values, add rows, or change assumptions. Keep the sheet names and header names the same.",
    "Save the file, then type 'reload' in the dashboard chatbot (or just refresh - it auto-reloads on save).",
    "",
    "Sheets:",
    "  Assumptions    - ROI parameters (working weeks, amortization years, etc.)",
    "  Offices        - 8 offices and headcount from the RFP",
    "  AI_Models      - AI platforms named in the RFP with cost, value and risk inputs for ROI",
    "  Monthly_Usage  - monthly active users per AI platform, Jan-Nov 2026",
    "  Agents         - inventory of discovered AI agents (owner, data access, permissions)",
    "  Training       - Safe AI Usage policy training by office and role group",
    "  Training_Trend - cumulative training completion % by region per month",
    "  Shadow_AI      - unsanctioned AI usage detections by month, region and tool category",
    "  Maturity       - NIST AI RMF maturity scores (1-5) by business unit and acquired entity (with Region for the risk map)",
    "  Agent_Requests - new AI agents waiting for approval (the dashboard scores each one and recommends a decision)",
    "",
    "Do not use formulas in data cells - the Java reader uses stored values.",
]
for line in readme:
    ws.append([line])
ws["A1"].font = Font(bold=True, size=14)
ws.column_dimensions["A"].width = 110

# Assumptions
write_sheet(wb, "Assumptions", ["Parameter", "Value", "Description"], [
    ("WorkingWeeksPerYear", 46, "Productive weeks per employee per year"),
    ("AmortizationYears", 3, "Years over which one-time implementation cost is spread"),
    ("GovernanceProgramAnnualCost", 2750000, "Proposed governance program run cost (people + tooling) - used for program ROI"),
    ("RiskReductionTargetPct", 0.60, "Expected reduction in annual risk exposure once controls are in place"),
    ("TrainingTargetPct", 0.90, "Target % of employees completing core Safe AI training"),
    ("HighRiskThreshold", 6, "Agent risk score at or above this is High risk"),
    ("MediumRiskThreshold", 3, "Agent risk score at or above this is Medium risk"),
    ("RiskWeight_HighRiskAgents", 30, "Region/office risk index: weight for share of agents that are High risk"),
    ("RiskWeight_OrphanedAgents", 15, "Region/office risk index: weight for share of agents with no owner"),
    ("RiskWeight_TrainingGap", 20, "Region/office risk index: weight for share of staff NOT trained"),
    ("RiskWeight_ShadowAI", 20, "Region/office risk index: weight for shadow AI users per employee (scaled to the worst region)"),
    ("RiskWeight_MaturityGap", 15, "Region/office risk index: weight for (5 - NIST maturity) / 4"),
    ("DuplicateSimilarityPct", 0.75, "Agent request name similarity at or above this = likely duplicate of an existing agent"),
], widths={"Parameter": 32, "Value": 14, "Description": 80})

# Offices
write_sheet(wb, "Offices", ["OfficeID", "Office", "City", "Country", "Region", "Employees", "PrimaryFunction"],
            OFFICES, widths={"Office": 32, "PrimaryFunction": 50, "City": 16, "Country": 16})

# AI models
write_sheet(wb, "AI_Models",
            ["Model", "Vendor", "Deployment", "Status", "LicensedUsers", "MonthlyActiveUsers", "CostPerUserMonth",
             "OneTimeImplementationCost", "AnnualPlatformCost", "HoursSavedPerUserWeek", "LoadedHourlyRate",
             "ValueRealizationPct", "AnnualRiskCostEstimate", "Notes"],
            [(m[0], m[1], m[2], m[3], m[4], m[12], m[5], m[6], m[7], m[8], m[9], m[10], m[11], m[13]) for m in MODELS],
            widths={"Model": 32, "Vendor": 20, "Deployment": 30, "Status": 26, "Notes": 70})

# Monthly usage (ends at MAU in AI_Models)
usage_rows = []
for m in MODELS:
    name, final = m[0], m[12]
    if name.startswith("Shadow"):
        # rises until audit (Apr), peaks Jun, falls after controls start
        series = [2100, 2700, 3400, 4300, 5300, 6100, 5900, 5600, 5300, 5050, final]
    else:
        series = ramp(USAGE_START[name], final, len(MONTHS), curve=0.85)
    for d, v in zip(MONTHS, series):
        usage_rows.append((d.strftime("%Y-%m"), name, v))
write_sheet(wb, "Monthly_Usage", ["Month", "Model", "ActiveUsers"], usage_rows, widths={"Model": 32})

# Agents
BU_BY_OFFICE = {
    "HOU": ["Corporate Finance", "Risk & Compliance", "HR", "Legal"],
    "ALB": ["Field Operations", "Engineering", "Maintenance"],
    "DEN": ["Energy Trading", "Commercial Ops", "Market Analytics"],
    "CHI": ["Data & AI", "Security", "Enterprise Platforms"],
    "LON": ["Energy Trading", "Corporate Development", "Sustainability"],
    "SIN": ["Supply Chain", "Procurement", "Business Ops"],
    "CBR": ["Field Operations", "Engineering", "Logistics", "Maintenance"],
    "BLR": ["Software Engineering", "Service Operations", "Digital Employee Experience"],
}
AGENT_NOUNS = {
    "Corporate Finance": ["Invoice Matcher", "Close Checklist Assistant", "Variance Explainer"],
    "Risk & Compliance": ["Policy Q&A Bot", "Regulatory Change Tracker", "Audit Evidence Collector"],
    "HR": ["Benefits Helper", "Onboarding Guide", "Job Description Drafter"],
    "Legal": ["Contract Clause Finder", "NDA Reviewer"],
    "Field Operations": ["Work Order Summarizer", "Safety Briefing Generator", "Shift Handover Notes", "Permit-to-Work Checker"],
    "Engineering": ["P&ID Lookup Assistant", "Design Spec Q&A", "Pipeline Integrity Analyst"],
    "Maintenance": ["Predictive Maintenance Triage", "Spare Parts Finder", "Failure Mode Advisor"],
    "Energy Trading": ["Trade Confirmation Summarizer", "Market News Digest", "Position Report Drafter"],
    "Commercial Ops": ["Customer Contract Assistant", "Nomination Scheduler"],
    "Market Analytics": ["Price Curve Explainer", "Forecast Commentary Writer"],
    "Data & AI": ["SQL Copilot", "Data Catalog Search", "Model Card Generator"],
    "Security": ["Alert Triage Agent", "Phishing Report Analyzer"],
    "Enterprise Platforms": ["Service Desk Router", "License Optimizer"],
    "Corporate Development": ["Deal Memo Drafter", "Target Screening Assistant"],
    "Sustainability": ["Emissions Report Assistant", "ESG Disclosure Checker"],
    "Supply Chain": ["Supplier Risk Monitor", "Shipment ETA Agent"],
    "Procurement": ["RFQ Comparison Agent", "PO Status Bot"],
    "Business Ops": ["Meeting Minutes Agent", "KPI Pack Builder"],
    "Logistics": ["Fleet Dispatch Assistant", "Route Planner"],
    "Software Engineering": ["Code Review Assistant", "Test Case Generator", "Release Notes Writer"],
    "Service Operations": ["Ticket Summarizer", "Knowledge Article Writer", "Call Wrap-up Agent"],
    "Digital Employee Experience": ["Device Health Advisor", "Nexthink Insight Bot"],
}
PLATFORMS = [("Copilot Studio agents", .44), ("Azure AI Foundry custom agents", .24), ("Microsoft 365 Copilot", .16),
             ("Claude (Anthropic)", .05), ("Copilot+ PC on-device AI", .05), ("Shadow AI (unsanctioned tools)", .06)]
SENS = [("Public", .12), ("Internal", .40), ("Confidential", .33), ("Restricted-OT", .15)]
SCOPE = [("User", .30), ("Site", .30), ("Tenant-wide", .20), ("Write", .12), ("OT-connected", .08)]
FIRST = ["A.", "B.", "C.", "D.", "E.", "F.", "G.", "H.", "J.", "K.", "L.", "M.", "N.", "P.", "R.", "S.", "T.", "V.", "W."]
LAST = ["Patel", "Nguyen", "Smith", "Okafor", "Garcia", "Chen", "Brown", "Iyer", "Walker", "Kumar", "Lee", "Martin",
        "Reid", "Singh", "Taylor", "Hughes", "Wong", "Clarke", "Murphy", "Rao"]

def pick(weighted):
    r, acc = random.random(), 0
    for v, w in weighted:
        acc += w
        if r <= acc:
            return v
    return weighted[-1][0]

office_weights = [(o[0], o[5]) for o in OFFICES]
tot = sum(w for _, w in office_weights)
office_weights = [(k, w / tot) for k, w in office_weights]

agents = []
used_names = set()
for i in range(1, 313):
    off = pick(office_weights)
    bu = random.choice(BU_BY_OFFICE[off])
    base = random.choice(AGENT_NOUNS[bu])
    name = f"{base} ({off})"
    n = 2
    while name in used_names:
        name = f"{base} ({off}) v{n}"; n += 1
    used_names.add(name)
    plat = pick(PLATFORMS)
    sens = pick(SENS)
    if off in ("ALB", "CBR") and bu in ("Field Operations", "Maintenance", "Engineering") and random.random() < .35:
        sens = "Restricted-OT"
    scope = pick(SCOPE)
    if plat == "Copilot+ PC on-device AI" and scope in ("Tenant-wide", "OT-connected"):
        scope = "User"
    orphan_p = {"Copilot Studio agents": .26, "Shadow AI (unsanctioned tools)": .55}.get(plat, .09)
    owner = "" if random.random() < orphan_p else f"{random.choice(FIRST)} {random.choice(LAST)}"
    registered = "Y" if (plat != "Shadow AI (unsanctioned tools)" and random.random() < .62) else "N"
    status = pick([("Active", .74), ("Under Review", .14), ("Quarantined", .05), ("Retired", .07)])
    last = date(2026, 11, 30) - timedelta(days=random.randint(0, 200 if owner == "" else 60))
    runs = 0 if status == "Retired" else int(random.lognormvariate(5.2, 1.0))
    hrs = round(runs * random.uniform(0.05, 0.25), 1)
    agents.append((f"AG-{i:04d}", name, plat, off, bu, owner, sens, scope, registered, status,
                   last.isoformat(), runs, hrs))
write_sheet(wb, "Agents",
            ["AgentID", "AgentName", "Platform", "OfficeID", "BusinessUnit", "Owner", "DataSensitivity",
             "PermissionScope", "RegisteredInInventory", "Status", "LastActivity", "MonthlyRuns", "EstHoursSavedPerMonth"],
            agents, widths={"AgentName": 44, "Platform": 32, "BusinessUnit": 26, "Owner": 16, "DataSensitivity": 16,
                            "PermissionScope": 16, "RegisteredInInventory": 12})

# Training
training = []
region_of = {o[0]: o[4] for o in OFFICES}
region_tot = {}
for o in OFFICES:
    oid, emp = o[0], o[5]
    roles = list(ROLE_MIX[oid].items())
    remaining = emp
    for idx, (role, share) in enumerate(roles):
        hc = remaining if idx == len(roles) - 1 else round(emp * share / 50) * 50
        remaining -= hc
        rate = max(.15, min(.97, ROLE_RATE[role] + REGION_ADJ[o[4]] + random.uniform(-.05, .05)))
        enrolled = min(hc, round(hc * min(.99, rate + .15)))
        core = round(hc * rate)
        attested = round(core * random.uniform(.88, .97))
        makers = round(hc * (.22 if role in ("IT & Data", "Engineering") else .06))
        makers_cert = round(makers * random.uniform(.25, .65))
        score = round(random.uniform(78, 92), 1)
        training.append((oid, o[1], o[4], role, hc, enrolled, core, attested, makers, makers_cert, score))
        r = region_tot.setdefault(o[4], [0, 0])
        r[0] += hc; r[1] += core
write_sheet(wb, "Training",
            ["OfficeID", "Office", "Region", "RoleGroup", "Headcount", "Enrolled", "CoreModulesCompleted",
             "PolicyAttested", "AgentMakersEligible", "AgentMakersCertified", "AvgQuizScore"],
            training, widths={"Office": 32, "RoleGroup": 22})

# Training trend - ends at actual completion per region
trend = []
for reg, (hc, core) in region_tot.items():
    final = core / hc
    # program launched March 2026 after the audit finding
    vals = [0, 0] + [final * ((i / 8) ** 0.9) for i in range(1, 10)]
    for d, v in zip(MONTHS, vals):
        trend.append((d.strftime("%Y-%m"), reg, round(v, 3)))
write_sheet(wb, "Training_Trend", ["Month", "Region", "CoreCompletionPct"], trend)

# Shadow AI
CATS = [("Public chatbots", .46), ("AI browser extensions", .18), ("AI meeting note-takers", .14),
        ("Code assistants (personal)", .12), ("Image / media generators", .10)]
REGION_SHARE = {"North America": .37, "Europe": .16, "APAC": .30, "Australia": .17}
shadow_total = [r[2] for r in usage_rows if r[1].startswith("Shadow")]
shadow = []
for d, total in zip(MONTHS, shadow_total):
    for reg, rs in REGION_SHARE.items():
        for cat, cs in CATS:
            users = round(total * rs * cs)
            uploads = round(users * random.uniform(1.5, 3.5) * (1.4 if cat == "Public chatbots" else 1))
            blocked = round(uploads * (0.05 if d.month < 6 else min(.7, .12 * (d.month - 4))))
            shadow.append((d.strftime("%Y-%m"), reg, cat, users, uploads, blocked))
write_sheet(wb, "Shadow_AI", ["Month", "Region", "ToolCategory", "UniqueUsers", "SensitiveUploadEvents", "BlockedEvents"],
            shadow, widths={"ToolCategory": 28})

# Maturity (NIST AI RMF functions, 1-5)
maturity = [
    ("Corporate & Risk (HQ)", "North America", "Business Unit", "", "M365 + Azure (standard)", 3.4, 3.0, 2.6, 2.8, "Strongest policy owner; measurement still manual"),
    ("Data & AI (Chicago DTC)", "North America", "Business Unit", "", "Azure AI Foundry, Databricks", 3.0, 3.5, 3.2, 3.0, "Builds most custom agents"),
    ("Global Capability Center (Bengaluru)", "APAC", "Business Unit", "", "Azure, GitHub, ServiceNow", 2.8, 3.1, 3.0, 2.7, "High maker volume, good SDLC discipline"),
    ("Energy Trading (Denver + London)", "Europe", "Business Unit", "", "M365 + vendor trading platforms", 2.4, 2.6, 2.0, 2.3, "Heavy shadow AI for market research"),
    ("North America Operations (Alberta)", "North America", "Business Unit", "", "M365, SCADA/OT, SAP PM", 2.0, 2.2, 1.6, 1.9, "OT-connected agents with weak controls"),
    ("Australian Operations", "Australia", "Business Unit", "", "M365, OT historians, satellite links", 1.8, 2.0, 1.5, 1.7, "Low connectivity - on-device AI candidate"),
    ("APAC Regional HQ (Singapore)", "APAC", "Business Unit", "", "M365, SAP Ariba", 2.5, 2.3, 2.1, 2.2, "Procurement agents growing quickly"),
    ("Legacy: Prairie Wind Renewables", "North America", "Acquired Entity", 2011, "Google Workspace + on-prem", 1.4, 1.6, 1.2, 1.3, "Not yet on M365 Copilot; shadow AI hotspot"),
    ("Legacy: Gulfline Pipeline Partners", "North America", "Acquired Entity", 2004, "Legacy AD, on-prem SCADA", 1.6, 1.8, 1.4, 1.5, "OT data exposure risk"),
    ("Legacy: Meridian Commodity Trading", "Europe", "Acquired Entity", 2014, "AWS + own trading stack", 2.2, 2.0, 1.9, 1.8, "Separate cloud - outside Azure controls"),
    ("Legacy: SunCoast Solar Developers", "Australia", "Acquired Entity", 2016, "M365 (separate tenant)", 1.9, 1.7, 1.5, 1.6, "Tenant consolidation pending"),
]
write_sheet(wb, "Maturity", ["Entity", "Region", "Type", "AcquiredYear", "TechStack", "Govern", "Map", "Measure", "Manage", "Notes"],
            maturity, widths={"Entity": 40, "Region": 16, "TechStack": 36, "Notes": 50})

# Agent requests waiting for approval ("should we add another AI agent?")
# A few deliberately re-use names of agents that already exist, so the duplicate check has something to find.
active_agents = [a for a in agents if a[9] != "Retired"]
def existing(bu):
    for a in active_agents:
        if a[4] == bu:
            return a
    return active_agents[0]
dup1, dup2, dup3 = existing("Energy Trading"), existing("Business Ops"), existing("Maintenance")
base = lambda a: a[1].split(" (")[0]
REQ = [
    # id, name, use case, requested by, proposed owner, office, BU, platform, sensitivity, scope, users, hrs/wk, build, run/yr,
    # owner trained, security review, OT safety review, privacy review, submitted, status
    ("REQ-1001", "Turbine Fault Diagnosis Assistant", "Suggest likely causes of wind-turbine faults from SCADA alarms and maintenance history", "R. Hughes", "R. Hughes", "CBR", "Field Operations", "Azure AI Foundry custom agents", "Restricted-OT", "OT-connected", 450, 2.0, 180000, 90000, "Y", "Pending", "Pending", "N/A", "2026-11-04", "Pending"),
    ("REQ-1002", "Remote Site Offline Safety Coach", "On-device safety Q&A for crews at sites with no connectivity (runs on Copilot+ PCs)", "K. Walker", "K. Walker", "CBR", "Field Operations", "Copilot+ PC on-device AI", "Internal", "User", 1200, 0.3, 120000, 40000, "Y", "Done", "N/A", "N/A", "2026-11-06", "Pending"),
    ("REQ-1003", base(dup1), f"Build a {base(dup1)} for the London {dup1[4]} team (an agent with this name already runs in {dup1[3]})", "S. Clarke", "S. Clarke", "LON", "Energy Trading", "Copilot Studio agents", "Confidential", "Site", 60, 1.5, 35000, 15000, "Y", "Pending", "N/A", "Pending", "2026-11-10", "Pending"),
    ("REQ-1004", "Team ChatGPT Plus accounts for market research", "Buy consumer chatbot seats for the trading research team", "J. Lee", "J. Lee", "DEN", "Market Analytics", "Shadow AI (unsanctioned tools)", "Confidential", "User", 60, 2.0, 0, 18000, "N", "Not started", "N/A", "N/A", "2026-11-12", "Pending"),
    ("REQ-1005", "Invoice Exception Triage Agent", "Route invoices that fail 3-way match and draft the fix in SAP", "M. Garcia", "M. Garcia", "HOU", "Corporate Finance", "Azure AI Foundry custom agents", "Confidential", "Write", 80, 3.0, 150000, 60000, "N", "Done", "N/A", "N/A", "2026-11-13", "Pending"),
    ("REQ-1006", "Supplier ESG Screening Agent", "Check new suppliers against ESG and sanctions lists before onboarding", "W. Chen", "W. Chen", "SIN", "Procurement", "Copilot Studio agents", "Internal", "Site", 140, 1.0, 30000, 15000, "Y", "N/A", "N/A", "N/A", "2026-11-14", "Pending"),
    ("REQ-1007", "Call Center Knowledge Assistant", "Answer agent questions from the service knowledge base during live calls", "P. Iyer", "P. Iyer", "BLR", "Service Operations", "Microsoft 365 Copilot", "Internal", "Site", 600, 0.25, 40000, 20000, "Y", "N/A", "N/A", "N/A", "2026-11-17", "Pending"),
    ("REQ-1008", "Board Pack Drafting Assistant", "Draft board and investment committee packs from deal data rooms", "E. Taylor", "E. Taylor", "LON", "Corporate Development", "Claude (Anthropic)", "Confidential", "Site", 25, 3.0, 20000, 18000, "Y", "Done", "N/A", "Pending", "2026-11-18", "Pending"),
    ("REQ-1009", "Pipeline Leak Detection Copilot", "Flag possible leaks from pressure and flow telemetry and open a work order", "A. Okafor", "", "ALB", "Engineering", "Azure AI Foundry custom agents", "Restricted-OT", "OT-connected", 120, 4.0, 400000, 160000, "N", "Not started", "Not started", "N/A", "2026-11-19", "Pending"),
    ("REQ-1010", base(dup2), f"Build a {base(dup2)} for the Singapore team (an agent with this name already runs in {dup2[3]})", "L. Wong", "L. Wong", "SIN", "Business Ops", "Copilot Studio agents", "Internal", "Site", 90, 0.5, 15000, 8000, "Y", "N/A", "N/A", "N/A", "2026-11-20", "Pending"),
    ("REQ-1011", "Emissions Data Validator", "Cross-check site emissions data before regulatory filing", "H. Murphy", "H. Murphy", "LON", "Sustainability", "Azure AI Foundry custom agents", "Confidential", "Tenant-wide", 40, 1.0, 220000, 110000, "Y", "Pending", "N/A", "Pending", "2026-11-21", "Pending"),
    ("REQ-1012", "OT Firmware Code Review Assistant", "Review PLC and RTU firmware changes before release", "V. Kumar", "V. Kumar", "BLR", "Software Engineering", "Claude (Anthropic)", "Restricted-OT", "Write", 300, 2.0, 60000, 70000, "Y", "Done", "Done", "N/A", "2026-11-24", "Pending"),
    ("REQ-1013", "Field Work Order Voice Notes", "Turn technician voice notes into structured work order updates, offline", "D. Reid", "D. Reid", "ALB", "Field Operations", "Copilot+ PC on-device AI", "Internal", "User", 900, 0.4, 90000, 30000, "Y", "N/A", "N/A", "N/A", "2026-11-25", "Pending"),
    ("REQ-1014", "Customer Contract Renewal Bot", "Draft renewal offers and update CRM records for commercial customers", "N. Patel", "N. Patel", "DEN", "Commercial Ops", "Copilot Studio agents", "Confidential", "Write", 70, 1.5, 45000, 25000, "Y", "Not started", "N/A", "N/A", "2026-11-26", "Pending"),
    ("REQ-0998", "Lubrication Schedule Optimizer", "Plan lubrication rounds from equipment run-hours", "T. Rao", "T. Rao", dup3[3], "Maintenance", "Copilot Studio agents", "Internal", "Site", 200, 0.5, 10000, 6000, "Y", "N/A", "N/A", "N/A", "2026-10-15", "Approved"),
    ("REQ-0999", "Personal AI meeting note-taker", "Third-party note-taker that joins Teams calls", "F. Brown", "F. Brown", "LON", "Corporate Development", "Shadow AI (unsanctioned tools)", "Confidential", "Tenant-wide", 30, 1.0, 0, 9000, "N", "Not started", "N/A", "Not started", "2026-10-20", "Rejected"),
]
write_sheet(wb, "Agent_Requests",
            ["RequestID", "AgentName", "UseCase", "RequestedBy", "ProposedOwner", "OfficeID", "BusinessUnit", "Platform",
             "DataSensitivity", "PermissionScope", "ExpectedUsers", "HoursSavedPerUserWeek", "BuildCost", "AnnualRunCost",
             "OwnerTrained", "SecurityReview", "OTSafetyReview", "PrivacyReview", "Submitted", "Status"],
            REQ, widths={"AgentName": 40, "UseCase": 70, "Platform": 32, "BusinessUnit": 22, "DataSensitivity": 16,
                         "PermissionScope": 16, "SecurityReview": 15, "OTSafetyReview": 15, "PrivacyReview": 15})

OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print("Wrote", OUT, "| agents:", len(agents), "| training rows:", len(training))
