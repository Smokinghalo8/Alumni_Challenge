# NorthStar AI Governance Command Center: MVP

A working governance dashboard prototype for the **NorthStar Resources "AI Transformation Recovery and Governance" RFP** (Alumni Challenge 2026).

- **Java 17+ only.** No Maven, no Gradle, no libraries. The Excel file is read with the JDK's own ZIP + XML parsers.
- **All data comes from a separate Excel workbook** (`data/NorthStar_Mock_Data.xlsx`). Edit it, save it, refresh the browser. The app reloads automatically.
- **Rudimentary chatbot ("NorthStar Navigator")** in the bottom-right corner. It is rule-based, answers from the same Excel data, and scrolls the dashboard to the related panel.

> NorthStar is fictitious, and so is every number in the workbook. Office names and headcounts come from the RFP. Everything else is invented but internally consistent.

---

## Run it (about 1 minute)

1. Install a JDK 17 or newer (`java -version` to check).
2. From this folder:
   - **Mac/Linux:** `./run.sh`
   - **Windows:** double-click `run.bat`
3. Open **http://localhost:8080**

Manual equivalent:
```
javac --release 17 -d out src/northstar/*.java
java -cp out northstar.App data/NorthStar_Mock_Data.xlsx 8080
```
Run the commands from the project folder, because the app looks for `web/index.html` there. In IntelliJ/Eclipse, set the working directory to the project root and run `northstar.App`.

---

## Project layout

| Path | What it is |
|---|---|
| `src/northstar/App.java` | Starts the web server (JDK `HttpServer`): `/`, `/api/dashboard`, `/api/chat`, `/api/reload` |
| `src/northstar/XlsxReader.java` | Zero-dependency .xlsx reader (an .xlsx is a ZIP of XML files) |
| `src/northstar/GovernanceData.java` | **All the business logic**: loads sheets, ROI math, agent risk scoring, training and shadow AI rollups |
| `src/northstar/ChatBot.java` | Keyword/command chatbot |
| `src/northstar/Json.java` | Tiny JSON writer |
| `web/index.html` | Dashboard UI: plain HTML/CSS/JS with hand-drawn SVG charts (no CDN, so it works offline at the venue) |
| `data/NorthStar_Mock_Data.xlsx` | **The mock data source** |
| `tools/generate_mock_data.py` | Optional. Regenerates the workbook (needs Python + openpyxl). |

---

## Dashboard sections and the RFP deliverables they cover

| Section | NIST AI RMF | RFP requirement |
|---|---|---|
| **World risk map** | Map / Measure | Risk index by region and office (high-risk agents, orphaned agents, training gap, shadow AI, maturity), with a breakdown of what drives each score |
| Governance at a glance (8 KPIs) | Measure | "Risk exposure (number of high-risk AI systems)" and "workforce readiness (% completing AI training)", plus adoption, value and ROI |
| AI models: value, cost & ROI | Measure | Measurement of business value and ROI for Microsoft 365 Copilot, Copilot+ PC on-device AI, Claude, Azure AI custom agents, Copilot Studio agents and shadow AI |
| Adoption trend | Measure | AI adoption over time |
| Agent inventory & risk | Map / Manage | AI agent discovery and lifecycle: inventory, ownership, permissions, risk classification, retirement |
| **New agent approvals** | Govern / Manage | AI agent lifecycle intake: should another agent be added? Projected risk, business case, required reviews, duplicate check, decision rights, and recorded decisions |
| Workforce training | Govern | Safe AI Usage policy training across all 8 offices (Houston, Alberta, Denver, Chicago, London, Singapore, Canberra, Bengaluru) and every role group |
| Shadow AI | Map / Manage | Identification and risk-reduction approach for shadow AI |
| Maturity heatmap | Govern | AI maturity compared across business units and legacy acquired entities |

### Simple chart view (for non-technical judges)

Ask the chatbot about **one** AI model or agent (`chart claude`, `summary copilot studio`, `chart AG-0007`), or **click a row** in the model scorecard or agent register. That section switches to a plain-language view:

- **AI model:** "for every $1 spent you get $X back", profit after risk costs, payback months, seats used vs paid for, users per month, agents by risk, and a "What this means" box.
- **Agent:** risk level and owner, one red block per risk point with a plain-English reason, a Low/Medium/High meter, how the agent compares with similar agents, and a "What to do next" list.

To return to the full view: press **← Back to full view**, press **Esc**, type **back**, or tap the **← back** chip in the chatbot.

---

## The Excel workbook

Every sheet is read **by sheet name and column header**, so you can add rows or change values freely. Keep the names the same.

| Sheet | Contents |
|---|---|
| `Assumptions` | ROI parameters: working weeks, amortization years, governance program cost, risk-reduction target, training target, risk thresholds |
| `Offices` | The 8 offices and 30,000 employees from the RFP |
| `AI_Models` | Per platform: licensed users, monthly active users, cost per user, implementation cost, platform cost, hours saved, hourly rate, value realization %, annual risk cost |
| `Monthly_Usage` | Active users per platform, Jan–Nov 2026 |
| `Agents` | 312 discovered agents: platform, office, business unit, owner, data sensitivity, permission scope, registered, status, runs |
| `Training` | Safe AI training by office × role group: headcount, enrolled, core modules completed, policy attested, agent-maker certification, quiz score |
| `Training_Trend` | Cumulative completion % by region per month |
| `Shadow_AI` | Unsanctioned tool users by month × region × tool category, with sensitive uploads and blocked events |
| `Maturity` | Govern / Map / Measure / Manage scores (1–5) for 7 business units and 4 acquired entities, each tagged with a Region |
| `Agent_Requests` | 16 requests to build new agents: use case, owner, office, platform, data, permissions, expected users and hours saved, build and run cost, owner training, and the status of security / OT safety / privacy reviews |

Keep data cells as typed values, not formulas. The reader uses stored values, and formulas written by some tools have no stored value until Excel recalculates them.

**Live demo trick:** during the presentation, open the workbook, change `TrainingTargetPct` or a model's `MonthlyActiveUsers`, save, and refresh the browser. The numbers change in front of the judges.

---

## How the numbers are calculated (`GovernanceData.java`)

**Per-model ROI**
```
Annual value      = monthly active users × hours saved/user/week × working weeks × loaded hourly rate × value realization %
Recurring cost    = licensed users × cost/user/month × 12 + annual platform cost
Annual cost       = recurring cost + implementation cost ÷ amortization years
ROI               = (annual value − annual cost) ÷ annual cost
Risk-adjusted ROI = (annual value − annual cost − annual risk cost) ÷ annual cost
Payback (months)  = (implementation + one year recurring cost) ÷ (annual value ÷ 12)
Idle license spend = (licensed − monthly active) × cost/user/month × 12
```
Shadow AI value is **not measured**. It contributes risk exposure only.

**Governance program ROI** (the "business case" card)
```
Benefit = total annual risk exposure × risk-reduction target + idle license spend reclaimed
ROI     = (benefit − governance program annual cost) ÷ governance program annual cost
```

**Agent risk score (0–11)**, explainable on purpose:

| Factor | Points |
|---|---|
| Data sensitivity | Public 0 · Internal 1 · Confidential 2 · Restricted-OT 3 |
| Permission scope | User 0 · Site 1 · Tenant-wide 2 · Write 2 · OT-connected 3 |
| No named owner | +2 |
| Not registered in inventory | +1 |
| Built on an unsanctioned tool | +2 |

Score ≥ 6 → **High**, ≥ 3 → **Medium**, otherwise **Low** (thresholds are in the `Assumptions` sheet). Retired agents are excluded from active counts.

**Regional risk index (0–100)**, used by the world map. Weights are in the `Assumptions` sheet (default 30/15/20/20/15):
```
index = 30 × share of agents that are High risk
      + 15 × share of agents with no owner
      + 20 × share of staff not trained
      + 20 × shadow AI users per employee (scaled so the worst region = 1)
      + 15 × (5 − average NIST maturity) ÷ 4
```
Office scores use the office's own agents and training, plus its region's shadow AI and maturity.

**Changing the map colors.** Click **⚙ Map colors** on the map card, or type `map colors` in the chatbot. You can:
- pick a theme: Red (default), Orange, Purple, Blue (colorblind-safe), Teal, Grayscale (for printing), or Traffic light
- pick your own low-risk and high-risk colors, plus the color for countries with no NorthStar office
- switch between a **smooth gradient** and **4 risk bands** (Low under 25, Moderate 25–39, Elevated 40–54, High 55+)
- set the gradient range (default 25 → 55)

Changes show on the map straight away and are remembered in that browser. **Reset to default** undoes them, and **Done** or Esc closes the panel. Tip: use Grayscale before printing screenshots for the written proposal, and Blue if a judge is colorblind.

**New agent approvals.** For each row in `Agent_Requests` the app works out:

| Output | How |
|---|---|
| Projected risk | Same 0–11 scoring as live agents (requests count as registered because they came through intake) |
| Business case | Expected users × hours saved × working weeks × the platform's hourly rate and realization % (from `AI_Models`), against build cost ÷ amortization years + yearly run cost |
| Duplicate check | Compares the name with every active agent (word overlap, ignoring words like "agent", "assistant", office codes and version numbers). At or above `DuplicateSimilarityPct` (75%) it counts as a duplicate. From 30% it is shown as related. |
| Required reviews | Security review if the data is Confidential/Restricted-OT or access is Tenant-wide/Write/OT. OT safety review if it touches OT. Privacy (DPIA) for confidential data in Europe or HR/Legal use |
| Who decides | High risk or OT → **AI Risk Committee**; Medium → **AI Governance Office**; Low → **Business-unit AI Champion** (fast track) |
| Recommendation | Unapproved platform → *Reject*; duplicate → *Reuse existing agent*; no positive ROI → *Reject*; no owner or untrained owner → *Needs more info*; reviews outstanding → *Approve with conditions*; otherwise *Approve* |

Decisions made with the Approve / Reject buttons are appended to `data/approval_decisions.csv`, which is created on first use. They override the `Status` column in Excel and survive a restart. Delete that file to reset the demo.

---

## Chatbot commands

| Type | Gets you |
|---|---|
| `help` | Command list |
| `summary` | Headline KPIs |
| `roi` | ROI for every model |
| `chart claude` · `summary copilot studio` · `roi copilot` · just `claude` | **Simple chart view** of one AI model (replaces the ROI section until you go back) |
| `chart AG-0007` · `ag7` · `agent pipeline integrity` | **Simple chart view** of one agent: why it scored what it did and what to do next |
| `back` (or Esc, or the ← Back button) | Return to the full dashboard view |
| `training` · `training houston` · `training field` · `training apac` | Training by office, office detail, role or region |
| `risk` · `risk canberra` | Top high-risk agents overall or for one office |
| `orphaned` | Agents with no owner, by platform |
| `shadow` | Shadow AI trend, top tool type and region |
| `maturity` | NIST maturity ranking, business units vs acquired entities |
| `office london` (or just `london`) | One office at a glance |
| `map` · `which region is riskiest` | Region risk ranking and the biggest driver of each score |
| `map colors` · `settings` | Opens the map color settings |
| `approvals` · `pending` | New agent requests waiting for a decision, with recommendations |
| `review REQ-1003` · `req 1009` | **Simple view** of one request: recommendation, checklist, duplicate check, money, risk, and decision buttons. The chatbot never approves anything itself. A person clicks the button. |
| `reload` | Re-read the Excel file |

Talking point: the bot is deliberately rule-based. No data leaves NorthStar's boundary, and every answer is traceable to a cell in the workbook. The production version would sit on Azure OpenAI inside the tenant, governed like any other agent on the register.

---

## Suggested 2-minute demo flow

1. **Overview:** 292 agents, 44 high-risk, 46 orphaned, training at 68% vs a 90% target.
2. **ROI:** Copilot Studio agents show a positive ROI but a *negative* risk-adjusted ROI. That gap is why governance matters.
3. **Business case:** governance pays for itself through avoided risk plus reclaimed idle Copilot licenses.
4. **Agent register:** filter to *No owner* and *High* to get the remediation list for week 1.
5. **Training:** Canberra field operations is the gap, which supports offline/mobile training and on-device AI.
6. **Risk map:** hover over Australia. Training gap and maturity drive its score, which supports on-device AI and offline training.
7. **Approvals:** open REQ-1003. The tool spots that four "Trade Confirmation Summarizer" agents already exist and recommends reuse. That is agent sprawl caught at the front door.
8. **Chatbot:** type `summary copilot studio`. The ROI section turns into a simple chart showing it loses money once risk is counted. Then type `chart AG-0007` to explain one risky agent, and `back`.

## Production path (for the roadmap slide)

Replace the Excel file with live feeds: Microsoft Graph / M365 admin usage reports (Copilot adoption), Microsoft Purview + Entra (agent permissions and owners), Power Platform admin APIs (Copilot Studio inventory), Defender for Cloud Apps (shadow AI), Viva Learning or the LMS (training), Intune (Copilot+ PC fleet). Host on Azure App Service behind Entra ID sign-in.
