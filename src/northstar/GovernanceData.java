package northstar;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.stream.Collectors;

/**
 * Loads the mock Excel workbook and computes every governance metric the dashboard shows:
 * ROI per AI model, agent risk tiers, training readiness, shadow AI trend and NIST AI RMF maturity.
 *
 * All business logic lives here so it can be explained (and defended to judges) in one place.
 */
public class GovernanceData {

    // ------------------------------------------------------------------ typed rows
    public record Office(String id, String name, String city, String country, String region, int employees, String function) { }

    public record AiModel(String name, String vendor, String deployment, String status,
                          int licensed, int activeUsers, double costPerUserMonth, double implementationCost,
                          double annualPlatformCost, double hoursSavedPerWeek, double hourlyRate,
                          double realizationPct, double annualRiskCost, String notes) {
        boolean sanctioned() { return !status.toLowerCase().startsWith("unsanctioned"); }
    }

    public record Agent(String id, String name, String platform, String officeId, String businessUnit, String owner,
                        String sensitivity, String scope, boolean registered, String status, String lastActivity,
                        int monthlyRuns, double hoursSavedMonth, int riskScore, String riskTier, List<String> riskReasons,
                        List<Map<String, Object>> factors) {
        boolean active() { return !"Retired".equalsIgnoreCase(status); }
        boolean orphaned() { return owner == null || owner.isBlank(); }
    }

    public record TrainingRow(String officeId, String office, String region, String role, int headcount, int enrolled,
                              int completed, int attested, int makersEligible, int makersCertified, double avgScore) { }

    public record Maturity(String entity, String region, String type, String acquiredYear, String techStack,
                           double govern, double map, double measure, double manage, String notes) {
        double overall() { return (govern + map + measure + manage) / 4.0; }
    }

    // ------------------------------------------------------------------ state
    private final File source;
    private long loadedModified = -1;
    private String loadedAt = "";

    public Map<String, Double> assumptions = new LinkedHashMap<>();
    public List<Office> offices = new ArrayList<>();
    public List<AiModel> models = new ArrayList<>();
    public List<Map<String, String>> usage = new ArrayList<>();
    public List<Agent> agents = new ArrayList<>();
    public List<TrainingRow> training = new ArrayList<>();
    public List<Map<String, String>> trainingTrend = new ArrayList<>();
    public List<Map<String, String>> shadow = new ArrayList<>();
    public List<Maturity> maturity = new ArrayList<>();
    public List<Request> requests = new ArrayList<>();
    /** Approval decisions made in the dashboard: request id -> [decision, note, timestamp]. Saved to approval_decisions.csv */
    private final Map<String, String[]> decisions = new LinkedHashMap<>();

    public record Request(String id, String name, String useCase, String requestedBy, String owner, String officeId,
                          String businessUnit, String platform, String sensitivity, String scope, int expectedUsers,
                          double hoursSavedPerWeek, double buildCost, double annualRunCost, boolean ownerTrained,
                          String securityReview, String otReview, String privacyReview, String submitted, String sheetStatus) { }

    public GovernanceData(File source) {
        this.source = source;
    }

    /** Reloads automatically if the Excel file was saved since the last load. */
    public synchronized void ensureFresh() throws Exception {
        if (source.lastModified() != loadedModified) load();
    }

    public synchronized void load() throws Exception {
        Map<String, List<Map<String, String>>> wb = XlsxReader.read(source);

        assumptions.clear();
        for (var r : sheet(wb, "Assumptions")) assumptions.put(r.get("Parameter"), num(r, "Value"));

        offices = sheet(wb, "Offices").stream().map(r -> new Office(r.get("OfficeID"), r.get("Office"), r.get("City"),
                r.get("Country"), r.get("Region"), (int) num(r, "Employees"), r.get("PrimaryFunction"))).collect(Collectors.toList());

        models = sheet(wb, "AI_Models").stream().map(r -> new AiModel(r.get("Model"), r.get("Vendor"), r.get("Deployment"),
                r.get("Status"), (int) num(r, "LicensedUsers"), (int) num(r, "MonthlyActiveUsers"), num(r, "CostPerUserMonth"),
                num(r, "OneTimeImplementationCost"), num(r, "AnnualPlatformCost"), num(r, "HoursSavedPerUserWeek"),
                num(r, "LoadedHourlyRate"), num(r, "ValueRealizationPct"), num(r, "AnnualRiskCostEstimate"),
                r.getOrDefault("Notes", ""))).collect(Collectors.toList());

        usage = sheet(wb, "Monthly_Usage");

        Set<String> unsanctioned = models.stream().filter(m -> !m.sanctioned()).map(AiModel::name).collect(Collectors.toSet());
        agents = sheet(wb, "Agents").stream().map(r -> scoreAgent(r, unsanctioned)).collect(Collectors.toList());

        training = sheet(wb, "Training").stream().map(r -> new TrainingRow(r.get("OfficeID"), r.get("Office"), r.get("Region"),
                r.get("RoleGroup"), (int) num(r, "Headcount"), (int) num(r, "Enrolled"), (int) num(r, "CoreModulesCompleted"),
                (int) num(r, "PolicyAttested"), (int) num(r, "AgentMakersEligible"), (int) num(r, "AgentMakersCertified"),
                num(r, "AvgQuizScore"))).collect(Collectors.toList());

        trainingTrend = sheet(wb, "Training_Trend");
        shadow = sheet(wb, "Shadow_AI");

        maturity = sheet(wb, "Maturity").stream().map(r -> new Maturity(r.get("Entity"), r.getOrDefault("Region", ""), r.get("Type"), r.get("AcquiredYear"),
                r.get("TechStack"), num(r, "Govern"), num(r, "Map"), num(r, "Measure"), num(r, "Manage"),
                r.getOrDefault("Notes", ""))).collect(Collectors.toList());

        requests = wb.containsKey("Agent_Requests") ? wb.get("Agent_Requests").stream().map(r -> new Request(
                r.get("RequestID"), r.get("AgentName"), r.getOrDefault("UseCase", ""), r.getOrDefault("RequestedBy", ""),
                r.getOrDefault("ProposedOwner", "").trim(), r.get("OfficeID"), r.get("BusinessUnit"), r.get("Platform"),
                r.get("DataSensitivity"), r.get("PermissionScope"), (int) num(r, "ExpectedUsers"), num(r, "HoursSavedPerUserWeek"),
                num(r, "BuildCost"), num(r, "AnnualRunCost"), "Y".equalsIgnoreCase(r.get("OwnerTrained")),
                r.getOrDefault("SecurityReview", ""), r.getOrDefault("OTSafetyReview", ""), r.getOrDefault("PrivacyReview", ""),
                r.getOrDefault("Submitted", ""), r.getOrDefault("Status", "Pending"))).collect(Collectors.toList())
                : new ArrayList<>();
        loadDecisions();

        loadedModified = source.lastModified();
        loadedAt = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"));
        System.out.printf("Loaded %s: %d models, %d agents, %d training rows%n",
                source.getName(), models.size(), agents.size(), training.size());
    }

    // ------------------------------------------------------------------ risk scoring (NIST AI RMF "Map")

    /**
     * Rule-based agent risk score. Simple and explainable on purpose:
     *   data sensitivity  Public 0 | Internal 1 | Confidential 2 | Restricted-OT 3
     *   permission scope  User 0 | Site 1 | Tenant-wide 2 | Write 2 | OT-connected 3
     *   no named owner +2,  not in inventory +1,  unsanctioned platform +2
     * Tier: score >= HighRiskThreshold -> High, >= MediumRiskThreshold -> Medium, else Low.
     */
    private Agent scoreAgent(Map<String, String> r, Set<String> unsanctioned) {
        List<String> reasons = new ArrayList<>();
        int score = 0;
        String sens = r.get("DataSensitivity");
        int s = switch (sens == null ? "" : sens) {
            case "Internal" -> 1;
            case "Confidential" -> 2;
            case "Restricted-OT" -> 3;
            default -> 0;
        };
        if (s >= 2) reasons.add(sens + " data");
        score += s;
        String scope = r.get("PermissionScope");
        int p = switch (scope == null ? "" : scope) {
            case "Site" -> 1;
            case "Tenant-wide", "Write" -> 2;
            case "OT-connected" -> 3;
            default -> 0;
        };
        if (p >= 2) reasons.add(scope + " permissions");
        score += p;
        String owner = r.getOrDefault("Owner", "");
        if (owner.isBlank()) { score += 2; reasons.add("no owner"); }
        boolean registered = "Y".equalsIgnoreCase(r.get("RegisteredInInventory"));
        if (!registered) { score += 1; reasons.add("not registered"); }
        boolean unsanc = unsanctioned.contains(r.get("Platform"));
        if (unsanc) { score += 2; reasons.add("unsanctioned tool"); }

        // per-factor breakdown so the UI can explain the score in plain language
        List<Map<String, Object>> factors = new ArrayList<>();
        factors.add(factor("Data sensitivity", sens == null ? "-" : sens, s, 3));
        factors.add(factor("Permission scope", scope == null ? "-" : scope, p, 3));
        factors.add(factor("Ownership", owner.isBlank() ? "No named owner" : owner, owner.isBlank() ? 2 : 0, 2));
        factors.add(factor("Registered in inventory", registered ? "Yes" : "No", registered ? 0 : 1, 1));
        factors.add(factor("Platform", unsanc ? "Unsanctioned tool" : "Sanctioned platform", unsanc ? 2 : 0, 2));

        double hi = assumptions.getOrDefault("HighRiskThreshold", 6.0);
        double med = assumptions.getOrDefault("MediumRiskThreshold", 3.0);
        String tier = score >= hi ? "High" : score >= med ? "Medium" : "Low";

        return new Agent(r.get("AgentID"), r.get("AgentName"), r.get("Platform"), r.get("OfficeID"), r.get("BusinessUnit"),
                owner, sens, scope, registered, r.get("Status"), r.get("LastActivity"),
                (int) num(r, "MonthlyRuns"), num(r, "EstHoursSavedPerMonth"), score, tier, reasons, factors);
    }

    private static Map<String, Object> factor(String name, String detail, int points, int max) {
        Map<String, Object> f = new LinkedHashMap<>();
        f.put("factor", name); f.put("detail", detail); f.put("points", points); f.put("max", max);
        return f;
    }

    // ------------------------------------------------------------------ ROI

    /** Per-model ROI. Formulas are documented in README.md. */
    public Map<String, Object> roiFor(AiModel m) {
        double weeks = assumptions.getOrDefault("WorkingWeeksPerYear", 46.0);
        double years = Math.max(1, assumptions.getOrDefault("AmortizationYears", 3.0));

        double value = m.activeUsers() * m.hoursSavedPerWeek() * weeks * m.hourlyRate() * m.realizationPct();
        double recurring = m.licensed() * m.costPerUserMonth() * 12 + m.annualPlatformCost();
        double annualCost = recurring + m.implementationCost() / years;
        double net = value - annualCost;
        Double roi = annualCost > 0 ? net / annualCost : null;
        Double riskAdjRoi = annualCost > 0 ? (net - m.annualRiskCost()) / annualCost : null;
        // payback = months of value needed to recover first-year spend (implementation + one year of run cost)
        Double payback = value > 0 ? (m.implementationCost() + recurring) / (value / 12.0) : null;
        int unused = Math.max(0, m.licensed() - m.activeUsers());
        double idleSpend = unused * m.costPerUserMonth() * 12;

        Map<String, Object> o = new LinkedHashMap<>();
        o.put("model", m.name());
        o.put("vendor", m.vendor());
        o.put("deployment", m.deployment());
        o.put("status", m.status());
        o.put("sanctioned", m.sanctioned());
        o.put("licensed", m.licensed());
        o.put("activeUsers", m.activeUsers());
        o.put("adoptionPct", m.licensed() > 0 ? (double) m.activeUsers() / m.licensed() : null);
        o.put("annualValue", m.sanctioned() ? value : null);   // value of shadow AI is unmeasured
        o.put("annualCost", annualCost);
        o.put("netValue", m.sanctioned() ? net : null);
        o.put("roiPct", m.sanctioned() ? roi : null);
        o.put("riskAdjustedRoiPct", m.sanctioned() ? riskAdjRoi : null);
        o.put("paybackMonths", m.sanctioned() ? payback : null);
        o.put("annualRiskCost", m.annualRiskCost());
        o.put("costPerActiveUserYear", m.activeUsers() > 0 && annualCost > 0 ? annualCost / m.activeUsers() : null);
        o.put("idleLicenses", unused);
        o.put("idleLicenseSpend", idleSpend);
        o.put("notes", m.notes());
        return o;
    }

    // ------------------------------------------------------------------ dashboard payload

    public synchronized Map<String, Object> dashboard() {
        Map<String, Object> d = new LinkedHashMap<>();
        d.put("meta", Map.of("source", source.getName(), "loadedAt", loadedAt));

        // ---- ROI
        List<Map<String, Object>> roi = models.stream().map(this::roiFor).collect(Collectors.toList());
        double totValue = 0, totCost = 0, riskExposure = 0, idle = 0;
        for (Map<String, Object> r : roi) {
            if ((Boolean) r.get("sanctioned")) {
                totValue += (Double) r.get("annualValue");
                totCost += (Double) r.get("annualCost");
            }
            riskExposure += (Double) r.get("annualRiskCost");
            idle += (Double) r.get("idleLicenseSpend");
        }
        double programCost = assumptions.getOrDefault("GovernanceProgramAnnualCost", 0.0);
        double riskReduction = riskExposure * assumptions.getOrDefault("RiskReductionTargetPct", 0.0);
        Map<String, Object> portfolio = new LinkedHashMap<>();
        portfolio.put("annualValue", totValue);
        portfolio.put("annualCost", totCost);
        portfolio.put("netValue", totValue - totCost);
        portfolio.put("roiPct", totCost > 0 ? (totValue - totCost) / totCost : null);
        portfolio.put("riskExposure", riskExposure);
        portfolio.put("idleLicenseSpend", idle);
        portfolio.put("governanceProgramCost", programCost);
        portfolio.put("riskAvoided", riskReduction);
        portfolio.put("governanceBenefit", riskReduction + idle);
        portfolio.put("governanceRoiPct", programCost > 0 ? (riskReduction + idle - programCost) / programCost : null);
        d.put("roi", roi);
        d.put("portfolio", portfolio);

        // ---- adoption trend
        d.put("usageTrend", pivot(usage, "Month", "Model", "ActiveUsers"));

        // ---- agents
        List<Agent> active = agents.stream().filter(Agent::active).collect(Collectors.toList());
        Map<String, Object> ag = new LinkedHashMap<>();
        ag.put("total", agents.size());
        ag.put("active", active.size());
        ag.put("byTier", countBy(active, Agent::riskTier, List.of("High", "Medium", "Low")));
        ag.put("orphaned", active.stream().filter(Agent::orphaned).count());
        ag.put("unregistered", active.stream().filter(a -> !a.registered()).count());
        ag.put("byStatus", countBy(agents, Agent::status, List.of("Active", "Under Review", "Quarantined", "Retired")));
        Map<String, Map<String, Long>> byPlat = new LinkedHashMap<>();
        for (AiModel m : models) byPlat.put(m.name(), countBy(active.stream().filter(a -> a.platform().equals(m.name()))
                .collect(Collectors.toList()), Agent::riskTier, List.of("High", "Medium", "Low")));
        ag.put("byPlatform", byPlat);
        Map<String, Map<String, Long>> byOffice = new LinkedHashMap<>();
        for (Office o : offices) byOffice.put(o.id(), countBy(active.stream().filter(a -> a.officeId().equals(o.id()))
                .collect(Collectors.toList()), Agent::riskTier, List.of("High", "Medium", "Low")));
        ag.put("byOffice", byOffice);
        ag.put("list", agents.stream().map(this::agentMap).collect(Collectors.toList()));
        d.put("agents", ag);

        // ---- training
        d.put("training", trainingSummary());

        // ---- shadow AI
        d.put("shadow", shadowSummary());

        // ---- maturity
        List<Map<String, Object>> mat = new ArrayList<>();
        for (Maturity m : maturity) {
            Map<String, Object> o = new LinkedHashMap<>();
            o.put("entity", m.entity()); o.put("region", m.region()); o.put("type", m.type()); o.put("acquiredYear", m.acquiredYear());
            o.put("techStack", m.techStack()); o.put("govern", m.govern()); o.put("map", m.map());
            o.put("measure", m.measure()); o.put("manage", m.manage()); o.put("overall", round1(m.overall()));
            o.put("level", maturityLevel(m.overall())); o.put("notes", m.notes());
            mat.add(o);
        }
        d.put("maturity", mat);

        // ---- offices
        d.put("offices", offices.stream().map(o -> {
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("id", o.id()); m.put("name", o.name()); m.put("city", o.city()); m.put("country", o.country());
            m.put("region", o.region()); m.put("employees", o.employees()); m.put("function", o.function());
            return m;
        }).collect(Collectors.toList()));

        // ---- regional risk map + approval queue
        d.put("riskMap", riskMap());
        d.put("approvals", approvals());

        // ---- headline KPIs
        Map<String, Object> t = castMap(d.get("training"));
        Map<String, Object> sh = castMap(d.get("shadow"));
        Map<String, Object> k = new LinkedHashMap<>();
        k.put("employees", offices.stream().mapToInt(Office::employees).sum());
        k.put("activeAgents", active.size());
        k.put("highRiskAgents", ((Map<?, ?>) ag.get("byTier")).get("High"));
        k.put("orphanedAgents", ag.get("orphaned"));
        k.put("unregisteredAgents", ag.get("unregistered"));
        k.put("trainingCompletionPct", t.get("completionPct"));
        k.put("trainingTargetPct", assumptions.getOrDefault("TrainingTargetPct", 0.9));
        k.put("policyAttestedPct", t.get("attestedPct"));
        k.put("shadowUsersLatest", sh.get("latestUsers"));
        k.put("shadowUsersPeak", sh.get("peakUsers"));
        k.put("portfolioRoiPct", portfolio.get("roiPct"));
        k.put("netValue", portfolio.get("netValue"));
        k.put("riskExposure", riskExposure);
        k.put("idleLicenseSpend", idle);
        k.put("avgMaturity", round1(maturity.stream().mapToDouble(Maturity::overall).average().orElse(0)));
        d.put("kpis", k);
        return d;
    }

    private Map<String, Object> trainingSummary() {
        Map<String, Object> t = new LinkedHashMap<>();
        int hc = 0, comp = 0, att = 0, mk = 0, mkc = 0;
        for (TrainingRow r : training) { hc += r.headcount(); comp += r.completed(); att += r.attested(); mk += r.makersEligible(); mkc += r.makersCertified(); }
        t.put("headcount", hc);
        t.put("completed", comp);
        t.put("completionPct", hc > 0 ? (double) comp / hc : 0.0);
        t.put("attestedPct", hc > 0 ? (double) att / hc : 0.0);
        t.put("makersEligible", mk);
        t.put("makersCertifiedPct", mk > 0 ? (double) mkc / mk : 0.0);
        t.put("byOffice", groupTraining(r -> r.officeId()));
        t.put("byRole", groupTraining(TrainingRow::role));
        t.put("byRegion", groupTraining(TrainingRow::region));
        t.put("rows", training.stream().map(r -> {
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("officeId", r.officeId()); m.put("office", r.office()); m.put("region", r.region()); m.put("role", r.role());
            m.put("headcount", r.headcount()); m.put("completed", r.completed());
            m.put("completionPct", r.headcount() > 0 ? (double) r.completed() / r.headcount() : 0.0);
            m.put("attestedPct", r.headcount() > 0 ? (double) r.attested() / r.headcount() : 0.0);
            m.put("avgScore", r.avgScore());
            return m;
        }).collect(Collectors.toList()));
        t.put("trend", pivot(trainingTrend, "Month", "Region", "CoreCompletionPct"));
        return t;
    }

    private List<Map<String, Object>> groupTraining(java.util.function.Function<TrainingRow, String> key) {
        Map<String, List<TrainingRow>> g = training.stream().collect(Collectors.groupingBy(key, LinkedHashMap::new, Collectors.toList()));
        List<Map<String, Object>> out = new ArrayList<>();
        for (var e : g.entrySet()) {
            int hc = 0, comp = 0, att = 0, mk = 0, mkc = 0; double scoreW = 0;
            for (TrainingRow r : e.getValue()) {
                hc += r.headcount(); comp += r.completed(); att += r.attested();
                mk += r.makersEligible(); mkc += r.makersCertified(); scoreW += r.avgScore() * r.completed();
            }
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("key", e.getKey());
            Office off = offices.stream().filter(o -> o.id().equals(e.getKey())).findFirst().orElse(null);
            if (off != null) { m.put("name", off.name()); m.put("city", off.city()); m.put("country", off.country()); m.put("region", off.region()); }
            m.put("headcount", hc);
            m.put("completed", comp);
            m.put("notCompleted", hc - comp);
            m.put("completionPct", hc > 0 ? (double) comp / hc : 0.0);
            m.put("attestedPct", hc > 0 ? (double) att / hc : 0.0);
            m.put("makersCertifiedPct", mk > 0 ? (double) mkc / mk : null);
            m.put("avgScore", comp > 0 ? round1(scoreW / comp) : null);
            out.add(m);
        }
        return out;
    }

    private Map<String, Object> shadowSummary() {
        Map<String, Object> s = new LinkedHashMap<>();
        TreeMap<String, double[]> byMonth = new TreeMap<>(); // users, uploads, blocked
        for (var r : shadow) {
            double[] a = byMonth.computeIfAbsent(r.get("Month"), x -> new double[3]);
            a[0] += num(r, "UniqueUsers"); a[1] += num(r, "SensitiveUploadEvents"); a[2] += num(r, "BlockedEvents");
        }
        List<Map<String, Object>> trend = new ArrayList<>();
        double peak = 0; String peakMonth = "";
        for (var e : byMonth.entrySet()) {
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("month", e.getKey()); m.put("users", e.getValue()[0]); m.put("uploads", e.getValue()[1]); m.put("blocked", e.getValue()[2]);
            trend.add(m);
            if (e.getValue()[0] > peak) { peak = e.getValue()[0]; peakMonth = e.getKey(); }
        }
        String latest = byMonth.isEmpty() ? "" : byMonth.lastKey();
        s.put("trend", trend);
        s.put("latestMonth", latest);
        s.put("latestUsers", byMonth.isEmpty() ? 0 : byMonth.lastEntry().getValue()[0]);
        s.put("peakUsers", peak);
        s.put("peakMonth", peakMonth);
        Map<String, Double> cat = new LinkedHashMap<>(), reg = new LinkedHashMap<>();
        for (var r : shadow) {
            if (!latest.equals(r.get("Month"))) continue;
            cat.merge(r.get("ToolCategory"), num(r, "UniqueUsers"), Double::sum);
            reg.merge(r.get("Region"), num(r, "UniqueUsers"), Double::sum);
        }
        s.put("byCategory", sortDesc(cat));
        s.put("byRegion", sortDesc(reg));
        return s;
    }


    // ------------------------------------------------------------------ regional risk index (world map)

    /**
     * Risk index 0-100 for each region and office. Weighted sum of five shares (weights in the Assumptions sheet):
     *   high-risk agents / active agents, orphaned agents / active agents, staff not trained,
     *   shadow AI users per employee (scaled so the worst region = 1), and maturity gap (5 - maturity) / 4.
     */
    public Map<String, Object> riskMap() {
        double wHigh = assumptions.getOrDefault("RiskWeight_HighRiskAgents", 30.0);
        double wOrph = assumptions.getOrDefault("RiskWeight_OrphanedAgents", 15.0);
        double wTrain = assumptions.getOrDefault("RiskWeight_TrainingGap", 20.0);
        double wShadow = assumptions.getOrDefault("RiskWeight_ShadowAI", 20.0);
        double wMat = assumptions.getOrDefault("RiskWeight_MaturityGap", 15.0);
        double wSum = wHigh + wOrph + wTrain + wShadow + wMat;

        List<String> regions = offices.stream().map(Office::region).distinct().collect(Collectors.toList());
        // shadow AI users per employee, latest month, per region
        String latest = shadow.stream().map(r -> r.get("Month")).max(String::compareTo).orElse("");
        Map<String, Double> shadowPerEmp = new LinkedHashMap<>();
        for (String reg : regions) {
            double users = shadow.stream().filter(r -> latest.equals(r.get("Month")) && reg.equals(r.get("Region")))
                    .mapToDouble(r -> num(r, "UniqueUsers")).sum();
            int emp = offices.stream().filter(o -> o.region().equals(reg)).mapToInt(Office::employees).sum();
            shadowPerEmp.put(reg, emp > 0 ? users / emp : 0);
        }
        double maxShadow = shadowPerEmp.values().stream().mapToDouble(Double::doubleValue).max().orElse(1);
        Map<String, Double> matGap = new LinkedHashMap<>();
        for (String reg : regions) {
            double avg = maturity.stream().filter(m -> reg.equalsIgnoreCase(m.region())).mapToDouble(Maturity::overall).average()
                    .orElse(maturity.stream().mapToDouble(Maturity::overall).average().orElse(2.5));
            matGap.put(reg, Math.max(0, Math.min(1, (5 - avg) / 4)));
        }

        List<Map<String, Object>> regionOut = new ArrayList<>();
        for (String reg : regions) {
            Set<String> ids = offices.stream().filter(o -> o.region().equals(reg)).map(Office::id).collect(Collectors.toSet());
            regionOut.add(riskIndex(reg, null, ids, shadowPerEmp.get(reg) / (maxShadow > 0 ? maxShadow : 1), matGap.get(reg),
                    wHigh, wOrph, wTrain, wShadow, wMat, wSum, shadowPerEmp.get(reg)));
        }
        List<Map<String, Object>> officeOut = new ArrayList<>();
        for (Office o : offices) {
            Map<String, Object> m = riskIndex(o.name(), o, Set.of(o.id()), shadowPerEmp.get(o.region()) / (maxShadow > 0 ? maxShadow : 1),
                    matGap.get(o.region()), wHigh, wOrph, wTrain, wShadow, wMat, wSum, shadowPerEmp.get(o.region()));
            officeOut.add(m);
        }
        regionOut.sort((a, b) -> Double.compare((Double) b.get("index"), (Double) a.get("index")));
        Map<String, Object> out = new LinkedHashMap<>();
        out.put("regions", regionOut);
        out.put("offices", officeOut);
        out.put("bands", List.of(Map.of("name", "Low", "min", 0), Map.of("name", "Moderate", "min", 25),
                Map.of("name", "Elevated", "min", 40), Map.of("name", "High", "min", 55)));
        return out;
    }

    private Map<String, Object> riskIndex(String name, Office office, Set<String> officeIds, double shadowScaled, double matGap,
                                          double wHigh, double wOrph, double wTrain, double wShadow, double wMat, double wSum,
                                          double shadowPerEmp) {
        List<Agent> act = agents.stream().filter(a -> a.active() && officeIds.contains(a.officeId())).collect(Collectors.toList());
        double high = act.isEmpty() ? 0 : act.stream().filter(a -> a.riskTier().equals("High")).count() / (double) act.size();
        double orph = act.isEmpty() ? 0 : act.stream().filter(Agent::orphaned).count() / (double) act.size();
        int hc = 0, comp = 0, emp = 0;
        for (TrainingRow t : training) if (officeIds.contains(t.officeId())) { hc += t.headcount(); comp += t.completed(); }
        for (Office o : offices) if (officeIds.contains(o.id())) emp += o.employees();
        double gap = hc > 0 ? 1 - (double) comp / hc : 0;

        List<Map<String, Object>> parts = new ArrayList<>();
        parts.add(part("High-risk agents", high, wHigh / wSum * 100, fmtPct(high) + " of agents are High risk"));
        parts.add(part("Orphaned agents", orph, wOrph / wSum * 100, fmtPct(orph) + " of agents have no owner"));
        parts.add(part("Training gap", gap, wTrain / wSum * 100, fmtPct(gap) + " of staff not yet trained"));
        parts.add(part("Shadow AI", shadowScaled, wShadow / wSum * 100, String.format("%.0f shadow AI users per 1,000 staff", shadowPerEmp * 1000)));
        parts.add(part("Maturity gap", matGap, wMat / wSum * 100, String.format("maturity %.1f of 5", 5 - matGap * 4)));
        double index = parts.stream().mapToDouble(p -> (Double) p.get("points")).sum();

        Map<String, Object> m = new LinkedHashMap<>();
        m.put("name", name);
        if (office != null) {
            m.put("id", office.id()); m.put("city", office.city()); m.put("country", office.country()); m.put("region", office.region());
        }
        m.put("index", round1(index));
        m.put("band", index >= 55 ? "High" : index >= 40 ? "Elevated" : index >= 25 ? "Moderate" : "Low");
        m.put("employees", emp);
        m.put("activeAgents", act.size());
        m.put("parts", parts);
        return m;
    }

    private static Map<String, Object> part(String name, double share, double weight, String detail) {
        Map<String, Object> p = new LinkedHashMap<>();
        p.put("name", name); p.put("share", share); p.put("weight", weight);
        p.put("points", round1(share * weight)); p.put("detail", detail);
        return p;
    }

    private static String fmtPct(double v) { return Math.round(v * 100) + "%"; }

    // ------------------------------------------------------------------ agent approval queue

    /** Scores every request: projected risk, ROI, required reviews, duplicate check, approver and a recommendation. */
    public Map<String, Object> analyzeRequest(Request q) {
        Set<String> unsanctioned = models.stream().filter(m -> !m.sanctioned()).map(AiModel::name).collect(Collectors.toSet());
        AiModel model = models.stream().filter(m -> m.name().equals(q.platform())).findFirst().orElse(null);
        Office office = offices.stream().filter(o -> o.id().equals(q.officeId())).findFirst().orElse(null);

        // projected risk - same rules as live agents (requests come through intake, so they count as registered)
        Map<String, String> row = new HashMap<>();
        row.put("AgentID", q.id()); row.put("AgentName", q.name()); row.put("Platform", q.platform());
        row.put("OfficeID", q.officeId()); row.put("BusinessUnit", q.businessUnit()); row.put("Owner", q.owner());
        row.put("DataSensitivity", q.sensitivity()); row.put("PermissionScope", q.scope()); row.put("RegisteredInInventory", "Y");
        row.put("Status", "Requested");
        Agent risk = scoreAgent(row, unsanctioned);

        // business case
        double weeks = assumptions.getOrDefault("WorkingWeeksPerYear", 46.0);
        double years = Math.max(1, assumptions.getOrDefault("AmortizationYears", 3.0));
        double rate = model != null ? model.hourlyRate() : 60, realization = model != null ? model.realizationPct() : 0.35;
        double value = q.expectedUsers() * q.hoursSavedPerWeek() * weeks * rate * realization;
        double cost = q.annualRunCost() + q.buildCost() / years;
        Double roi = cost > 0 ? (value - cost) / cost : null;
        Double payback = value > 0 ? (q.buildCost() + q.annualRunCost()) / (value / 12) : null;

        // duplicate / overlap check against agents that already exist
        double dupAt = assumptions.getOrDefault("DuplicateSimilarityPct", 0.6);
        Set<String> qt = tokens(q.name());
        List<Map<String, Object>> similar = new ArrayList<>();
        for (Agent a : agents) {
            if (!a.active()) continue;
            double sim = jaccard(qt, tokens(a.name()));
            if (sim < 0.3) continue;
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("id", a.id()); m.put("name", a.name()); m.put("office", a.officeId()); m.put("bu", a.businessUnit());
            m.put("owner", a.orphaned() ? "" : a.owner()); m.put("platform", a.platform()); m.put("status", a.status());
            m.put("tier", a.riskTier()); m.put("runs", a.monthlyRuns()); m.put("similarity", round2(sim));
            similar.add(m);
        }
        similar.sort((a, b) -> Double.compare((Double) b.get("similarity"), (Double) a.get("similarity")));
        if (similar.size() > 5) similar = new ArrayList<>(similar.subList(0, 5));
        Map<String, Object> dup = similar.isEmpty() || (Double) similar.get(0).get("similarity") < dupAt ? null : similar.get(0);

        // required reviews / gates
        boolean sensitive = Set.of("Confidential", "Restricted-OT").contains(q.sensitivity())
                || Set.of("Tenant-wide", "Write", "OT-connected").contains(q.scope());
        boolean ot = "Restricted-OT".equals(q.sensitivity()) || "OT-connected".equals(q.scope());
        boolean privacy = (office != null && "Europe".equals(office.region()) && Set.of("Confidential", "Restricted-OT").contains(q.sensitivity()))
                || Set.of("HR", "Legal").contains(q.businessUnit());
        boolean sanctioned = !unsanctioned.contains(q.platform());
        List<Map<String, Object>> checks = new ArrayList<>();
        checks.add(check("Named business owner", true, q.owner().isBlank() ? "fail" : "pass",
                q.owner().isBlank() ? "No owner proposed - nobody would be accountable" : q.owner() + " will own it"));
        checks.add(check("Owner trained (Safe AI + Agent Maker)", true, q.ownerTrained() ? "pass" : "fail",
                q.ownerTrained() ? "Training complete" : "Owner has not finished the required training"));
        checks.add(check("Approved AI platform", true, sanctioned ? "pass" : "fail",
                sanctioned ? q.platform() + " is approved" : q.platform() + " is not approved by NorthStar"));
        checks.add(review("Security review", sensitive, q.securityReview(), "needed because of " + q.sensitivity() + " data / " + q.scope() + " access"));
        checks.add(review("OT safety review", ot, q.otReview(), "needed because it touches operational technology"));
        checks.add(review("Privacy review (DPIA)", privacy, q.privacyReview(), "needed for confidential data in Europe or HR/Legal use"));
        checks.add(check("Positive business case", true, roi != null && roi > 0 ? "pass" : "fail",
                roi == null ? "No cost data" : "Projected ROI " + fmtPct(roi)));
        checks.add(check("Not a duplicate of an existing agent", true, dup == null ? "pass" : "fail",
                dup == null ? (similar.isEmpty() ? "No similar agents found" : similar.size() + " related agent(s), none the same")
                        : dup.get("id") + " " + dup.get("name") + " already does this"));

        // who decides (decision rights from the target operating model)
        String approver = "High".equals(risk.riskTier()) || ot ? "AI Risk Committee (monthly)"
                : "Medium".equals(risk.riskTier()) ? "AI Governance Office (weekly)" : "Business-unit AI Champion (fast track)";

        // recommendation
        String rec;
        List<String> why = new ArrayList<>();
        List<String> failed = checks.stream().filter(c -> "fail".equals(c.get("status"))).map(c -> (String) c.get("check")).collect(Collectors.toList());
        List<String> pending = checks.stream().filter(c -> "pending".equals(c.get("status"))).map(c -> (String) c.get("check")).collect(Collectors.toList());
        if (!sanctioned) {
            rec = "Reject";
            why.add("It would run on a tool NorthStar has not approved. Offer Microsoft 365 Copilot or Claude for this need instead.");
        } else if (dup != null) {
            rec = "Reuse existing agent";
            why.add(dup.get("id") + " (" + dup.get("name") + ") already does this job. Share or extend it rather than adding another agent.");
        } else if (roi == null || roi <= 0) {
            rec = "Reject";
            why.add("It costs more each year than the time it is expected to save (projected ROI " + (roi == null ? "n/a" : fmtPct(roi)) + ").");
        } else if (failed.contains("Named business owner") || failed.contains("Owner trained (Safe AI + Agent Maker)")) {
            rec = "Needs more info";
            if (failed.contains("Named business owner")) why.add("Name an accountable business owner.");
            if (failed.contains("Owner trained (Safe AI + Agent Maker)")) why.add("The owner must finish Safe AI and Agent Maker training.");
        } else if (!pending.isEmpty()) {
            rec = "Approve with conditions";
            for (String p : pending) why.add("Complete the " + (p.startsWith("OT") ? p : Character.toLowerCase(p.charAt(0)) + p.substring(1)) + " before go-live.");
        } else {
            rec = "Approve";
            why.add("All required checks pass and the business case is positive.");
        }

        String[] dec = decisions.get(q.id());
        String status = dec != null ? dec[0] : q.sheetStatus();

        Map<String, Object> m = new LinkedHashMap<>();
        m.put("id", q.id()); m.put("name", q.name()); m.put("useCase", q.useCase()); m.put("requestedBy", q.requestedBy());
        m.put("owner", q.owner()); m.put("office", q.officeId()); m.put("city", office != null ? office.city() : q.officeId());
        m.put("region", office != null ? office.region() : ""); m.put("bu", q.businessUnit()); m.put("platform", q.platform());
        m.put("sensitivity", q.sensitivity()); m.put("scope", q.scope()); m.put("expectedUsers", q.expectedUsers());
        m.put("hoursSaved", q.hoursSavedPerWeek()); m.put("buildCost", q.buildCost()); m.put("runCost", q.annualRunCost());
        m.put("submitted", q.submitted());
        m.put("riskScore", risk.riskScore()); m.put("riskTier", risk.riskTier()); m.put("factors", risk.factors());
        m.put("annualValue", value); m.put("annualCost", cost); m.put("roiPct", roi); m.put("paybackMonths", payback);
        m.put("checks", checks);
        m.put("checksPassed", checks.stream().filter(c -> "pass".equals(c.get("status"))).count());
        m.put("checksRequired", checks.stream().filter(c -> !"n/a".equals(c.get("status"))).count());
        m.put("similar", similar); m.put("duplicateOf", dup == null ? null : dup.get("id"));
        m.put("approver", approver); m.put("recommendation", rec); m.put("reasons", why);
        m.put("status", status);
        m.put("decisionNote", dec != null ? dec[1] : ""); m.put("decidedAt", dec != null ? dec[2] : "");
        return m;
    }

    public Map<String, Object> approvals() {
        List<Map<String, Object>> list = requests.stream().map(this::analyzeRequest).collect(Collectors.toList());
        List<Map<String, Object>> pending = list.stream().filter(r -> "Pending".equals(r.get("status"))).collect(Collectors.toList());
        Map<String, Object> o = new LinkedHashMap<>();
        o.put("pending", pending.size());
        o.put("pendingHigh", pending.stream().filter(r -> "High".equals(r.get("riskTier"))).count());
        o.put("duplicates", pending.stream().filter(r -> r.get("duplicateOf") != null).count());
        o.put("approvableValue", pending.stream().filter(r -> r.get("recommendation").toString().startsWith("Approve"))
                .mapToDouble(r -> (Double) r.get("annualValue")).sum());
        Map<String, Long> recs = new LinkedHashMap<>();
        for (String k : List.of("Approve", "Approve with conditions", "Needs more info", "Reuse existing agent", "Reject")) recs.put(k, 0L);
        pending.forEach(r -> recs.merge((String) r.get("recommendation"), 1L, Long::sum));
        o.put("recommendations", recs);
        o.put("list", list);
        return o;
    }

    public Request findRequest(String id) {
        return requests.stream().filter(r -> r.id().equalsIgnoreCase(id)).findFirst().orElse(null);
    }

    public static final List<String> DECISIONS = List.of("Approved", "Approved with conditions", "Rejected", "Pending");

    /** Records a decision in memory and appends it to approval_decisions.csv (next to the workbook). */
    public synchronized void recordDecision(String id, String decision, String note) throws IOException {
        Request q = findRequest(id);
        if (q == null) throw new IllegalArgumentException("Unknown request " + id);
        if (!DECISIONS.contains(decision)) throw new IllegalArgumentException("Decision must be one of " + DECISIONS);
        String at = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm"));
        String clean = note == null ? "" : note.replaceAll("[\r\n]+", " ").trim();
        if (clean.length() > 300) clean = clean.substring(0, 300);
        if ("Pending".equals(decision)) decisions.remove(q.id()); else decisions.put(q.id(), new String[]{decision, clean, at});
        File log = decisionsFile();
        boolean header = !log.exists();
        try (Writer w = new OutputStreamWriter(new FileOutputStream(log, true), StandardCharsets.UTF_8)) {
            if (header) w.write("RequestID,Decision,Note,DecidedAt\n");
            w.write(q.id() + "," + csv(decision) + "," + csv(clean) + "," + at + "\n");
        }
    }

    private File decisionsFile() {
        File dir = source.getAbsoluteFile().getParentFile();
        return new File(dir, "approval_decisions.csv");
    }

    private void loadDecisions() throws IOException {
        decisions.clear();
        File f = decisionsFile();
        if (!f.exists()) return;
        List<String> lines = Files.readAllLines(f.toPath(), StandardCharsets.UTF_8);
        for (int i = 1; i < lines.size(); i++) {
            List<String> c = parseCsvLine(lines.get(i));
            if (c.size() < 4) continue;
            if ("Pending".equals(c.get(1))) decisions.remove(c.get(0));
            else decisions.put(c.get(0), new String[]{c.get(1), c.get(2), c.get(3)});
        }
    }

    private static String csv(String v) {
        return v.contains(",") || v.contains("\"") ? "\"" + v.replace("\"", "\"\"") + "\"" : v;
    }

    private static List<String> parseCsvLine(String line) {
        List<String> out = new ArrayList<>();
        StringBuilder cur = new StringBuilder();
        boolean q = false;
        for (int i = 0; i < line.length(); i++) {
            char ch = line.charAt(i);
            if (q) {
                if (ch == '"' && i + 1 < line.length() && line.charAt(i + 1) == '"') { cur.append('"'); i++; }
                else if (ch == '"') q = false;
                else cur.append(ch);
            } else if (ch == '"') q = true;
            else if (ch == ',') { out.add(cur.toString()); cur.setLength(0); }
            else cur.append(ch);
        }
        out.add(cur.toString());
        return out;
    }

    private static Map<String, Object> check(String name, boolean required, String status, String detail) {
        Map<String, Object> c = new LinkedHashMap<>();
        c.put("check", name); c.put("required", required); c.put("status", required ? status : "n/a"); c.put("detail", detail);
        return c;
    }

    private static Map<String, Object> review(String name, boolean required, String state, String because) {
        if (!required) return check(name, false, "n/a", "Not required for this request");
        String st = state == null ? "" : state.trim();
        if (st.equalsIgnoreCase("Done")) return check(name, true, "pass", "Completed");
        return check(name, true, "pending", (st.isEmpty() || st.equalsIgnoreCase("N/A") ? "Not started" : st) + " - " + because);
    }

    private static final Set<String> STOP = Set.of("for", "the", "of", "and", "a", "an", "to", "agent", "assistant", "bot", "v2", "v3", "v4", "with");

    static Set<String> tokens(String name) {
        String n = name.toLowerCase(Locale.ROOT).replaceAll("\\([a-z]{3}\\)", " ").replaceAll("[^a-z0-9+ ]", " ");
        Set<String> t = new LinkedHashSet<>();
        for (String w : n.split("\\s+")) if (!w.isBlank() && !STOP.contains(w) && !w.matches("v?\\d+")) t.add(w);
        return t;
    }

    static double jaccard(Set<String> a, Set<String> b) {
        if (a.isEmpty() || b.isEmpty()) return 0;
        Set<String> inter = new HashSet<>(a); inter.retainAll(b);
        Set<String> uni = new HashSet<>(a); uni.addAll(b);
        return (double) inter.size() / uni.size();
    }

    static double round2(double v) { return Math.round(v * 100.0) / 100.0; }

    // ------------------------------------------------------------------ helpers

    private Map<String, Object> agentMap(Agent a) {
        Map<String, Object> m = new LinkedHashMap<>();
        m.put("id", a.id()); m.put("name", a.name()); m.put("platform", a.platform()); m.put("office", a.officeId());
        m.put("bu", a.businessUnit()); m.put("owner", a.orphaned() ? "" : a.owner()); m.put("sensitivity", a.sensitivity());
        m.put("scope", a.scope()); m.put("registered", a.registered()); m.put("status", a.status());
        m.put("lastActivity", a.lastActivity()); m.put("runs", a.monthlyRuns()); m.put("score", a.riskScore());
        m.put("tier", a.riskTier()); m.put("reasons", String.join(", ", a.riskReasons()));
        m.put("hoursSaved", a.hoursSavedMonth()); m.put("factors", a.factors());
        return m;
    }

    public static String maturityLevel(double v) {
        if (v >= 4.0) return "Optimized";
        if (v >= 3.0) return "Defined";
        if (v >= 2.0) return "Developing";
        return "Initial";
    }

    /** Long-format rows -> {labels:[...], series:{name:[...]}} for charts. */
    private static Map<String, Object> pivot(List<Map<String, String>> rows, String xCol, String seriesCol, String valCol) {
        TreeSet<String> xs = new TreeSet<>();
        Map<String, Map<String, Double>> series = new LinkedHashMap<>();
        for (var r : rows) {
            xs.add(r.get(xCol));
            series.computeIfAbsent(r.get(seriesCol), k -> new HashMap<>()).merge(r.get(xCol), num(r, valCol), Double::sum);
        }
        Map<String, Object> out = new LinkedHashMap<>();
        out.put("labels", new ArrayList<>(xs));
        Map<String, List<Double>> s = new LinkedHashMap<>();
        for (var e : series.entrySet()) {
            List<Double> vals = new ArrayList<>();
            for (String x : xs) vals.add(e.getValue().getOrDefault(x, 0.0));
            s.put(e.getKey(), vals);
        }
        out.put("series", s);
        return out;
    }

    private static <T> Map<String, Long> countBy(List<T> items, java.util.function.Function<T, String> f, List<String> order) {
        Map<String, Long> m = new LinkedHashMap<>();
        for (String o : order) m.put(o, 0L);
        for (T t : items) m.merge(f.apply(t), 1L, Long::sum);
        return m;
    }

    private static List<Map<String, Object>> sortDesc(Map<String, Double> m) {
        return m.entrySet().stream().sorted((a, b) -> Double.compare(b.getValue(), a.getValue()))
                .map(e -> { Map<String, Object> x = new LinkedHashMap<>(); x.put("key", e.getKey()); x.put("value", e.getValue()); return x; })
                .collect(Collectors.toList());
    }

    private static List<Map<String, String>> sheet(Map<String, List<Map<String, String>>> wb, String name) {
        List<Map<String, String>> s = wb.get(name);
        if (s == null) throw new IllegalStateException("Workbook is missing the sheet '" + name + "'");
        return s;
    }

    static double num(Map<String, String> r, String col) {
        String v = r.get(col);
        if (v == null || v.isBlank()) return 0;
        try {
            return Double.parseDouble(v.replace(",", "").replace("$", "").replace("%", "").trim());
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    static double round1(double v) { return Math.round(v * 10.0) / 10.0; }

    @SuppressWarnings("unchecked")
    static Map<String, Object> castMap(Object o) { return (Map<String, Object>) o; }

    @SuppressWarnings("unchecked")
    static List<Map<String, Object>> castList(Object o) { return (List<Map<String, Object>>) o; }
}
