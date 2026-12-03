package northstar;

import java.text.NumberFormat;
import java.util.*;
import java.util.stream.Collectors;

/**
 * "NorthStar Navigator" - a deliberately rudimentary, rule-based chatbot.
 * No AI model: it matches keywords to commands and answers from the same Excel data
 * the dashboard uses. (Good talking point: governance-safe, no data leaves the box.)
 */
public class ChatBot {

    private final GovernanceData data;
    private static final NumberFormat INT = NumberFormat.getIntegerInstance(Locale.US);

    public ChatBot(GovernanceData data) {
        this.data = data;
    }

    /** Returns {reply, focus} - focus is the dashboard section id to scroll to (may be null). */
    public Map<String, Object> answer(String input) {
        String q = input == null ? "" : input.trim().toLowerCase(Locale.ROOT);
        String reply;
        String focus = null;
        Map<String, Object> view = null;
        String action = null;
        try {
            GovernanceData.Agent agent;
            GovernanceData.AiModel model;
            GovernanceData.Request request;
            if (q.matches("^(back|reset|undo|exit|close|normal( view)?|full (view|dashboard)|go back|restore)\\b.*")) {
                reply = "Back to the full dashboard view.";
                view = Map.of("type", "reset");
            } else if (q.contains("setting") || q.contains("color") || q.contains("colour") || q.contains("theme")) {
                reply = "Opening the map color settings. Pick a theme (colorblind-safe blue and print-friendly grayscale are included), "
                        + "set your own low and high colors, or switch to 4 risk bands. Choices are remembered in this browser.";
                focus = "map";
                action = "mapSettings";
            } else if ((request = matchRequest(q)) != null) {
                reply = requestSummary(request) + "\n\nShowing everything needed to decide. Use the Approve / Reject buttons to record the decision, or type 'back'.";
                focus = "approvals";
                view = Map.of("type", "request", "key", request.id());
            } else if ((agent = matchAgent(q)) != null) {
                reply = agentSummary(agent) + "\n\nShowing a simple chart view of this agent. Type 'back' (or press ← Back) to return.";
                focus = "agents";
                view = Map.of("type", "agent", "key", agent.id());
            } else if ((model = matchModel(q)) != null && (hasTrigger(q) || isJustModelName(q))) {
                reply = roi(model.name().toLowerCase(Locale.ROOT)).replaceFirst("^• ", "")
                        + "\n\nShowing a simple chart view of " + model.name() + ". Type 'back' (or press ← Back) to return.";
                focus = "roi";
                view = Map.of("type", "model", "key", model.name());
            } else if (q.matches("^(chart|graph|visuali[sz]e|show|explain|focus)\\b.*")) {
                reply = "Which one should I chart? Try a model (chart claude, chart copilot studio) or an agent ID (chart AG-0007).";
            } else if (q.isEmpty() || q.equals("help") || q.equals("?") || q.equals("commands") || q.startsWith("menu")) {
                reply = help();
            } else if (q.matches("^(hi|hello|hey).*")) {
                reply = "Hi! I'm NorthStar Navigator. Type 'help' to see what I can do.";
            } else if (q.startsWith("reload") || q.startsWith("refresh")) {
                data.load();
                reply = "Reloaded the Excel data. Refresh the page to redraw the charts.";
            } else if (q.contains("summary") || q.contains("kpi") || q.contains("status") || q.contains("overview")) {
                reply = summary();
                focus = "kpis";
            } else if (q.startsWith("roi") || q.contains("return") || q.contains("value") || q.startsWith("model") || q.contains("cost")) {
                reply = roi(q.replaceFirst("^(roi|models?|cost|value)\\s*", ""));
                focus = "roi";
            } else if (q.startsWith("train") || q.contains("readiness") || q.contains("course")) {
                reply = training(q.replaceFirst("^training?\\s*", ""));
                focus = "training";
            } else if (q.contains("approv") || q.contains("pending") || q.contains("queue") || q.contains("request")
                    || q.contains("new agent") || q.contains("intake")) {
                reply = approvals();
                focus = "approvals";
            } else if (q.contains("map") || q.contains("region") || q.contains("world") || q.contains("geograph")
                    || q.contains("where") || q.contains("country") || q.contains("countries")) {
                reply = regions();
                focus = "map";
            } else if (q.contains("orphan") || q.contains("owner")) {
                reply = orphans();
                focus = "agents";
            } else if (q.contains("risk") || q.startsWith("agent")) {
                reply = risk(q.replaceFirst("^(high risk|risk|agents?)\\s*", ""));
                focus = "agents";
            } else if (q.contains("shadow") || q.contains("unsanctioned") || q.contains("unauthorized")) {
                reply = shadow();
                focus = "shadow";
            } else if (q.contains("matur") || q.contains("nist") || q.contains("acquired") || q.contains("legacy")) {
                reply = maturity();
                focus = "maturity";
            } else if (q.startsWith("office") || q.startsWith("site")) {
                reply = office(q.replaceFirst("^(office|site)\\s*", ""));
            } else {
                // last try: did they just type an office or city name?
                GovernanceData.Office o = findOffice(q);
                reply = o != null ? office(q)
                        : "Sorry, I only know a few commands. Type 'help' to see them.";
            }
        } catch (Exception e) {
            reply = "Something went wrong reading the data: " + e.getMessage();
        }
        Map<String, Object> out = new LinkedHashMap<>();
        out.put("reply", reply);
        out.put("focus", focus);
        out.put("view", view);
        out.put("action", action);
        return out;
    }

    // ------------------------------------------------------------------ commands

    private String help() {
        return String.join("\n",
                "Commands I understand:",
                "• summary - headline governance KPIs",
                "• chart <model> - simple chart view (chart claude, summary copilot studio)",
                "• chart <agent ID> - explain one agent's risk (chart AG-0007)",
                "• back - return to the full dashboard view",
                "• map - which regions and offices are riskiest",
                "• map colors - change the colors of the risk map",
                "• approvals - new agents waiting for approval",
                "• review REQ-1001 - everything needed to approve or reject one request",
                "• roi - ROI for every AI model  (or: roi copilot, roi claude ...)",
                "• training - Safe AI training by office  (or: training houston, training field)",
                "• risk - top high-risk agents  (or: risk alberta)",
                "• orphaned - agents with no owner",
                "• shadow - shadow AI trend and top tools",
                "• maturity - NIST AI RMF maturity by business unit",
                "• office <name> - one office at a glance (e.g. office london)",
                "• reload - re-read the Excel file");
    }

    private String summary() {
        Map<String, Object> k = GovernanceData.castMap(data.dashboard().get("kpis"));
        return String.join("\n",
                "NorthStar AI governance snapshot:",
                "• " + INT.format(num(k.get("activeAgents"))) + " active AI agents, " + INT.format(num(k.get("highRiskAgents"))) + " high risk, "
                        + INT.format(num(k.get("orphanedAgents"))) + " with no owner",
                "• Safe AI training: " + pct(k.get("trainingCompletionPct")) + " complete (target " + pct(k.get("trainingTargetPct")) + ")",
                "• Shadow AI users: " + INT.format(num(k.get("shadowUsersLatest"))) + " (peak " + INT.format(num(k.get("shadowUsersPeak"))) + ")",
                "• AI portfolio ROI: " + pct(k.get("portfolioRoiPct")) + ", net value " + money(k.get("netValue")) + "/yr",
                "• Annual AI risk exposure: " + money(k.get("riskExposure")),
                "• Idle license spend: " + money(k.get("idleLicenseSpend")) + "/yr",
                "• Average maturity: " + k.get("avgMaturity") + " / 5");
    }

    private String roi(String filter) {
        List<Map<String, Object>> rows = GovernanceData.castList(data.dashboard().get("roi"));
        String f = filter.trim();
        List<Map<String, Object>> hits = rows.stream()
                .filter(r -> f.isEmpty() || f.equals("all") || r.get("model").toString().toLowerCase().contains(f)
                        || r.get("vendor").toString().toLowerCase().contains(f))
                .collect(Collectors.toList());
        if (hits.isEmpty()) return "No model matches '" + f + "'. Try: copilot, claude, azure, studio, shadow.";
        StringBuilder sb = new StringBuilder(hits.size() == rows.size() ? "ROI by AI model (annual):\n" : "");
        for (Map<String, Object> r : hits) {
            if (!(Boolean) r.get("sanctioned")) {
                sb.append("• ").append(r.get("model")).append(": unsanctioned, value not measured. Risk exposure ")
                        .append(money(r.get("annualRiskCost"))).append("/yr, ").append(INT.format(num(r.get("activeUsers")))).append(" users\n");
                continue;
            }
            sb.append("• ").append(r.get("model")).append(": ROI ").append(pct(r.get("roiPct")))
                    .append(" (risk-adjusted ").append(pct(r.get("riskAdjustedRoiPct"))).append("), value ")
                    .append(money(r.get("annualValue"))).append(" vs cost ").append(money(r.get("annualCost")));
            if (r.get("paybackMonths") != null) sb.append(", payback ").append(String.format("%.1f", num(r.get("paybackMonths")))).append(" mo");
            if (num(r.get("idleLicenses")) > 0 && num(r.get("idleLicenseSpend")) > 0)
                sb.append(", ").append(INT.format(num(r.get("idleLicenses")))).append(" idle seats");
            sb.append("\n");
        }
        return sb.toString().trim();
    }

    private String training(String filter) {
        Map<String, Object> t = GovernanceData.castMap(data.dashboard().get("training"));
        String f = filter.trim();
        if (f.isEmpty() || f.equals("all")) {
            StringBuilder sb = new StringBuilder("Safe AI training: " + pct(t.get("completionPct")) + " of "
                    + INT.format(num(t.get("headcount"))) + " employees complete.\nBy office (lowest first):\n");
            List<Map<String, Object>> offices = new ArrayList<>(GovernanceData.castList(t.get("byOffice")));
            offices.sort(Comparator.comparingDouble(o -> num(o.get("completionPct"))));
            for (Map<String, Object> o : offices)
                sb.append("• ").append(o.get("city")).append(" (").append(o.get("name")).append("): ")
                        .append(pct(o.get("completionPct"))).append(", ").append(INT.format(num(o.get("notCompleted")))).append(" still to train\n");
            return sb.toString().trim();
        }
        // role match?
        for (Map<String, Object> r : GovernanceData.castList(t.get("byRole"))) {
            if (r.get("key").toString().toLowerCase().contains(f))
                return r.get("key") + " staff (all offices): " + pct(r.get("completionPct")) + " complete, "
                        + INT.format(num(r.get("notCompleted"))) + " still to train, policy attested " + pct(r.get("attestedPct")) + ".";
        }
        for (Map<String, Object> r : GovernanceData.castList(t.get("byRegion"))) {
            if (r.get("key").toString().toLowerCase().contains(f))
                return r.get("key") + " region: " + pct(r.get("completionPct")) + " complete, "
                        + INT.format(num(r.get("notCompleted"))) + " still to train.";
        }
        GovernanceData.Office o = findOffice(f);
        if (o == null) return "I couldn't find '" + f + "'. Try an office (houston, london), a region (apac) or a role (field, call center).";
        StringBuilder sb = new StringBuilder(o.name() + " - " + o.city() + ":\n");
        for (Map<String, Object> r : GovernanceData.castList(t.get("rows"))) {
            if (!o.id().equals(r.get("officeId"))) continue;
            sb.append("• ").append(r.get("role")).append(": ").append(pct(r.get("completionPct"))).append(" of ")
                    .append(INT.format(num(r.get("headcount")))).append(", avg quiz ").append(r.get("avgScore")).append("\n");
        }
        return sb.toString().trim();
    }

    private String risk(String filter) {
        String f = filter.trim();
        GovernanceData.Office o = f.isEmpty() ? null : findOffice(f);
        List<GovernanceData.Agent> list = data.agents.stream()
                .filter(GovernanceData.Agent::active)
                .filter(a -> o == null || a.officeId().equals(o.id()))
                .sorted(Comparator.comparingInt(GovernanceData.Agent::riskScore).reversed()
                        .thenComparing(GovernanceData.Agent::monthlyRuns, Comparator.reverseOrder()))
                .collect(Collectors.toList());
        long high = list.stream().filter(a -> a.riskTier().equals("High")).count();
        StringBuilder sb = new StringBuilder((o == null ? "All offices" : o.name()) + ": " + high + " high-risk of "
                + list.size() + " active agents. Top 5:\n");
        list.stream().limit(5).forEach(a -> sb.append("• ").append(a.id()).append(" ").append(a.name())
                .append(" - score ").append(a.riskScore()).append(" (").append(String.join(", ", a.riskReasons())).append(")\n"));
        return sb.toString().trim();
    }

    private String orphans() {
        Map<String, Long> byPlat = data.agents.stream().filter(GovernanceData.Agent::active).filter(GovernanceData.Agent::orphaned)
                .collect(Collectors.groupingBy(GovernanceData.Agent::platform, LinkedHashMap::new, Collectors.counting()));
        long total = byPlat.values().stream().mapToLong(Long::longValue).sum();
        StringBuilder sb = new StringBuilder(total + " active agents have no named owner:\n");
        byPlat.entrySet().stream().sorted(Map.Entry.<String, Long>comparingByValue().reversed())
                .forEach(e -> sb.append("• ").append(e.getKey()).append(": ").append(e.getValue()).append("\n"));
        sb.append("Recommended: assign owner within 30 days or retire (lifecycle policy).");
        return sb.toString();
    }

    private String shadow() {
        Map<String, Object> s = GovernanceData.castMap(data.dashboard().get("shadow"));
        List<Map<String, Object>> cats = GovernanceData.castList(s.get("byCategory"));
        List<Map<String, Object>> regs = GovernanceData.castList(s.get("byRegion"));
        double latest = num(s.get("latestUsers")), peak = num(s.get("peakUsers"));
        return String.join("\n",
                "Shadow AI (" + s.get("latestMonth") + "): " + INT.format(latest) + " users, down "
                        + pct(peak > 0 ? (peak - latest) / peak : 0) + " from the " + s.get("peakMonth") + " peak of " + INT.format(peak) + ".",
                "• Top tool type: " + (cats.isEmpty() ? "-" : cats.get(0).get("key") + " (" + INT.format(num(cats.get(0).get("value"))) + " users)"),
                "• Top region: " + (regs.isEmpty() ? "-" : regs.get(0).get("key") + " (" + INT.format(num(regs.get(0).get("value"))) + " users)"),
                "Approach: discover (Defender for Cloud Apps) → offer a sanctioned alternative → block high-risk uploads.");
    }

    private String maturity() {
        StringBuilder sb = new StringBuilder("NIST AI RMF maturity (1-5, avg of Govern/Map/Measure/Manage):\n");
        data.maturity.stream().sorted(Comparator.comparingDouble(GovernanceData.Maturity::overall))
                .forEach(m -> sb.append("• ").append(m.entity()).append(": ")
                        .append(String.format("%.1f", m.overall())).append(" ").append(GovernanceData.maturityLevel(m.overall())).append("\n"));
        double bu = data.maturity.stream().filter(m -> m.type().startsWith("Business")).mapToDouble(GovernanceData.Maturity::overall).average().orElse(0);
        double acq = data.maturity.stream().filter(m -> m.type().startsWith("Acquired")).mapToDouble(GovernanceData.Maturity::overall).average().orElse(0);
        sb.append(String.format("Business units avg %.1f vs acquired entities avg %.1f.", bu, acq));
        return sb.toString();
    }

    private String office(String f) {
        GovernanceData.Office o = findOffice(f.trim());
        if (o == null) return "Which office? Try: houston, alberta, denver, chicago, london, singapore, canberra, bengaluru.";
        long active = data.agents.stream().filter(a -> a.active() && a.officeId().equals(o.id())).count();
        long high = data.agents.stream().filter(a -> a.active() && a.officeId().equals(o.id()) && a.riskTier().equals("High")).count();
        int hc = 0, comp = 0;
        for (GovernanceData.TrainingRow r : data.training) if (r.officeId().equals(o.id())) { hc += r.headcount(); comp += r.completed(); }
        return String.join("\n",
                o.name() + " - " + o.city() + ", " + o.country() + " (" + o.region() + ")",
                "• " + INT.format(o.employees()) + " employees · " + o.function(),
                "• " + active + " active agents, " + high + " high risk",
                "• Safe AI training " + pct(hc > 0 ? (double) comp / hc : 0) + " complete");
    }

    // ------------------------------------------------------------------ specific model / agent

    private static final String[] TRIGGERS = {"summary", "summarize", "summarise", "chart", "graph", "show", "visual",
            "explain", "focus", "about", "detail", "breakdown", "simple", "roi", "tell me"};

    private static boolean hasTrigger(String q) {
        for (String t : TRIGGERS) if (q.contains(t)) return true;
        return false;
    }

    /** Lets "claude" or "copilot studio" on their own open the chart view, but keeps plain "shadow" on the shadow AI section. */
    private static boolean isJustModelName(String q) {
        return q.split("\\s+").length <= 3 && !q.startsWith("shadow");
    }

    /** Maps everyday names to one AI model. More specific names are checked first ("copilot studio" before "copilot"). */
    GovernanceData.AiModel matchModel(String q) {
        String key = null;
        if (q.contains("copilot+") || q.contains("copilot plus") || q.contains("on-device") || q.contains("on device")
                || q.contains("npu") || q.contains("ai pc") || q.contains("copilot pc")) key = "copilot+";
        else if (q.contains("studio")) key = "studio";
        else if (q.contains("azure") || q.contains("foundry") || q.contains("custom agent")) key = "azure";
        else if (q.contains("claude") || q.contains("anthropic")) key = "claude";
        else if (q.contains("shadow") || q.contains("unsanctioned")) key = "shadow";
        else if (q.contains("m365") || q.contains("microsoft 365") || q.contains("copilot")) key = "microsoft 365";
        if (key == null) return null;
        for (GovernanceData.AiModel m : data.models) if (m.name().toLowerCase(Locale.ROOT).contains(key)) return m;
        return null;
    }

    /** An agent ID anywhere in the text (AG-0007, ag7, ag 12), or "agent <part of its name>". */
    GovernanceData.Agent matchAgent(String q) {
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("\\bag[- ]?(\\d{1,4})\\b").matcher(q);
        if (m.find()) {
            String id = String.format("AG-%04d", Integer.parseInt(m.group(1)));
            return data.agents.stream().filter(a -> a.id().equalsIgnoreCase(id)).findFirst().orElse(null);
        }
        String name = q.replaceFirst("^(chart|graph|summary of|summary|summarize|explain|show me|show|details for|details|about)\\s+", "");
        if (!name.startsWith("agent ")) return null;
        String term = name.substring(6).trim();
        if (term.length() < 4 || findOffice(term) != null) return null; // "agent alberta" stays an office risk list
        return data.agents.stream().filter(GovernanceData.Agent::active)
                .filter(a -> a.name().toLowerCase(Locale.ROOT).contains(term))
                .max(Comparator.comparingInt(GovernanceData.Agent::riskScore))
                .orElse(null);
    }

    GovernanceData.Request matchRequest(String q) {
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("\\breq[- ]?(\\d{3,4})\\b").matcher(q);
        if (!m.find()) return null;
        String id = String.format("REQ-%04d", Integer.parseInt(m.group(1)));
        return data.findRequest(id);
    }

    private String requestSummary(GovernanceData.Request r) {
        Map<String, Object> a = data.analyzeRequest(r);
        return String.join("\n",
                r.id() + " " + r.name() + " (" + a.get("city") + ", " + r.businessUnit() + ")",
                "• Recommendation: " + a.get("recommendation") + " · status " + a.get("status"),
                "• Projected risk: " + a.get("riskTier") + " (score " + a.get("riskScore") + ")",
                "• Value " + money(a.get("annualValue")) + "/yr vs cost " + money(a.get("annualCost")) + "/yr, ROI " + pct(a.get("roiPct")),
                "• Checks passed: " + a.get("checksPassed") + " of " + a.get("checksRequired"),
                "• Who decides: " + a.get("approver"),
                a.get("duplicateOf") != null ? "• Possible duplicate of " + a.get("duplicateOf") : "• No duplicate agent found");
    }

    private String approvals() {
        Map<String, Object> ap = data.approvals();
        StringBuilder sb = new StringBuilder(ap.get("pending") + " agent requests are waiting for a decision ("
                + ap.get("pendingHigh") + " would be High risk, " + ap.get("duplicates") + " look like duplicates):\n");
        for (Map<String, Object> r : GovernanceData.castList(ap.get("list"))) {
            if (!"Pending".equals(r.get("status"))) continue;
            sb.append("• ").append(r.get("id")).append(" ").append(r.get("name")).append(" → ").append(r.get("recommendation")).append("\n");
        }
        sb.append("Type 'review REQ-1001' (any ID) to see everything needed to decide.");
        return sb.toString();
    }

    private String regions() {
        Map<String, Object> rm = data.riskMap();
        StringBuilder sb = new StringBuilder("AI risk index by region (0 = low, 100 = high):\n");
        for (Map<String, Object> r : GovernanceData.castList(rm.get("regions"))) {
            List<Map<String, Object>> parts = GovernanceData.castList(r.get("parts"));
            Map<String, Object> top = parts.stream().max(Comparator.comparingDouble(p -> num(p.get("points")))).orElse(null);
            sb.append("• ").append(r.get("name")).append(": ").append(r.get("index")).append(" ").append(r.get("band"))
                    .append(top == null ? "" : " - biggest driver: " + top.get("name").toString().toLowerCase(Locale.ROOT)).append("\n");
        }
        List<Map<String, Object>> offs = new ArrayList<>(GovernanceData.castList(rm.get("offices")));
        offs.sort((a, b) -> Double.compare(num(b.get("index")), num(a.get("index"))));
        sb.append("Riskiest office: ").append(offs.get(0).get("city")).append(" (").append(offs.get(0).get("index")).append(").");
        return sb.toString();
    }

    private String agentSummary(GovernanceData.Agent a) {
        return String.join("\n",
                a.id() + " " + a.name(),
                "• " + a.riskTier() + " risk, score " + a.riskScore() + " of " + a.factors().stream().mapToInt(f -> (Integer) f.get("max")).sum()
                        + (a.riskReasons().isEmpty() ? "" : " (" + String.join(", ", a.riskReasons()) + ")"),
                "• Owner: " + (a.orphaned() ? "none" : a.owner()) + " · " + a.businessUnit() + " · " + a.officeId(),
                "• Platform: " + a.platform() + " · Status: " + a.status(),
                "• Runs " + INT.format(a.monthlyRuns()) + " times a month");
    }

    // ------------------------------------------------------------------ helpers

    private GovernanceData.Office findOffice(String f) {
        if (f == null || f.isBlank()) return null;
        String q = f.toLowerCase(Locale.ROOT).trim();
        Map<String, String> alias = Map.of("hq", "HOU", "india", "BLR", "bangalore", "BLR", "australia", "CBR",
                "canada", "ALB", "uk", "LON", "england", "LON", "gcc", "BLR", "dtc", "CHI");
        String id = alias.get(q);
        for (GovernanceData.Office o : data.offices) {
            if (o.id().equalsIgnoreCase(q) || o.id().equals(id) || o.city().toLowerCase().contains(q)
                    || o.name().toLowerCase().contains(q) || (q.length() > 3 && q.contains(o.city().toLowerCase().split(",")[0])))
                return o;
        }
        return null;
    }

    private static double num(Object o) { return o instanceof Number n ? n.doubleValue() : 0; }

    private static String pct(Object o) {
        if (!(o instanceof Number n)) return "n/a";
        return Math.round(n.doubleValue() * 100) + "%";
    }

    private static String money(Object o) {
        if (!(o instanceof Number n)) return "n/a";
        double v = n.doubleValue();
        String sign = v < 0 ? "-" : "";
        v = Math.abs(v);
        if (v >= 1e6) return sign + String.format("$%.1fM", v / 1e6);
        if (v >= 1e3) return sign + String.format("$%.0fK", v / 1e3);
        return sign + String.format("$%.0f", v);
    }
}
