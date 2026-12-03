package northstar;

import com.sun.net.httpserver.HttpExchange;
import com.sun.net.httpserver.HttpServer;

import java.io.File;
import java.io.IOException;
import java.io.OutputStream;
import java.net.InetSocketAddress;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.Map;

/**
 * NorthStar AI Governance Dashboard - MVP
 *
 * Starts a small web server using only the JDK (com.sun.net.httpserver):
 *   GET  /                -> the dashboard page (web/index.html)
 *   GET  /api/dashboard   -> all metrics as JSON, computed from the Excel file
 *   POST /api/chat        -> chatbot reply (request body = the user's message as plain text)
 *   POST /api/decision    -> record an approval decision for an agent request (saved to approval_decisions.csv)
 *   POST /api/reload      -> re-read the Excel file
 *
 * Usage: java -cp out northstar.App [path/to/NorthStar_Mock_Data.xlsx] [port]
 */
public class App {

    public static void main(String[] args) throws Exception {
        File xlsx = new File(args.length > 0 ? args[0] : "data/NorthStar_Mock_Data.xlsx");
        int port = args.length > 1 ? Integer.parseInt(args[1]) : 8080;
        File webDir = new File("web");

        if (!xlsx.exists()) {
            System.err.println("Excel file not found: " + xlsx.getAbsolutePath());
            System.exit(1);
        }
        GovernanceData data = new GovernanceData(xlsx);
        data.load();
        ChatBot bot = new ChatBot(data);

        HttpServer server = HttpServer.create(new InetSocketAddress(port), 0);

        server.createContext("/", ex -> {
            String path = ex.getRequestURI().getPath();
            if (path.equals("/") || path.equals("/index.html")) {
                File page = new File(webDir, "index.html");
                send(ex, 200, "text/html; charset=utf-8", Files.readAllBytes(page.toPath()));
            } else {
                send(ex, 404, "text/plain", "Not found".getBytes(StandardCharsets.UTF_8));
            }
        });

        server.createContext("/api/dashboard", ex -> {
            try {
                data.ensureFresh(); // picks up edits to the Excel file automatically
                sendJson(ex, 200, data.dashboard());
            } catch (Exception e) {
                sendJson(ex, 500, Map.of("error", String.valueOf(e.getMessage())));
            }
        });

        server.createContext("/api/chat", ex -> {
            if (!"POST".equalsIgnoreCase(ex.getRequestMethod())) {
                sendJson(ex, 405, Map.of("error", "POST only"));
                return;
            }
            String msg = new String(ex.getRequestBody().readAllBytes(), StandardCharsets.UTF_8);
            if (msg.length() > 500) msg = msg.substring(0, 500);
            try { data.ensureFresh(); } catch (Exception ignored) { }
            sendJson(ex, 200, bot.answer(msg));
        });

        // Body: three lines -> request id, decision (Approved | Approved with conditions | Rejected | Pending), note
        server.createContext("/api/decision", ex -> {
            if (!"POST".equalsIgnoreCase(ex.getRequestMethod())) {
                sendJson(ex, 405, Map.of("error", "POST only"));
                return;
            }
            String[] parts = new String(ex.getRequestBody().readAllBytes(), StandardCharsets.UTF_8).split("\n", 3);
            try {
                data.recordDecision(parts[0].trim(), parts.length > 1 ? parts[1].trim() : "", parts.length > 2 ? parts[2] : "");
                sendJson(ex, 200, Map.of("ok", true));
            } catch (Exception e) {
                sendJson(ex, 400, Map.of("error", String.valueOf(e.getMessage())));
            }
        });

        server.createContext("/api/reload", ex -> {
            try {
                data.load();
                sendJson(ex, 200, Map.of("ok", true));
            } catch (Exception e) {
                sendJson(ex, 500, Map.of("error", String.valueOf(e.getMessage())));
            }
        });

        server.setExecutor(null);
        server.start();
        System.out.println("NorthStar AI Governance Dashboard running at http://localhost:" + port);
        System.out.println("Data source: " + xlsx.getAbsolutePath() + "  (edit + save the workbook, then refresh)");
    }

    private static void sendJson(HttpExchange ex, int code, Object body) throws IOException {
        send(ex, code, "application/json; charset=utf-8", Json.write(body).getBytes(StandardCharsets.UTF_8));
    }

    private static void send(HttpExchange ex, int code, String type, byte[] bytes) throws IOException {
        ex.getResponseHeaders().set("Content-Type", type);
        ex.getResponseHeaders().set("Cache-Control", "no-store");
        ex.sendResponseHeaders(code, bytes.length);
        try (OutputStream os = ex.getResponseBody()) {
            os.write(bytes);
        }
    }
}
