package northstar;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import java.io.File;
import java.io.InputStream;
import java.math.BigDecimal;
import java.util.*;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

/**
 * A tiny, zero-dependency .xlsx reader.
 *
 * An .xlsx file is just a ZIP of XML files, so we can read it with the JDK alone
 * (java.util.zip + javax.xml) instead of pulling in Apache POI. That keeps the
 * project to "javac + java" with no Maven/Gradle setup.
 *
 * Every sheet is returned as a list of rows; each row is a Map of header -> cell text.
 * Row 1 of every sheet is treated as the header row.
 */
public final class XlsxReader {

    private XlsxReader() { }

    public static Map<String, List<Map<String, String>>> read(File file) throws Exception {
        try (ZipFile zip = new ZipFile(file)) {
            List<String> shared = readSharedStrings(zip);
            Map<String, String> relTargets = readWorkbookRels(zip);

            Document wb = parse(zip, "xl/workbook.xml");
            NodeList sheets = wb.getElementsByTagNameNS("*", "sheet");
            Map<String, List<Map<String, String>>> out = new LinkedHashMap<>();
            for (int i = 0; i < sheets.getLength(); i++) {
                Element s = (Element) sheets.item(i);
                String name = s.getAttribute("name");
                String rid = s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
                String target = relTargets.get(rid);
                if (target == null) continue;
                String path = target.startsWith("/") ? target.substring(1) : "xl/" + target;
                out.put(name, readSheet(zip, path, shared));
            }
            return out;
        }
    }

    // ------------------------------------------------------------------ internals

    private static List<Map<String, String>> readSheet(ZipFile zip, String path, List<String> shared) throws Exception {
        Document doc = parse(zip, path);
        NodeList rows = doc.getElementsByTagNameNS("*", "row");
        List<String> headers = new ArrayList<>();
        List<Map<String, String>> result = new ArrayList<>();

        for (int r = 0; r < rows.getLength(); r++) {
            Element row = (Element) rows.item(r);
            Map<Integer, String> cells = new TreeMap<>();
            NodeList cs = row.getElementsByTagNameNS("*", "c");
            for (int c = 0; c < cs.getLength(); c++) {
                Element cell = (Element) cs.item(c);
                int col = columnIndex(cell.getAttribute("r"), c);
                cells.put(col, cellValue(cell, shared));
            }
            if (r == 0) {
                int max = cells.isEmpty() ? -1 : Collections.max(cells.keySet());
                for (int i = 0; i <= max; i++) headers.add(cells.getOrDefault(i, "Col" + i).trim());
                continue;
            }
            Map<String, String> rec = new LinkedHashMap<>();
            boolean any = false;
            for (int i = 0; i < headers.size(); i++) {
                String v = cells.getOrDefault(i, "");
                if (!v.isBlank()) any = true;
                rec.put(headers.get(i), v);
            }
            if (any) result.add(rec);
        }
        return result;
    }

    private static String cellValue(Element cell, List<String> shared) {
        String type = cell.getAttribute("t");
        if ("inlineStr".equals(type)) return textOf(cell, "t");
        String v = firstText(cell, "v");
        if (v == null) return "";
        switch (type) {
            case "s":
                int idx = Integer.parseInt(v.trim());
                return idx < shared.size() ? shared.get(idx) : "";
            case "b":
                return "1".equals(v) ? "TRUE" : "FALSE";
            case "str":
            case "e":
                return v;
            default: // number
                try {
                    return new BigDecimal(v.trim()).stripTrailingZeros().toPlainString();
                } catch (NumberFormatException e) {
                    return v;
                }
        }
    }

    /** "C12" -> 2. Falls back to position if the r attribute is missing. */
    private static int columnIndex(String ref, int fallback) {
        if (ref == null || ref.isEmpty()) return fallback;
        int col = 0;
        for (char ch : ref.toCharArray()) {
            if (Character.isLetter(ch)) col = col * 26 + (Character.toUpperCase(ch) - 'A' + 1);
            else break;
        }
        return col - 1;
    }

    private static List<String> readSharedStrings(ZipFile zip) throws Exception {
        List<String> list = new ArrayList<>();
        if (zip.getEntry("xl/sharedStrings.xml") == null) return list;
        Document doc = parse(zip, "xl/sharedStrings.xml");
        NodeList sis = doc.getElementsByTagNameNS("*", "si");
        for (int i = 0; i < sis.getLength(); i++) list.add(textOf((Element) sis.item(i), "t"));
        return list;
    }

    private static Map<String, String> readWorkbookRels(ZipFile zip) throws Exception {
        Map<String, String> map = new HashMap<>();
        Document doc = parse(zip, "xl/_rels/workbook.xml.rels");
        NodeList rels = doc.getElementsByTagNameNS("*", "Relationship");
        for (int i = 0; i < rels.getLength(); i++) {
            Element e = (Element) rels.item(i);
            map.put(e.getAttribute("Id"), e.getAttribute("Target"));
        }
        return map;
    }

    /** Concatenate all descendant <t> elements (handles rich-text runs). */
    private static String textOf(Element parent, String tag) {
        StringBuilder sb = new StringBuilder();
        NodeList ts = parent.getElementsByTagNameNS("*", tag);
        for (int i = 0; i < ts.getLength(); i++) {
            Node n = ts.item(i);
            // skip phonetic runs (<rPh>) which Excel uses for East Asian text
            if (n.getParentNode() != null && "rPh".equals(n.getParentNode().getLocalName())) continue;
            sb.append(n.getTextContent());
        }
        return sb.toString();
    }

    private static String firstText(Element parent, String tag) {
        NodeList ts = parent.getElementsByTagNameNS("*", tag);
        return ts.getLength() == 0 ? null : ts.item(0).getTextContent();
    }

    private static Document parse(ZipFile zip, String path) throws Exception {
        ZipEntry entry = zip.getEntry(path);
        if (entry == null) throw new IllegalStateException("Missing part in xlsx: " + path);
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        // harden the parser - workbook files are untrusted input
        f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        f.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        f.setExpandEntityReferences(false);
        DocumentBuilder b = f.newDocumentBuilder();
        try (InputStream in = zip.getInputStream(entry)) {
            return b.parse(in);
        }
    }
}
