package com.example.export;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.FilterInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Enumeration;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;
import org.xml.sax.SAXException;

/**
 * 외부에서 업로드된 xlsx를 LibreOffice에 넘기기 전에 검사하고 정리합니다. (JDK만 사용)
 *
 * <h3>거부 (XlsxSecurityException)</h3>
 * <ul>
 * <li>ZIP이 아니거나 손상된 파일, 크기·항목 수·압축 해제 크기 초과 (zip bomb)</li>
 * <li>경로 조작 항목명(.., 절대 경로, 역슬래시 등), 중복 항목명</li>
 * <li>xlsx가 아닌 형식: xlsm(매크로), xlsb, xltx/xltm(서식 파일)</li>
 * <li>매크로(vbaProject), ActiveX, OLE 개체, 외부 통합 문서 연결(DDE 포함), 데이터 연결/쿼리</li>
 * <li>XML의 DOCTYPE/ENTITY 선언 (XXE)</li>
 * <li>외부 접근 함수: WEBSERVICE, RTD, CALL, REGISTER.ID, IMAGE, DDE, EXEC, 외부 참조 [n]</li>
 * <li>이미지가 아닌 미디어 파일, 외부 주소를 참조하는 SVG/VML</li>
 * </ul>
 *
 * <h3>제거 후 계속 진행 (Report에 기록)</h3>
 * <ul>
 * <li>외부 주소를 가리키는 연결 이미지 등 모든 외부 관계(TargetMode="External")</li>
 * <li>http/https/mailto 외의 하이퍼링크 (file://, \\서버\공유, C:\... 등)</li>
 * </ul>
 *
 * 스레드 안전합니다.
 */
public class XlsxSanitizer {

    static final String MAIN_TYPE =
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private static final String HYPERLINK_TYPE_SUFFIX = "/hyperlink";

    private static final String[] FORBIDDEN_TYPES = {
        "macroenabled", "vbaproject", "activex", "oleobject", "sheet.binary", "template.main",
        "externallink", "connections+xml", "querytable", "macrosheet", "dialogsheet"
    };
    private static final String[] FORBIDDEN_PREFIXES = {
        "xl/activex/", "xl/embeddings/", "xl/externallinks/", "xl/querytables/",
        "xl/macrosheets/", "xl/dialogsheets/", "customui/", "xl/connections.xml"
    };
    private static final Set<String> IMAGE_EXTENSIONS = new HashSet<String>(Arrays.asList(
            "png", "jpg", "jpeg", "jfif", "gif", "bmp", "dib", "tif", "tiff", "emf", "wmf", "svg"));
    private static final Set<String> FORMULA_ELEMENTS = new HashSet<String>(Arrays.asList(
            "f", "formula", "formula1", "formula2", "definedName"));

    private static final Pattern DANGEROUS_FUNCTION = Pattern.compile(
            "(?i)(?:^|[^A-Za-z0-9_.])(?:_xlfn\\.|_xlws\\.)?"
                    + "(WEBSERVICE|RTD|CALL|REGISTER\\.ID|IMAGE|DDE|EXEC)\\s*\\(");
    private static final Pattern EXTERNAL_REFERENCE = Pattern.compile("\\[\\d+\\][^\\[\\](),;]*!");
    private static final Pattern EXTERNAL_URL_IN_MARKUP = Pattern.compile(
            "(?i)(?:href|src|url)\\s*[=(]\\s*[\"']?\\s*(?:(?!data:)[a-z][a-z0-9+.-]*:|\\\\\\\\|//)");
    private static final Pattern DTD = Pattern.compile("<!(?:DOCTYPE|ENTITY)", Pattern.CASE_INSENSITIVE);

    private final long maxFileBytes;
    private final int maxEntries;
    private final long maxEntryBytes;
    private final long maxTotalBytes;

    /** 기본값: 파일 20MB, 항목 3,000개, 항목당 압축 해제 100MB, 전체 압축 해제 300MB */
    public XlsxSanitizer() {
        this(20L << 20, 3000, 100L << 20, 300L << 20);
    }

    public XlsxSanitizer(long maxFileBytes, int maxEntries, long maxEntryBytes, long maxTotalBytes) {
        this.maxFileBytes = maxFileBytes;
        this.maxEntries = maxEntries;
        this.maxEntryBytes = maxEntryBytes;
        this.maxTotalBytes = maxTotalBytes;
    }

    public long getMaxFileBytes() {
        return maxFileBytes;
    }

    /**
     * source를 검사하고, 정리된 파일을 target에 씁니다.
     *
     * @return 제거한 항목 목록 (감사 로그용)
     * @throws XlsxSecurityException 허용하지 않는 내용이 있는 경우
     */
    public Report sanitize(Path source, Path target) throws IOException {
        if (Files.size(source) > maxFileBytes) {
            throw new XlsxSecurityException("파일 크기가 제한(" + (maxFileBytes >> 20) + "MB)을 초과합니다.");
        }
        if (!startsWithZipSignature(source)) {
            throw new XlsxSecurityException("xlsx 파일이 아닙니다.");
        }

        Report report = new Report();
        Map<String, byte[]> rewritten = new HashMap<String, byte[]>();

        try (ZipFile zip = new ZipFile(source.toFile(), StandardCharsets.UTF_8)) {
            List<ZipEntry> entries = listEntries(zip);
            Set<String> names = new HashSet<String>();
            for (ZipEntry e : entries) {
                names.add(e.getName());
            }

            checkContentTypes(zip, names);

            long[] total = {0};
            for (ZipEntry e : entries) {
                String name = e.getName();
                String lower = name.toLowerCase(Locale.ROOT);

                for (String prefix : FORBIDDEN_PREFIXES) {
                    if (lower.startsWith(prefix)) {
                        throw new XlsxSecurityException(
                                "매크로, ActiveX, OLE 개체, 외부 연결이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
                    }
                }
                if (lower.contains("vbaproject")) {
                    throw new XlsxSecurityException("매크로가 포함된 파일은 변환할 수 없습니다.");
                }
                if (lower.startsWith("xl/media/")) {
                    String ext = lower.substring(lower.lastIndexOf('.') + 1);
                    if (!IMAGE_EXTENSIONS.contains(ext)) {
                        throw new XlsxSecurityException("허용하지 않는 미디어 파일이 포함되어 있습니다. (" + name + ")");
                    }
                }

                if (lower.endsWith(".rels")) {
                    byte[] data = read(zip, e, total);
                    byte[] cleaned = cleanRelationships(name, data, names, report);
                    if (cleaned != null) {
                        rewritten.put(name, cleaned);
                    }
                } else if (lower.endsWith(".xml")) {
                    scanXml(zip, e, total);
                } else if (lower.endsWith(".vml") || lower.endsWith(".svg")) {
                    byte[] data = read(zip, e, total);
                    String text = decode(data);
                    if (DTD.matcher(text).find()) {
                        throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
                    }
                    if (EXTERNAL_URL_IN_MARKUP.matcher(text).find()) {
                        throw new XlsxSecurityException("외부 주소를 참조하는 그림이 포함되어 있습니다. (" + name + ")");
                    }
                } else {
                    // 이미지 등 바이너리: 크기 제한만 확인
                    drain(zip, e, total);
                }
            }

            write(zip, entries, rewritten, target);
        } catch (ZipException ex) {
            throw new XlsxSecurityException("손상된 xlsx 파일입니다.", ex);
        }
        return report;
    }

    // ------------------------------------------------------------------ ZIP

    private List<ZipEntry> listEntries(ZipFile zip) throws XlsxSecurityException {
        List<ZipEntry> list = new ArrayList<ZipEntry>();
        Set<String> seen = new HashSet<String>();
        Enumeration<? extends ZipEntry> en = zip.entries();
        while (en.hasMoreElements()) {
            ZipEntry e = en.nextElement();
            if (list.size() >= maxEntries) {
                throw new XlsxSecurityException("파일 내부 항목 수가 너무 많습니다.");
            }
            String name = e.getName();
            checkEntryName(name);
            if (!seen.add(name.toLowerCase(Locale.ROOT))) {
                throw new XlsxSecurityException("손상된 xlsx 파일입니다. (중복 항목)");
            }
            if (!e.isDirectory()) {
                list.add(e);
            }
        }
        return list;
    }

    private static void checkEntryName(String name) throws XlsxSecurityException {
        boolean bad = name.isEmpty() || name.startsWith("/") || name.indexOf('\\') >= 0
                || name.indexOf(':') >= 0 || name.length() > 260;
        for (String seg : name.split("/")) {
            if (seg.equals("..") || seg.equals(".")) {
                bad = true;
            }
        }
        for (int i = 0; i < name.length() && !bad; i++) {
            if (name.charAt(i) < 0x20) {
                bad = true;
            }
        }
        if (bad) {
            throw new XlsxSecurityException("허용하지 않는 경로가 포함된 파일입니다.");
        }
    }

    private static boolean startsWithZipSignature(Path file) throws IOException {
        byte[] sig = new byte[4];
        try (InputStream in = Files.newInputStream(file)) {
            int n = in.read(sig);
            return n == 4 && sig[0] == 'P' && sig[1] == 'K' && sig[2] == 3 && sig[3] == 4;
        }
    }

    private void write(ZipFile zip, List<ZipEntry> entries, Map<String, byte[]> rewritten, Path target)
            throws IOException {
        long[] total = {0};
        try (ZipOutputStream out = new ZipOutputStream(Files.newOutputStream(target), StandardCharsets.UTF_8)) {
            for (ZipEntry e : entries) {
                out.putNextEntry(new ZipEntry(e.getName()));
                byte[] replaced = rewritten.get(e.getName());
                if (replaced != null) {
                    out.write(replaced);
                } else {
                    try (InputStream in = limited(zip, e, total)) {
                        copy(in, out);
                    }
                }
                out.closeEntry();
            }
        }
    }

    private InputStream limited(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        return new LimitedInputStream(zip.getInputStream(e), e.getName(), total);
    }

    private byte[] read(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        ByteArrayOutputStream buf = new ByteArrayOutputStream();
        try (InputStream in = limited(zip, e, total)) {
            copy(in, buf);
        }
        return buf.toByteArray();
    }

    private void drain(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        byte[] b = new byte[16384];
        try (InputStream in = limited(zip, e, total)) {
            while (in.read(b) >= 0) {
                // 크기 확인만
            }
        }
    }

    private static void copy(InputStream in, OutputStream out) throws IOException {
        byte[] b = new byte[16384];
        int n;
        while ((n = in.read(b)) >= 0) {
            out.write(b, 0, n);
        }
    }

    /** 실제 압축 해제 크기로 제한을 검사 (ZIP 헤더의 크기 값은 조작될 수 있음) */
    private final class LimitedInputStream extends FilterInputStream {
        private final String name;
        private final long[] total;
        private long count;

        LimitedInputStream(InputStream in, String name, long[] total) {
            super(in);
            this.name = name;
            this.total = total;
        }

        @Override
        public int read() throws IOException {
            int b = super.read();
            if (b >= 0) {
                add(1);
            }
            return b;
        }

        @Override
        public int read(byte[] b, int off, int len) throws IOException {
            int n = super.read(b, off, len);
            if (n > 0) {
                add(n);
            }
            return n;
        }

        private void add(int n) throws XlsxSecurityException {
            count += n;
            total[0] += n;
            if (count > maxEntryBytes || total[0] > maxTotalBytes) {
                throw new XlsxSecurityException("압축 해제 크기가 제한을 초과합니다. (" + name + ")");
            }
        }
    }

    // ------------------------------------------------------------------ [Content_Types].xml

    private void checkContentTypes(ZipFile zip, Set<String> names) throws IOException {
        ZipEntry ct = zip.getEntry("[Content_Types].xml");
        if (ct == null) {
            throw new XlsxSecurityException("xlsx 파일이 아닙니다.");
        }
        Document doc = parseDom(read(zip, ct, new long[] {0}), "[Content_Types].xml");
        boolean hasMain = false;
        for (String tag : new String[] {"Override", "Default"}) {
            NodeList list = doc.getElementsByTagNameNS("*", tag);
            for (int i = 0; i < list.getLength(); i++) {
                String type = ((Element) list.item(i)).getAttribute("ContentType");
                String lower = type.toLowerCase(Locale.ROOT);
                for (String bad : FORBIDDEN_TYPES) {
                    if (lower.contains(bad)) {
                        throw new XlsxSecurityException(
                                "매크로 사용 통합 문서(xlsm), xlsb, 서식 파일이나 매크로·외부 연결이 포함된 파일은 변환할 수 없습니다.");
                    }
                }
                if (MAIN_TYPE.equals(type)) {
                    hasMain = true;
                }
            }
        }
        if (!hasMain) {
            throw new XlsxSecurityException("xlsx 파일이 아닙니다.");
        }
    }

    // ------------------------------------------------------------------ 관계(.rels)

    /** @return 변경된 내용, 변경이 없으면 null */
    private byte[] cleanRelationships(String relsName, byte[] data, Set<String> names, Report report)
            throws IOException {
        Document doc = parseDom(data, relsName);
        NodeList list = doc.getElementsByTagNameNS("*", "Relationship");
        List<Element> remove = new ArrayList<Element>();

        for (int i = 0; i < list.getLength(); i++) {
            Element rel = (Element) list.item(i);
            String target = rel.getAttribute("Target").trim();
            String type = rel.getAttribute("Type");
            boolean external = "External".equalsIgnoreCase(rel.getAttribute("TargetMode"));

            if (external) {
                if (type.endsWith(HYPERLINK_TYPE_SUFFIX) && isSafeHyperlink(target)) {
                    continue;
                }
                remove.add(rel);
                report.add((type.endsWith(HYPERLINK_TYPE_SUFFIX) ? "하이퍼링크 제거: " : "외부 참조 제거: ")
                        + relsName + " → " + abbreviate(target));
            } else {
                checkInternalTarget(relsName, target);
            }
        }
        if (remove.isEmpty()) {
            return null;
        }
        for (Element rel : remove) {
            rel.getParentNode().removeChild(rel);
        }
        return serialize(doc);
    }

    private static boolean isSafeHyperlink(String target) {
        String t = target.toLowerCase(Locale.ROOT);
        return t.startsWith("http://") || t.startsWith("https://") || t.startsWith("mailto:");
    }

    private static void checkInternalTarget(String relsName, String target) throws XlsxSecurityException {
        if (target.isEmpty() || target.indexOf(':') >= 0 || target.startsWith("//") || target.indexOf('\\') >= 0) {
            throw new XlsxSecurityException("허용하지 않는 내부 참조가 포함된 파일입니다. (" + relsName + ")");
        }
        // 패키지 밖을 가리키는지 확인
        String base;
        if (target.startsWith("/")) {
            base = "";
        } else {
            // xl/worksheets/_rels/sheet1.xml.rels → xl/worksheets/
            int idx = relsName.lastIndexOf("_rels/");
            base = idx < 0 ? "" : relsName.substring(0, idx);
        }
        int depth = base.isEmpty() ? 0 : base.split("/").length;
        for (String seg : target.split("/")) {
            if (seg.equals("..")) {
                depth--;
            } else if (!seg.isEmpty() && !seg.equals(".")) {
                depth++;
            }
            if (depth < 0) {
                throw new XlsxSecurityException("허용하지 않는 내부 참조가 포함된 파일입니다. (" + relsName + ")");
            }
        }
    }

    // ------------------------------------------------------------------ XML 내용 검사

    private void scanXml(ZipFile zip, ZipEntry e, long[] total) throws IOException {
        XMLInputFactory f = XMLInputFactory.newInstance();
        f.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        f.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        f.setProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES, Boolean.FALSE);

        try (InputStream in = limited(zip, e, total)) {
            XMLStreamReader r = f.createXMLStreamReader(in);
            try {
                while (r.hasNext()) {
                    int ev = r.next();
                    if (ev == XMLStreamConstants.DTD || ev == XMLStreamConstants.ENTITY_REFERENCE) {
                        throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + e.getName() + ")");
                    }
                    if (ev == XMLStreamConstants.START_ELEMENT && FORMULA_ELEMENTS.contains(r.getLocalName())) {
                        checkFormula(e.getName(), collectText(r));
                    }
                }
            } finally {
                r.close();
            }
        } catch (XMLStreamException ex) {
            if (ex.getNestedException() instanceof XlsxSecurityException) {
                throw (XlsxSecurityException) ex.getNestedException();
            }
            throw new XlsxSecurityException("손상된 xlsx 파일입니다. (" + e.getName() + ")", ex);
        }
    }

    /** 현재 요소의 텍스트를 읽음 (하위 요소가 있어도 오류 없이 텍스트만 모음) */
    private static String collectText(XMLStreamReader r) throws XMLStreamException {
        StringBuilder sb = new StringBuilder();
        int depth = 1;
        while (depth > 0 && r.hasNext()) {
            int ev = r.next();
            if (ev == XMLStreamConstants.START_ELEMENT) {
                depth++;
            } else if (ev == XMLStreamConstants.END_ELEMENT) {
                depth--;
            } else if (ev == XMLStreamConstants.CHARACTERS || ev == XMLStreamConstants.CDATA) {
                if (sb.length() < 65536) {
                    sb.append(r.getText());
                }
            }
        }
        return sb.toString();
    }

    private static void checkFormula(String part, String formula) throws XlsxSecurityException {
        if (DANGEROUS_FUNCTION.matcher(formula).find()) {
            throw new XlsxSecurityException(
                    "외부에 접근하는 함수(WEBSERVICE, RTD, IMAGE 등)가 포함된 파일은 변환할 수 없습니다. (" + part + ")");
        }
        if (EXTERNAL_REFERENCE.matcher(stripStringLiterals(formula)).find()) {
            throw new XlsxSecurityException("다른 통합 문서를 참조하는 수식이 포함된 파일은 변환할 수 없습니다. (" + part + ")");
        }
    }

    private static String stripStringLiterals(String formula) {
        return formula.replaceAll("\"(?:[^\"]|\"\")*\"", "\"\"");
    }

    // ------------------------------------------------------------------ XML 유틸

    private static Document parseDom(byte[] data, String name) throws XlsxSecurityException {
        if (DTD.matcher(decode(data)).find()) {
            throw new XlsxSecurityException("DTD 선언이 포함된 파일은 변환할 수 없습니다. (" + name + ")");
        }
        try {
            DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            f.setNamespaceAware(true);
            f.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
            f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
            f.setFeature("http://xml.org/sax/features/external-general-entities", false);
            f.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
            f.setXIncludeAware(false);
            f.setExpandEntityReferences(false);
            DocumentBuilder b = f.newDocumentBuilder();
            b.setErrorHandler(null);
            return b.parse(new ByteArrayInputStream(data));
        } catch (ParserConfigurationException ex) {
            throw new IllegalStateException(ex);
        } catch (SAXException | IOException ex) {
            throw new XlsxSecurityException("손상된 xlsx 파일입니다. (" + name + ")", ex);
        }
    }

    private static byte[] serialize(Document doc) throws IOException {
        try {
            TransformerFactory tf = TransformerFactory.newInstance();
            tf.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
            tf.setAttribute(XMLConstants.ACCESS_EXTERNAL_STYLESHEET, "");
            Transformer t = tf.newTransformer();
            t.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
            t.setOutputProperty(OutputKeys.STANDALONE, "yes");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            t.transform(new DOMSource(doc), new StreamResult(out));
            return out.toByteArray();
        } catch (Exception ex) {
            throw new IOException("관계 파일 저장 실패", ex);
        }
    }

    private static String decode(byte[] data) {
        if (data.length >= 2 && ((data[0] == (byte) 0xFE && data[1] == (byte) 0xFF)
                || (data[0] == (byte) 0xFF && data[1] == (byte) 0xFE))) {
            return new String(data, StandardCharsets.UTF_16);
        }
        return new String(data, StandardCharsets.UTF_8);
    }

    private static String abbreviate(String s) {
        return s.length() > 200 ? s.substring(0, 200) + "..." : s;
    }

    // ------------------------------------------------------------------ 결과

    /** 정리 결과. 제거한 항목이 없으면 isClean()이 true */
    public static final class Report {
        private final List<String> removed = new ArrayList<String>();

        void add(String item) {
            removed.add(item);
        }

        public boolean isClean() {
            return removed.isEmpty();
        }

        public List<String> getRemoved() {
            return Collections.unmodifiableList(removed);
        }

        @Override
        public String toString() {
            return isClean() ? "제거 항목 없음" : "제거 " + removed.size() + "건: " + removed;
        }
    }
}
