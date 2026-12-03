package com.example.export;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileVisitResult;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.SimpleFileVisitor;
import java.nio.file.StandardCopyOption;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.Semaphore;
import java.util.concurrent.TimeUnit;

/**
 * xlsx → pdf 변환기 (Java 1.8, JDK 외 라이브러리 의존성 없음)
 *
 * 서버에 설치된 LibreOffice(soffice)를 headless 모드의 별도 프로세스로 실행해 변환합니다.
 * 이미지, 차트, 조건부 서식, 인쇄 영역, 페이지 나누기, 배율, 머리글/바닥글 등
 * Excel의 인쇄 설정을 그대로 반영합니다.
 *
 * 외부 사용자가 올린 파일을 안전하게 처리하기 위해 두 단계로 방어합니다.
 * 1) XlsxSanitizer로 변환 전에 파일을 검사·정리
 * 2) 변환마다 새로 만드는 LibreOffice 프로필에 매크로 실행, 외부 링크 로드, 링크 갱신을 끄는 설정 적용
 *    (DisableActiveContent는 차트까지 숨기므로 사용하지 않음. OLE/DDE는 1단계에서 거부)
 *
 * 상태가 변하지 않으므로 Spring 싱글톤 빈으로 등록해 사용합니다.
 */
public class XlsxToPdfConverter {

    /** LibreOffice 보안 설정 (변환마다 새 프로필에 기록) */
    private static final String PROFILE_SETTINGS =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n"
            + "<oor:items xmlns:oor=\"http://openoffice.org/2001/registry\""
            + " xmlns:xs=\"http://www.w3.org/2001/XMLSchema\""
            + " xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">\n"
            + item("org.openoffice.Office.Common/Security/Scripting", "DisableMacrosExecution", "true")
            + item("org.openoffice.Office.Common/Security/Scripting", "MacroSecurityLevel", "3")
            + item("org.openoffice.Office.Common/Security/Scripting", "BlockUntrustedRefererLinks", "true")
            + item("org.openoffice.Office.Calc/Content/Update", "Link", "1")             // 외부 링크: 갱신 안 함
            + item("org.openoffice.Office.Calc/Formula/Load", "OOXMLRecalcMode", "1")    // 저장된 계산값 사용
            + "</oor:items>\n";

    private final String sofficePath;
    private final long timeoutSeconds;
    private final Semaphore permits;
    private final Path workRoot;
    private final XlsxSanitizer sanitizer;

    /**
     * @param sofficePath    soffice 실행 파일 경로 (예: D:/app/LibreOffice/program/soffice.exe)
     * @param timeoutSeconds 변환 1건 제한 시간(초)
     * @param maxConcurrent  동시에 실행할 LibreOffice 프로세스 수
     * @param sanitizer      업로드 파일 검사기 (제한값 조정 시 직접 생성해 전달)
     */
    public XlsxToPdfConverter(String sofficePath, long timeoutSeconds, int maxConcurrent,
            XlsxSanitizer sanitizer) throws IOException {
        if (!new File(sofficePath).canExecute()) {
            throw new IllegalArgumentException("soffice를 실행할 수 없습니다: " + sofficePath);
        }
        this.sofficePath = sofficePath;
        this.timeoutSeconds = timeoutSeconds;
        this.permits = new Semaphore(maxConcurrent, true);
        this.sanitizer = sanitizer;
        this.workRoot = Files.createDirectories(
                Paths.get(System.getProperty("java.io.tmpdir"), "xlsx2pdf"));
    }

    public XlsxToPdfConverter(String sofficePath, long timeoutSeconds, int maxConcurrent) throws IOException {
        this(sofficePath, timeoutSeconds, maxConcurrent, new XlsxSanitizer());
    }

    /** 기본값: 제한 시간 120초, 동시 2건, 기본 검사 제한값 */
    public XlsxToPdfConverter(String sofficePath) throws IOException {
        this(sofficePath, 120, 2);
    }

    /**
     * 파일 → 파일
     *
     * @return 변환 전에 제거한 항목 (감사 로그용)
     * @throws XlsxSecurityException 보안 검사에 걸린 경우 (사용자에게 메시지를 보여 줘도 됨)
     */
    public XlsxSanitizer.Report convert(File xlsx, File pdf) throws IOException, InterruptedException {
        try (InputStream in = Files.newInputStream(xlsx.toPath())) {
            Path tmp = Files.createTempFile(pdf.getAbsoluteFile().getParentFile().toPath(), "xlsx2pdf", ".tmp");
            try {
                XlsxSanitizer.Report report;
                try (OutputStream out = Files.newOutputStream(tmp)) {
                    report = convert(in, out);
                }
                Files.move(tmp, pdf.toPath(), StandardCopyOption.REPLACE_EXISTING);
                return report;
            } finally {
                Files.deleteIfExists(tmp);
            }
        }
    }

    /**
     * 스트림 → 스트림 (스트림은 호출한 쪽에서 닫습니다)
     *
     * @return 변환 전에 제거한 항목 (감사 로그용)
     * @throws XlsxSecurityException 보안 검사에 걸린 경우 (사용자에게 메시지를 보여 줘도 됨)
     */
    public XlsxSanitizer.Report convert(InputStream xlsx, OutputStream pdf) throws IOException, InterruptedException {
        Path job = Files.createTempDirectory(workRoot, "job");
        try {
            // 업로드 원본은 크기 제한을 두고 저장, 사용자 파일명은 사용하지 않음
            Path upload = job.resolve("upload.bin");
            copyLimited(xlsx, upload, sanitizer.getMaxFileBytes());

            Path input = job.resolve("input.xlsx");
            XlsxSanitizer.Report report = sanitizer.sanitize(upload, input);
            Files.delete(upload);

            permits.acquire();
            try {
                runSoffice(job, input);
            } finally {
                permits.release();
            }
            Files.copy(job.resolve("out").resolve("input.pdf"), pdf);
            return report;
        } finally {
            deleteQuietly(job);
        }
    }

    private void runSoffice(Path job, Path input) throws IOException, InterruptedException {
        Path outDir = Files.createDirectory(job.resolve("out"));
        Path profile = job.resolve("profile");
        Path user = Files.createDirectories(profile.resolve("user"));
        Files.write(user.resolve("registrymodifications.xcu"), PROFILE_SETTINGS.getBytes(StandardCharsets.UTF_8));

        List<String> cmd = new ArrayList<String>();
        cmd.add(sofficePath);
        cmd.add("-env:UserInstallation=" + profile.toUri().toString());
        cmd.add("--headless");
        cmd.add("--invisible");
        cmd.add("--nologo");
        cmd.add("--nodefault");
        cmd.add("--nolockcheck");
        cmd.add("--norestore");
        cmd.add("--convert-to");
        cmd.add("pdf:calc_pdf_Export");
        cmd.add("--outdir");
        cmd.add(outDir.toString());
        cmd.add(input.toString());

        Path log = job.resolve("soffice.log");
        Process p = new ProcessBuilder(cmd)
                .directory(job.toFile())
                .redirectErrorStream(true)
                .redirectOutput(log.toFile())
                .start();

        if (!p.waitFor(timeoutSeconds, TimeUnit.SECONDS)) {
            p.destroyForcibly();
            p.waitFor(10, TimeUnit.SECONDS);
            throw new IOException("PDF 변환 시간 초과 (" + timeoutSeconds + "초)");
        }
        Path result = outDir.resolve("input.pdf");
        if (p.exitValue() != 0 || !Files.isRegularFile(result) || Files.size(result) == 0) {
            throw new IOException("PDF 변환 실패 (exit=" + p.exitValue() + "): " + readLog(log));
        }
    }

    private static String item(String path, String name, String value) {
        return "<item oor:path=\"/" + path + "\"><prop oor:name=\"" + name
                + "\" oor:op=\"fuse\"><value>" + value + "</value></prop></item>\n";
    }

    private static void copyLimited(InputStream in, Path target, long limit) throws IOException {
        byte[] b = new byte[16384];
        long total = 0;
        try (OutputStream out = Files.newOutputStream(target)) {
            int n;
            while ((n = in.read(b)) >= 0) {
                total += n;
                if (total > limit) {
                    throw new XlsxSecurityException("파일 크기가 제한(" + (limit >> 20) + "MB)을 초과합니다.");
                }
                out.write(b, 0, n);
            }
        }
    }

    private static String readLog(Path log) {
        try {
            String s = new String(Files.readAllBytes(log), StandardCharsets.UTF_8).trim();
            return s.length() > 1000 ? s.substring(0, 1000) : s;
        } catch (IOException e) {
            return "";
        }
    }

    private static void deleteQuietly(Path dir) {
        try {
            Files.walkFileTree(dir, new SimpleFileVisitor<Path>() {
                @Override
                public FileVisitResult visitFile(Path f, BasicFileAttributes a) throws IOException {
                    Files.deleteIfExists(f);
                    return FileVisitResult.CONTINUE;
                }

                @Override
                public FileVisitResult postVisitDirectory(Path d, IOException e) throws IOException {
                    Files.deleteIfExists(d);
                    return FileVisitResult.CONTINUE;
                }
            });
        } catch (IOException ignore) {
            // 임시 폴더 정리 실패는 변환 결과에 영향 없음
        }
    }
}
