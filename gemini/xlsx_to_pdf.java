package com.example.converter;

import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.stereotype.Service;

import javax.annotation.PostConstruct;
import java.io.BufferedReader;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileVisitResult;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.SimpleFileVisitor;
import java.nio.file.StandardCopyOption;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.Locale;
import java.util.UUID;
import java.util.concurrent.Semaphore;
import java.util.concurrent.TimeUnit;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

/**
 * Windows Server 2016 환경에서 무설치(복사) 방식의 LibreOffice를 사용하여
 * XLSX 파일을 Excel 인쇄 화면과 유사한 PDF로 변환하는 서비스 클래스.
 *
 * - 환경: Java 1.8, Spring 4.2.5, Apache POI 4.1.2
 * - 보안: Zip Bomb, Path Traversal, Command Injection, 매크로/OLE/외부링크(SSRF), 위험 수식(DDE/WEBSERVICE) 방어
 */
@Service
public class XlsxToPdfConverter {

    private static final Logger logger = LoggerFactory.getLogger(XlsxToPdfConverter.class);

    // ZIP(XLSX) 매직 넘버: PK\x03\x04
    private static final byte[] ZIP_MAGIC_NUMBER = new byte[]{0x50, 0x4B, 0x03, 0x04};

    // 보안 제한 상수
    private static final long MAX_FILE_SIZE_BYTES = 20L * 1024L * 1024L;          // 최대 업로드 파일 크기: 20MB
    private static final long MAX_UNCOMPRESSED_SIZE_BYTES = 100L * 1024L * 1024L; // 압축 해제 시 최대 크기: 100MB (Zip Bomb 방어)
    private static final int MAX_ZIP_ENTRIES = 2000;                              // 최대 ZIP 엔트리 개수

    // 위험한 수식 패턴 (SSRF, DDE, 외부 실행 등 방어)
    private static final Pattern DANGEROUS_FORMULA_PATTERN = Pattern.compile(
            "(?i).*(WEBSERVICE|FILTERXML|DDE|CALL|REGISTER\\.ID|EXEC|CMD\\||POWERSHELL|MSHTA|WSCRIPT|CSCRIPT).*"
    );

    // 복사된 LibreOffice 실행 파일 경로 (예: C:/apps/LibreOffice/program/soffice.exe)
    @Value("${libreoffice.soffice.path:C:/apps/LibreOffice/program/soffice.exe}")
    private String sofficePath;

    // 변환 작업용 임시 루트 디렉터리
    @Value("${libreoffice.temp.dir:${java.io.tmpdir}/xlsx-pdf-conv}")
    private String tempRootDir;

    // 변환 타임아웃 (초)
    @Value("${libreoffice.timeout.seconds:60}")
    private long timeoutSeconds;

    // 동시 변환 허용 개수 (DoS 및 메모리 고갈 방어)
    @Value("${libreoffice.max.concurrent:3}")
    private int maxConcurrentConversions;

    private Semaphore concurrencyLimiter;

    @PostConstruct
    public void init() {
        this.concurrencyLimiter = new Semaphore(maxConcurrentConversions, true);
        // POI Zip Bomb 방어 전역 설정 (최소 압축률 1%)
        ZipSecureFile.setMinInflateRatio(0.01);
        ZipSecureFile.setMaxEntrySize(MAX_UNCOMPRESSED_SIZE_BYTES);
    }

    /**
     * 외부에서 업로드된 XLSX InputStream을 보안 검증 후 PDF byte 배열로 변환합니다.
     *
     * @param xlsxInputStream 업로드된 XLSX 파일 스트림
     * @return 변환된 PDF 바이너리 데이터
     * @throws SecurityException 보안 검증 실패 시 발생
     * @throws IOException       파일 처리 또는 변환 실패 시 발생
     */
    public byte[] convertToPdf(InputStream xlsxInputStream) throws IOException {
        if (xlsxInputStream == null) {
            throw new IllegalArgumentException("입력 스트림이 null입니다.");
        }

        // 1. 실행 파일 존재 여부 사전 확인
        Path sofficeExe = Paths.get(sofficePath).toAbsolutePath().normalize();
        if (!Files.isRegularFile(sofficeExe)) {
            throw new IllegalStateException("LibreOffice 실행 파일을 찾을 수 없습니다: " + sofficeExe);
        }

        // 2. 격리된 작업 디렉터리 생성 (UUID 사용으로 Path Traversal 및 파일명 충돌 원천 차단)
        String jobId = UUID.randomUUID().toString();
        Path jobDir = Paths.get(tempRootDir, jobId).toAbsolutePath().normalize();
        Path inputFile = jobDir.resolve("input.xlsx");
        Path outputDir = jobDir.resolve("out");
        Path userProfileDir = jobDir.resolve("profile");

        boolean acquired = false;
        try {
            Files.createDirectories(outputDir);
            Files.createDirectories(userProfileDir);

            // 3. 크기 제한을 두며 임시 파일로 안전하게 저장
            saveWithSizeLimit(xlsxInputStream, inputFile, MAX_FILE_SIZE_BYTES);

            // 4. 변환 전 보안 검증 (매직넘버, Zip Bomb, 매크로/외부링크/OLE, 위험 수식)
            validateXlsxSecurity(inputFile);

            // 5. 동시성 제어 (대기 시간 초과 시 거절)
            acquired = concurrencyLimiter.tryAcquire(timeoutSeconds, TimeUnit.SECONDS);
            if (!acquired) {
                throw new IOException("현재 변환 요청이 많아 처리할 수 없습니다. 잠시 후 다시 시도해 주세요.");
            }

            // 6. LibreOffice 외부 프로세스 실행
            executeLibreOffice(sofficeExe, inputFile, outputDir, userProfileDir);

            // 7. 결과 PDF 읽기
            Path pdfFile = outputDir.resolve("input.pdf");
            if (!Files.isRegularFile(pdfFile) || Files.size(pdfFile) == 0) {
                throw new IOException("PDF 변환 결과 파일이 생성되지 않았습니다.");
            }

            return Files.readAllBytes(pdfFile);

        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
            throw new IOException("PDF 변환 작업이 중단되었습니다.", e);
        } finally {
            if (acquired) {
                concurrencyLimiter.release();
            }
            // 8. 작업용 임시 파일 및 LibreOffice 프로필 디렉터리 완전 삭제
            deleteDirectoryQuietly(jobDir);
        }
    }

    /**
     * 파일 크기를 제한하며 안전하게 디스크에 기록합니다.
     */
    private void saveWithSizeLimit(InputStream in, Path target, long maxBytes) throws IOException {
        byte[] buffer = new byte[8192];
        long totalRead = 0;
        try (InputStream is = in) {
            Path tempPart = target.resolveSibling("upload.part");
            try (java.io.OutputStream out = Files.newOutputStream(tempPart)) {
                int bytesRead;
                while ((bytesRead = is.read(buffer)) != -1) {
                    totalRead += bytesRead;
                    if (totalRead > maxBytes) {
                        throw new SecurityException("파일 크기가 허용된 최대치(" + (maxBytes / 1024 / 1024) + "MB)를 초과했습니다.");
                    }
                    out.write(buffer, 0, bytesRead);
                }
            }
            if (totalRead < 4) {
                throw new SecurityException("유효하지 않은 빈 파일 또는 손상된 파일입니다.");
            }
            Files.move(tempPart, target, StandardCopyOption.REPLACE_EXISTING);
        }
    }

    /**
     * 외부 사용자가 업로드한 XLSX 파일의 보안 위협 요소를 사전 검증합니다.
     */
    private void validateXlsxSecurity(Path xlsxPath) throws IOException {
        // 4-1. 매직 넘버 검증 (실제 ZIP 기반 OOXML 파일인지 확인)
        byte[] header = new byte[4];
        try (InputStream is = Files.newInputStream(xlsxPath)) {
            if (is.read(header) != 4 || !Arrays.equals(header, ZIP_MAGIC_NUMBER)) {
                throw new SecurityException("유효한 XLSX 파일 형식이 아닙니다.");
            }
        }

        // 4-2. ZIP 구조 검사 (Zip Bomb, Zip Slip, 매크로, 외부링크, OLE 임베딩 차단)
        long totalUncompressedSize = 0;
        int entryCount = 0;
        boolean hasWorkbookXml = false;

        try (ZipInputStream zis = new ZipInputStream(new FileInputStream(xlsxPath.toFile()))) {
            ZipEntry entry;
            byte[] buffer = new byte[8192];

            while ((entry = zis.getNextEntry()) != null) {
                entryCount++;
                if (entryCount > MAX_ZIP_ENTRIES) {
                    throw new SecurityException("ZIP 엔트리 개수가 허용치를 초과했습니다. (Zip Bomb 의심)");
                }

                String entryName = entry.getName().toLowerCase(Locale.ROOT);

                // Zip Slip (Path Traversal) 방어
                if (entryName.contains("..") || entryName.startsWith("/") || entryName.startsWith("\\")) {
                    throw new SecurityException("허용되지 않은 파일 경로가 포함되어 있습니다: " + entryName);
                }

                // 매크로(VBA) 차단
                if (entryName.endsWith("vbaproject.bin") || entryName.contains("/vba/")) {
                    throw new SecurityException("매크로가 포함된 엑셀 파일은 변환할 수 없습니다.");
                }

                // 외부 링크(SSRF 및 외부 데이터 로드) 차단
                if (entryName.contains("externallinks/") || entryName.contains("connections.xml") || entryName.contains("querytables/")) {
                    throw new SecurityException("외부 링크 또는 외부 데이터 연결이 포함된 파일은 보안상 변환할 수 없습니다.");
                }

                // OLE 임베딩 객체(실행 파일 등) 차단
                if (entryName.contains("embeddings/") || entryName.contains("activex/")) {
                    throw new SecurityException("포함된 개체(OLE/ActiveX)가 있는 파일은 변환할 수 없습니다.");
                }

                if ("xl/workbook.xml".equals(entryName)) {
                    hasWorkbookXml = true;
                }

                // 실제 압축 해제 크기 누적 측정 (ZipEntry.getSize()는 위조 가능하므로 직접 읽음)
                int read;
                while ((read = zis.read(buffer)) != -1) {
                    totalUncompressedSize += read;
                    if (totalUncompressedSize > MAX_UNCOMPRESSED_SIZE_BYTES) {
                        throw new SecurityException("압축 해제 크기가 허용치를 초과했습니다. (Zip Bomb 의심)");
                    }
                }
                zis.closeEntry();
            }
        }

        if (!hasWorkbookXml) {
            throw new SecurityException("유효한 Excel 통합 문서 구조(xl/workbook.xml)가 아닙니다.");
        }

        // 4-3. Apache POI를 이용한 수식 보안 검증 (DDE, WEBSERVICE 등 위험 수식 차단)
        try (FileInputStream fis = new FileInputStream(xlsxPath.toFile());
             XSSFWorkbook workbook = new XSSFWorkbook(fis)) {

            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                Sheet sheet = workbook.getSheetAt(i);
                for (Row row : sheet) {
                    for (Cell cell : row) {
                        if (cell.getCellType() == CellType.FORMULA) {
                            String formula = cell.getCellFormula();
                            if (formula != null && DANGEROUS_FORMULA_PATTERN.matcher(formula).matches()) {
                                throw new SecurityException("보안상 허용되지 않는 수식이 포함되어 있습니다: " + cell.getAddress());
                            }
                        }
                    }
                }
            }
        } catch (SecurityException se) {
            throw se;
        } catch (Exception e) {
            throw new SecurityException("XLSX 파일 구조 검증 중 오류가 발생했습니다. 손상되었거나 암호화된 파일일 수 있습니다.", e);
        }
    }

    /**
     * LibreOffice 프로세스를 안전하게 실행합니다.
     * - cmd.exe를 거치지 않고 ProcessBuilder 인자 배열로 직접 실행 (Command Injection 방어)
     * - 작업마다 독립된 UserInstallation 프로필을 지정하여 동시 실행 충돌 및 권한 문제 해결
     */
    private void executeLibreOffice(Path sofficeExe, Path inputFile, Path outputDir, Path userProfileDir)
            throws IOException, InterruptedException {

        // Windows 경로를 LibreOffice file URI 형식으로 변환 (예: file:///C:/temp/.../profile)
        String userProfileUri = userProfileDir.toUri().toString();

        List<String> command = new ArrayList<>();
        command.add(sofficeExe.toString());
        command.add("-env:UserInstallation=" + userProfileUri);
        command.add("--headless");
        command.add("--nologo");
        command.add("--nodefault");
        command.add("--nofirststartwizard");
        command.add("--norestore");
        command.add("--nolockcheck");
        command.add("--convert-to");
        command.add("pdf:calc_pdf_Export");
        command.add("--outdir");
        command.add(outputDir.toString());
        command.add(inputFile.toString());

        ProcessBuilder pb = new ProcessBuilder(command);
        pb.redirectErrorStream(true);

        logger.debug("LibreOffice 변환 시작: {}", command);
        Process process = pb.start();

        // 프로세스 출력 버퍼 데드락 방지를 위해 별도 스레드 또는 스트림 소비
        StringBuilder outputLog = new StringBuilder();
        Thread logReader = new Thread(() -> {
            try (BufferedReader reader = new BufferedReader(
                    new InputStreamReader(process.getInputStream(), StandardCharsets.UTF_8))) {
                String line;
                while ((line = reader.readLine()) != null) {
                    outputLog.append(line).append(System.lineSeparator());
                }
            } catch (IOException ignored) {
            }
        });
        logReader.setDaemon(true);
        logReader.start();

        boolean finished = process.waitFor(timeoutSeconds, TimeUnit.SECONDS);
        if (!finished) {
            process.destroyForcibly();
            throw new IOException("LibreOffice PDF 변환 시간이 초과되었습니다 (" + timeoutSeconds + "초).");
        }

        logReader.join(2000);
        int exitCode = process.exitValue();
        if (exitCode != 0) {
            logger.error("LibreOffice 변환 실패 (ExitCode: {}): {}", exitCode, outputLog);
            throw new IOException("LibreOffice PDF 변환 중 오류가 발생했습니다. ExitCode=" + exitCode);
        }
    }

    /**
     * 작업 완료 후 임시 디렉터리를 재귀적으로 삭제합니다.
     */
    private void deleteDirectoryQuietly(Path dir) {
        if (dir == null || !Files.exists(dir)) {
            return;
        }
        try {
            Files.walkFileTree(dir, new SimpleFileVisitor<Path>() {
                @Override
                public FileVisitResult visitFile(Path file, BasicFileAttributes attrs) {
                    try {
                        Files.deleteIfExists(file);
                    } catch (IOException e) {
                        logger.warn("임시 파일 삭제 실패: {}", file);
                    }
                    return FileVisitResult.CONTINUE;
                }

                @Override
                public FileVisitResult postVisitDirectory(Path d, IOException exc) {
                    try {
                        Files.deleteIfExists(d);
                    } catch (IOException e) {
                        logger.warn("임시 디렉터리 삭제 실패: {}", d);
                    }
                    return FileVisitResult.CONTINUE;
                }
            });
        } catch (IOException e) {
            logger.warn("임시 디렉터리 정리 중 오류: {}", dir, e);
        }
    }
}