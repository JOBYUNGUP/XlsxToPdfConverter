# XlsxToPdfConverter — 엑셀(xlsx) → PDF 변환 모듈

서버에 설치한 LibreOffice를 별도 프로세스로 실행해 xlsx를 PDF로 변환합니다.
Excel의 인쇄 설정(인쇄 영역, 페이지 나누기, 배율, 머리글/바닥글)과 이미지, 차트, 조건부 서식을 그대로 반영하고,
외부 사용자가 올린 파일도 처리할 수 있도록 **변환 전 보안 검사**를 수행합니다.

| 항목 | 내용 |
|---|---|
| 대상 환경 | Java 1.8, Spring 4.2.5, Windows Server 2016 |
| Java 의존성 | 없음 (JDK 표준 API만 사용) |
| 외부 프로그램 | LibreOffice 26.2.7 이상 또는 26.8.2 이상 |
| 라이선스 | 이 모듈은 LibreOffice를 링크하지 않고 실행만 하므로 LibreOffice의 MPL-2.0이 적용되지 않음 |

---

## 1. 구성

| 파일 | 역할 |
|---|---|
| `XlsxToPdfConverter.java` | 변환 진입점. 업로드 저장 → 보안 검사 → LibreOffice 실행 → PDF 반환 |
| `XlsxSanitizer.java` | 변환 전 보안 검사·정리 (위험 요소는 거부, 외부 링크는 제거) |
| `XlsxSecurityException.java` | 보안 검사에 걸렸을 때 발생하는 예외 (`IOException` 하위 클래스) |

패키지는 `com.example.export`입니다. 프로젝트에 맞게 바꿔서 사용하세요.

### 처리 흐름

```
업로드 스트림
  │ ① 크기 제한을 두고 임시 폴더에 저장 (사용자 파일명은 사용하지 않음)
  ▼
XlsxSanitizer
  │ ② ZIP 구조, 형식, 매크로·외부 연결·XXE·위험 함수 검사 → 문제 있으면 XlsxSecurityException
  │ ③ 외부 이미지 링크, 위험한 하이퍼링크 제거 → 정리된 input.xlsx 생성
  ▼
LibreOffice (headless, 변환마다 새 프로필)
  │ ④ 매크로 실행 금지, 외부 링크 차단, 링크 갱신 안 함, 저장된 계산값 사용
  ▼
PDF 출력 → 임시 폴더 삭제
```

---

## 2. 설치 (Windows Server 2016)

### 2.1 LibreOffice 설치 (설치 프로그램 없이 복사)

1. 인터넷이 되는 PC에서 https://www.libreoffice.org/download/ 의 **Windows x86-64 MSI**를 받습니다.
   운영 서버에는 지원 기간이 긴 "Still" 계열의 최신 버전을 권장합니다.
2. 같은 PC에서 관리자 설치(파일 추출만 수행)를 실행합니다.
   ```
   msiexec /a LibreOffice_x.y.z_Win_x86-64.msi /qb TARGETDIR=C:\LO_extract
   ```
3. `C:\LO_extract\LibreOffice` 폴더를 서버에 복사합니다. 예: `D:\app\LibreOffice`
4. 서버에 **Microsoft Visual C++ 2015-2022 재배포 패키지(x64)**가 설치되어 있어야 합니다.
   복사 방식에서는 자동으로 설치되지 않으며, 없으면 soffice가 바로 종료됩니다.
5. 서버에서 직접 변환이 되는지 확인합니다.
   ```
   "D:\app\LibreOffice\program\soffice.exe" --headless --convert-to pdf --outdir D:\temp D:\temp\test.xlsx
   ```

### 2.2 폰트

Windows Server에는 맑은 고딕이 기본으로 있으므로 별도 작업이 필요 없습니다.
양식에서 다른 폰트(예: 나눔고딕)를 쓴다면 서버에도 설치해야 Excel과 같은 결과가 나옵니다.
폰트가 없으면 다른 폰트로 대체되어 줄바꿈과 페이지 나누기 위치가 달라집니다.

### 2.3 외부 통신 차단 (권장)

검사 로직과 별개로, LibreOffice가 외부와 통신하지 못하도록 Windows 방화벽에서 아웃바운드를 막아 둡니다.
관리자 권한 명령 프롬프트에서 실행합니다.

```
netsh advfirewall firewall add rule name="LibreOffice block outbound (bin)" dir=out action=block program="D:\app\LibreOffice\program\soffice.bin" enable=yes
netsh advfirewall firewall add rule name="LibreOffice block outbound (exe)" dir=out action=block program="D:\app\LibreOffice\program\soffice.exe" enable=yes
```

### 2.4 실행 계정 권한

Tomcat을 Windows 서비스로 실행한다면 LocalSystem이 아닌 **전용 계정**을 쓰는 것을 권장합니다. 이 계정에 필요한 권한은 다음과 같습니다.

- `D:\app\LibreOffice` 읽기·실행
- `java.io.tmpdir` 폴더 읽기·쓰기 (변환용 임시 폴더 `xlsx2pdf`가 여기에 생성됨)

임시 폴더를 바꾸려면 Tomcat 실행 옵션에 `-Djava.io.tmpdir=D:\temp\tomcat`을 지정합니다.

---

## 3. Spring 설정

```xml
<bean id="xlsxSanitizer" class="com.example.export.XlsxSanitizer">
    <constructor-arg value="20971520"/>   <!-- 업로드 파일 최대 크기: 20MB -->
    <constructor-arg value="3000"/>       <!-- ZIP 내부 항목 최대 수 -->
    <constructor-arg value="104857600"/>  <!-- 항목 1개 압축 해제 최대 크기: 100MB -->
    <constructor-arg value="314572800"/>  <!-- 전체 압축 해제 최대 크기: 300MB -->
</bean>

<bean id="xlsxToPdfConverter" class="com.example.export.XlsxToPdfConverter">
    <constructor-arg value="D:/app/LibreOffice/program/soffice.exe"/>
    <constructor-arg value="120"/>        <!-- 변환 1건 제한 시간(초) -->
    <constructor-arg value="2"/>          <!-- 동시 변환 수 -->
    <constructor-arg ref="xlsxSanitizer"/>
</bean>
```

기본값을 그대로 쓸 때는 다음처럼 간단히 등록해도 됩니다.

```xml
<bean id="xlsxToPdfConverter" class="com.example.export.XlsxToPdfConverter">
    <constructor-arg value="D:/app/LibreOffice/program/soffice.exe"/>
</bean>
```

생성자에서 soffice 실행 파일이 없으면 `IllegalArgumentException`이 발생하므로, 경로가 틀리면 애플리케이션이 시작할 때 바로 알 수 있습니다.

---

## 4. 사용 방법

### 4.1 API

| 메서드 | 설명 |
|---|---|
| `Report convert(InputStream xlsx, OutputStream pdf)` | 스트림 변환. 스트림은 호출한 쪽에서 닫음 |
| `Report convert(File xlsx, File pdf)` | 파일 변환. 실패하면 대상 파일을 만들지 않음 |

반환값 `XlsxSanitizer.Report`에는 변환 전에 제거한 항목(외부 링크 등)이 들어 있습니다. 감사 로그로 남기세요.

| 예외 | 의미 | 처리 |
|---|---|---|
| `XlsxSecurityException` | 보안 검사 불통과 | 메시지를 사용자에게 그대로 보여 줘도 됨 (HTTP 400) |
| `IOException` | 변환 실패, 시간 초과, 디스크 오류 | 서버 로그에 기록, 사용자에게는 일반 오류 안내 (HTTP 500) |
| `InterruptedException` | 대기 중 스레드 중단 | 인터럽트 상태 복원 |

### 4.2 업로드 → PDF 다운로드 컨트롤러 예

```java
@Controller
public class ExcelPdfController {

    private static final Logger log = LoggerFactory.getLogger(ExcelPdfController.class);

    @Autowired
    private XlsxToPdfConverter converter;

    @RequestMapping(value = "/excel/pdf", method = RequestMethod.POST)
    public void toPdf(@RequestParam("file") MultipartFile file, HttpServletResponse response) throws IOException {
        ByteArrayOutputStream pdf = new ByteArrayOutputStream();
        try (InputStream in = file.getInputStream()) {
            XlsxSanitizer.Report report = converter.convert(in, pdf);
            if (!report.isClean()) {
                log.warn("업로드 파일 정리: name={}, {}", file.getOriginalFilename(), report);
            }
        } catch (XlsxSecurityException e) {
            log.warn("업로드 파일 거부: name={}, reason={}", file.getOriginalFilename(), e.getMessage());
            response.sendError(HttpServletResponse.SC_BAD_REQUEST, e.getMessage());
            return;
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
            response.sendError(HttpServletResponse.SC_SERVICE_UNAVAILABLE);
            return;
        } catch (IOException e) {
            log.error("PDF 변환 실패: name={}", file.getOriginalFilename(), e);
            response.sendError(HttpServletResponse.SC_INTERNAL_SERVER_ERROR, "PDF 변환 중 오류가 발생했습니다.");
            return;
        }

        response.setContentType("application/pdf");
        response.setHeader("Content-Disposition", "attachment; filename=\"converted.pdf\"");
        response.setContentLength(pdf.size());
        pdf.writeTo(response.getOutputStream());
    }
}
```

- PDF를 먼저 메모리에 만든 뒤 응답하므로, 실패했을 때 깨진 파일이 내려가지 않습니다.
- 다운로드 파일명에 사용자가 올린 파일명을 쓰려면 헤더 주입을 막기 위해 RFC 5987 방식으로 인코딩하세요.
- `multipartResolver`의 `maxUploadSize`도 `XlsxSanitizer`의 최대 크기와 같거나 조금 크게 맞춥니다.

---

## 5. 보안 검사 내용

### 5.1 거부하는 파일 (`XlsxSecurityException`)

| 구분 | 검사 내용 | 막는 공격 |
|---|---|---|
| 형식 | ZIP 서명, `[Content_Types].xml`의 통합 문서 형식이 xlsx인지 | 확장자만 바꾼 파일 |
| 형식 | xlsm, xlsb, xltx/xltm | 매크로 |
| 크기 | 업로드 크기, 항목 수, 실제 압축 해제 크기 (헤더 값을 믿지 않음) | zip bomb, 자원 고갈 |
| 경로 | `..`, 절대 경로, 역슬래시, `:`, 제어 문자, 중복 항목명 | 경로 조작(Zip Slip), 파서 혼동 |
| 내용 | `vbaProject`, `xl/activeX`, `xl/embeddings`(OLE), `xl/externalLinks`(DDE 포함), `xl/connections.xml`, `xl/queryTables`, 매크로 시트, `customUI` | 매크로·OLE·DDE 실행, 외부 데이터 연결 |
| XML | DOCTYPE/ENTITY 선언 | XXE (서버 파일 읽기) |
| 수식 | `WEBSERVICE`, `RTD`, `CALL`, `REGISTER.ID`, `IMAGE`, `DDE`, `EXEC` (셀, 이름 정의, 조건부 서식, 데이터 유효성 모두) | 서버 측 요청 위조(SSRF) |
| 수식 | 다른 통합 문서 참조 (`[1]Sheet1!A1`) | 외부 파일 접근 |
| 내부 참조 | 관계(.rels)의 내부 대상이 URL이거나 패키지 밖을 가리키는 경우 | 로컬 파일 접근 |
| 미디어 | `xl/media`의 이미지가 아닌 파일 (동영상, 재생목록 등) | 미디어 엔진을 통한 파일·URL 접근 |
| 그림 | 외부 주소를 참조하는 SVG·VML | SSRF |

### 5.2 제거하고 계속 변환 (`Report`에 기록)

| 대상 | 처리 |
|---|---|
| 외부 주소를 가리키는 연결 이미지 등 모든 외부 관계 (`TargetMode="External"`) | 관계 삭제 → 해당 그림은 PDF에 나오지 않음 |
| http/https/mailto 이외의 하이퍼링크 (`file://`, `\\서버\공유`, `C:\...`) | 링크 삭제 → 글자는 남고 링크만 사라짐 |

### 5.3 LibreOffice 실행 설정

변환할 때마다 새 사용자 프로필을 만들고 다음 설정을 적용합니다. 변환이 끝나면 프로필을 삭제합니다.

| 설정 | 값 | 효과 |
|---|---|---|
| `DisableMacrosExecution` | true | 모든 매크로(Basic, Python 등) 실행 금지 |
| `MacroSecurityLevel` | 3 | 매크로 보안 수준 "매우 높음" |
| `BlockUntrustedRefererLinks` | true | 신뢰하지 않는 위치의 문서에서 외부 링크 로드 차단 |
| Calc `Content/Update/Link` | 1 (안 함) | 외부 링크 자동 갱신 안 함 |
| Calc `OOXMLRecalcMode` | 1 (안 함) | 파일 열 때 전체 재계산 안 함 (Excel이 저장한 계산값 사용) |

> `DisableActiveContent`(OLE/DDE 비활성화)는 **차트까지 숨기므로** 사용하지 않습니다. OLE와 DDE는 5.1의 검사에서 이미 거부합니다.

### 5.4 검증 결과

Linux와 LibreOffice 24.2 환경에서 아래 샘플로 확인했습니다.

| 샘플 | 결과 |
|---|---|
| 정상 파일 (이미지, 표, 조건부 서식 3종, 차트, 메모, 하이퍼링크, 데이터 유효성, 이름 정의) | 변환됨, 제거 항목 없음 |
| 외부 주소 연결 이미지 | 링크 제거 후 변환, 외부 요청 0건 |
| `file:///C:/Windows/System32/calc.exe` 하이퍼링크 | 링크 제거 후 변환 |
| WEBSERVICE 수식, 매크로, xlsm, 외부 통합 문서 연결, 외부 참조 수식 3종, XXE, 경로 조작, m3u8 미디어, 400MB zip bomb, ZIP 아닌 파일, 외부 참조 SVG | 모두 거부 |
| 열 이름이 숫자인 표 참조 `실적표[2024]` | 정상 변환 (오탐 없음) |

---

## 6. 유의사항

### 6.1 운영

- **LibreOffice를 최신 버전으로 유지하세요.** https://www.libreoffice.org/advisories 를 정기적으로 확인합니다.
  복사 방식으로 설치했다면 새 버전을 같은 방법으로 풀어서 폴더를 통째로 바꾸면 됩니다.
- **동시 변환 수**: LibreOffice 프로세스 1개가 파일에 따라 수백 MB의 메모리를 쓸 수 있습니다. 서버 메모리에 맞게 `maxConcurrent`를 정하세요.
  한도를 넘는 요청은 앞의 변환이 끝날 때까지 기다립니다.
- **시간 초과**: 제한 시간이 지나면 프로세스를 강제 종료하고 `IOException`을 던집니다.
- **임시 파일**: `java.io.tmpdir\xlsx2pdf\job*` 폴더는 변환 후 자동 삭제됩니다.
  서버가 비정상 종료되면 남을 수 있으므로 하루 지난 폴더를 지우는 정리 작업을 두는 것이 좋습니다.
- **사용자 파일명은 명령어에 넣지 않습니다.** 변환에는 항상 `input.xlsx`라는 고정 이름을 씁니다. 이 구조를 바꾸지 마세요.

### 6.2 변환 결과의 한계

- **Excel 표 서식(표 스타일)의 색과 줄무늬는 나오지 않습니다.** 양식에서 셀에 직접 채우기 색을 지정하면 그대로 나옵니다.
- 셀 안 그림(Excel 365의 `IMAGE` 함수)이 있는 파일은 보안상 거부됩니다. 그림은 "셀 위에 배치"로 넣어야 합니다.
- 외부 주소를 가리키는 연결 그림은 제거되므로 PDF에 나오지 않습니다. 그림은 파일 안에 포함해서 저장해야 합니다.
- 파일을 열 때 전체 재계산을 하지 않으므로, **Excel에서 저장한 계산값**이 그대로 출력됩니다.
  POI 등 프로그램으로 만든 파일은 계산값이 저장되지 않는데, 이런 수식은 LibreOffice가 계산해서 출력합니다.
- 서버에 없는 폰트는 다른 폰트로 대체되어 페이지 나뉘는 위치가 달라질 수 있습니다.

### 6.3 거부될 수 있는 정상 파일

다음 기능을 쓴 파일은 보안 정책상 거부됩니다. 거부 메시지를 사용자에게 보여 주면 원인을 알 수 있습니다.

- 매크로, ActiveX 컨트롤, 삽입된 개체(Word 문서, PDF 등의 OLE 개체)
- 다른 통합 문서를 참조하는 수식, 외부 데이터 연결(파워 쿼리, 데이터베이스 연결)
- `WEBSERVICE`, `IMAGE` 등 외부에 접근하는 함수

업무상 꼭 필요한 경우에만 `XlsxSanitizer`의 `FORBIDDEN_PREFIXES`, `FORBIDDEN_TYPES`, `DANGEROUS_FUNCTION`을 조정하세요.
조정한 뒤에는 5.4의 샘플로 다시 검증해야 합니다.

### 6.4 보안 검사의 범위

- 이 검사는 **알려진 공격 경로를 줄이는 장치**이며, LibreOffice 자체의 취약점(이미지·문서 파서 버그 등)까지 막지는 못합니다.
  최신 버전 유지, 방화벽 아웃바운드 차단, 전용 실행 계정을 **함께** 적용해야 합니다.
- 서버 OS인 Windows Server 2016의 Microsoft 지원 종료 일정도 확인하세요. 지원이 끝나면 OS 보안 패치가 나오지 않습니다.

---

## 7. 문제 해결

| 증상 | 원인과 조치 |
|---|---|
| 시작 시 `soffice를 실행할 수 없습니다` | Spring 설정의 경로 확인. `/` 또는 `\\` 구분자 사용 |
| `PDF 변환 실패 (exit=...)` | 2.1의 5번 명령으로 직접 실행해 오류 확인. Visual C++ 재배포 패키지 누락이 흔한 원인 |
| 서비스로 실행할 때만 실패 | 실행 계정의 LibreOffice 폴더 실행 권한, 임시 폴더 쓰기 권한 확인 |
| 시간 초과가 자주 발생 | 파일이 큰 경우 `timeoutSeconds`를 늘림. 동시 요청이 많으면 `maxConcurrent` 조정 |
| 한글이 다른 글꼴로 나옴 | 양식에 쓰인 폰트를 서버에 설치 |
| 표 머리글 색이 안 나옴 | 6.2 참고. 셀 채우기 색을 직접 지정 |
| 정상 파일이 거부됨 | 거부 메시지에 나온 항목(파일 내부 경로) 확인 후 6.3 참고 |
