# XLSX to PDF 보안 변환기 (LibreOffice 기반)

Java 1.8, Spring 4.2.5, Apache POI 4.1.2 및 Windows Server 2016 환경에서 `.xlsx` 파일을 Excel 인쇄 화면과 최대한 동일하게 PDF로 변환하는 모듈입니다.

---

## 1. 아키텍처 및 오픈소스 라이선스

### 왜 LibreOffice 외부 프로세스 방식을 사용하는가?
- **렌더링 품질**: 순수 Java 라이브러리(POI + iText/PDFBox 등)는 엑셀의 **조건부 서식, 복잡한 표 병합, 이미지 배치, 페이지 나누기**를 완벽히 재현하기 어렵습니다. LibreOffice Calc 엔진은 Excel의 인쇄 레이아웃과 조건부 서식을 매우 높은 수준으로 재현합니다.
- **라이선스 안전성 (MPL 2.0)**: LibreOffice는 MPL 2.0(Mozilla Public License 2.0) 라이선스입니다. 본 클래스는 LibreOffice의 소스 코드를 수정하거나 라이브러리로 직접 링크(Link)하지 않고, **별도의 OS 프로세스(`soffice.exe`)로 실행하여 결과 파일만 주고받는 방식**을 사용하므로 상용/사내 서비스 코드에 대한 소스 공개 의무가 발생하지 않습니다.

---

## 2. Windows Server 2016 무설치(복사) 배포 방법

서버에 설치 프로그램(`.msi`)을 직접 실행하지 않고 폴더 복사만으로 배포하는 방법입니다.

### 방법 A: 공식 MSI 패키지 압축 해제 후 복사 (권장)
1. 인터넷이 연결된 로컬 Windows PC에서 [LibreOffice 공식 사이트](https://www.libreoffice.org/)의 **Windows (64-bit) `.msi`** 파일을 다운로드합니다.
2. 로컬 PC에서 명령 프롬프트(CMD)를 열고 아래 명령어로 관리자 압축 해제(Administrative Install)를 수행합니다. (레지스트리에 등록되지 않고 순수 파일만 추출됩니다.)
   ```cmd
   msiexec /a LibreOffice_x.x.x_Win_x86-64.msi /qb TARGETDIR=C:\LibreOffice_Extract
   ```
3. 추출된 폴더 내의 `C:\LibreOffice_Extract\program` 등이 포함된 루트 폴더를 Windows Server 2016의 원하는 경로(예: `C:\apps\LibreOffice`)로 그대로 복사합니다.
4. 서버에서 `C:\apps\LibreOffice\program\soffice.exe` 파일이 존재하는지 확인합니다.

> **참고**: Windows Server 2016에 **Visual C++ Redistributable (2015-2022 x64)**가 설치되어 있지 않다면 `soffice.exe` 실행 시 DLL 누락 오류가 발생할 수 있습니다. 이 경우 로컬에서 추출한 VC++ 런타임 DLL을 `program` 폴더에 함께 두거나 서버에 VC++ 재배포 패키지를 1회 설치해야 합니다.

---

## 3. Spring 4.2.5 설정 및 사용 방법

### 3.1 `application.properties` 설정
```properties
# 복사한 LibreOffice soffice.exe 절대 경로
libreoffice.soffice.path=C:/apps/LibreOffice/program/soffice.exe

# 변환 작업 시 사용할 임시 디렉터리 (서비스 계정에 읽기/쓰기 권한 필요)
libreoffice.temp.dir=C:/temp/xlsx-pdf-conv

# 변환 타임아웃 (초)
libreoffice.timeout.seconds=60

# 동시 변환 허용 개수 (서버 CPU 코어 수의 50% 이하 권장)
libreoffice.max.concurrent=3
```

### 3.2 Controller 사용 예시
```java
@Controller
public class ConvertController {

    @Autowired
    private XlsxToPdfConverter xlsxToPdfConverter;

    @RequestMapping(value = "/api/convert/pdf", method = RequestMethod.POST)
    public ResponseEntity<byte[]> convertExcelToPdf(@RequestParam("file") MultipartFile file) {
        try {
            byte[] pdfBytes = xlsxToPdfConverter.convertToPdf(file.getInputStream());

            HttpHeaders headers = new HttpHeaders();
            headers.setContentType(MediaType.APPLICATION_PDF);
            headers.setContentDispositionFormData("attachment", "converted.pdf");

            return new ResponseEntity<>(pdfBytes, headers, HttpStatus.OK);
        } catch (SecurityException e) {
            // 보안 검증 실패 (매크로, 외부링크, Zip Bomb 등)
            return new ResponseEntity<>(HttpStatus.BAD_REQUEST);
        } catch (Exception e) {
            return new ResponseEntity<>(HttpStatus.INTERNAL_SERVER_ERROR);
        }
    }
}
```

---

## 4. 적용된 보안 방어 로직

외부 사용자가 직접 파일을 업로드하는 환경을 가정하여 다음 공격 벡터를 차단합니다.

1. **Command Injection 방어**: `cmd.exe /c`를 사용하지 않고 `ProcessBuilder`의 인자 배열로 직접 실행하며, 파일명은 사용자 입력값을 배제하고 UUID(`input.xlsx`)로 고정합니다.
2. **Path Traversal (Zip Slip) 방어**: 작업 디렉터리를 UUID로 격리하고, XLSX 내부 ZIP 엔트리에 `..` 또는 절대 경로가 포함된 경우 즉시 차단합니다.
3. **Zip Bomb (압축 폭탄) 방어**: 업로드 파일 크기(20MB), 압축 해제 총 크기(100MB), 엔트리 개수(2,000개) 및 POI `ZipSecureFile` 최소 압축률을 제한합니다.
4. **매크로 / OLE / ActiveX 차단**: `vbaProject.bin`, `embeddings/`, `activeX/` 엔트리가 포함된 악성 문서 실행을 사전 차단합니다.
5. **SSRF 및 외부 데이터 로드 차단**: `externalLinks/`, `connections.xml`, `queryTables/` 및 `WEBSERVICE`, `FILTERXML`, `DDE`, `CMD|` 등의 위험 수식을 POI로 사전 스캔하여 차단합니다.
6. **DoS (리소스 고갈) 방어**: `Semaphore`로 동시 실행 프로세스 수를 제한하고, 타임아웃 초과 시 `destroyForcibly()`로 좀비 프로세스를 강제 종료합니다.

---

## 5. 운영 및 Excel 인쇄 화면 일치화를 위한 유의사항

### 5.1 폰트 설치 (매우 중요)
Windows Server 2016에는 일반 PC용 Excel에서 자주 쓰는 폰트가 누락되어 있을 수 있습니다. 폰트가 없으면 대체 폰트로 렌더링되어 **표의 줄바꿈이나 페이지 나누기가 틀어집니다.**
- 엑셀에서 사용하는 폰트(예: 맑은 고딕, 굴림, 바탕, 나눔고딕, Arial, Calibri 등)가 서버의 `C:\Windows\Fonts`에 설치되어 있는지 확인하세요.

### 5.2 Excel 문서 자체의 인쇄 설정
LibreOffice는 엑셀 파일에 저장된 **페이지 설정(Page Setup)**을 그대로 따릅니다.
- 변환할 엑셀 파일에서 **[페이지 레이아웃] → [인쇄 영역 설정]**, **[용지 방향(가로/세로)]**, **[모든 열을 한 페이지에 맞추기]**가 설정되어 있어야 PDF에서도 표가 잘리지 않고 Excel 인쇄 미리보기와 동일하게 출력됩니다.

### 5.3 독립된 UserInstallation 프로필
본 클래스는 매 변환 요청마다 `-env:UserInstallation=file:///.../profile` 옵션을 부여합니다.
- **이유**: LibreOffice는 기본적으로 단일 사용자 프로필을 잠그므로, 이 옵션이 없으면 동시 요청 시 변환이 실패하거나 Windows 서비스 계정(SYSTEM) 환경에서 권한 오류로 멈출 수 있습니다.
- 작업이 끝난 후 `finally` 블록에서 임시 프로필 폴더를 자동 삭제하지만, 서버 비정상 종료 시 잔여 파일이 남을 수 있으므로 `libreoffice.temp.dir` 경로에 대해 주기적인(예: 1일 1회) 오래된 임시 폴더 정리 배치를 권장합니다.

### 5.4 방화벽(네트워크 격리) 권장
코드 레벨에서 외부 링크와 `WEBSERVICE` 수식을 차단하고 있으나, 심층 방어(Defense in Depth)를 위해 Windows 방화벽에서 `soffice.exe` 및 `soffice.bin`의 **아웃바운드(Outbound) 네트워크 통신을 차단**하는 것을 강력히 권장합니다.