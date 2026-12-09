# 한 번에 PDF

Windows에서 한글, 엑셀, 파워포인트, 워드 문서를 PDF로 변환합니다. 변환 작업은 이 PC에서 실행됩니다.

## 실행

1. [GitHub Releases](https://github.com/cybereun/batch-to-pdf/releases/latest)에서 Windows x64 실행 파일을 내려받아 실행합니다.
2. **파일 선택**을 누르거나 문서 여러 개를 변환 영역으로 끌어다 놓습니다.
3. **폴더 변경**에서 PDF를 저장할 폴더를 고릅니다.
4. **PDF로 변환**을 누르면 대기 중인 파일을 모두 변환합니다. 한 파일만 변환하려면 그 파일의 **변환** 버튼을 누릅니다.

변환이 끝나면 목록에서 PDF를 열 수 있습니다. 저장 폴더는 다음 실행 때도 기억합니다. 원본은 그대로 두며, 저장 위치에 같은 이름의 PDF가 있으면 `파일명 (2).pdf`부터 번호를 붙입니다. 엑셀은 문서의 인쇄 영역과 페이지 설정을 따릅니다.

## 지원 형식

| 파일 | 이 PC에 필요한 프로그램 |
| --- | --- |
| HWP, HWPX | 한컴오피스 한글 |
| XLS, XLSX, XLSM, XLSB | Microsoft Excel |
| PPT, PPTX, PPTM, PPS, PPSX | Microsoft PowerPoint |
| DOC, DOCX, DOCM, RTF | Microsoft Word |

앱의 **도움말**에서 프로그램 설치 여부를 확인할 수 있습니다. 한글이 파일 접근 확인을 요청하면 내용을 확인한 뒤 한글 창에서 응답하세요. 한컴의 공식 접근 승인 모듈을 이미 설치한 경우 `PAPERFLOW_HWP_SECURITY_MODULE` 환경 변수에 사용자가 등록한 모듈 이름을 지정할 수 있습니다.

## 빌드

Windows의 .NET 8 SDK에서 실행합니다.

```powershell
dotnet build -c Release
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -p:DebugType=none -o dist
```

빌드 결과는 `dist/한 번에 PDF.exe`에 생성됩니다.
