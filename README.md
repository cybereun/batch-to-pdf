# 한 번에 PDF

[![Developer · Cybereun](https://img.shields.io/badge/Developer-Cybereun-205A45?logo=github&logoColor=white)](https://github.com/cybereun)

**한 번에 PDF**(`batch-to-pdf`)는 설치 없이 실행하는 **Windows x64 포터블 앱**입니다. 한글, 엑셀, 파워포인트, 워드 문서를 개별 또는 일괄 변환해 선택한 폴더에 PDF로 저장합니다. 변환은 이 PC에서 이루어집니다.

## 실행 화면

![한 번에 PDF 앱에 예시 문서 네 개를 추가한 모습](docs/images/app-screenshot.jpg)

## 포터블 버전 다운로드 및 실행

1. 비공개 저장소에 접근할 수 있는 GitHub 계정으로 로그인한 뒤 릴리즈 페이지를 엽니다. [GitHub Releases](https://github.com/cybereun/batch-to-pdf/releases/latest)
2. 릴리즈 하단의 **Assets**에서 Windows x64 실행 파일을 다운로드합니다. v1.0.0 파일 이름은 `batch-to-pdf-v1.0.0-win-x64.exe`입니다.
3. 다운로드한 `.exe`를 더블클릭합니다. 실행 파일에 .NET 런타임이 포함되어 있으며, 원하는 폴더에 옮겨 바로 실행할 수 있습니다.
4. **변환에 필요한 프로그램을 확인합니다.** HWP·HWPX를 변환하려면 한컴오피스 한글이, 엑셀·파워포인트·워드 문서를 변환하려면 해당 Microsoft Office 데스크톱 앱이 PC에 설치되어 있어야 합니다. 앱의 **도움말**에서도 설치 상태를 확인할 수 있습니다.

## 사용법

1. **파일 선택**을 누르거나 문서를 변환 영역에 끌어다 놓습니다. 여러 형식의 파일을 한 목록에 추가할 수 있습니다.
2. **폴더 변경**을 눌러 PDF를 저장할 폴더를 선택합니다.
3. 한 파일만 처리하려면 목록에서 해당 파일의 **변환**을 누릅니다. 대기 중인 파일을 모두 처리하려면 오른쪽 아래의 **PDF로 변환**을 누릅니다.
4. 변환이 끝나면 목록에서 **열기**를 눌러 결과를 확인합니다. **완료 후 저장 폴더 열기**를 선택해 두면 변환이 끝났을 때 저장 폴더가 열립니다.

저장 폴더는 다음 실행 때도 기억합니다. 같은 이름의 PDF가 있으면 `파일명 (2).pdf`부터 번호를 붙여 저장합니다. 변환에 실패하면 목록에서 실패 이유를 확인할 수 있습니다.

## 지원 형식

| 파일 | 이 PC에 필요한 프로그램 |
| --- | --- |
| HWP, HWPX | 한컴오피스 한글 |
| XLS, XLSX, XLSM, XLSB | Microsoft Excel |
| PPT, PPTX, PPTM, PPS, PPSX | Microsoft PowerPoint |
| DOC, DOCX, DOCM, RTF | Microsoft Word |

엑셀은 문서의 인쇄 영역과 페이지 설정을 따릅니다. 한글이 파일 접근 확인을 요청하면 내용을 확인한 뒤 한글 창에서 응답하세요. 한컴의 공식 접근 승인 모듈을 이미 설치한 경우 `PAPERFLOW_HWP_SECURITY_MODULE` 환경 변수에 등록한 모듈 이름을 지정할 수 있습니다.

## 빌드

Windows의 .NET 8 SDK에서 실행합니다.

```powershell
dotnet build -c Release
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -p:DebugType=none -o dist
```

빌드 결과는 `dist/한 번에 PDF.exe`에 생성됩니다.

## 개발자

- **개발자 및 단독 저작권자** · Cybereun
- **GitHub** · [Lebi (@cybereun)](https://github.com/cybereun)

## 저작권

**Copyright © 2026 Cybereun. All rights reserved.**
