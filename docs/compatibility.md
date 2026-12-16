# MasterPPT Helper 0.1.0 환경별 호환성

2026-12-16 · Windows 데스크톱용 PowerPoint가 설치된 운영 PC 기준

**배포본은 AnyCPU EXE 한 개를 유지한다.** Windows 10·11에서 .NET Framework 4.8 이상과 WPF가 동작하고, Helper에서 실행 중인 PowerPoint에 COM으로 연결할 수 있어야 한다. 추가 설치 없이 실행 가능한지는 해당 PC의 런타임과 프로그램 실행 정책에 달려 있다.

## 결과를 읽는 법

- **실제 연동 검사**는 Windows 11 x64 빌드 26300에서 PowerPoint 2010 64비트 14.0.4754.1000과 Microsoft 365 64비트 16.0.20625.20232를 각각 창 모드로 실행해 진행했다. .NET Framework 레지스트리 Release 값은 534296이었다. x86과 x64는 Helper의 테스트 프로세스 비트 수다.
- **이전 실행**은 [사전 검증 기록](verification.md)에 있는 다른 빌드나 검증용 클라이언트의 결과다.
- **모의 검사**는 실제 Helper 코드에 대체 객체나 화면 크기를 제공한 것이다. Office 제품별 호환성 인증을 의미하지 않는다.
- **조건부 예상**은 API 구조가 맞지만 해당 OS·Office 조합에서 실행하지 않은 경우다. Microsoft의 [Windows와 Office 제품 지원 기간](https://learn.microsoft.com/lifecycle/office-windows-configuration-matrix)도 별도로 확인한다.

## 설치 환경별 판정

| 환경 | 근거와 남은 조건 |
|---|---|
| Windows 11 x64, PowerPoint 2010 x64 | **통과.** x86·x64 Helper에서 쇼 제어와 저장 전 변경 감지를 확인했다. 선택한 장에서 시작하는 F5 기능은 x64 Helper에서 시험했다. |
| Windows 11 x64, Microsoft 365 x64 | **통과.** x86·x64 Helper에서 각각 기본 쇼 제어, 예외 상황, 자동 선택에 관한 실제 연동 검사 170개를 통과했다. |
| PowerPoint 2013 | **조건부 예상.** 15.0 분기의 모의 검사만 통과했다. 블랙 해제 후 실제 화면과 애니메이션 진행 상태가 우선 확인 대상이다. |
| PowerPoint 2016·2019·2021·2024·LTSC | **조건부 예상.** 16.0 분기의 모의 검사는 통과했다. 각 제품과 업데이트 채널의 실제 화면은 별도 시험이 필요하다. |
| Windows 10 x64 | **조건부 예상.** .NET Framework 4.8 이상을 확인한다. 특히 1809 기반 LTSC 등 구형 이미지는 기본 탑재 버전이 낮을 수 있다. |
| Windows x64, Office x86 | **조건부 예상.** 프로세스 간 COM은 비트 수가 달라도 동작하도록 설계됐다. 이번에 직접 확인한 방향은 x86 클라이언트에서 x64 Office로의 연결이다. |
| Windows 10 x86, Office x86 | **조건부 예상.** x86 코드 실행만 확인했다. 32비트 OS의 메모리 한계와 실제 32비트 Office는 미검증이다. |
| Windows on ARM, 가상 데스크톱, 원격 세션 | **미검증.** 실행 아키텍처, 같은 데스크톱 세션에서의 자동화 연결 및 출력 모니터 선택을 확인해야 한다. |
| 웹용 PowerPoint, macOS, 모바일 | **대상 밖.** 이 앱은 Windows의 WPF와 데스크톱 PowerPoint 자동화 인터페이스를 사용한다. |

[.NET Framework 버전별 기본 탑재 OS](https://learn.microsoft.com/en-us/dotnet/framework/install/versions-and-dependencies)와 [Release 값 확인 기준](https://learn.microsoft.com/en-us/dotnet/framework/install/how-to-determine-which-versions-are-installed)에 따라 Release가 528040 이상인지 검사한다. 이번 PC에서 4.8 최초 릴리스 자체를 실행한 것은 아니다.

[Windows의 프로세스 간 COM 상호 운용](https://learn.microsoft.com/en-us/windows/win32/winprog64/process-interoperability)에 따라 Office와 같은 비트 수의 EXE를 별도로 배포할 필수 이유는 발견되지 않았다. 배포 파일의 PE 플래그는 `I386 ILOnly`이며 32비트 강제·선호 플래그가 없다. 화면 리소스 `Window.xaml`이 내장돼 있고 어셈블리 참조 목록에는 .NET Framework 구성 요소만 있었다. 배포 EXE만 담은 폴더에서 파일을 읽어 별도 WPF 프로세스 안에서 초기 화면 생성과 배치를 확인했다. 새 PC에서 직접 더블 클릭한 시험은 남아 있다.

## Microsoft 365 연동 결과

2026-12-16에 커밋 `fb31826`의 소스와 테스트를 별도 폴더에서 빌드했다. 실제 PowerPoint에 연결하는 세 시험에는 686장과 620장 파일의 읽기 전용 사본, 새 빈 문서와 시험용 구형 `.ppt`를 사용했다. 표의 수치는 키 이벤트와 사전 조건 확인을 포함한 PASS 행 수다. 같은 기능을 두 비트 수에서 반복했다.

| 실제 PowerPoint 연동 | 2010 · x64 Helper | 365 · x64 Helper | 365 · x86 Helper |
|---|---:|---:|---:|
| 기본 제어 및 편집 반영 `--office` | 42/42 | 42/42 | 42/42 |
| 예외 상황과 재시작 `--office-edges` | 114/114 | 114/114 | 114/114 |
| 자동 선택 `--office-selection` | 14/14 | 14/14 | 14/14 |

2010 열은 각 기능 개발 당시의 후속 시험 기록이다. 자동 선택은 F5 기능 추가 전에 검사했다. 아래 초기 호환성 시험 이후 검사 항목이 늘었다.

### 실제 운영 동작

- 편집 창은 42번에 두고 Helper에서 59번을 고른 뒤 **F5**를 눌렀다. PowerPoint가 처음 보고한 장은 59번이었고 58번으로 돌아갈 수 있었다. 숨긴 장, 마지막 장, 다른 문서가 활성화된 상태에서도 선택한 장부터 시작했다. 지정 범위와 사용자 지정 쇼에 없는 장은 송출 전에 차단했고 기존 쇼 설정은 유지됐다.
- **자동 선택**은 태그가 있는 두 사본이 동점일 때 보류됐다. 태그가 없는 620장 사본에서 쇼를 시작하자 그 문서에 연결했다. 쇼 종료 후 선택을 유지하고 문서가 닫히면 연결을 해제했다.
- **저장 전 편집**에서 42번 한국어 가사 변경이 카드 데이터와 검색에 반영되기까지 x64에서 152ms, x86에서 194ms가 걸렸다. 686장 문서의 장 복제는 각각 1.74초와 1.33초가 걸렸다. 각 수치는 한 번의 관측값이다. 태그 누락 및 복원, 구형 PPT, 그룹과 표, 이미지 전용 장, 장 순서 변경과 전체 삭제도 확인했다.
- **블랙 해제** 시 예약이 없으면 현재 장으로, 예약이 있으면 선택한 660번으로 복귀했다. 블랙 중 외부에서 장을 이동하면 Helper가 예약을 취소했다.

### 2010에서 사용한 추가 검사

창 모드에서 시험용 쇼 창 중앙의 밝은 픽셀 비율을 측정했다. [2010에서 확인한 결과](verification.md#블랙-해제-방식-비교)와 달리 이 Microsoft 365 빌드에서는 실행 상태를 직접 지정한 뒤 약 200ms 시점에 두 문서 모두 원래 밝기와 장 번호가 확인됐다. 같은 장으로 이동하는 2010용 복귀 방식도 각 문서에서 3회씩 성공했다.

| 시험 대상 | 정상 | 블랙 | 실행 상태로 복귀 |
|---|---:|---:|---:|
| 686장 문서의 42번 | 4.362% | 0% | 4.362% |
| 620장 문서의 46번 | 2.641% | 0% | 2.641% |

파일 내용과 PowerPoint가 보고한 값을 대조했다. 48개 구역과 686장 전체의 ID·유형·곡 ID·파트명·한국어 가사, 파트가 있는 79장의 회차와 쪽수, 42번의 언어·독음 18칸에서 불일치가 없었다. ‘아바 아바 아바’는 686장 파일에서 59·63번, 620장 파일에서 46·50번으로 검색됐다. 별도 관찰 프로그램으로 가사를 세 번 연속 변경했을 때 새 검색 결과 반영과 이전 결과 제거를 73ms, 106ms, 168ms 뒤에 확인했다.

두 비트 수에서 각각 파일과 WPF 검사 70/70, 파일 예외 검사 30/30, 선택 로직 검사 32/32, 환경별 모의 시나리오 33/33을 통과했다. 이 검사와 별도 관찰 결과는 실제 연동 170개에 포함하지 않았다.

시험 전후 원본 PPTX 두 파일의 SHA-256이 일치했다. 같은 PowerPoint 프로세스에 열린 문서와 쇼는 전후 모두 0개였다. 단축키는 WPF 키 이벤트로 입력했다. 실제 키보드 포커스와 한글 IME, 전체 화면의 첫 프레임, 발표자 보기 및 듀얼 모니터 출력은 확인하지 않았다.

## PowerPoint 2010 초기 호환성 시험

| 검사 | x86 Helper | x64 Helper | 범위 |
|---|---:|---:|---|
| 환경별 시나리오 | 32/32 | 32/32 | 7개 문화권, 18개 화면 조합, 잠긴 설정 파일, 6개 Office 모의 검사 |
| 기존 회귀 검사 | 63/63 | 63/63 | 686장·620장 자료, 가사, 카드, 단축키 이벤트, 셋리스트 |
| 파일 예외 검사 | 30/30 | 30/30 | 손상된 연결·태그, 중복 ID, 누락 자료, 5천 장 모의 데이터 |
| PowerPoint 2010 x64 연동 | 34/34 | 34/34 | 창 모드 쇼 시작·이동·블랙·예약·종료, 저장 전 편집과 태그 복구 |
| PowerPoint 2010 x64 추가 연동 | 미실행 | 96/96 | 구형 .ppt, 다중 문서, 숨김 장, 블랙 중 문서 닫기, 쇼 재시작 3회, 표·그룹과 복제 |

각 행은 해당 검사 묶음의 집계 단위를 사용한다. 두 아키텍처에 같은 시험이 포함되어 있다. 키는 WPF 이벤트로 주입했고, 실제 키보드 포커스와 한글 IME 조합은 따로 확인해야 한다.

### Office 자동화

- 위 시험 이후 F5와 쇼 시작 버튼은 [현재 슬라이드부터 실행](https://learn.microsoft.com/en-us/office/vba/api/office.commandbars.executemso)하는 `SlideShowFromCurrent` 명령으로 변경했다. PowerPoint 2010 창 모드에서 지정 범위 밖의 장을 요청하면 범위의 첫 장이 송출되는 사례를 확인해, Helper에서 범위를 먼저 확인한다.
- 쇼 실행 중에는 [슬라이드 이동](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slideshowview.gotoslide), [쇼 상태](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slideshowview.state)를 사용한다. 예약 없이 블랙에서 돌아올 때 14.0·15.0은 같은 장으로 이동하고, 16.0 이상은 실행 상태를 요청한다. 모의 검사는 이 명령 선택을 확인했다. [여러 Office 제품이 16.0을 공유](https://learn.microsoft.com/microsoft-365-apps/deploy/install-different-office-visio-and-project-versions-on-the-same-computer)하므로 버전 문자열만으로 세부 동작까지 판정할 수 없다.
- 이 PC에서는 두 비트 수의 등록 경로가 모두 Office16을 가리켰지만 실제 연결한 개체는 열린 Office14였다. Helper는 PowerPoint를 새로 실행하지 않는다. 등록이 늦어지는 경우 PowerPoint를 연 다음 Helper 창을 클릭하고 새로 고침한다. [Office 실행 개체 등록 동작](https://learn.microsoft.com/en-us/previous-versions/office/troubleshoot/office-developer/use-visual-c-automate-run-program-instance)을 참고한다.
- 권한이 거부된 문서 한 개 때문에 정상 문서의 탐색까지 멈추는 상황을 재현했다. 이제 이름 또는 전체 경로를 읽을 수 없는 문서는 건너뛴다. PowerPoint 전체 접근이 제한되면 이 처리로 연결할 수 없다. 두 프로그램은 같은 Windows 사용자·세션에서 같은 일반 권한으로 실행하는 구성을 권장한다.
- 보호된 보기, 별도 PowerPoint 프로세스, 조직 정책으로 자동화가 금지된 문서는 목록에 없을 수 있다. 네트워크 URL 형태의 문서는 가짜 개체에서 COM 텍스트 읽기 경로만 확인했다. 실제 OneDrive·SharePoint 동기화와 공동 편집은 미검증이다.
- 전체 화면, 발표자 보기와 다중 모니터는 별도 시험이 필요하다. 이때 송출 모니터와 쇼 범위는 PowerPoint 설정을 따른다.

### 화면·언어·저장

- 기존 최소 창 크기 1000×620이 일부 작업 영역보다 컸다. 최소 크기를 820×392로 조정하고 작은 화면에서 헤더·상태줄과 사이드바를 줄였다. 파트 목록이 길어지면 해당 영역 안에서 스크롤할 수 있다.
- 한국어 UI와 영어 UI에서 각각 1600×900, 1366×680, 1280×632, 1093×526, 1024×680, 1000×540, 960×452, 911×424, 853×392의 **콘텐츠 영역**에 주요 버튼과 첫 줄 카드가 표시되는지 검사했다. 예를 들어 1366×768 화면에서 배율 125%를 적용하면 작업 표시줄과 창 테두리를 빼기 전 약 1093×614가 된다. [WPF의 논리 단위와 화면 배율](https://learn.microsoft.com/en-us/windows/desktop/hidpi/declaring-managed-apps-dpi-aware)에 따라 작은 영역을 모의했으며, 실제 모니터 DPI 변경과 배율이 다른 화면 간 이동은 미검증이다.
- 한국어·영어·중국어 간체·일본어·독일어·튀르키예어·아랍어 문화권에서 번호 및 가사 조회를 점검했다. UI 번역은 한국어와 영어다. 영어 UI에서는 Pretendard를 글꼴 목록에서 빼고 아랍어 가사 방향도 확인했다. OS의 해당 문자 글꼴이 모두 없는 경우까지 보장하지 않는다.
- 한글과 특수 문자가 들어간 경로에서 잠긴 설정 파일 교체를 거부하고 기존 값이 유지되는지 확인했다. 설정이 저장되지 않는 PC에서는 사용자 프로필의 쓰기 권한을 확인한다.

## 재현 방법

별도 PPT 자료나 Office 실행이 필요 없는 모의 검사다. 저장소 루트에서 실행한다. x64 시험은 64비트 Windows에서만 실행한다. 배포 EXE는 두 빌드 모두 AnyCPU로 생성된다.

~~~powershell
.\build.ps1 -Tests -TestPlatform x86
.\.codex-work\build\x86\HelperTests.exe --compat
.\build.ps1 -Tests -TestPlatform x64
.\.codex-work\build\x64\HelperTests.exe --compat
~~~

[일반·실제 Office 시험](../README.md#개발-및-테스트)도 같은 방식으로 테스트 실행 파일 경로를 선택한다. `--office`용 전용 사본은 해당 테스트 EXE와 같은 폴더에 둔다.

[읽기 전용 진단 스크립트](../tests/Test-Environment.ps1)는 Windows PowerShell 5.1용이다. PowerPoint를 실행하거나 문서 이름·내용을 수집하지 않는다. 환경 확인만 필요하면 `-HelperPath`를 생략한다.

~~~powershell
powershell.exe -NoProfile -STA -File .\tests\Test-Environment.ps1 -HelperPath .\.codex-work\release\MasterPPT.Helper.exe
~~~

이 PC의 64비트 Windows PowerShell에서는 진단이 동작했다. 32비트 Windows PowerShell에서는 스크립트 실행 정책 때문에 실행되지 않았다. 정책은 변경하지 않았다. Helper EXE는 이 스크립트나 PowerShell을 호출하지 않는다.
