# MasterPPT Helper 0.1.0 환경별 호환성

2026-12-16 · Windows 데스크톱용 PowerPoint가 설치된 운영 PC 기준

**배포본은 AnyCPU EXE 한 개를 유지한다.** Windows 10·11에서 .NET Framework 4.8 이상과 WPF가 동작하고, Helper에서 실행 중인 PowerPoint에 COM으로 연결할 수 있어야 한다. 추가 설치 없이 실행 가능한지는 해당 PC의 런타임과 프로그램 실행 정책에 달려 있다.

## 결과를 읽는 법

- **이번 실행**은 Windows 11 x64 빌드 26300과 PowerPoint 2010 64비트 14.0.4754.1000의 창 모드에서 진행했다. .NET Framework 레지스트리 Release 값은 534296이었다. x86과 x64는 Helper의 테스트 프로세스 비트 수다.
- **이전 실행**은 [사전 검증 기록](verification.md)에 있는 다른 빌드나 검증용 클라이언트의 결과다.
- **모의 검사**는 실제 Helper 코드에 대체 객체나 화면 크기를 제공한 것이다. Office 제품별 호환성 인증을 의미하지 않는다.
- **조건부 예상**은 API 구조가 맞지만 해당 OS·Office 조합에서 실행하지 않은 경우다. Microsoft의 [Windows와 Office 제품 지원 기간](https://learn.microsoft.com/lifecycle/office-windows-configuration-matrix)도 별도로 확인한다.

## 설치 환경별 판정

| 환경 | 근거와 남은 조건 |
|---|---|
| Windows 11 x64, PowerPoint 2010 x64 | **이번 실행 통과.** x86·x64 Helper에서 모두 쇼 제어와 저장 전 변경 감지를 확인했다. 원본은 그대로 두고 별도 사본으로 시험했다. |
| Windows 11 x64, Microsoft 365 x64 | **이전 실행에서 핵심 제어 확인.** 16.0.20625.20232에서 검증용 두 클라이언트가 연결됐다. 이번 빌드의 365 전체 시험은 남아 있다. |
| PowerPoint 2013 | **조건부 예상.** 15.0 분기의 모의 검사만 통과했다. 블랙 해제 후 실제 화면과 애니메이션 진행 상태가 우선 확인 대상이다. |
| PowerPoint 2016·2019·2021·2024·LTSC | **조건부 예상.** 16.0 분기의 모의 검사는 통과했다. 각 제품과 업데이트 채널의 실제 화면은 별도 시험이 필요하다. |
| Windows 10 x64 | **조건부 예상.** .NET Framework 4.8 이상을 확인한다. 특히 1809 기반 LTSC 등 구형 이미지는 기본 탑재 버전이 낮을 수 있다. |
| Windows x64, Office x86 | **조건부 예상.** 프로세스 간 COM은 비트 수가 달라도 동작하도록 설계됐다. 이번에 직접 확인한 방향은 x86 클라이언트에서 x64 Office로의 연결이다. |
| Windows 10 x86, Office x86 | **조건부 예상.** x86 코드 실행만 확인했다. 32비트 OS의 메모리 한계와 실제 32비트 Office는 미검증이다. |
| Windows on ARM, 가상 데스크톱, 원격 세션 | **미검증.** 실행 아키텍처, 같은 데스크톱 세션에서의 자동화 연결 및 출력 모니터 선택을 확인해야 한다. |
| 웹용 PowerPoint, macOS, 모바일 | **대상 밖.** 이 앱은 Windows의 WPF와 데스크톱 PowerPoint 자동화 인터페이스를 사용한다. |

[.NET Framework 버전별 기본 탑재 OS](https://learn.microsoft.com/en-us/dotnet/framework/install/versions-and-dependencies)와 [Release 값 확인 기준](https://learn.microsoft.com/en-us/dotnet/framework/install/how-to-determine-which-versions-are-installed)에 따라 Release가 528040 이상인지 검사한다. 이번 PC에서 4.8 최초 릴리스 자체를 실행한 것은 아니다.

[Windows의 프로세스 간 COM 상호 운용](https://learn.microsoft.com/en-us/windows/win32/winprog64/process-interoperability)에 따라 Office와 같은 비트 수의 EXE를 별도로 배포할 필수 이유는 발견되지 않았다. 배포 파일의 PE 플래그는 `I386 ILOnly`이며 32비트 강제·선호 플래그가 없다. 화면 리소스 `Window.xaml`이 내장돼 있고 어셈블리 참조 목록에는 .NET Framework 구성 요소만 있었다. 배포 EXE만 담은 폴더에서 파일을 읽어 별도 WPF 프로세스 안에서 초기 화면 생성과 배치를 확인했다. 새 PC에서 직접 더블 클릭한 시험은 남아 있다.

## 실행 및 모의 시험 결과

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
