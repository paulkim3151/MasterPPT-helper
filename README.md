# MasterPPT Helper

Windows용 PowerPoint 운영 도구입니다. PowerPoint가 슬라이드 쇼를 송출하고, Helper는 열린 문서의 가사를 읽어 운영자용 카드로 보여 줍니다. **0.1.0은 현장 리허설용 첫 빌드입니다.**

## 실행

Windows 10·11, .NET Framework 4.8 이상, Windows 데스크톱용 PowerPoint가 필요합니다. [빌드](#개발-및-테스트) 후 `.codex-work\release\MasterPPT.Helper.exe` 하나를 복사해 실행합니다. 설치나 Office 추가 기능 등록은 필요 없습니다.

1. PowerPoint에서 송출할 파일을 엽니다. 발표자 보기와 송출 모니터는 PowerPoint에서 설정합니다.
2. Helper를 실행합니다. 첫 연결에서는 아래 기준으로 문서를 자동 선택합니다. 직접 선택하려면 상단 목록을 엽니다. 이름 위에 마우스를 올리면 경로를 확인할 수 있습니다.
3. 곡 목록이나 검색 결과에서 원하는 가사를 찾습니다. 메뉴는 한국어와 영어를 지원합니다. 메뉴 언어와 카드에 표시하는 가사 언어는 독립적입니다.
4. 카드를 클릭하거나 번호를 입력하고 Enter를 눌러 시작할 장을 선택합니다. **쇼 대기**에 표시된 번호를 확인한 뒤 **F5** 또는 **쇼 시작**을 누르면 그 장부터 송출합니다. 처음 연결했을 때 기본 선택은 1번입니다.
5. 쇼가 실행 중이면 가사 카드나 파트 버튼을 누르는 즉시 이동합니다. 현재 송출 장은 녹색으로, 이동 대기는 노란색으로 표시합니다. 곡 목록·셋리스트·검색 결과를 고르면 송출 화면을 유지하면서 해당 위치만 찾아갑니다.

## 가사 언어와 글꼴

가사 메뉴에는 현재 문서에서 인식한 언어와 독음이 최대 53개까지 표시됩니다. 한국어와 영어를 차례로 맨 위에 두고, 구분선 아래는 한국어 UI에서 가나다순, 영어 UI에서 알파벳순으로 정렬합니다. UI 언어를 바꿔도 선택한 가사 언어와 송출 위치는 유지됩니다. 선택한 언어의 가사가 비어 있으면 카드에 ‘해당 언어 가사 없음’이 표시됩니다.

EXE에 Pretendard Regular·SemiBold·Bold 세 굵기를 포함합니다. 별도로 설치할 필요가 없습니다. [글꼴 저작권 및 SIL OFL 1.1](src/MasterPptHelper/Fonts/LICENSE.txt)은 `MasterPPT.Helper.exe --licenses`로도 볼 수 있습니다.

가사 카드와 카드·파트 툴팁은 선택한 가사 언어를 따릅니다. 검색 결과는 검색어가 일치한 가사의 언어를 따릅니다. Helper는 읽은 텍스트를 유니코드 NFC로 정규화하며 PowerPoint 원본과 송출 서식을 변경하지 않습니다.

| 가사 언어 | 우선 글꼴 | 대체 글꼴 |
|---|---|---|
| 한국어·라틴 문자·키릴 문자·독음 | 내장 Pretendard | Segoe UI, 맑은 고딕 |
| 중국어 간체 / 번체 | Microsoft YaHei UI / Microsoft JhengHei UI | 맑은 고딕 |
| 일본어 | Yu Gothic UI | 맑은 고딕 |
| 미얀마어 | Pyidaungsu | Myanmar Text |
| 우르두어 | Jameel Noori Nastaleeq | Segoe UI |
| 라오어 | Phetsarath OT | Leelawadee UI |
| 아랍어·다리어 | Dubai | Segoe UI, Tahoma |
| 페르시아어 | Segoe UI | Tahoma, Arial |
| 히브리어 | Segoe UI | Arial, Noto Sans Hebrew |
| 조지아어·아르메니아어 | Segoe UI | Sylfaen |
| 네팔어·힌디어(데바나가리) | Nirmala UI | Noto Sans Devanagari, Mangal |
| 벵골어 | Nirmala UI | Noto Sans Bengali, Vrinda |
| 텔루구어 | Nirmala UI | Noto Sans Telugu, Gautami |
| 말라얄람어 | Nirmala UI | Noto Sans Malayalam, Kartika |
| 크메르어 | Leelawadee UI | Noto Sans Khmer, Khmer UI |
| 태국어 | Leelawadee UI | Tahoma |
| 암하라어 | Ebrima | Noto Sans Ethiopic, Nyala |

히브리어 원문·우르두어·아랍어·페르시아어·다리어는 오른쪽에서 왼쪽으로 표시합니다. 히브리 독음과 힌디어 로마자 표기는 왼쪽에서 오른쪽으로 표시합니다.

Pretendard 외의 글꼴은 PC에 설치된 경우에만 사용합니다. 글꼴이 없거나 특정 글자를 지원하지 않으면 차례로 대체 글꼴을 사용합니다. 필요한 문자를 지원하는 글꼴이 PC에 하나도 없으면 글자가 깨질 수 있습니다.

## 첫 문서 자동 선택

MasterPPT 태그, 언어별 가사 자리표시자, 파일명 중 하나로 식별되는 문서만 후보가 됩니다. **일반 PPT는 한 개만 열려 있거나 쇼가 실행 중이어도 직접 선택해야 합니다.** 후보가 없으면 운영 화면에 안내가 나타납니다.

| 순위 | 기준 |
|---|---|
| 1 | 후보 중 현재 슬라이드 쇼를 실행하는 문서 |
| 2 | `WSONG_VERSION=1` 태그 또는 버전 표시 없이 `SONG_ID`가 있는 문서 |
| 3 | 한 슬라이드에서 MasterPPT의 서로 다른 언어별 가사 자리표시자가 두 개 이상 확인되는 문서 |
| 4 | 파일명에 대소문자 구분 없이 `MasterPPT`가 포함된 문서 |

가장 높은 순위에 두 개 이상이 있으면 직접 선택을 기다립니다. 이때 낮은 순위 기준으로 동점을 깨지 않습니다. 아직 연결하지 않았다면 문서 목록과 실행 중인 쇼의 변화에 따라 다시 판단합니다. 저장 전 태그나 레이아웃을 바꿨다면 상단 새로 고침으로 재검사할 수 있습니다.

자동 또는 수동으로 한 번 연결한 뒤에는 다른 쇼가 시작되거나 선택한 파일이 닫혀도 대상을 자동으로 바꾸지 않습니다. 쇼를 시작하는 동작은 문서 선택과 별개입니다.

## 곡별 카드 배치와 자동 스크롤

- 곡마다 새 행에서 시작합니다. 빈 장도 원래 번호로 한 번만 표시합니다. 곡을 구분할 수 없는 문서는 번호 순서대로 이어서 표시합니다.
- 한 화면에 들어오는 곡은 곡 안에서 이동해도 카드 위치를 유지합니다. 긴 곡은 이전 가사를 함께 볼 수 있게 스크롤합니다. 두 행이 보일 때는 이전 행과 현재 행을 함께 보여 줍니다.
- **빈 장을 송출하는 동안** 상단에 실제 송출 번호와 ‘빈 장’을 표시하고, 곡명·파트 버튼·스크롤은 마지막으로 송출한 가사를 기준으로 유지합니다. 예를 들어 53번이 마지막 가사이고 54번이 다음 곡의 시작 빈 장이면 55번 가사에 진입할 때 곡이 바뀝니다. 55번에서 다시 54번으로 돌아오면 55번의 곡을 유지합니다. 쇼에 처음 연결했을 때 빈 장이면 그 장이 속한 곡을 표시합니다.
- 송출 중 카드 영역에서 마우스 휠이나 스크롤 막대로 이동하면 자동 스크롤이 일시 정지됩니다. **현재 송출 위치로**를 누르거나 Helper에서 카드나 방향키로 직접 이동하면 다시 따라갑니다.

## 사이드바 너비 조절

왼쪽 목록과 가사 카드 사이의 세로 구분선을 좌우로 드래그합니다. 마우스를 놓으면 너비가 저장됩니다. 창을 좁히면 송출 버튼이 보이도록 사이드바 너비가 일시적으로 줄어들고, 창을 넓히면 저장한 너비로 돌아갑니다. **구분선을 더블클릭하면 창 크기에 맞춰 자동으로 조절되는 기본 너비로 복원됩니다.**

## 단축키

Helper 창에 포커스가 있을 때 동작합니다. PowerPoint가 포커스를 가지면 PowerPoint 자체 단축키가 적용됩니다.

| 키 | 동작 |
|---|---|
| F5 / Esc | Helper에서 선택한 장부터 쇼 시작 / 종료. 번호 입력·검색 중에는 Esc로 해당 작업부터 취소 |
| → 또는 ↓ / ← 또는 ↑ | 다음 / 이전. 쇼가 꺼져 있으면 미리보기 |
| 숫자 + Enter | 빈 장을 포함한 원본 슬라이드 순번으로 이동. 숫자 패드 지원 |
| Backspace | 입력 번호 한 자리 삭제 |
| B | 블랙 전환 또는 복귀 |
| Ctrl+F → Enter | 전체 언어의 슬라이드 텍스트와 곡명 검색. 검색창의 숫자는 검색어로 처리 |
| Ctrl + 마우스 휠 | 카드 확대·축소. 화면의 ＋, − 버튼으로도 2~10열 조절 |

**쇼 대기 중**에는 Helper에서 자유롭게 미리 볼 수 있습니다. 쇼를 시작할 때만 대상 PowerPoint 편집 창을 활성화하고 선택한 장으로 맞춰 ‘현재 슬라이드부터’를 실행합니다. 파일 내용과 쇼 범위 설정은 변경하지 않습니다. 선택한 장을 확인할 수 없거나 해당 장이 PowerPoint의 지정 범위 또는 사용자 지정 쇼에 포함되지 않으면 시작을 취소하고 하단에 이유를 표시합니다.

**블랙 상태에서** 카드나 파트, 방향키, 번호를 선택하면 Helper에 다음 장을 예약합니다. 하단의 ×를 눌러 취소할 수 있습니다. B를 다시 누르면 예약 장으로 이동하거나 기존 화면으로 복귀합니다. PowerPoint에서 직접 장을 넘기면 블랙이 해제될 수 있습니다. Helper 창을 닫아도 PowerPoint와 쇼는 유지합니다.

## 셋리스트와 저장

- 곡을 선택한 후 **＋ 셋리스트**로 추가합니다. 같은 곡을 여러 번 추가할 수 있습니다. 셋리스트 탭에서 ↑, ↓, 삭제를 사용하고 JSON으로 내보내거나 불러옵니다.
- 태그가 있는 곡은 곡 ID와 제목·첫 가사를 확인합니다. 곡 ID가 없으면 같은 파일 내 구역과 시작 슬라이드 ID를 확인합니다. 일치 여부가 불분명하면 ‘연결 확인 필요’로 남겨 둡니다.
- 메뉴 언어, 가사 언어, 열 수, 사이드바 너비와 셋리스트는 사용자별 %LOCALAPPDATA%\MasterPPT Helper\settings.json에 저장합니다. 셋리스트에는 연결 확인용 파일 경로·곡명·첫 가사 등이 포함될 수 있습니다.
- 앱은 PPT에 가사·태그·쇼 설정을 쓰거나 저장하지 않습니다. 저장된 파일은 처음 읽을 때만 보조 자료로 사용하며 이후 편집은 PowerPoint에서 확인합니다.

## 동기화 및 지원 범위

현재 편집 장을 우선 확인하고 나머지 장은 나누어 대조합니다. 저장 전 대량 변경이나 다른 창의 편집은 반영까지 시간이 걸릴 수 있습니다. 상단 새로 고침 버튼으로 문서를 다시 읽을 수 있습니다. 파일이 닫히면 다른 문서로 자동 전환하지 않습니다.

- 기존 18칸, 미얀마어를 포함한 19칸, 확장된 53칸 레이아웃을 지원합니다. 저장된 문서에서는 본문 자리표시자 번호와 언어 안내 문구를 대조합니다. 태그가 없는 장도 원래 번호를 유지하며 읽을 수 있는 텍스트는 검색합니다. 식별할 수 없는 언어는 추정하지 않습니다. 이미지 문자는 검색하지 않습니다.
- 실행 중인 PowerPoint의 한 COM 인스턴스에 연결합니다. 보호된 보기와 별도 프로세스의 문서는 목록에 나타나지 않을 수 있습니다.
- PowerPoint 2010 64비트 14.0.4754.1000과 Microsoft 365 64비트 16.0.20625.20232에서 창 모드로 통합 시험했습니다. 두 환경 모두 F5로 선택한 장부터 시작하고, 블랙에서 원래 장 또는 예약한 장으로 복귀하는 동작을 확인했습니다. 전체 화면·발표자 보기·듀얼 모니터·32비트 Office 및 다른 버전은 현장 시험이 필요합니다.
- [환경별 호환성 보고서](docs/compatibility.md)에서 Office 버전별 검증 범위, 32·64비트 조합, 작은 화면과 배율, 읽기 전용 진단 방법을 확인할 수 있습니다.

## 개발 및 테스트

C#과 WPF, .NET Framework 4.8을 사용합니다. 기본 빌드는 Windows PowerShell 또는 PowerShell에서 프로젝트 루트의 다음 명령으로 실행합니다.

~~~powershell
.\build.ps1
~~~

.NET Framework에 포함된 C# 컴파일러를 이용합니다. 추가 NuGet 패키지는 없습니다. Visual Studio에서는 .NET Framework 4.8 타기팅 팩과 함께 [프로젝트 파일](src/MasterPptHelper/MasterPptHelper.csproj)을 열 수 있습니다.

회귀 테스트에는 별도로 준비한 두 시험 파일이 필요합니다. 첫 번째 인수는 48곡 태그 샘플, 두 번째는 42곡 기존 파일입니다. 아래 경로는 각 파일의 위치에 맞게 지정합니다.

~~~powershell
.\build.ps1 -Tests
.\.codex-work\build\HelperTests.exe --compat
$tagged = 'C:\src\excel2ppt\.codex-work\MasterPPT-48songs-Tags.pptx'
$legacy = '.\★Wsongs_SMC+HSC_MasterPPT_261205.pptx'
.\.codex-work\build\HelperTests.exe $tagged $legacy
.\.codex-work\build\HelperTests.exe --edges $tagged $legacy
.\.codex-work\build\HelperTests.exe --selection $tagged $legacy
~~~

`--edges`는 매번 별도 사본을 만들어 일부 태그, 연결 정보, 자리표시자, 슬라이드 순서 등을 바꿉니다. 손상된 파일은 PowerPoint에서 열지 않습니다. 파일 판독, 번호 입력, 블랙 예약, 셋리스트와 검색에 대한 31개 검사를 실행합니다.

53개 언어용 `test.pptx` 샘플(686장)이 있으면 다음 명령으로 가사 인식, 네팔어 검색, 두 UI의 메뉴 정렬, 53개 항목의 카드와 툴팁을 검사합니다.

~~~powershell
.\.codex-work\build\HelperTests.exe --languages '.\test.pptx'
~~~

실제 Office 통합 시험은 따로 실행합니다. 진행 중인 슬라이드 쇼가 없을 때만 실행합니다. 시험 코드가 창 모드로 복사본을 열고, 메모리에서 가사와 태그를 변경하고, 쇼 제어 후 사본을 저장하지 않고 닫습니다. 이 코드는 배포용 EXE에 들어가지 않습니다.

~~~powershell
$fixture = Join-Path $PWD '.codex-work\build\Helper-Disposable-Test.pptx'
[System.IO.File]::Copy($tagged, $fixture, $false)
try { .\.codex-work\build\HelperTests.exe --office }
finally { [System.IO.File]::Delete($fixture) }
~~~

추가 통합 시험은 PowerPoint를 먼저 열고 아래 명령으로 실행합니다. 새 빈 문서와 임시 `.ppt` 파일, 두 원본의 읽기 전용 사본을 사용합니다. 시험 중에는 PowerPoint 창과 창 모드 쇼가 열렸다 닫히므로 송출 중에는 실행하지 마세요. 시험이 끝나면 시험용 문서와 사본만 정리합니다.

~~~powershell
.\.codex-work\build\HelperTests.exe --office-edges $tagged $legacy
.\.codex-work\build\HelperTests.exe --office-selection $tagged $legacy
~~~

[앱 소스](src/MasterPptHelper/) · [시험 코드](tests/) · [설계서](docs/MasterPPT-Helper.md) · [사전 검증 기록](docs/verification.md) · [엣지 케이스 시험](docs/edge-tests.md)
