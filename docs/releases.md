# 버전과 배포

`VERSION`의 숫자 세 자리가 기준이다. 버그 수정은 패치, 기능 추가는 마이너, 호환성을 깨는 변경은 메이저를 올린다. 릴리스마다 새 번호를 사용한다. `CHANGELOG.md`에는 `## 0.2.0` 형식의 제목으로 변경 내용을 기록한다.

| 명령 | 결과 |
|---|---|
| `.\build.ps1` | 개발용 EXE. `0.2.0-dev.25`의 마지막 숫자는 HEAD까지의 커밋 수 |
| `.\build.ps1 -Tests` | 개발용 EXE와 테스트 실행 파일 |
| `.\release.ps1 -Channel beta -Sequence 1` | 서명한 베타 패키지 |
| `.\release.ps1 -Channel rc -Sequence 1` | 서명한 출시 후보 패키지 |
| `.\release.ps1` | 서명한 안정 버전 패키지 |
| `.\release.ps1 -Publish` | 안정 버전 빌드, 검사, 서명, GitHub 게시 |

`release.ps1`은 프로젝트 루트에서 실행한다. 별도 지정이 없으면 한국어 변경 내용은 `CHANGELOG.md`에서 가져온다. 영문 내용은 `-NotesEn`, 한국어 대체 내용은 `-NotesKo`로 받는다. 파일 속성의 제품 버전에는 커밋 해시가 붙는다. 작업 트리에 변경이 있으면 `-dirty`가 추가된다.

## 업데이트 내역 작성 규칙

`CHANGELOG.md`와 `-NotesKo`에 작성하는 한국어 업데이트 내역은 한 항목씩 `- `로 시작한다. 각 문장은 현재형 ‘합니다’체로 쓰고 마침표로 끝낸다. 한 항목에 여러 문장이 있으면 모두 같은 문체를 사용한다.

- 프로그램 정보에 버전과 빌드 시각을 표시합니다.
- 송출 중에는 업데이트 설치를 보류합니다.

## 게시

1. 버전과 변경 내용을 커밋하고 `main`에 푸시한다. 로컬 HEAD와 원격 main이 같고 작업 트리가 깨끗해야 게시할 수 있다.
2. 해당 패키지 명령에 `-Publish`를 붙인다. 예를 들어 `.\release.ps1 -Channel rc -Sequence 1 -Publish`는 `v0.2.0-rc.1`을 시험판으로 게시한다. Git Credential Manager의 GitHub 계정에 저장소 쓰기 권한이 필요하다.
3. 스크립트가 테스트와 EXE 시작 검사를 마치면 GitHub에 초안을 만들고 `MasterPPT.Helper.exe`, `latest.json`, `latest.json.sig`만 업로드한다. 업로드 확인 후 초안을 공개하며 GitHub가 지정한 커밋에 태그를 만든다. 중간 실패 시 게시 전 초안과 태그 상태를 확인한다.

패키지는 `.codex-work/release/archive/v<버전>/`에 생성된다. 작업 트리를 수정한 상태에서는 베타·RC의 로컬 시험만 허용하며 결과는 `.codex-work/test-releases/`에 둔다. 매번 빌드 시각이 바뀌므로 게시된 태그의 자산을 교체하지 않는다.

## 서명 키

새 PC를 추가하거나 개인키를 백업할 때는 [서명 키 내보내기·가져오기 및 검증](signing-key.md)을 따른다. 스크립트의 디지털 서명 오류 해결 방법도 이 문서에서 확인할 수 있다.

공개키는 `src/MasterPptHelper/UpdatePublicKey.xml`로 EXE에 내장한다. RSA 3072비트와 SHA-256으로 JSON 원본 바이트에 서명한다. 이 서명은 Helper가 확인하는 배포 서명이며 Windows Authenticode 인증서는 별개다.

**`.codex-work/signing/update-key.dpapi`를 지우지 않는다.** 현재 Windows 사용자 프로필의 DPAPI로 암호화되어 있다. 이 파일과 Windows 사용자 프로필의 복구 수단을 함께 보호한다. 암호화된 파일만 다른 PC로 복사해서는 서명 키를 복구할 수 없다. 현재 키를 잃으면 기존 설치본에 보내는 업데이트에 서명할 수 없고 새 공개키를 넣은 EXE를 수동 배포해야 한다. `tools/New-UpdateKey.ps1`은 최초 키 발급용이다.

## 앱 동작

- 하단 **정보**에서 수동 확인, 자동 확인·다운로드, 베타·RC 수신, 버전 건너뛰기, 설치 예약과 이전 버전 복원을 관리한다. 기본은 안정 버전이며 성공한 확인 후 24시간 동안 자동 조회를 생략한다.
- 하단 상태 표시와 정보창에 슬라이드 순서 확인 및 내용 동기화 진행률을 단계별로 표시한다. 동기화 중에도 버전을 확인할 수 있고, 쇼가 없으면 다운로드할 수 있다. 설치와 이전 버전 복원은 동기화가 끝날 때까지 보류한다.
- 송출 중에는 정보창에서 수동으로 버전만 확인할 수 있다. 블랙 화면이나 다른 문서의 쇼도 송출로 처리한다. 다운로드 도중 쇼가 시작되면 전송을 취소하고 쇼 종료 후 파일을 처음부터 다시 받는다. 자동 다운로드를 끈 경우 **업데이트 확인** 후 **다운로드**를 별도로 누른다.
- 안정 버전은 GitHub의 [최신 릴리스](https://github.com/paulkim3151/MasterPPT-helper/releases/latest)에서 매니페스트와 서명을 읽는다. 시험판 수신을 켜면 최근 공개 릴리스 30개 중 버전 번호가 가장 높은 안정·RC·베타 후보를 찾는다. EXE는 서명에 명시된 버전의 태그에서 받는다.
- 사용자가 설치 또는 종료 시 설치를 선택해야 교체한다. 예약은 현재 실행 중에만 유지된다. 송출 중이거나 로딩 중이거나 PowerPoint 상태가 불명확하면 설치를 건너뛴다. PowerPoint가 실행되지 않은 경우에는 설치할 수 있다.
- 사용자별 `%LOCALAPPDATA%\MasterPPT Helper\updates`에 경로별 캐시와 두 세대의 암호화된 백업을 둔다. 같은 사용자와 경로에서 직전 버전을 복원할 수 있다. 작업 프로세스는 서명과 해시를 다시 확인한다. 실행 파일과 같은 볼륨에서 파일을 교체하고 PowerPoint에 연결하지 않는 시작 검사에 실패하면 원본을 복원한다.
- 실행 폴더에 쓰기 권한이 없거나 파일 교체를 지원하지 않는 파일 시스템에서는 [릴리스 목록](https://github.com/paulkim3151/MasterPPT-helper/releases)에서 직접 받아 교체한다. 관리자 권한으로 실행한 경우 자동 설치를 막는다.

## 로컬 검증

~~~powershell
.\release.ps1 -Channel rc -Sequence 1
.\build.ps1 -Tests
.\.codex-work\build\HelperTests.exe --updates
.\.codex-work\build\HelperTests.exe --compat
~~~

개발 버전보다 높은 서명 패키지 경로를 `HelperTests.exe --upgrade <경로>`에 넘기면 빌드 폴더 안의 사본으로 설치와 복원을 검사한다. 송출 여부는 이 시험에서만 대기 상태로 고정한다.
