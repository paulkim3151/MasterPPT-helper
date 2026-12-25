# 다른 PC에서 같은 업데이트 서명 키 사용하기

기존 PC에서 키를 한 번 내보내고, 새 PC에서 가져온 뒤 서명을 검증한다. 두 PC에서 계속 같은 키를 사용할 수 있다. 이미 보관한 `update-key.p8`과 암호가 있으면 2단계부터 진행한다.

| 파일 | 관리 방법 |
|---|---|
| [tools/Transfer-UpdateKey.ps1](../tools/Transfer-UpdateKey.ps1) | Git으로 받는 내보내기·가져오기·검증 도구 |
| [src/MasterPptHelper/UpdatePublicKey.xml](../src/MasterPptHelper/UpdatePublicKey.xml) | 앱에 내장되는 공개키. Git으로 받고 그대로 유지한다. |
| `.codex-work/signing/update-key.dpapi` | PC별 Windows 사용자 계정으로 보호한 개인키. 각 PC에 그대로 둔다. |
| `.codex-work/update-key.p8` | 암호로 보호한 이동용 개인키. Git과 별도로 안전하게 전달한다. |

**개인키와 암호는 Git이나 GitHub 릴리스에 올리지 않는다.** 기존 키를 잃으면 이미 설치된 앱이 새 서명을 신뢰하지 않는다. PC를 추가할 때는 최초 발급용 `tools/New-UpdateKey.ps1`을 실행하지 않는다.

## 두 PC에서 준비할 사항

1. 기존 PC에서는 키를 만든 Windows 계정, 새 PC에서는 앞으로 배포할 Windows 계정으로 로그인한다.
2. Git으로 [저장소](https://github.com/paulkim3151/MasterPPT-helper)를 복제하거나 기존 작업 사본을 갱신해 `tools\Transfer-UpdateKey.ps1`이 있는지 확인한다.
3. **PowerShell 7.4 이상**(`pwsh`)에서 프로젝트 루트를 열고 명령을 실행한다. 버전은 `$PSVersionTable.PSVersion`으로 확인한다. 필요하면 [PowerShell 7 설치 안내](https://learn.microsoft.com/powershell/scripting/install/install-powershell-on-windows)에 따라 `winget install --id Microsoft.PowerShell --source winget`으로 설치하고 새 PowerShell 7 창을 연다.

스크립트 실행 시 디지털 서명 오류가 나면 [실행 정책 확인](#실행-정책-확인)을 따른다.

## 1. 기존 PC에서 내보내기

~~~powershell
.\tools\Transfer-UpdateKey.ps1 Export
~~~

- **10자 이상**의 무작위 암호를 두 번 입력한다. 암호는 파일과 분리해 비밀번호 관리자 등에 보관한다.
- `Exported and verified`가 표시되면 `.codex-work\update-key.p8`이 생성된 것이다. 기존 개인키는 유지된다.
- 같은 이름의 백업이 있으면 덮어쓰지 않는다. 기존 백업을 안전한 위치로 옮긴 뒤 필요할 때만 다시 내보낸다.

## 2. 새 PC에서 가져오기

프로젝트 루트에서 로컬 폴더를 만든다. 두 번째 명령은 이 저장소의 커밋 전 검사를 설정해 강제로 추가한 키 파일도 차단한다. 이미 별도 Git 훅을 사용한다면 기존 설정을 먼저 확인한다.

~~~powershell
New-Item -ItemType Directory -Force -Path .\.codex-work | Out-Null
git config --local core.hooksPath .githooks
~~~

암호화된 USB 등으로 **`update-key.p8` 한 파일만** 전달해 새 PC의 `.codex-work\update-key.p8`에 놓는다. 암호는 별도로 전달한다. 다음 명령을 실행하고 내보낼 때 사용한 암호를 입력한다.

~~~powershell
.\tools\Transfer-UpdateKey.ps1 Import
~~~

`Imported and verified`가 표시되면 공개키 일치와 시험 서명을 확인하고 새 계정의 [DPAPI](https://learn.microsoft.com/dotnet/api/system.security.cryptography.dataprotectionscope)로 보호한 개인키를 저장한 것이다. 기존에 사용하던 스크립트로 만든 `.p8`도 그대로 가져올 수 있다.

## 3. 새 PC에서 검증하기

~~~powershell
.\tools\Transfer-UpdateKey.ps1 Verify
~~~

`Verified: local DPAPI key matches UpdatePublicKey.xml and passed the signing test.`가 나오면 이 계정으로 서명할 수 있다. 안전한 장소에 백업을 보관한 뒤 두 PC의 전송용 `.p8` 사본을 정리한다. **각 PC의 `update-key.dpapi`는 유지한다.**

실제 패키지까지 확인하려면 `.\release.ps1 -Channel beta -Sequence 1`을 실행한다. 로컬에서 빌드와 패키지 검사를 수행한다. GitHub에 [게시](releases.md#게시)하려면 해당 PC에서 저장소 쓰기 권한이 있는 계정으로 인증하고 별도로 `-Publish`를 지정해야 한다.

## 실행 정책 확인

“디지털 서명이 없습니다”는 PowerShell이 스크립트 실행을 차단했다는 뜻이다. 앱의 업데이트 서명 키를 다시 만들 필요가 없다. 오류가 발생한 PowerShell 7 창에서 확인한다.

~~~powershell
Get-ExecutionPolicy
Get-ExecutionPolicy -List
~~~

- **RemoteSigned**에서 다운로드한 스크립트가 차단되면 출처와 내용을 확인한다. 신뢰할 수 있는 원본과 같은 파일일 때만 아래 명령으로 해당 파일의 [차단을 해제](https://learn.microsoft.com/powershell/module/microsoft.powershell.utility/unblock-file)하고 실패한 명령을 다시 실행한다.

~~~powershell
Unblock-File -LiteralPath .\tools\Transfer-UpdateKey.ps1
~~~

- **Restricted**이고 개인 소유 PC에서 `MachinePolicy`와 `UserPolicy`가 모두 `Undefined`이면 현재 창에만 `Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned`를 적용할 수 있다. 필요하면 위의 파일 차단 해제 후 다시 실행한다. 창을 닫으면 이 설정은 사라진다.
- **AllSigned**이거나 조직 정책이 실행을 제한하면 [실행 정책](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_execution_policies)을 확인하고 관리자에게 신뢰할 수 있는 코드 서명 인증서로 서명된 스크립트 또는 승인된 실행 방법을 요청한다.

## 키 관련 오류

| 증상 | 확인할 사항 |
|---|---|
| `A local key already exists` | 기존 파일을 지우지 말고 먼저 `Verify`를 실행한다. 성공하면 가져올 필요가 없다. |
| `Signing key mismatch` | 백업과 저장소의 공개키가 다르다. 올바른 저장소와 백업인지 확인한다. 공개키를 덮어쓰지 않는다. |
| 암호가 틀리거나 백업을 읽을 수 없음 | 암호와 파일 경로를 확인한다. 필요하면 원본 PC의 백업을 다시 복사한다. |
| DPAPI 복호화 실패 | 해당 키를 생성하거나 가져온 Windows 계정인지 확인한다. 다른 PC에서 복사한 `.dpapi`만으로는 가져올 수 없다. |
