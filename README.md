# MasterPPT Helper

PowerPoint 예배 가사 송출을 위한 Windows 도구. MasterPPT 문서의 가사를 곡별로 찾아보고, 가사 카드나 파트 버튼으로 송출할 슬라이드를 선택한다.

## 개발 메모

- C# · WPF · .NET Framework 4.8 · PowerPoint 데스크톱 버전
- 빌드 `.\build.ps1` → `.codex-work\release\MasterPPT.Helper.exe`
- [다른 PC에서 업데이트 서명 키 가져오기](docs/signing-key.md)
- PPT·Excel 원본은 로컬에만 보관
- 커밋 전 검사 `git config --local core.hooksPath .githooks`

[설계 기록](docs/MasterPPT-Helper.md) · [버전과 배포](docs/releases.md) · [호환성 및 테스트](docs/compatibility.md) · [Pretendard 라이선스](src/MasterPptHelper/Fonts/LICENSE.txt)
