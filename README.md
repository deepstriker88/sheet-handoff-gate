# sheet-handoff-gate — 엑셀 파일 넘기기 전 위험 신호 검사

## 한 줄 요약
엑셀 파일(`.xlsx`)을 남에게 넘기기 전에 **숨은 시트·외부 링크·매크로·외부 연결** 같은 위험 신호가 있는지 세어 보고, 기준을 넘으면 실패시키는 검사기입니다.

## 핵심 기능
- 표준 레이아웃 XLSX·XLSM 파일을 한 번에 1~20개까지 검사합니다.
- 숨은 시트, 외부 관계(링크), 외부 링크, VBA·매크로, 포함 개체·ActiveX, 연결·쿼리 표, 피벗 캐시 표시를 숫자로 셉니다.
- 결과에는 파일 이름·셀 값·시트 이름이 나오지 않고, 몇 번째 파일에서 무엇이 몇 개 나왔는지만 보고합니다.
- 기본 한도는 0(하나라도 있으면 실패)이고, 정책 JSON(`--policy`)으로 허용 개수를 정할 수 있습니다. 종료 코드: 0 통과, 1 초과, 2 검사 불가·입력 오류.
- HTML 보고서(`--html`)와 데스크톱 창 모드(`--gui`)를 지원합니다.

## 사용법
1. Python 3.11 이상을 준비합니다. 따로 설치할 것은 없습니다.
2. GitHub 릴리스 v0.1.1 ZIP(`sheet-handoff-gate-0.1.1-local.zip`)을 풀고 실행합니다.

```sh
python3 sheet-handoff-gate.pyz workbook.xlsx
python3 sheet-handoff-gate.pyz --policy examples/strict.json workbook.xlsx
```

## 현재 상태
- **공개·운영 중:** 최신 릴리스 **v0.1.1**(2026-11-27). 무료 로컬 도구(MIT), 유료 구독 없음.
- 저장소에 자동 테스트가 있으며, 2026-12-30 이 작업 환경(Python 3.12)에서 32개 모두 통과했습니다.
- 주의: 셀 내용·주석·작성자·수식은 검사하지 않습니다. Excel의 Document Inspector나 회사 보안 절차를 대신하지 않습니다. 평범한 외부 하이퍼링크도 위험 신호로 잡힙니다.

## 더 보기
- [CHANGELOG.md](CHANGELOG.md) · [SECURITY.md](SECURITY.md)
