# PLAN — 열연 일일 생산·품질 대시보드

> 구현 전에 이 계획을 사용자에게 확인받는다. 각 단계가 끝나면 status.md를 갱신한다.
> 도구: Python 3.14, pandas 3.0, openpyxl 3.1 (설치 확인됨)

## 단계 1. 데이터 열 확인 ✅ (문서 작성 시 완료)
- 파일·시트·열·행 수·값 종류 확인 → prd.md §3
- 기준일 이상값 후보 확인 → prd.md §6
- **산출물**: prd.md §3, §6 / 미결 사항 prd.md §8
- **완료 조건**: §8 미결 사항에 사용자 답변 받기

## 단계 2. 집계 ✅
- `도구/make_dashboard.py` 안에 읽기·검사·집계 함수 작성
  - `load()` : 엑셀 4개를 읽기 전용으로 로드 (검사결과는 시트명 지정)
  - `find_anomalies(date)` : 이상값 행 목록 (규칙명, 원본 행)
  - `aggregate(date)` : 전체 KPI, 라인별 지표
  - `check_limits()` : 관리기준 이탈 목록
- 기준일 인자 검증 (형식 오류, 데이터에 없는 날짜 → 오류 메시지 후 종료)
- **완료 조건**: 콘솔에 KPI·라인별 표·이상값·이탈 목록 출력

## 단계 3. HTML 생성 ✅
- 문자열 템플릿으로 단일 HTML 작성 (CSS 인라인, JS 불필요)
- 막대그래프는 파이썬에서 인라인 SVG로 생성 (관리기준선 포함)
- '데이터 확인 필요' 영역: 경고색 + 원본 값 그대로
- **완료 조건**: `docs/index.html` 생성, 오프라인 브라우저에서 열림, 외부 URL 0개

## 단계 4. 검산 ✅
- 별도 검산 스크립트(`도구/check_dashboard.py`)로 KPI·라인별 값을 다른 방식(groupby 대신 행 루프 등)으로 재계산해 HTML 값과 대조
- 이상값 3건(0415, 0416, 0427 중복)이 화면에 표시되는지 확인
- HTML에 `http://`·`https://`·`<script src`·`<link` 외부 참조가 없는지 검사
- **완료 조건**: 불일치 0건, 결과를 status.md에 기록

## 단계 5. git 초기화와 첫 커밋 ✅
- `.gitignore` 작성: `데이터/`, `__pycache__/`, `*.xlsx` 등
- `git init` → `git status`로 `데이터/` 미포함 확인 → 첫 커밋
- 비밀값이 어떤 파일에도 없는지 확인
- **완료 조건**: 커밋에 prd/plan/status/CLAUDE.md, 도구/, docs/, .gitignore만 포함

## 단계 6. GitHub Pages 공개 ✅
- **사용자 확인 후** 원격 저장소 생성·push (공개 행위이므로)
- 공개 전 확인: 데이터가 가상 데이터인지 (prd.md §8-6)
- Pages 설정: branch `main`, folder `/docs`
- **완료 조건**: Pages URL에서 대시보드 열람, URL을 status.md에 기록

## 예상 폴더 구조
```
First Proget_이동근/
├─ CLAUDE.md, prd.md, plan.md, status.md
├─ .gitignore
├─ 데이터/            (읽기 전용, git 제외)
├─ 도구/
│   ├─ make_dashboard.py
│   └─ check_dashboard.py
└─ docs/
    └─ index.html    (공개 대상)
```
