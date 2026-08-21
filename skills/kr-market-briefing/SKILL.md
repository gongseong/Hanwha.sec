---
name: kr-market-briefing
description: Generates the "국내 증시 시황 브리핑" (Korean domestic stock market briefing) Word document for Hanwha Investment & Securities WM지원팀, published twice on trading days at 09:30 (오전) and 13:30 (오후) KST. Pulls live index/sector/flow/news data from finance.daum.net via Chrome browser automation, fills it into a bundled docx-generation script, and verifies the result is exactly 1 page before delivering. Use this skill whenever the user asks to write, update, refresh, or regenerate the 시황 브리핑 / 국내 증시 브리핑 / market briefing, asks to fill specific 특징주(featured stocks) into it, or asks to tweak this report's table formatting, column widths, or content sections — even if they just say something short like "지금 시간으로 업데이트해줘" or "종목은 A, B, C 넣어줘" in an ongoing thread about this document.
---

# 국내 증시 시황 브리핑 생성

한화투자증권 WM지원팀이 매 거래일 오전 09:30 / 오후 13:30(KST)에 배포하는 1페이지짜리 시황 브리핑을
자동 생성하는 스킬. 실시간 공식 API가 아니라 다음금융(finance.daum.net) 웹페이지를 브라우저로 읽어서
채우기 때문에, 매번 그 시점의 실제 값을 새로 확인하는 것이 핵심이다 — 이전 실행 결과를 재사용하거나
지어내지 않는다.

## 준비

1. 작업 디렉터리 하나를 정하고, `scripts/build_briefing.js`와 `assets/hanwha-logo.png` **두 파일을 그
   작업 디렉터리 바로 아래(같은 폴더, 서브폴더 아님)에** 복사한다. 스크립트가 `fs.readFileSync("hanwha-logo.png")`처럼
   cwd 기준 상대경로로 로고를 읽기 때문에, `assets/hanwha-logo.png`라는 스킬 내부 경로 구조를 그대로
   유지한 채 복사하면(예: 작업폴더/assets/hanwha-logo.png) 빌드가 로고를 못 찾아 실패한다 — 반드시
   `작업폴더/build_briefing.js`, `작업폴더/hanwha-logo.png`처럼 평평하게(flatten) 복사할 것. 이전에 이미
   이 스킬로 작업 중인 세션이면 기존 파일을 그대로 이어서 쓴다.
2. **`references/작성규칙.md`를 먼저 읽는다.** 문서 서식(폰트, 색상, 표 구조, 여백, 1페이지 유지 규칙),
   섹션별 내용 기준(뉴스 5개, 섹터 상위/하위 4개, 특징주 최대 5개 등), 표3 순매수 상위 표의 현재 열 구성이
   전부 이 파일에 정리돼 있다. 이 규칙과 다르게 작성하지 말 것 — 사용자가 세션 도중 요청한 변경사항은
   이 파일에 계속 업데이트되어 왔으므로 최신 버전을 신뢰한다.
3. **`references/ticker_codes.md`도 함께 읽는다.** 자주 나오는 종목의 코드 캐시와, 브라우저 왕복을 줄이는
   구체적인 팁(검색 생략, 이미 로드된 위젯 재사용, 탭 제목으로 빠르게 가격 읽기)이 정리돼 있다 — 매 실행마다
   데이터 수집이 가장 시간이 오래 걸리는 단계이므로 이 파일을 먼저 확인하는 게 체감 속도에 가장 크게 영향을
   준다. 새로 확인한 종목코드는 실행이 끝난 뒤 이 표에 추가해 다음 실행을 더 빠르게 만들어 둔다.

## 워크플로우

1. **시각 확인 및 파일명 결정**: 현재 KST 시각을 확인해 정오 이전이면 오전판, 이후면 오후판으로 판단한다
   (`build_briefing.js`의 `kstOutputFilename()`이 이 로직을 그대로 구현하고 있으니 별도로 계산할 필요 없음 —
   `node build_briefing.js` 실행 시 자동으로 `YYMMDD_시황브리핑_오전.docx` / `_오후.docx` 형식 파일이 나온다).
   이전 실행에서 시간이 꽤 지났거나 날짜가 바뀌었으면(예: 거래일이 넘어감, 장중 급변 발생) 모든 데이터를
   처음부터 새로 수집해야 한다 — 일부만 업데이트하면 앞뒤가 안 맞는 문서가 나온다.

2. **데이터 수집**: `references/data_sources.md`를 참고해 Chrome 브라우저 자동화로 다음금융에서
   지수/수급/섹터/해외증시/환율원자재금리/뉴스/개별종목 데이터를 수집한다. 이 문서에 각 페이지 URL,
   위젯 위치, 그리고 반복적으로 겪은 UI 함정(탭 클릭이 잘 안 먹는 문제, 검색창 포커스 문제, 종목코드
   오추측 문제 등)이 정리돼 있으니 먼저 읽고 시작하면 시행착오를 줄일 수 있다.

3. **`build_briefing.js` 데이터 갱신**: 아래 위치의 데이터 배열/인자를 실제로 확인한 값으로 교체한다.
   - `makeIndexTable()` 내부 `left`/`right` 배열 — 국내 지수, 원/달러, 국고채10년물(라이브 소스 없음 —
     data_sources.md의 carryover 컨벤션 사용), 해외지수, 환율/원자재
   - `makeSectorTable()` 내부 `gainers`/`losers` 배열
   - 헤더의 날짜/시각 캡션 문자열
   - KOSPI/KOSDAQ `bulletRuns(...)` 수급동향 숫자
   - 5개 `bullet(...)` 뉴스 헤드라인 (대괄호 태그 제거 규칙 적용)
   - `makeFlowTableSideBySide(...)` 호출 인자 — 외국인/기관 순매수 상위 각 5종목 (종목/종가/등락률만,
     순매수 금액은 표에 넣지 않음). **ETF/ETN은 제외하고 개별 종목만 선정** — data_sources.md의 "표3 종가를
     더 빠르게 채우는 법" 절차를 따르면 종목 선정과 종가 조회를 사실상 개별 페이지 방문 없이 끝낼 수 있음
   - `makeFeatureTablePrefilled(...)` 호출 인자 — 특징주. 사용자가 종목을 직접 지정했으면 종목/종가/등락률만
     채우고 비고는 비워둔다(작성규칙.md 3번 섹션 참고)

4. **생성**: `node build_briefing.js` 실행 → 콘솔에 찍히는 파일명(`done: ...`) 확인.

5. **검증 (건너뛰지 말 것)**:
   - `soffice --headless --convert-to pdf <파일명>.docx` 로 PDF 변환
   - Python `pypdf`로 페이지 수 확인 — **반드시 1페이지**. 넘치면 작성규칙.md의 "전체 1페이지 분량 유지"
     항목에 따라 여백/줄간격을 먼저 좁히고, 그래도 안 되면 폰트 크기를 조정한다. 표 행 수(섹터 4개,
     특징주 5개, 순매수 상위 각 5개)를 규칙 이상으로 늘리지 않는다.
   - `pdftoppm -png -r 150 <파일명>.pdf preview` 로 PNG 변환 후 `Read` 툴로 직접 시각 확인한다 — 날짜/시각,
     상승/하락 색상, 표 내용 누락 여부, 특징주 비고 열이 (지정된 경우) 비어 있는지 등을 눈으로 확인
   - 확인 후 임시 PDF/PNG 파일은 삭제

6. **전달**: `SendUserFile`로 완성된 `.docx`를 보낸다. 간단히 무엇이 바뀌었는지 한두 문장으로만 설명하고
   문서 내용을 다시 나열하지 않는다.

## 표 서식을 조정해 달라는 요청 처리

사용자가 "종목 열 넓혀줘", "순매수 금액 빼줘" 처럼 표의 열 구성/폭을 바꿔 달라고 하면:
- 해당 표를 만드는 함수(`makeIndexTable`, `makeSectorTable`, `makeFlowTableSideBySide`,
  `makeFeatureTablePrefilled` 등)의 `*_W` DXA 폭 상수를 찾아 조정한다.
- 표 전체 폭(`INDEX_TABLE_WIDTH = 9700` 등)은 유지하고, 늘린 열만큼 다른 열에서 줄여서 합을 맞춘다.
- 열을 통째로 추가/삭제하는 경우 헤더 배열, 데이터 행을 그리는 함수, 구분선(divider) 위치를 넣는 컬럼
  인덱스까지 같이 수정해야 한다 (열 개수가 바뀌면 divider가 엉뚱한 열에 붙는 실수가 나기 쉬움).
- 조정 후에는 **반드시** 4~5단계(재생성 → 1페이지 검증 → 시각 확인)를 다시 거친다.
- 이후 세션에서도 같은 기준으로 작업할 수 있도록, 열 구성이 바뀌면 `references/작성규칙.md`의 관련
  섹션도 함께 업데이트해 둔다.

## 데이터 정확성에 대한 사용자 질문 처리

사용자가 특정 수치("이거 왜 이렇게 나왔어?")에 의문을 제기하면, 그냥 재확인했다고 답하지 말고 실제로
다음금융 페이지로 돌아가 그 값의 출처를 다시 열어서 교차 검증한다(예: 순매수/순매도가 분리된 위젯끼리
비교, 개별 종목 페이지의 일자별 매매동향과 비교). 브리핑은 사내 배포 자료이므로 근거 없이 안심시키는
답변을 하지 않는다.
