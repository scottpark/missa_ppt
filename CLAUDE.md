# CLAUDE.md — missa_ppt 프로젝트

매일미사 웹데이터로 미사 PPT를 자동 생성하는 도구. 성인미사와 청년미사 두 갈래를 지원하며 둘 다 Python
소스 zip(+`.bat` 런처)으로 배포한다(exe 배포는 하지 않는다, `python tools/build_dist_zip.py`).

**파이프라인:** `missa_to_json.py`(missa.cbck.or.kr 크롤링 → `missa_YYYYMMDD.json`) →
`missa_to_ppt.py`(JSON + 성가번호로 참조/템플릿 PPT를 수정해 결과 PPT 생성).

## 모듈 구성 (한 줄 요약, 상세는 `docs/missa_to_ppt-module-notes.md`)

- `missa_to_ppt.py` — 진입점. CLI 인자·파일 탐색·JSON 로드·`main()`/`_run_gui_mode()` 분기.
- `missa_ooxml_utils.py` — 슬라이드/도형 복사·rId 매핑·배경 상속 등 OOXML 저수준 프리미티브.
- `missa_gui.py` — Tkinter 팝업 전부 + config.json 로드/저장 + OneDrive 로컬 폴더 루트 3종(공용/성인/청년)·찾아보기 시작 폴더 기억·결과 복사 + 실행 로그(`RunLog`)·진행 창 중단·실행 기록 OneDrive 보관.
- `missa_reading_layout.py` — 독서·복음 절 파싱 → COM 실측으로 슬라이드마다 정확히 9줄씩 채우기(폴백 Pillow).
- `missa_sections.py` — 섹션 탐색(`find_sections`)과 검증(`validate*`) + 결과 PPT 손상 검사(`check_pptx_integrity`).
- `missa_content_updaters.py` — 화답송·성가·입당송 등 섹션별 콘텐츠 갱신(`update_*`).
- `missa_psalm_score_image.py` — 화답송 악보 원본 이미지 → 슬라이드 변환(leaf 모듈; 성인미사 화답송은 텍스트 전용이라 청년 성가 PDF 모듈의 이미지 유틸로만 쓰임).
- `missa_youth_gospel.py` — 청년미사 영문 독서/복음 조회(universalis.com).
- `missa_youth_hymn_pdf.py` — PDF 성가집(나주노/야훼이레) → 성가 슬라이드 PPT 생성.
- `missa_updater.py` — GitHub 기반 자동 업데이트(화이트리스트 파일만 덮어씀).
- `ppt_com_verify.py` — PowerPoint COM으로 실제 줄 수 실측 검증 + 손상 검사용 PowerPoint 왕복(`powerpoint_roundtrip`).
- `tests/` — 테스트 전부(`test_missa_progression.py`=신규 동작 명세, `test_missa_regression.py`
  =회귀, `test_missa_integrity_runlog.py`=손상 검사·실행 로그·보관, 나머지는 OneDrive 폴더 루트/GUI/COM/업데이터별 분리). 저장소 루트 `conftest.py`가 `sys.path`에
  루트를 추가해 `tests/`에서 루트의 런타임 모듈을 import할 수 있게 한다.
- `dist/` — 빌드 산출물(배포 zip) 전용 폴더, git 추적 안 함.
- `docs/` — 4단계 문서 체계: `PRD.md`(한 장) · `SPECS/SPEC_*.md`(기능별 명세, 절 번호 매핑은
  `SPECS/README.md`) · `ARCHITECTURE.md`(구조·기술 사양) · `IMPLEMENTATION_PLAN.md`(진행 중 작업, 임시).
  `archive/`(과거 버전 원문 + `legacy-2026-10-06/` 이관 전 요구사항·구현 계획·변경이력),
  `ooxml-pitfalls-log.md`(아래 규칙들의 상세 발견 경위), `missa_to_ppt-module-notes.md`(모듈별 구현 상세),
  `README_성인미사_운영자.md`·`README_청년미사_운영자.md`(운영자 안내서 — 배포 zip 최상위로 들어감).

**새 기능·변경 요구는 질문부터(2026-10-18)**: SPEC을 쓰기 전에 열린 질문을 옵션과 함께 먼저 묻고, 답을 받은 뒤
SPEC에 확정 결정으로 반영해 리뷰를 요청한다(열린 질문을 SPEC 끝에 남기지 않는다).

**요구사항이 바뀌면 코드부터 고치지 않는다**: PRD/SPEC → ARCHITECTURE → IMPLEMENTATION_PLAN 순으로 수정하되 각
문서마다 사용자 승인을 받고, PLAN 승인 후 코딩한다(승인 후 설계→테스트→구현→리뷰→검증은 자동 연속). 상세는
글로벌 `~/.claude/CLAUDE.md`와 `mass-ppt-dev` 스킬 Phase A. 에이전트별 모델은 harness v2 기준(설계·구현·리뷰=opus, 회귀 검증=sonnet; 근거는 각 에이전트 frontmatter와 `mass-ppt-dev` 표).

## OOXML·GUI·캐싱 함정 규칙 (필수 적용)

각 규칙의 전체 설명·코드 예제·발견 경위 전문은 `docs/ooxml-pitfalls-log.md`의 동일 제목
절에 있다. 새 함정을 발견하면 여기에 규칙 한 줄 + 날짜만 추가하고, 전문은 그 문서에 쓴다.

1. **`pPr.append()` 금지** — `<a:pPr>` 자식은 `lnSpc→spcBef→spcAft→...→extLst` 순서가
   강제된다. 추가/교체는 `insert(0, ...)` 또는 스키마 위치에 맞게. append는 항상 맨 끝에
   붙어 순서를 깬다.
2. **순서 스키마는 pPr 외 다른 요소에도 적용** — 예: `<a:p>`는 `pPr?→(run|br)*→endParaRPr?`.
   `endParaRPr`가 남아있는 단락에 새 run을 append하면 순서 위반. run 추가는 `_para_append_run()`으로(2026-12-01 복음 제목 재발).
3. **슬라이드 복사 후 배경 재설정 금지** — `copy_slide_from_prs()`가 이미 배경을 정확히
   복사하므로 직후 `_set_slide_bg_black()` 호출 금지. 같은 프레젠테이션 내부 복제
   (`duplicate_slide`)에는 걸어도 안전.
4. **슬라이드 복제 시 `showMasterSp` 속성도 원본과 맞춘다** — `p:bg`와 별개 속성, 마스터
   상속 요소 노출 여부를 결정. `add_slide()` 기본값엔 이 속성이 없다.
5. **같은 프레젠테이션 내부 복제는 원본 레이아웃을 그대로 재사용** — `_blank_layout()`류
   "이름으로 검색"은 다른 프레젠테이션에서 복사할 때만의 최후 폴백.
6. **fit-보정 함수의 안전 마진은 이미 실측된 보정치를 재사용** — 새 임의 값을 발명하지
   말고 `_FIT_HEIGHT_SAFETY_MARGIN=1.15`(Pillow가 실제 줄 높이보다 14~18% 작다는 실측)를
   재사용한다.
7. **빈 문자열은 falsy** — 도형 분류에서 `if key=='content' and txt:` 패턴은 텍스트 없는
   배경 도형(`BlackBg`)을 걸러내지 못한다. 이름으로 명시적으로 먼저 제외한다.
8. **텍스트 키워드로 도형 식별 시 부분 문자열 충돌 주의** — 키워드가 다른 도형에도 우연히
   포함되면 순회 순서에만 의존하는 암묵적 안전성이 된다. 더 구체적인 패턴으로 좁힌다.
9. **post-write 재조정 이후엔 계획값이 아니라 실제 물리 상태를 재측정** — 앞 단계가 슬라이드를
   추가/재배치했을 수 있으므로 `units_pages` 같은 계획값 참조 금지.
10. **1줄 높이를 "박스 height ÷ 고정 줄 수"로 역산하지 않는다** — 실제 폰트 메트릭
    (`_content_line_height_emu()`)으로 계산.
11. **한글 줄 수 계산: TTC 인덱스는 실측, Pillow 폭은 보정** — `batang.ttc` 등 인덱스를
    추측하지 말고 `getname()`으로 확인. `libraqm` 미지원으로 폭이 넓게 나와
    `_RENDER_WIDTH_CALIBRATION=1.03` 보정.
12. **페이지네이션과 검증은 반드시 같은 박스 폭을 써야 한다** — 한쪽에만 안전 마진을 곱하면
    실제로 들어가는 단어가 다음 슬라이드로 밀려나는 반대 방향 버그가 생긴다(과거 0.97 마진을
    페이지네이션에만 곱했던 사례, 경위는 pitfalls 로그).
13. **단락 분리·병합 함수는 run 개수를 2개로 가정하지 않는다** — 절 병합 시 run이 3개 이상
    될 수 있다. 분리 지점을 실제로 계산해 앞뒤 run의 rPr을 보존한다.
14. **run 재작성은 통짜 재배치 대신 의미 단위 경계로 나눈다** — `_update_prefix_in_runs()`의
    `segments=[(old,new),...]`처럼, 길이 변화가 다른 의미 구간의 run을 침범하면 안 된다.
15. **검증은 텍스트 존재가 아니라 절 번호별 오렌지색 렌더링을 확인** — `_missing_orange_
    verse_numbers()`.
16. **이미지에서 여러 그룹을 크롭할 때 전역 경계가 아니라 그룹별 경계를 쓴다** —
    `_group_content_bbox(gray, group)`처럼 그 그룹의 행 범위 안에서만 잉크 경계 재계산.
17. **재시도 루프는 "정확히 못 맞추면 포기"가 아니라 best-so-far를 보존** — 불변조건(오버
    플로 금지)을 지키는 가장 근접한 결과를 버리지 않는다. 이웃을 통째로 흡수해 빈 이웃이
    남으면 삭제해서 병합하는 것이 "아무것도 안 하는 것"보다 낫다.
18. **GUI 위젯의 "펼침" 등 다중 트리거 상태 변화는 가상 이벤트 하나로 감지** — Treeview는
    더블클릭과 화살표클릭이 다른 이벤트다. `<<TreeviewOpen>>` 하나에만 로직을 건다.
19. **표시 문자열과 실제 처리값은 반드시 분리** — `textvariable`을 보여주기 좋게 다듬으면
    그 값을 읽는 실제 처리 로직이 존재하지 않는 경로를 받는다. 표시용/처리용 변수를 분리하고
    단일 헬퍼로 우선순위를 강제한다.
20. **계속 확장되는 함수에 새 부작용을 추가할 때는 그 함수를 모킹 없이 실행하는 기존 테스트를
    찾아 갱신한다** — 안 하면 헤드리스 테스트가 실제 모달 창 앞에서 무한 대기한다.
21. **Tkinter 합성 클릭(`event_generate`)은 좌표+`update_idletasks()` 없이 무시될 수 있다** —
    좌표 없이는 트리거 안 됨, 좌표만으론 깊이 중첩된 위젯에서 부족할 수 있음.
22. **`Application.Visible=True`는 창을 보이게 하지만 포커스를 가져가지 않는다**(실측
    확인) — 사용자 안내 문구는 이 사실대로 정정.
23. **캐시 계층이 여러 개 겹칠 때, 한 계층의 스냅샷을 다른 계층의 최종 판단에 재사용하지
    않는다** — "UI 표시용"과 "최종 재사용 판단용"은 다른 질문이다. 후자는 항상 실시간
    재확인 경로를 거친다.
24. **공백행 연속 길이로 영역 분할 시 스트레이 잉크에 흔들리지 않는 보조 지표를 둔다** —
    1차 패스(공백 연속 길이)가 영역을 잘못 합치면, 영역 내부 밀도 군집(오선행 등)으로
    2차 보정 분할을 건다(2026-10-04, 나주노 172).
25. **"전체를 추정으로 나눈 뒤 사후 보정"하지 말고 슬라이드 단위로 실측해 채운다** — 추정 오차를 이웃
    슬라이드 간 이동으로 메우면 보정 단계가 늘고 한두 글자 꼬리 줄(widow) 같은 부작용이 남는다.
    남은 본문을 실제 상자에 놓고 COM 줄 시작 위치로 정확히 N줄에서 자르면 앞 조각의 마지막 줄은 항상
    꽉 찬다(2026-10-03, 20261004 복음 '짓는' → 슬라이드 단위 채우기로 교체).
26. **스캔 악보의 오선은 row_fill이 아니라 열 연속 커버리지로 판정하고, 시스템 경계는 화음 줄 단서로 정한다** —
    기울거나 흐린 스캔은 row_fill이 낮아 시스템이 누락된다. 임계 변경 시 697곡 전수로 구/신 밴드를 비교한다
    (2026-10-18, 나주노 479·692·468).
27. **개발자 OCR 캐시에 없는 곡을 조용히 생략하지 않는다** — 저작권은 미등록 시 폴백+경고, 공유 페이지(곡 2~3개)는
    곡별 `y_range`가 없으면 오류로 중단한다. `has_copyright:false`는 OCR이 Copyright를 못 찾았을 때만(2026-10-18).

28. **넘침 보정은 전 run 일괄 덮어쓰기 금지, 대상 단락만·단방향·COM 실측으로** — 템플릿의 단락/run별 크기(◎37·○라벨30·○본문32)를
    보존하고, 실측 불가 시 서식은 두고 경고만 한다. 라벨 run과 본문 run을 합치지 않는다(2026-11-18, 11월 주일 화답송).
    줄간격도 같다 — 단락마다 다른 줄간격을 첫 단락 값으로 일괄 덮지 말고 단락별 자기 값에서 내린다(2026-12-11, 성인 복음환호송 ◎1.1/○1.2).
    예외: 글자 축소 단계(화답송·복음환호송)는 ○ 단락의 라벨·본문 run을 같은 크기로 맞춰 줄인다 — ◎ 단락은 두고 run은 합치지 않는다(2026-12-11 사용자 결정).
29. **PowerPoint COM은 사용자 인스턴스에 붙을 수 있다** — 우리가 띄운 인스턴스(`_we_launched_app`)이고 열린 문서가 0개로 확인될 때만
    `Quit()`한다. 불확실하면 종료하지 않는다(2026-11-18).
30. **rPr에 fill을 다시 넣을 때 위치는 'font 태그 앞'이 아니라 'a:ln 바로 뒤(없으면 맨 앞)'** — 스키마 순서는 ln→fill→effectLst→...→latin/ea/cs/sym이라
    effectLst가 있는 템플릿에서 font 기준으로 넣으면 순서가 깨져 PowerPoint만 슬라이드를 못 읽는다(python-pptx는 정상). `_set_rpr_fill`(2026-11-21).
31. **라벨/탭/본문 run 경계는 run 인덱스가 아니라 탭 run 위치로 찾고, 형제 분기(○/◎)를 함께 고친다** — 템플릿마다 탭이 라벨 run에 붙어 있거나 별도 run이다. 인덱스 가정은 탭 run에 본문을 덮어써 탭과 본문 서식을 잃는다(2026-11-23, 밤미사 알렐루야).
32. **zip XML과 슬라이드 번호는 `slide.part.partname`이 아니라 sldIdLst로 짝짓는다** — python-pptx는 로드할 때 파트 이름을 표시 순서로 다시 붙인다. 우리 결과 PPT는 zip 이름이 표시 순서와 다르다(`slide_xml_parts`, 2026-12-10).
33. **OneDrive 폴더 안 파일을 COM으로 열지 말고 %TEMP% 사본을 연다** — PowerPoint가 클라우드 문서로 열어 Close가 수 초~18초 걸리고 그동안 파일이 잠긴다(2026-12-10, 손상 검사).
34. **COM 참조·초기화 상태를 남기는 helper 스레드와 테스트는 좀비 PowerPoint를 만든다** — 종료 경로에서 helper를 join한다. 실제 `shutdown()`을 부르는 테스트는 `_com_initialized`·`_available_cache`를 격리한다(2026-12-10).

## 회귀 테스트

`tests/test_missa_regression.py`에 주일·평일 통합 테스트와 핵심 함수 단위 테스트가 있다.

**선택 실행 우선, 전체 실행은 최종 게이트 1회**: 기능별 클래스(`TestIsSundayMass`/
`TestWrapLineCount`/`TestSplitParaPreservesVerseColors`/`TestComVerify` 등)와 별도 파일(OneDrive 폴더 루트/
COM검증/업데이터)로 이미 나뉘어 있다. 작업 중엔 관련 클래스/파일만 `-k`나
`::클래스명`으로 좁혀 돌리고, 전체 스위트(`pytest tests/ -v`)는 오래 걸리므로 리뷰
통과 후 최종 게이트로 한 번만 돌린다.

**알려진 환경 함정**: PowerPoint COM `Application`은 정상 종료 시 `atexit`(`com.shutdown`)로
정리되지만, pytest 프로세스가 강제 종료(메모리 부족 kill 등)되면 `atexit`가 돌지 않아
`POWERPNT.EXE`가 남을 수 있다. COM 관련 테스트(`TestComVerify` 등) 실행 전 `tasklist`로
잔여 프로세스가 없는지 확인한다.

## 하네스: missa_ppt 개발

**목표:** 성인·청년미사를 지원하는 코드를 어린이미사 등 새 미사 유형/성당으로
안전하게 확장한다. 새 기능은 실패하는 프로그레션 테스트로 먼저 명세하고, 안정화되면
회귀 테스트로 승격한다. 설계·구현·리뷰·검증을 분리된 전문 에이전트가 담당한다.

**트리거:** 새 미사 유형/성당 지원 추가, PPT 템플릿 구조 확장, 섹션 처리·OOXML 로직
구현/버그 수정 요청 시 `mass-ppt-dev` 스킬을 사용하라. 단순 질문은 직접 응답 가능.

**구성:** `.claude/agents/`(mass-template-architect·ppt-ooxml-specialist·
ooxml-code-reviewer·regression-qa), `.claude/skills/`(mass-ppt-dev 오케스트레이터 +
mass-template-analysis·tdd-progression-testing·ooxml-pitfalls·boundary-verification·
docs-sync). 과거 변경 이력은 `docs/archive/legacy-2026-10-06/`의 변경이력 파일, 이후는 git 이력.

**하네스 변경 이력 기록 필수**: 에이전트·스킬·하네스 관련 CLAUDE.md/글로벌 규칙·모델 설정이 바뀔 때마다, 같은
작업 단위 안에서 `docs/missa_to_ppt-module-notes.md` 마지막 절 "하네스(mass-ppt-dev) 변경 이력" 표에
행(날짜 | 변경 내용 | 대상 | 사유)을 추가한다. 작업 완료 보고 전에 이 기록 여부를 스스로 확인한다.

**다음 미사 유형(어린이미사) 도입 시:** `docs/SPECS/SPEC_어린이미사.md`
작성(+PRD 우선순위 갱신) 승인부터 시작해 위 승인 게이트를 따른다.
