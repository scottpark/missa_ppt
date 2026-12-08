---
name: mass-ppt-dev
description: "missa_ppt 프로젝트(미사 PPT 자동 생성 도구)의 개발·확장·버그 수정 오케스트레이터. 문서 승인 게이트(PRD/SPEC→ARCHITECTURE→IMPLEMENTATION_PLAN, 각 단계 사용자 승인) 후 자동 TDD(프로그레션 테스트 선작성→구현→독립 코드 리뷰→회귀 검증→문서 동기화) 파이프라인으로 새 미사 유형(청년미사·어린이미사 등) 지원을 코드로 구현, 새 성당/본당 지원 추가, PPT 템플릿 구조 확장, missa_to_ppt.py/missa_to_json.py의 섹션 처리·OOXML 슬라이드 조작 로직 구현 또는 버그 수정 시 반드시 사용. '청년미사 지원 만들어줘/구현해줘', '어린이미사 지원 추가해줘', '이 본당용 템플릿 지원해줘', 'PPT 생성 로직 고쳐줘', '독서 슬라이드 줄바꿈 버그 고쳐줘' 같은 요청에 트리거. 특정 날짜의 미사 PPT를 실제로 생성하는 단순 실행 요청(예: '이번 주 청년미사 PPT 만들어줘', '20260830 미사 PPT 뽑아줘')은 이미 구현된 기능이면 missa_to_ppt.py를 직접 실행하면 되므로 이 스킬의 대상이 아니다 — 아직 지원하지 않는 유형/성당이라 코드 작업이 필요할 때만 트리거. 후속 작업(설계 다시 검토, 일부 미사유형만 재구현, 이전 설계 기반 보완, 프로그레션/회귀 테스트 추가·재실행, 리뷰만 다시, 문서 동기화만 다시)에도 반드시 이 스킬을 사용."
---

# Mass PPT Dev Orchestrator

missa_ppt 프로젝트의 확장(새 미사 유형·새 성당) 및 유지보수 작업을 **설계 → TDD 구현(프로그레션
테스트 선작성) → 독립 코드 리뷰 → 회귀 검증/승격 → 문서동기화** 파이프라인으로 조율하는
오케스트레이터.

## 실행 모드: 지속형 에이전트 협업 (기본) — 소규모 작업은 서브에이전트 경량 경로로 하이브리드 축소

(harness v2 기준, 2026-11-26 이전. v1의 `TeamCreate`/`TeamDelete`는 현행 런타임에 없으므로 쓰지 않는다.)

이 프로젝트는 로직이 `missa_to_ppt.py`·`missa_content_updaters.py`·`missa_reading_layout.py` 등 소수의 큰 모듈에 집중돼 있어 여러 에이전트가
동시에 같은 파일을 편집하면 충돌한다. 그래서 **파이프라인 패턴**을 지속형 에이전트(이름 있는 `Agent` +
`SendMessage` + `TaskCreate`)로 운영한다 — 순차 실행이 기본이지만, 구현 중 설계 재검토·리뷰 왕복·검증 실패로
되돌아가는 경우가 실제로 잦으므로 대화 맥락을 유지한 채 `SendMessage`로 왕복할 수 있는 지속형 에이전트가
서브에이전트 단발 호출보다 유리하다. 대상 목록을 코드로 미리 정할 수 있는 일괄 작업이 아니므로 워크플로
(`Workflow`) 모드는 쓰지 않는다.

## 문서 체계와 승인 게이트 (2026-10-06 도입, 글로벌 `~/.claude/CLAUDE.md` "문서 체계" 준수)

`docs/PRD.md`(한 장) · `docs/SPECS/SPEC_<기능>.md` · `docs/ARCHITECTURE.md` · `docs/IMPLEMENTATION_PLAN.md`.
**Phase A(문서 단계)는 사용자 승인이 필요하고, Phase B(Phase 3~8: 설계 확정 이후 구현·리뷰·검증·문서 동기화)는
IMPLEMENTATION_PLAN 승인 후 사용자 개입 없이 자동으로 이어진다.** 에이전트별 모델은 아래 "에이전트 구성" 표를 따른다(harness v2 기준).

### Phase A: 문서 승인 게이트 (구조적 확장 또는 요구사항 변경 시)
0. **질문 선행(2026-10-18)**: 새 기능·기능 변경 요구를 받으면 SPEC을 쓰기 **전에** `AskUserQuestion`으로 열린
   질문을 옵션(권장안 첫 번째)과 함께 먼저 묻는다(코드·문서로 확인되는 사실은 묻지 않고 직접 확인). **답변을
   받은 뒤에** 요구사항·SPEC을 쓴다. 열린 질문을 SPEC 끝에 남긴 채 리뷰를 요청하지 않는다.
1. **PRD/SPEC**: 질문 답변을 반영해, 새 기능이면 착수 직전에 그 기능의 `SPECS/SPEC_<기능>.md`만 쓴다(동작·인수
   기준·범위 밖·확정된 결정과 근거; 구현 방식 금지). 목표/비목표/우선순위가 바뀌면 PRD도 수정(PRD를 고칠 필요 없는 변경은 SPEC만).
   → **사용자 리뷰·승인 대기.**
2. **ARCHITECTURE**: `mass-template-architect`가 참조 PPT를 실측 조사해 `ARCHITECTURE.md`에 구조 변경을 반영
   (조사 상세는 `_workspace/01_architect_design.md`). → **사용자 승인 대기.**
3. **IMPLEMENTATION_PLAN**: 단계별 체크리스트와 "테스트 대상 행동 목록"을 작성. → **사용자 승인 대기.**
4. 승인 순서를 건너뛰거나 앞 문서 수정 승인 전에 다음 문서로 넘어가지 않는다. 하위 문서에서 상위 문서의 결함을
   발견하면 멈추고 상위 문서부터 다시 수정·승인받는다. **IMPLEMENTATION_PLAN 승인 전 코딩 금지.**
5. **한두 시간짜리 작은 변경·국소 버그 수정**(동작이 SPEC 범위 안): SPEC 신규 작성 없이 IMPLEMENTATION_PLAN에
   체크리스트 한 단락만 쓰고 승인받은 뒤 경량 경로로 진행. 단 **SPEC이 규정한 동작이 바뀌면** 반드시 SPEC부터 수정.
6. 승인 이후 구현 중 요구사항이 또 바뀌면 코드를 멈추고 다시 Phase A 해당 단계부터.
7. **매포콕 스킬 연결**(규칙 원본: 전역 `~/.claude/CLAUDE.md` "매포콕 스킬 연결"): 해당 단계에 이르면 사용자에게
   `/mattpocock-skills:grill-with-docs`(질문 선행) · `/mattpocock-skills:to-spec`(SPEC) ·
   `/mattpocock-skills:to-tickets`(PLAN 체크리스트)를 쓸 수 있다고 안내한다(대신 호출하지 않는다). 테스트
   경계(seam)는 PLAN 승인 때 "테스트 대상 행동 목록"과 함께 확정한다. 리팩터링 후보 발굴은 별도 트랙으로
   `/mattpocock-skills:improve-codebase-architecture`를 안내한다.

## 에이전트 구성

| 에이전트 | 에이전트 타입 | 모델 | 역할 | 스킬 | 출력 |
|------|-------------|------|------|------|------|
| mass-template-architect | mass-template-architect | opus | 새 템플릿 조사·설계 (코드 수정 안 함) | mass-template-analysis | `_workspace/01_architect_design.md` |
| ppt-ooxml-specialist | ppt-ooxml-specialist | opus | TDD 구현(프로그레션 테스트 선작성) + 문서 동기화 | tdd-progression-testing, ooxml-pitfalls, docs-sync | 코드 변경 + `test_missa_progression.py` + `_workspace/02_specialist_impl_notes.md` |
| ooxml-code-reviewer | ooxml-code-reviewer | opus | specialist와 독립된 시각의 코드 리뷰 | ooxml-pitfalls | `_workspace/02b_review_report.md` |
| regression-qa | regression-qa | sonnet | 회귀 검증 + 경계면 교차 검증 + 프로그레션 테스트 승격 | boundary-verification | `_workspace/03_qa_report.md` |

**모델 선택 근거(harness v2 `model-selection-guide`, 2026-11-26)**: 설계·코드 생성·교차 검증은 범위가 분명하지만 깊은 추론이
필요한 업무라 opus. regression-qa는 pytest 실행·경계면 대조·테스트 파일 이동처럼 절차가 분명한 업무라 sonnet.
리더(오케스트레이터)는 세션 모델을 따른다(조율 계층과 실행 계층은 따로 고른다).

**왜 리뷰어가 구현자와 분리돼 있는가**: 같은 에이전트가 테스트와 구현을 모두 쓰면 자신의
암묵적 가정(예: "절 하나 = run 2개")을 테스트에도 똑같이 반영해버려, 테스트가 통과해도 그
가정 자체가 틀렸을 때는 못 잡는다. `ooxml-code-reviewer`는 별도 이름의 지속형 에이전트(독립 인스턴스)로 실행되므로
기본적으로 specialist의 대화 맥락을 공유하지 않는다 — 게다가 에이전트 정의 자체가
"specialist의 자체 설명(`02_specialist_impl_notes.md`)을 독립 판단 이후에만 읽는다"는 원칙을
강제한다.

## 워크플로우

> 아래 Phase 1~8 중 사용자 승인이 필요한 곳은 Phase A뿐이다. Phase 3의 architect 작업은 Phase A-2와 동일
> 산출물(`ARCHITECTURE.md` 반영)을 만들며, 승인된 계획 이후엔 리더가 Phase 3~8을 멈춤 없이 이어서 실행한다.

### Phase 0: 컨텍스트 확인 (후속 작업 지원)

1. 프로젝트 루트의 `_workspace/` 존재 여부 확인
2. 실행 모드 결정:
   - **`_workspace/` 미존재** → 초기 실행. Phase 1로 진행
   - **`_workspace/` 존재 + 사용자가 부분 수정 요청**(예: "구현만 다시", "리뷰만 다시",
     "문서만 갱신") → 부분 재실행. 해당 에이전트만 재호출하고 나머지 산출물은 그대로 둔다
   - **`_workspace/` 존재 + 새 미사유형/성당 요청** → 새 실행. 기존 `_workspace/`를
     `_workspace_{YYYYMMDD_HHMMSS}/`로 이동 후 Phase 1 진행
3. 부분 재실행 시: 이전 산출물 경로(`_workspace/01_architect_design.md` 등)를 재호출하는
   에이전트의 프롬프트에 포함해, 기존 결과를 읽고 개선하도록 지시

### Phase 1: 요청 분석 및 팀 필요 여부 판단 (Triage)

1. 사용자 요청이 다음 중 무엇인지 판단한다:
   - **구조적 확장** (새 미사 유형, 새 성당, 새 섹션, 템플릿 구조 변경) → Phase 2로 진행(지속형 에이전트 4명)
   - **국소적 버그 수정** (기존 함수 1~2개, 새 템플릿/구조 변경 없음) → **경량 경로**: 전체
     지속형 에이전트를 구성하지 않고 아래 순서로 서브에이전트(`Agent` 도구, 에이전트 정의의 `model:` 사용)를 순차 호출:
     `ppt-ooxml-specialist`(TDD로 수정, `test_missa_progression.py`에 재현 테스트 선작성) →
     `ooxml-code-reviewer`(리뷰) → 리더가 `boundary-verification` 절차 직접 수행 또는
     `regression-qa` 1회 호출 → Phase 7(문서 동기화)로 진행. **경량 경로에서도 TDD와 독립
     리뷰는 생략하지 않는다** — 국소적이라고 해서 품질 게이트를 건너뛰지 않는다
   - **경량 경로 중 PPT·OOXML·COM을 건드리지 않는 수정**(크롤러·JSON 생성 `missa_to_json.py`, 그 밖에
     PPT 파일을 읽거나 쓰지 않는 코드, 2026-12-09 사용자 지정) → **리더 직접 경로**: 리더(메인 세션)가
     `tdd-progression-testing` 절차로 직접 테스트 선작성→구현한다. 독립 리뷰는 `ooxml-code-reviewer` 대신
     범용 리뷰 서브에이전트(`subagent_type: "general-purpose"`, `model: "opus"`, 읽기 전용 지시)에게
     **diff와 IMPLEMENTATION_PLAN(또는 SPEC)만** 넘겨 맡긴다 — 리더의 작업 노트·추론은 넘기지 않는다(독립성 유지).
     이후 회귀 검증 → Phase 7(문서 동기화)은 경량 경로와 같다.
     - 근거: specialist·ooxml-code-reviewer의 전문성(CLAUDE.md OOXML·COM 함정 규칙)이 쓰이지 않는 작업에서
       서브에이전트를 새로 띄우면 리더가 이미 확인한 원인·HTML 구조를 다시 조사해 시간과 비용만 늘어난다.
       테스트와 구현을 같은 주체가 쓰는 위험은 독립 리뷰가 막는다.
     - 판단 기준: 변경 파일이 PPT를 만들거나 고치는 모듈(`missa_to_ppt.py`·`missa_content_updaters.py`·
       `missa_reading_layout.py`·`missa_ooxml_utils.py`·`missa_youth_hymn_pdf.py`·`ppt_com_verify.py` 등)에 하나라도
       닿으면 기존 경량 경로(specialist + ooxml-code-reviewer)를 쓴다. 애매하면 기존 경량 경로
2. 구조적 확장으로 판단되면: 참조 PPT 파일 경로를 확보한다. 사용자가 아직 제공하지 않았다면
   `AskUserQuestion`으로 요청한다(추측으로 진행하지 않는다 — 이 프로젝트는 "참조 PPT의 실제
   구조를 실측 확인"하는 것이 핵심 원칙이다)
3. `_workspace/` 생성(초기 실행 시), 참조 PPT 경로/미사유형명을 `_workspace/00_request.md`에
   기록
4. **기준 커밋 기록**(구조적 확장만, 코드 수정 전): `git rev-parse HEAD`와 그 시점의 미커밋 변경 목록
   (`git status --short`)을 `_workspace/00_request.md`에 적는다 — Phase 5-B의 code-review 기준점이며, 작업 전부터
   있던 변경(`config.json` 등)은 리뷰 대상에서 제외한다

### Phase 2: 에이전트 실행 (구조적 확장인 경우만)

**실행 모드:** 지속형 에이전트 협업. 팀 객체(`TeamCreate`)는 없다 — 한 메시지에서 이름 있는 `Agent`를 병렬로
실행하면 세션의 협업 그룹이 자동 구성된다. 에이전트는 완료 후에도 `SendMessage`를 받으면 대화 맥락을 유지한 채 재개된다.

```
Agent(name: "mass-template-architect", subagent_type: "mass-template-architect", model: "opus",
      prompt: "<대상 미사유형/성당명>, 참조 PPT 경로: <경로>. mass-template-analysis 스킬로 조사 후 _workspace/01_architect_design.md 작성")
Agent(name: "ppt-ooxml-specialist", subagent_type: "ppt-ooxml-specialist", model: "opus",
      prompt: "architect의 설계서(_workspace/01_architect_design.md)가 완성되면 tdd-progression-testing 스킬로 항목별 red→green→refactor 진행. ooxml-pitfalls 스킬 필독. 완료 후 ooxml-code-reviewer에게 리뷰 요청")
Agent(name: "ooxml-code-reviewer", subagent_type: "ooxml-code-reviewer", model: "opus",
      prompt: "specialist의 리뷰 요청을 받으면 _workspace/02_specialist_impl_notes.md보다 diff와 _workspace/01_architect_design.md를 먼저 읽고 독립적으로 판단할 것. ooxml-pitfalls 체크리스트를 감사 렌즈로 적용")
Agent(name: "regression-qa", subagent_type: "regression-qa", model: "sonnet",
      prompt: "리더의 code-review 게이트 통과 통지를 받으면 boundary-verification 스킬로 검증하고 pytest 전체(회귀+진행중 프로그레션) 실행 후 안정된 프로그레션 테스트를 MASS_CASES로 승격, _workspace/03_qa_report.md 작성")
```
(위 4개 호출은 한 메시지에 묶어 병렬로 실행한다. 모델은 각 에이전트 정의의 `model:`과 같게 둔다.)

```
TaskCreate(tasks: [
  { title: "템플릿 조사·설계", description: "...", assignee: "mass-template-architect" },
  { title: "TDD 구현", description: "...", assignee: "ppt-ooxml-specialist", depends_on: ["템플릿 조사·설계"] },
  { title: "독립 코드 리뷰", description: "...", assignee: "ooxml-code-reviewer", depends_on: ["TDD 구현"] },
  { title: "code-review 게이트", description: "Phase 5-B (리더 수행)", depends_on: ["독립 코드 리뷰"] },
  { title: "회귀 검증·승격", description: "...", assignee: "regression-qa", depends_on: ["code-review 게이트"] }
])
```

> 에이전트 4명, 작업 5개(게이트 1개는 리더 수행) — v2 가이드의 "지속형 에이전트 3~5명" 범위 안이다. 설계/구현/리뷰/검증이
> 요구하는 전문성이 서로 명확히 달라 통합보다 분리가 낫다고 판단했다(에이전트 분리 기준: 전문성).

**단계 경계 산출물 동결**: 지속형 에이전트는 완료를 보고한 뒤에도 메시지를 받으면 이미 넘긴 산출물을 고칠 수 있다.
따라서 (1) architect → specialist, (2) specialist → reviewer, (3) reviewer → code-review 게이트 → qa로 넘어가기 전에 앞 단계 에이전트의
완료 보고를 확인하고 "이 산출물은 동결, 변경은 리더에게만 요청"을 SendMessage로 알린 뒤 산출물(설계서·변경 파일·리뷰 보고서)의
해시를 `_workspace/freeze.md`에 기록한다. 최종 검증(Phase 6) 때 해시를 다시 확인하고, 재작업 왕복(리뷰/QA 피드백)으로
의도적으로 바뀐 파일은 그 사유와 함께 해시를 갱신한다.

### Phase 3: 설계 (architect)

**실행 방식**: architect 단독 작업. 완료 시 리더와 specialist에게 SendMessage 통지.

### Phase 4: TDD 구현 (specialist)

**실행 방식**: specialist가 `_workspace/01_architect_design.md`의 "6. 테스트 대상 행동 목록"
항목마다 `tdd-progression-testing` 스킬의 red→green→refactor 사이클을 반복한다(`mattpocock-skills:tdd`는 좋은
테스트 판단의 참고 자료 — 충돌하면 프로젝트 규칙 우선, seam은 PLAN에서 확정한 것을 쓰고 다시 묻지 않는다). 설계 결함을
발견하면 architect에게 SendMessage로 재설계 요청(Phase 3로 되돌아간 것으로 간주, 리더가
TaskUpdate로 반영). 모든 항목이 green이 되면 ooxml-code-reviewer에게 리뷰 요청.

### Phase 5: 독립 코드 리뷰 (ooxml-code-reviewer)

**실행 방식**: reviewer가 diff + 설계 스펙을 specialist의 자체 설명보다 먼저 읽고 독립적으로
판단(에이전트 정의의 "컨텍스트 격리 원칙" 참고). 발견 사항을 specialist에게 SendMessage로
전달(파일:라인 + 실패 시나리오). specialist 수정 → 재리뷰. **최대 2회 왕복**, 그래도 이견이
남으면 reviewer가 리더에게 에스컬레이션(심각도 판단을 리더가 대신하거나 사용자에게 확인).
리뷰 통과 시 **리더에게** SendMessage 통지(qa에게 바로 넘기지 않는다).

### Phase 5-B: code-review 게이트 (리더 수행, 구조적 확장에서 매번 필수)

**적용 범위**: 구조적 확장에만 적용한다. **경량 경로(국소 버그 수정)에서는 `mattpocock-skills:code-review`를 실행하지 않고**
`ooxml-code-reviewer` 리뷰만 한다(2026-11-27 사용자 지정 — 전역 "매번 필수 게이트" 규칙의 이 프로젝트 예외).

**실행 방식**: 리더(메인 세션)가 `Skill`로 `mattpocock-skills:code-review`를 실행한다(내장 `/code-review` 아님).
세부 규칙은 전역 `~/.claude/CLAUDE.md` "매포콕 스킬 연결"을 따른다.
- 비교: `git diff <Phase 1에서 기록한 기준 커밋>` + `git ls-files --others --exclude-standard`의 새 파일. 작업 전부터
  있던 변경과 산출물(`output/` 등)은 제외한다. 커밋하지 않는다
- 명세: `docs/SPECS/`의 해당 SPEC(작은 변경은 `docs/IMPLEMENTATION_PLAN.md` 항목)
- 표준: `CLAUDE.md`의 OOXML·GUI·캐싱 함정 규칙, `ooxml-pitfalls` 스킬
- 서브에이전트 2개(Standards·Spec)는 `model: "opus"`
- 명세 불일치·문서화된 표준의 명백한 위반은 specialist에게 SendMessage로 수정 요청 → 해당 축 재확인(**최대 2회**,
  초과 시 사용자에게 보고). 코드 스멜 등 판단 사항은 최종 보고에만 적는다
- 통과하면 동결 해시를 갱신하고 regression-qa에게 SendMessage로 통지한다

### Phase 6: 회귀 검증 및 프로그레션 테스트 승격 (regression-qa)

**실행 방식**: qa가 `boundary-verification` 스킬로 경계면 교차 검증 + 전체 pytest 실행. 안정된
`test_missa_progression.py` 항목을 `test_missa_regression.py`의 `MASS_CASES`/테스트 클래스로
옮기고 원본에서 제거(졸업). 실패 발견 시 specialist에게 SendMessage로 재작업 요청(**최대 2회
재시도**, 초과 시 리더에게 에스컬레이션).

### Phase 7: 문서 동기화

**Phase 6(regression-qa)의 실행 여부·범위와 무관하게 항상 수행한다.** 사용자가 "회귀는
화답송 관련만", "regression-qa는 생략해도 된다"처럼 Phase 6을 축소·생략하라고 지시하는
경우가 실제로 있다 — 이는 *검증 범위*에 대한 지시이지 *문서 동기화를 건너뛰라는 지시가
아니다. 리더는 Phase 6을 축소/생략한 경우에도, 리뷰(Phase 5)가 통과하고 사용자가 기능을
승인한 시점에 Phase 7을 별도로 트리거해야 한다 — "QA 리포트 통과"라는 조건에 자동으로
걸려 넘어오는 부수효과로 취급하지 말고, 체크리스트 항목으로 명시적으로 확인한다.

1. `ppt-ooxml-specialist`(경량 경로면 리더 본인)가 `docs-sync` 스킬로
   `docs/SPECS/`·`docs/ARCHITECTURE.md`·`docs/IMPLEMENTATION_PLAN.md`(완료 체크)·(필요 시) `CLAUDE.md`를
   구현 결과와 정합하게 갱신(승인된 SPEC 범위를 넘는 차이는 사용자에게 보고)
2. 변경 이력 부록은 폐지됨 — 이력은 git 커밋이 대신한다
3. 사용자에게 최종 보고(Phase 8)하기 **직전에** "문서 동기화 완료"를 리더 스스로 체크리스트로
   재확인한다 — 커밋 여부를 묻는 시점에 문서 갱신이 빠져 있으면 이미 늦은 것이다

### Phase 8: 정리 및 보고

1. 지속형 에이전트를 실행했다면: 남은 에이전트에 종료를 알리고(SendMessage), 더 필요 없는 백그라운드 작업은 `TaskStop`으로 중지(팀 객체 정리 단계는 없다)
2. `_workspace/` 보존(중간 산출물 삭제하지 않음 — 사후 검증·감사 추적용)
3. 사용자에게 요약 보고: 무엇을 구현했는지, 리뷰에서 발견/수정된 사항, 회귀 테스트 결과,
   승격된 프로그레션 테스트 목록, 갱신된 문서 목록
4. **피드백 요청(하네스 진화 7-1)**: 보고 끝에 "결과·에이전트 구성·워크플로우에서 바꾸고 싶은 점이 있나요?"를
   한 번 묻는다(강요 금지). 피드백이 오면 `harness:harness` 스킬의 진화 절차(반영 대상 매핑 → 수정 → 변경 이력)로
   처리한다 — 에이전트·스킬을 직접 고치기 전에 그 스킬을 먼저 호출한다.
5. **커밋/푸시는 사용자가 명시적으로 요청할 때만** 수행한다(git 안전 정책, 이 하네스의 어떤
   에이전트도 자동으로 커밋하지 않는다)

## 데이터 흐름

```
[리더] → Phase1 triage → (경량) specialist→reviewer 순차 서브 호출
                        → (구조적) 이름 있는 Agent 4개 병렬 실행(지속형)
                                     │
                architect ──SendMessage/설계완료──> specialist
                                                        │
                                    (TDD 사이클: red→green→refactor 반복)
                                                        │
                                              SendMessage/리뷰요청
                                                        ↓
                                                    reviewer
                                                        │
                                    이견 시 SendMessage 왕복(최대 2회) ──┐
                                                        │              │
                                              SendMessage/리뷰통과      └→ specialist 재작업
                                                        ↓
                              [리더] code-review 게이트 (위반 시 specialist 재작업, 최대 2회)
                                                        ↓
                                                       qa
                                                        │
                                    실패 시 SendMessage 왕복(최대 2회) → specialist 재작업
                                                        ↓
                                          _workspace/03_qa_report.md (+ 승격 결과)
                                                        ↓
                                              [리더] docs-sync 확인 → 보고
```

## 에러 핸들링

| 상황 | 전략 |
|------|------|
| architect가 참조 PPT를 찾지 못함 | 추측 금지, 리더가 AskUserQuestion으로 사용자에게 재확인 |
| specialist가 테스트보다 구현을 먼저 씀(TDD 위반 발견) | 리더 또는 reviewer가 지적, 테스트를 먼저 쓰고 실패를 확인한 뒤 재작업 |
| specialist 구현이 기존 회귀(20260712/20260624/20260705)를 깨뜨림 | 롤백 후 원인 분석, 새 기능이 기존 동작을 희생해선 안 됨 |
| reviewer와 specialist가 심각도에 이견(2회 왕복 후에도) | 리더에게 에스컬레이션, 필요 시 사용자에게 판단 요청 |
| code-review 게이트가 2회 수정 후에도 위반 | 사용자에게 남은 지적을 보고하고 진행 여부 확인 |
| code-review 실행 불가(git 아님·플러그인 없음) | 건너뛰고 최종 보고에 "code-review 미실행(사유)"을 적는다. 통과로 보고하지 않는다 |
| qa 2회 재시도 후에도 실패 | 리더에게 에스컬레이션, 사용자에게 미해결 항목 명시하고 진행 여부 확인 |
| PowerPoint COM 사용 불가 환경 | COM 전용 검증만 "미검증(환경 제약)"으로 리포트, 실패로 취급하지 않음 |
| 에이전트 유휴/중단 | 리더가 SendMessage로 상태 확인 후 재지시. 응답이 없으면 같은 에이전트 타입을 새 이름으로 실행하고 필요한 맥락을 프롬프트로 넘긴다 |
| 사용량 한도 소진·인증 만료·권한 거부(다시 시도해도 같은 실패) | 재시도하지 않는다. 부분 산출물을 직접 열어 진행 정도를 확인하고, 누락 내용을 `_workspace/`에 파일로 기록해 사용자에게 보고(한도라면 해제 시각 포함). 리더는 확인한 사실만 대신 반영하고 에이전트의 판단은 추측해 채우지 않는다 |
| 사용자가 Phase 6(회귀 검증)의 범위를 축소하거나 생략하라고 지시 | Phase 7(문서 동기화)까지 생략된 것으로 오해하지 않는다 — Phase 6과 Phase 7은 독립적인 체크리스트 항목. 리뷰 통과 + 사용자 기능 승인 시점에 Phase 7을 별도로 트리거 |

## 테스트 시나리오

### 정상 흐름 (구조적 확장)
1. 사용자: "청년미사 지원 추가해줘, 참조 PPT는 청년미사/180726.pptx야"
2. Phase 1: 구조적 확장으로 판단, `_workspace/` 생성
3. Phase 2: 이름 있는 에이전트 4명 병렬 실행, 4개 작업 등록(의존관계 포함)
4. Phase 3: architect가 템플릿 조사 후 설계서 작성(테스트 대상 행동 목록 포함)
5. Phase 4: specialist가 행동 목록 항목마다 red→green→refactor 반복, 전부 green
6. Phase 5: reviewer가 diff를 독립적으로 리뷰, 사소한 지적 1건 → specialist 수정 → 재리뷰 통과
   - Phase 5-B: 리더가 code-review 게이트 실행, 명백한 위반 없음
7. Phase 6: qa가 경계면 검증 + 전체 pytest 통과 확인, 안정된 프로그레션 테스트 3건을 MASS_CASES로 승격
8. Phase 7: 문서 동기화 완료
9. Phase 8: 남은 에이전트 종료 안내·`_workspace/` 보존, 사용자에게 요약 보고(커밋은 하지 않음)

### 정상 흐름 (경량 경로)
1. 사용자: "제1독서 줄 수 계산에서 오프바이원 버그 고쳐줘"
2. Phase 1: 국소적 버그 수정으로 판단, 지속형 에이전트 미구성
3. ppt-ooxml-specialist를 서브 에이전트로 호출 — 버그를 재현하는 실패 테스트를 먼저 작성 후 수정
4. ooxml-code-reviewer를 서브 에이전트로 호출해 독립 리뷰
5. 리더가 boundary-verification 절차 직접 수행(또는 qa 1회 서브 호출) — 경량 경로는 code-review 게이트 없음
6. Phase 7: 문서 동기화(영향 있는 경우만)
7. 사용자에게 보고

### 정상 흐름 (리더 직접 경로)
1. 사용자: "JSON 만들 때 복음 끝 `<또는, …>` 안내문 떼어 내줘"
2. Phase 1: `missa_to_json.py`만 바뀌는 국소 수정 → 리더 직접 경로. 질문 선행 후 IMPLEMENTATION_PLAN 승인
3. 리더가 HTML 조각 기반 프로그레션 테스트를 먼저 쓰고 red 확인 → 구현 → green
4. 범용 리뷰 서브에이전트(opus)에 diff + PLAN만 넘겨 독립 리뷰
5. 실데이터 확인(기존 JSON과 비교, 해당 날짜 PPT 재생성) → 선택 회귀 → 전체 pytest 1회 → 승격
6. Phase 7: 문서 동기화(SPEC 한 줄 등) → 보고

### 에러 흐름
1. Phase 5에서 reviewer가 "specialist의 새 함수가 run 개수를 2개로 가정해 CLAUDE.md 함정을
   재발시킴" 발견
2. specialist에게 SendMessage로 파일:라인 + 재현 시나리오 전달
3. specialist 수정 → 재리뷰 통과 → 리더의 code-review 게이트 통과 → qa에게 통지
4. Phase 6에서 qa가 pytest 실행 중 기존 회귀 케이스(20260624) 실패 발견
5. specialist에게 SendMessage로 재작업 요청 → 수정 → 재검증 → 여전히 실패
6. 2회 재시도 소진 → qa가 리더에게 에스컬레이션
7. 리더가 사용자에게 "회귀 실패가 해결 안 됨, architect 재설계 필요할 수 있음"으로 보고하고
   계속 여부 확인

## 하네스 변경 이력 (필수)

이 스킬·다른 스킬·에이전트 정의·하네스 관련 CLAUDE.md·모델 설정을 바꿀 때마다 **같은 작업 단위에서**
`docs/missa_to_ppt-module-notes.md` 마지막 절 "하네스(mass-ppt-dev) 변경 이력" 표에 행(날짜|변경 내용|대상|사유)을
추가한다. 보고 직전 체크리스트로 재확인한다(순수 기능 구현은 대상 아님).
