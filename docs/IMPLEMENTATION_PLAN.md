# IMPLEMENTATION_PLAN — 현재 진행 작업

> 임시/단기 문서. 작업이 끝나면 내용을 비우고(또는 `archive/`로 이동) 다음 작업으로 교체한다.
> 이전 작업(복음 끝 안내문 제거, 2026-12-09)은 `archive/IMPLEMENTATION_PLAN_20261209_복음안내문.md`로 이동.

## 진행 중: PowerPoint 손상 검사 · 실행 로그 보존 · 실행 기록 OneDrive 보관 (2026-12-10)

- 명세: `SPECS/SPEC_실행기록_손상검사.md`(2026-12-10 승인), 구조: `ARCHITECTURE.md` §1.11(2026-12-10 승인).
  설계 근거·실측: `_workspace/feature_실행기록_손상검사/01_architect_design.md`(맨 위 리더 메모가 본문보다 우선).
- 경로: `mass-ppt-dev` 구조적 변경 파이프라인 — specialist TDD → ooxml-code-reviewer → 리더 code-review 게이트 →
  regression-qa → 문서 동기화. 사용자 지시(2026-12-10)로 **이 PLAN은 사용자 리뷰 없이 바로 구현까지 진행**한다. 커밋은 하지 않는다.
- 기준 커밋 `5f16860`(기록: `_workspace/feature_실행기록_손상검사/00_request.md`).
- 공통 주의: PowerPoint COM은 사용자 인스턴스를 건드리지 않는다(규칙 29). COM 테스트 전후 `tasklist`로 POWERPNT.EXE 확인.
  손상 표본은 `tmp_path`에서 합성하고 저장소에 손상 파일을 추가하지 않는다.

### 단계별 체크리스트 (수직 슬라이스, 각 단계 red → green → refactor)

- [x] 1. **정적 구조 검사 + 서명 비교(순수)** — 행동 P1~P8 (선행: 없음)
      결과(2026-12-10): `missa_sections`에 `slide_xml_parts`/`static_order_violations`/`slide_signature(s)`/`diff_signatures`/`check_pptx_integrity`/`IntegrityResult`. 프로그레션 12개 green.
      인수: 표시 순서로 슬라이드 번호를 매기고, 순서 위반은 `warnings`(판정 불변), XML 파싱 실패만 `corrupt`, 서명 비교가
      fill 소실·텍스트/도형 변화를 슬라이드 번호로 보고하고 run 병합은 무시한다.
- [x] 2. **PowerPoint 왕복 + `check_pptx_integrity` 조립** — P9~P12 (선행: 1)
      결과(2026-12-10): `ppt_com_verify.powerpoint_roundtrip`(helper 스레드, bytes 반환)·`roundtrip_supported`·예외 3종, `shutdown()` helper join, `_discard_app()` temp 문서 제외. 실 PowerPoint 포함 21개 green, 잔여 POWERPNT 없음.
      인수: `%TEMP%` 사본으로 Open→SaveCopyAs→Close, 10초 넘으면 `timeout`, COM 불가/설정 꺼짐이면 정적 검사 포함 `skipped`,
      손상 A 합성은 실제 PowerPoint로 `corrupt`+슬라이드 번호, 정상 결과는 `ok`·10초 이하, 우리 인스턴스만 정리·helper join.
- [x] 3. **main 배선(GUI·CLI)** — P13·P14 (선행: 2)
      결과(2026-12-10): main `[8.5] 손상 검사`(`_last_integrity`, 저장 직전 `_pending_output_path`), `_exit_if_integrity_corrupt`(CLI exit 1),
      `_run_gui_mode` 손상 → 오류 결과창. `_y2m_stub_all_mass_calls`에 검사 스텁 추가(규칙 20). 프로그레션 11개 + 관련 64개 green.
      인수: 결과 저장 직후 검사, 손상이면 결과 PPT 보존 + 결과창 오류("N번째 슬라이드 손상"/미특정), CLI exit 1.
      timeout/skipped는 완료 + 로그 한 줄. warnings는 결과 그대로 + 결과창·로그에 "구조 위반 경고" 줄.
- [x] 4. **실행 로그 세션(RunLog)** — P15~P18 (선행: 없음, 3과 병행 가능하나 같은 파일이라 순차)
      결과(2026-12-10): `missa_gui.RunLog`/`_TeeStream`/`_begin_run_log`/`_end_run`, `_run_with_progress_window(main, run_log=)`,
      `_show_result_window`의 로그 쓰기·`log_text` 인자 제거. 기존 `_run_gui_mode` 스텁 4곳 갱신(규칙 20). P18은 6단계에서. 7개 green.
      인수: 진행 창 직전 파일 생성, write마다 flush, 강제 종료에도 그때까지 남음, `[종료]` 줄, 실행당 로그 파일 1개.
- [x] 5. **진행 창 X 취소** — P19~P21 (선행: 4)
      결과(2026-12-10): `UserCancelled(BaseException)`·`RUN_CANCELLED`·`_arm_cancel`/`request_cancel`/`_check_cancel`(tee write·`_report_progress`),
      `_remove_partial_output`, 진행 창 `WM_DELETE_WINDOW` → askyesno. `_run_gui_mode` 취소 → `[종료] 사용자 중단`·미완성 삭제·결과창 없음. 7개 green.
      인수: 확인 후 '예'면 협조적 중단(`UserCancelled`가 `except Exception`에 안 잡힘), 미완성 결과 PPT 삭제, 결과창 없음, '아니오'면 계속.
- [x] 6. **실행 기록 OneDrive 보관** — P22~P26 (선행: 4)
      결과(2026-12-10): `archive_folder_name`/`_read_onedrive_accounts`/`pick_onedrive_id`/`onedrive_account_id`/`_computer_name`/`archive_run_folder`,
      `_end_run`이 종료 줄 → 미완성 삭제 → 보관 → `[보관]` 줄, 실패 시 결과창 경고 한 줄. 이 PC 실측 `wamoon@SCOTT-PC`. 14개 green.
      Tk 진행 창 테스트 3개는 새 프로세스에서 실행(같은 프로세스 Tk 반복 생성 간헐 실패 — HEAD에서도 재현).
      인수: `{루트}/{YYYY}/log/{출력폴더}_{ts}_{OneDrive아이디}@{컴퓨터}/`에 폴더 통째 복사(`~$*` 제외), ts는 로그 파일과 동일,
      실패는 경고만(결과 불변), 완료/오류/취소 모든 경로에서 로그 → 보관 순서.
- [x] 7. **회귀 맨 앞 테스트 R1** — 결과(2026-12-10): `--collect-only`로 `[sunday]`·`[weekday]`가 가장 먼저 수집됨 확인, 2 passed.
      실측 중 helper가 Quit까지 끝낸 뒤 결과를 돌려줘 시간 초과가 나던 것을 "사본 읽은 즉시 전달, 정리는 백그라운드"로 고침. — `test_00_powerpoint_integrity`를 `tests/test_missa_regression.py` 최상단(MASS_CASES 바로 아래)에
      함수 단위 parametrize로 추가. `corrupt`만 실패, warnings는 pytest 경고, COM 불가면 skip (선행: 2)
- [x] 8. 독립 코드 리뷰(ooxml-code-reviewer, 최대 2회 왕복) (선행: 1~7) — 결과: 1차 수정 필요(중요 1: 일시적 COM 오류를 손상 판정) → 반영 → 2차 통과. `_workspace/…/02b_review_report.md`
- [x] 9. code-review 게이트(`mattpocock-skills:code-review`, 기준 `git diff 5f16860` + 새 파일, 최대 2회 수정) (선행: 8) — 결과: 1회 수정(미특정 보고 SPEC 복귀, 규칙 19·20) 후 통과. `02c_code_review_gate.md`
- [x] 10. 회귀 검증(regression-qa): 경계면 검증, 관련 선택 실행 → 전체 `pytest tests/` 1회, 프로그레션 → 회귀 승격 (선행: 9) — 결과: 경계면 4건 통과, 선택 실행 82 passed. **전체 pytest는 사용자 지시로 생략(2026-12-10).** 승격: `tests/test_missa_integrity_runlog.py`
- [x] 11. 실측 확인(리더): 20260712 GUI 아닌 경로로 생성 + 검사 시간, 손상 A 합성 판정 결과를 보고에 포함 (선행: 10) — 결과(2026-12-10): CLI 생성 32.7초 중 8.5단계 검사 2.2초 통과, 단독 검사(PowerPoint 미실행) 4.8초 ok, 손상 A·B 합성(슬라이드 42) 각각 5.9·5.8초에 `corrupt [42]`
- [x] 12. 문서 동기화: SPEC·ARCHITECTURE·`SPEC_공통_실행환경.md` §1.3(로그)·§1.9(복사), 운영자 안내서 2종(자동 보관·X 중단),
      `CLAUDE.md` 함정 규칙 추가 후보(OneDrive 경로를 PowerPoint가 클라우드 문서로 엶, helper 참조가 남아 좀비 PowerPoint,
      python-pptx 파트 이름 재번호), `ooxml-pitfalls-log.md` 규칙 30 서술 정정, PRD 우선순위 '완료' (선행: 11)
      결과(2026-12-10, docs-sync): SPEC 상태 '구현 완료' + §6 구현 확정 세부 규칙(CLI exit 1, 읽을 수 없는 파일, 일시 COM 오류 재시도→skipped,
      미특정+경고 줄, 로그 생성 실패 경고, 로그 끝 줄 순서, 중단 지연, 작업표시줄 표시). ARCHITECTURE §1.11 구현 반영(bytes 반환·백그라운드 정리·
      Quit 조건·keepalive·예외 분류·의존 방향 sections→ppt_com_verify/gui 지연 import·출력 폴더 예외) + §1.9 함수 목록 + §2.6 교차 참조.
      `SPEC_공통_실행환경.md` §1.3·§1.8·§1.9, 운영자 안내서 2종('중단하기 · 손상 검사' 절, 자동 보관 위치, 부록 D), CLAUDE.md 규칙 32~34 +
      모듈 요약·tests 목록, `ooxml-pitfalls-log.md` 규칙 30 정정 + 새 절 3개, module-notes 4개 모듈 절, PRD '완료'.
      heredoc 백슬래시 축소는 OOXML 함정·하네스 구조 변경이 아니라 기록하지 않음(필요하면 harness 스킬로 specialist 에이전트 지침에 반영).

### 테스트 대상 행동 (seam 확정 — 구현 중 다시 묻지 않는다)

seam: [P]=순수/파일 I/O, [C]=PowerPoint COM(없으면 skip), [G]=Tk(헤드리스 가능 범위). 프로그레션 테스트는
`tests/test_missa_progression.py`. 표의 상세는 설계서 §6과 같고, 아래는 사용자 결정(2026-12-10)에 따라 바뀐 부분만 다시 적는다.

| # | 행동 | seam |
|---|---|---|
| P1 | 슬라이드 XML 파트를 zip 이름이 아닌 표시 순서로 돌려준다 | P |
| P2 | 정상 생성 PPT의 정적 검사: 위반 0 | P |
| P3 | rPr fill이 effectLst 뒤(손상 A 합성) → 그 슬라이드 번호의 **경고**, status는 정적 단계만으로 `corrupt`가 되지 않음 | P |
| P4 | `<a:p>` endParaRPr 뒤 run(손상 B 합성) → 그 슬라이드 번호의 **경고** | P |
| P5 | 슬라이드 XML 비정형 → `corrupt` + 번호, roundtrip 호출 0 | P |
| P6~P8 | 서명 비교: run 병합 무시 / fill 소실 감지 / 텍스트·도형 수 변화 감지, 슬라이드 수 다르면 미특정 | P |
| P9 | 조립: roundtrip 예외 → `corrupt`(미특정), 시간 초과 → `timeout`, COM 불가·설정 꺼짐 → `skipped`(정적 검사도 실행 안 함) | P |
| P10 | 정상 결과 PPT 실제 검사 → `ok`, 10초 이하 | C |
| P11 | 손상 A 합성 실제 검사 → `corrupt`, 슬라이드 번호 일치(서명 비교로) + 같은 번호의 경고 | C |
| P12 | 우리 인스턴스만 정리, temp 문서는 사용자 문서로 안 셈, shutdown이 helper join | C+P |
| P13 | main: 손상 → 결과 PPT 보존·상태 기록·로그 문구, warnings → 결과 불변 + 경고 줄 | P |
| P14 | CLI: corrupt → exit 1, timeout/skipped/warnings만 → exit 0 + 로그 한 줄 | P |
| P15~P18 | RunLog: 즉시 생성·flush / 강제 종료 내성(subprocess kill) / `[종료]` 줄·파일 1개 / ts 공유 | P |
| P19~P21 | 취소: BaseException 전파·1회만 / 미완성 결과만 삭제 / X → 확인 → 취소·계속 | P, G |
| P22~P26 | 보관: 폴더 이름 정규화 / OneDrive 아이디 규칙 / 통째 복사·`~$` 제외·두 번이면 2개 / 실패는 경고만 / 모든 종료 경로에서 로그→보관 | P |
| R1 | 회귀 맨 앞: MASS_CASES 결과 → `corrupt` 아님, 실패 메시지에 케이스 id·슬라이드 번호, COM 불가 skip | C |
