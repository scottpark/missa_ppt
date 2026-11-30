# IMPLEMENTATION_PLAN — 현재 진행 작업

> 임시/단기 문서. 작업이 끝나면 내용을 비우고(또는 `archive/`로 이동) 다음 작업으로 교체한다.
> 이전 작업(화답송 악보 폐지·서식 보존, 2026-11-17~18)은 `archive/IMPLEMENTATION_PLAN_20261118_화답송.md`로 이동.

## 진행 중: 주님 성탄 대축일(12/25) 전례 선택 (2026-11-21)

명세: `SPECS/SPEC_성탄대축일.md`(승인). 설계: `ARCHITECTURE.md` §2.6(승인). 사용자가 PLAN 승인 절차를 생략하고 곧바로
자동 파이프라인 진행을 명시적으로 허용했다(2026-11-21). 커밋은 하지 않고 사용자에게 묻는다. 에이전트별 모델은 `mass-ppt-dev` 표를 따른다(harness v2 기준).

### 단계별 체크리스트
- [x] 1. 프로그레션 테스트 선작성(`tests/test_missa_progression.py`, 접두 `test_xmas_`) — red 확인
- [x] 2. `missa_to_json.py`: `LITURGY_SITE_LABEL`, `fetch_html(date_str, liturgy=None)`(목록 `a.missaList`에서 전례 상세 URL 탐색)
- [x] 3. `missa_gui.py`: `output_folder_key(..., liturgy=None)`, `_log_dir_for` 연동, `is_christmas_date()`, `_ask_liturgy_popup()`
- [x] 4. `missa_to_ppt.py`: `resolve_mass_flags`의 `is_christmas`·`copy_hymn_scores` 확장, `is_sunday_mass` 직접 호출부 플래그 치환,
      필수 악보 검증(2차봉헌 제외 규칙), `--전례` 인자·`parse_args` 반환값·`_run_gui_mode`/`main()` 배선·`get_json_data`/폴더 키 전달·재실행 커맨드
- [x] 5. 기존 테스트의 `parse_args` 언패킹·팝업 모킹 갱신(규칙 20), 12/25 아닌 날짜 회귀 불변 확인
- [x] 6. 독립 코드 리뷰 → 관련 테스트(선택 실행) → 전체 pytest 1회 → 프로그레션 승격 → 문서 동기화(README 운영자·module-notes·CLAUDE.md 필요 시)

### 추가 발견·수정 (2026-11-21, 성탄 템플릿 실출력 검증)
- 성탄 밤 템플릿으로 생성하니 독서·복음 본문 9장이 PowerPoint에서 빈 슬라이드로 읽힘 → 원인: `missa_reading_layout._orange_run/_white_run`의
  fill 삽입 위치(effectLst 앞 위반). `_set_rpr_fill`로 수정, `test_rprorder_*` 15개, CLAUDE.md 규칙 30·pitfalls 로그 추가.
- 템플릿 2종(성탄시기 폴더의 밤_20251224·낮 미사)은 `find_sections()` 전 구간 정상 인식(2차봉헌·삼종기도 없음).

### 테스트 대상 행동
1. `output_folder_key('20261225','adult','밤미사') == '20261225_밤미사'`, `liturgy=None`이면 기존 값(성인 `20261225`, 청년 `..._youth`) 불변.
2. `resolve_mass_flags('adult','20261225')`(금요일): copy_hymn_scores=True, include_2차봉헌=False, use_weekday_display=True, is_christmas=True.
3. `resolve_mass_flags('adult','20331225')`(일요일): copy_hymn_scores=True, include_2차봉헌=True, use_weekday_display=False.
4. 12/25 아닌 날짜(평일 20261224, 주일 20261220)와 청년 12/25의 플래그가 변경 전과 동일하고 is_christmas=False.
5. `fetch_html(date, liturgy)`가 고정 HTML 샘플(전례 목록 3개)에서 올바른 상세 URL을 요청한다(네트워크 모킹). 라벨이 없으면 전례명을 담은 오류.
6. `is_christmas_date('20261225')`는 True, 다른 날짜는 False.
7. `get_json_data(..., liturgy='낮미사')`가 `output/20261225_낮미사/`에 JSON을 저장하고 세 전례가 서로 덮어쓰지 않는다.
8. CLI: `--전례` 지정 시 해당 전례로 진행 / 12/25 성인 생략+비`--test` → `_ask_liturgy_popup` 호출 / `--test` 생략 → 오류 종료 / 12/25 아님·청년 → 무시+경고.
9. 필수 성가 번호·악보 검증: 12/25 평일은 4종(2차봉헌 불요), 일요일 12/25는 5종, 악보 복사 경로(copy_scores=True) 사용.
10. 전례 선택 팝업 취소 시 `_run_gui_mode`가 `sys.exit(0)`로 종료(PPT 미생성). 12/25 아니면 팝업 미호출.
11. 재실행 CLI 커맨드에 `--전례 {liturgy}`가 포함되고 liturgy 없으면 기존 문자열과 동일.
