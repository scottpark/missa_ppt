# 모듈별 구현 상세 노트

`CLAUDE.md`의 "프로젝트 구조"는 각 모듈을 한 줄로만 소개한다. 이 문서는 그중 설계 이유·
과거 변경 경위·비직관적인 내부 동작까지 알아야 안전하게 손댈 수 있는 모듈들의 상세를
모아둔다. 새 모듈 노트를 추가할 때는 이 파일에 새 절을 만들고, `CLAUDE.md`의 해당 모듈
한 줄 설명 끝에 "(상세: 이 문서)" 포인터만 남긴다.

---

## `missa_to_ppt.py` — 진입점

CLI 인자 파싱(`parse_args`)·파일 탐색(`find_files`)·JSON 로드(`get_json_data`)·`main()`/
`__main__` 흐름만 담당한다. 실제 처리 로직은 `missa_ooxml_utils`/`missa_gui`/
`missa_reading_layout`/`missa_sections`/`missa_content_updaters` 5개 모듈에 있고, 이
파일은 이들을 조합해 호출한다(2026-09 모듈 분리 리팩토링, 순수 이동·동작 무변경).

`if __name__ == '__main__':`은 `_dispatch_cli_or_gui()`(2026-09-26) 하나만 부른다 — 미사
유형 선택 팝업은 삭제됐고, `--미사유형`(기본 '성인', '어린이'는 미지원 안내 후 종료) CLI
플래그로만 정해진다. date가 있으면 `main()`(CLI), 없으면 `_run_gui_mode()`(GUI 입력 흐름,
성인은 최초 1회 'PPT 문서' 폴더 선택 `get_adult_ppt_folder(True)`; PowerPoint 백그라운드 실행 안내는
진행 창 첫머리 5초 라벨)로 간다. `_build_arg_parser()`가 인자 정의를 `parse_args()`와 공유한다(상세는
`docs/ARCHITECTURE.md` §1).

**성탄 대축일(2026-11-21)**: 성인 + 12/25일 때만 `liturgy`(밤미사/새벽미사/낮미사)를 `parse_args`(`--전례`, 반환 7-튜플)·`_run_gui_mode`
(날짜 확정 직후 `_ask_liturgy_popup`)·`main()`·`get_json_data`·`find_files`·`output_folder_key(..., liturgy)`로 전달한다. `resolve_mass_flags`는
`is_christmas`를 추가하고 `copy_hymn_scores`만 확장한다(상세 `ARCHITECTURE.md` §2.6, 명세 `SPECS/SPEC_성탄대축일.md`).
필수 악보 검증은 `_missing_score_labels`(2차봉헌 불요 시 제외). `missa_to_json.fetch_html(date, liturgy)`가 목록 `a.missaList`에서 전례 상세 URL을 찾는다.

**실행 기록·손상 검사(2026-12-10, `SPECS/SPEC_실행기록_손상검사.md`, ARCHITECTURE §1.11)**:
- `main()`: 시작할 때 `_last_integrity`·`_pending_output_path`·`_last_output_path`를 비운다. `prs.save()` 직전에 `_pending_output_path`를 남기고,
  검증 뒤 `[8.5] 손상 검사`(`check_pptx_integrity` → `_last_integrity`, `integrity_log_lines`)를 한다. `_last_output_path`는 마지막 print 뒤에 설정한다(취소 지점 회피).
- CLI: `_dispatch_cli_or_gui`가 `main()` 뒤 `_exit_if_integrity_corrupt()`로 손상이면 exit 1.
- `_run_gui_mode`: `_begin_run_log` → `_run_with_progress_window(main, run_log=)` → 취소(`RUN_CANCELLED`)/오류/손상/완료 분기 → `_end_run`(종료 줄·
  미완성 삭제·보관) → 결과창. 로그가 없거나 보관이 실패하면 결과창에 경고 한 줄을 붙인다.

## `missa_ooxml_utils.py` — OOXML 저수준 프리미티브

슬라이드/도형 복사·rId 매핑·배경 상속·텍스트런 조작. 프로젝트 내부 의존성이 없는 leaf
모듈. `HYMN_TYPES`도 여기 위치(entry↔content_updaters 순환 임포트 방지).

## `missa_gui.py` — Tkinter 팝업 + 설정/OneDrive 오케스트레이션

Tkinter 팝업 전부 + `is_sunday_mass`/config.json 로드·저장/`get_onedrive_hymn_folder`.
이 함수들은 GUI 팝업과 진입점 양쪽에서 호출되어 entry에 두면 순환 임포트가 생기므로 gui
모듈에 흡수했다(entry→gui 단방향). `OUTPUT_ROOT`도 entry·gui 양쪽에서 쓰여 여기 위치.

**2026-09-26**: 미사 유형 선택 팝업(`_ask_mass_type_popup`)과 `config.json`의
`last_mass_type`은 삭제됐다(미사 유형은 이제 CLI `--미사유형`으로만 온다).
`_on_check_update(parent)`(그 팝업의 클로저였던 업데이트 확인 로직)는 독립 함수로 남아
`_ask_combined_input_popup()`의 확인 버튼 아래 새 행(`_get_app_version()`이 읽은 버전
텍스트 + `tk.Label(cursor='hand2')` 링크)에 재배선됐다.

**2026-10-18 (OneDrive 폴더 구조 개편)**: OneDrive 접근은 로컬 동기화 폴더 전용으로 단순화됐다. Graph 로그인 폴백·원격
파일 브라우저(`_ask_onedrive_file_browser_popup`)·재귀 프리페치·다운로드 캐시(`onedrive_cache/`)·`ensure_onedrive_login`·
Graph 미러링(`_mirror_onedrive_folder`/`_resolve_onedrive_folder`)과 그 K1/K2/L1/L2 계열 로직은 모두 삭제됐다. 대신
루트 3종 관리(`get_root`/`ensure_ppt_roots`/`_ROOTS`), 경로 규칙(`ppt_subdir`), 성가 검색(`find_youth_hymn_file`), 찾아보기 시작
폴더·행별 기억(`browse_initial_dir`/`remember_browse_dir`), 결과 복사(`result_copy_dir` 등)가 한 절에 모여 있다. 상세는
`ARCHITECTURE.md` §3.3~3.5, 명세는 `SPECS/SPEC_OneDrive_폴더구조_개편.md`. 과거 설계 메모(2026-09-27 K/L 그룹)는 git 이력에 있다.

**2026-12-10 (실행 기록·진행 창 중단, ARCHITECTURE §1.11)**:
- 실행 로그: `RunLog`(처리 시작 때 파일 생성, write마다 flush, `finish`/`append_line`, ts 보유), `_TeeStream`(진행 창 stdout/stderr → 버퍼+파일),
  `_begin_run_log`/`_end_run`. `_show_result_window`는 더 이상 로그 파일을 쓰지 않는다(`log_text` 인자 제거).
- 중단: `UserCancelled(BaseException)`, `RUN_CANCELLED`, `_arm_cancel`/`request_cancel`/`_check_cancel`(worker 스레드에서 한 번만),
  `_remove_partial_output`. 진행 창 X → askyesno.
- OneDrive 보관: `archive_folder_name`/`_read_onedrive_accounts`(winreg)/`pick_onedrive_id`(순수)/`onedrive_account_id`/`_computer_name`/`archive_run_folder`.
- 상태 변수: `_last_integrity`, `_pending_output_path`.

## `missa_reading_layout.py` — 독서·복음 레이아웃 엔진

절 파싱(`parse_into_verse_units`)부터, PowerPoint COM 줄 실측으로 슬라이드마다 정확히
9줄을 채우는 슬라이드 단위 분배(`replace_reading_slides` — COM 불가 시 Pillow word-wrap 폴백),
종료 텍스트 병합까지 독서/복음 처리 파이프라인 전체.

## `missa_sections.py` — 섹션 탐색·검증

`find_sections`(섹션 탐색), `validate`/`validate_pptx_structure`/
`strip_ppt2007_incompatible`(검증).

**PowerPoint 손상 검사(2026-12-10)**: `check_pptx_integrity(path, timeout_s=10, roundtrip=None, com_status=None) -> IntegrityResult`는
정적 순서 검사(경고만) → PowerPoint 왕복(`ppt_com_verify.powerpoint_roundtrip`) → 슬라이드 서명 비교 순서로 돈다. 보조 함수는
`slide_xml_parts`(sldIdLst 순서), `static_order_violations`, `slide_signature(s)`/`diff_signatures`, `PptxMalformed`, 문구 함수
`integrity_error_message`/`integrity_warning_lines`/`integrity_log_lines`다. COM 가능 여부(`_integrity_com_status`)는 `missa_gui._com_verification_enabled`를
지연 import한다(sections → gui, 순환 없음).

## `missa_content_updaters.py` — 섹션별 콘텐츠 갱신

화답송·성가·입당송·복음환호송·영성체송·시작기도문·미사후기도 등 섹션별 콘텐츠 갱신
(`update_*`/`replace_*` 함수들). 청년미사 성가 5종×4출처 통합은 `replace_성가_youth()`/
`resolve_youth_hymn_pptx()`가 담당(청년미사 §참고).

**화답송 절 묶음·높이 조정(2026-12-11, SPEC_성인미사 §2.4, 성인·청년 공통)**: `update_화답송`은 첫 줄 이후 `○`로 시작하지
않는 줄을 앞 절에 이어 붙인다(이어지는 줄·따로 떨어진 ◎ 줄이 단독 슬라이드가 되지 않게). `_adjust_fit_if_needed`는 침범 시
단락마다 자기 템플릿 줄간격에서 0.1씩 내려 들어가는 가장 큰 값을 고르고(하한 1.0), 그래도 넘치면 글자를 1pt씩 줄인다.
판정은 `_fit_bottom_emu`(COM 실측 `_measure_fit_bottom_emu` → 없으면 `_FIT_HEIGHT_SAFETY_MARGIN` 추정). COM 하단 실측은
화답송 넘침 보정과 함께 `_measure_shape_bottom_emu(prs, slide, shape, label)` 한 곳에 있다. 제목 첫 콤마 규칙은
`missa_to_json.parse_section`이 화답송에만 적용한다. 첫 `○` 이전의 `또는` 줄과 대체 후렴 줄은 버린다(첫 후렴만 — 부활 시기
`또는 ◎ 알렐루야.`도 포함). 글자 축소는 화답송(`_fit_화답송_verse_to_slide`)·복음환호송(`_adjust_fit_if_needed`) 모두 ○ 단락의 run을
`_set_para_all_run_size_pt`로 같은 크기로 맞춰 줄이고 ◎ 단락은 두며, ○ 단락이 없는 입당송·영성체송만 전 run을 줄인다.

## `missa_psalm_score_image.py` — 화답송 악보 이미지 변환

화답송 악보 원본 이미지(PNG/JPG) → 슬라이드 변환. 순수 함수 묶음,
`missa_to_ppt.py`를 import하지 않는 단방향 의존. 진입점 `render_화답송_score_slide()`.
고정 템플릿 자산은 `assets/화답송_악보_template.pptx`(`tools/build_화답송_template.py`로
생성). **2026-11-17부터 성인미사 파이프라인에서는 호출되지 않는다**(화답송 악보 폐지, 텍스트 전용). 청년 성가 PDF 모듈이 이 모듈의 이미지 유틸을 import하므로 코드·자산은 보존.

## `missa_youth_gospel.py` — 청년미사 영문 복음/독서 조회

universalis.com에서 날짜별 **미사 전 섹션**(First reading·Responsorial Psalm·Second
reading·Gospel Acclamation·Gospel)을 조회해 JSON으로 반환. `fetch_gospel_html`(리다이렉트
차단 — 3xx면 `GospelFetchError`, 과거 날짜가 조용히 오늘자로 리다이렉트되는 함정 차단),
`parse_mass`(stdlib `html.parser`, 섹션 마커=`align="left"` th/참조=그 뒤 첫
`align="right"` th, 영어 키만 사용·한글 키 없음, Psalm은 reference만, Gospel
Acclamation의 "Or:" 대체 환호송은 `"or"` 중첩), `get_youth_mass`(기본 출력 파일명
`missa_en_YYYYMMDD.json`, 한글 미사 `missa_YYYYMMDD.json`과 구분). `parse_gospel`/
`get_youth_gospel`(Gospel 섹션만, 한글 키 `"복음"`)은 하위호환 래퍼로 유지.
`missa_to_ppt.py`의 `main()`이 `mass_type == 'youth'`일 때 `get_youth_mass(content_
date_str)`를 호출하고 `merge_youth_gospel_content()`로 기존 `json_data`와 병합한다.

## `missa_youth_hymn_pdf.py` — PDF 성가집 → 성가 슬라이드 PPT

PDF 성가집(나주노=스캔 이미지 / 야훼 이레=텍스트 레이어) → 성가 슬라이드 PPT 생성.

파이프라인: 번호 조회 → 이미지 오선 밴드 탐지(`detect_system_bands`, 콘텐츠폭 기준
row_fill>0.40) → `_group_content_bbox`(그룹 **행 범위 안의 잉크 열**만으로 좌우 경계를
잡는 per-group 크롭 — 전역 `detect_content_bounds`를 쓰면 그 그룹과 무관한 다른 줄이
폭을 오염시킨다, 상세: `docs/ooxml-pitfalls-log.md` "이미지에서 여러 그룹을 크롭할 때"
절) → `pack_systems`(동적 min-slide 균형 패킹: 같은 배율로 최대 3개 시스템까지 겹침 없이
들어가고 그것이 실제로 슬라이드 수를 줄이거나 균형을 개선할 때만 3개씩 묶는다) → 저작권
크롭(`resolve_copyright_crop`, 꼬리 마침표를 잉크런 분석으로 제거하는
`_trim_trailing_period_px`, 배치 높이는 288032×0.9=259229 EMU로 전곡 고정·폭은 곡별
크롭 종횡비 유지) → 헤더 run 조립(`build_header_runs`, 출처 표시명만 `SOURCE_DISPLAY`로
치환 — "야훼 이레"→"야훼이레"; 제목이 헤더 폭을 넘치면 `_autosize_header`가 자간 spc→0 →
그래도 넘치면 제목 run만 폰트 축소, 궁서 `batang.ttc` index 2 Pillow 측정) →
`duplicate_slide` 복제 조립(`build_hymn_pptx`).

고정 템플릿 자산 `assets/청년미사_성가_template.pptx`(`tools/build_청년미사_template.py`로
생성), 나주노 저작권 크롭 좌표는 `assets/나주노_copyright_bbox_cache.json`(개발자 PC에서
Tesseract OCR 1회 생성 — 재생성 툴 `tools/build_나주노_copyright_cache.py`, 개발 전용;
런타임·exe는 캐시만 읽고 Tesseract를 호출하지 않는다; 도구가 만드는 값은 초안일 뿐이며
447 항목처럼 손제작 샘플과 대조해 사람이 손으로 확정한 값이 있을 수 있으므로, 도구를
재실행하면 그 hand-tuned 값이 도구 기본값으로 덮인다).

`missa_content_updaters.py`의 `resolve_youth_hymn_pptx()`가 나주노/야훼 이레 캐시-미스
경로에서 이 모듈을 호출해 새 성가 PPT를 만든다(2026-09-27부터: OneDrive/로컬 캐시 어디서도
곡을 못 찾았을 때만).

## `missa_updater.py` — GitHub 기반 자동 업데이트

배포 형태를 PyInstaller exe에서 "Python 인터프리터 + run_missa.bat 런처"로 전환하면서
(청년미사), `.py` 파일 교체만으로 즉시 최신화가 가능해졌다. git CLI 대신 GitHub REST API
+ 브랜치 zip 아카이브 다운로드만으로 구현한다(저장소가 public이라 인증 불필요).

`apply_update()`는 화이트리스트(`_UPDATE_FILE_GLOBS = ["*.py", "*.spec", "VERSION"]`,
`_UPDATE_DIRS = ["assets"]`)에 해당하는 파일/폴더만 설치 위치에 덮어쓴다 — `config.json`/
`output/`/`reference/`/`cache/`/`.git/` 등 로컬 전용 상태는 자동으로 보존된다. `VERSION`은
2026-10-01부터 화이트리스트에 포함돼(이전엔 `.py`/`.spec`만) 업데이트 후 화면에 표시되는
버전 번호도 함께 동기화된다. 2026-10-05부터 운영자 안내서도 갱신한다: `_UPDATE_README_GLOB = "docs/README_*_운영자.md"`
(저장소에서는 `docs/` 아래, 설치 폴더에서는 최상위)를 **설치 폴더에 같은 이름의 파일이 이미 있을 때만** 덮어쓴다(성인 설치에 청년
안내서가 생기지 않게). `.bat`은 화이트리스트가 아니다 — 줄바꿈(CRLF) 보장은 배포 zip 빌더가 맡는다.

## `ppt_com_verify.py` — PowerPoint COM 실측 검증

Pillow 추정 줄 수를 실제 PowerPoint COM 자동화로 검증. `Application.Visible=True`는
변경 금지 제약(버전 호환성) — 프레임 창이 visible해지지만 포커스는 가져가지 않는다(실측
확인, 상세: `docs/ooxml-pitfalls-log.md` "PowerPoint Application.Visible=True" 절).

**손상 검사 왕복(2026-12-10)**: `powerpoint_roundtrip(src, timeout_s) -> bytes`. helper 스레드(`_roundtrip_in_thread`)가 %TEMP% 사본을
Open→SaveCopyAs하고 사본 bytes를 즉시 넘긴다. 정리는 백그라운드에서 한다. `roundtrip_supported()`(PowerPoint를 띄우지 않는 사전 확인),
예외 `ComRoundtripUnavailable`/`Failed`/`Timeout`, 일시 COM 오류 판정 `_is_transient_com_error`(1회 재시도)를 둔다.
`shutdown()`은 `_inflight_threads`를 최대 30초 기다린다. `_discard_app()`은 `INTEGRITY_TEMP_PREFIX` 문서를 사용자 문서로 세지 않는다.

## 저장소 구조 (2026-10-01 정리)

- `tests/` — 테스트 파일 전부(런타임 .py 13개는 `_SCRIPT_DIR` 상대경로 의존 때문에 루트에
  그대로 둔다).
- `conftest.py`(저장소 루트) — `tests/`에서 루트의 `missa_gui` 등을 import할 수 있도록
  `sys.path`에 루트를 추가.
- `dist/` — `tools/build_dist_zip.py`의 산출물(`missa_ppt_성인미사.zip`/`missa_ppt_청년미사.zip`) 보관 폴더(과거 exe
  산출물은 폐기). 전부
  재생성 가능한 빌드 결과물이라 git에서 제외(`.gitignore`).
- `output/YYYYMMDD[_youth]/` — 미사별 작업 디렉터리(`OUTPUT_ROOT`, `missa_gui.py`).
  입력/출력 산출물이라 매번 커밋하지 않으며, 회귀 테스트 픽스처 3개(`20260624` 평일·
  `20260705` 성수축복·`20260712` 주일)의 **입력 파일**(참조 템플릿·JSON·화답송 악보·시작기도)만 git으로
  추적한다. 결과 PPT와 `log/`는 추적하지 않으며(2026-10-04), 테스트는 입력만 임시 폴더로 복사해 결과를 거기에
  생성한다(`tests/_gen_helper.py`, 프로세스당 날짜별 1회 캐시) — 저장소 `output/`은 테스트가 덮어쓰지 않는다.
- `docs/` — `PRD.md`·`SPECS/`·`ARCHITECTURE.md`·`IMPLEMENTATION_PLAN.md`(2026-10-06 이후 4단계 문서 체계),
  `archive/`(과거 버전 원문·`legacy-2026-10-06/`), `ooxml-pitfalls-log.md`(OOXML 함정
  규칙의 상세 본문+발견 경위), 이 문서(모듈별 구현 상세 + 하네스 변경 이력).

## 하네스(mass-ppt-dev) 변경 이력

`CLAUDE.md` "하네스: missa_ppt 개발" 절이 참조하는 에이전트/스킬 구성 자체의 변경 이력.
순수 기능 구현(새 미사 유형 지원 등)은 이 표의 대상이 아니다 — 에이전트/스킬 구성이
바뀐 경우만 기록한다.

| 날짜 | 변경 내용 | 대상 | 사유 |
|------|----------|------|------|
| 2026-08-25 | 초기 구성 (에이전트 3명 + 오케스트레이터 1개 + 스킬 4개) | 전체 | 청년미사·어린이미사·타 성당 확장을 앞두고 설계/구현/검증 역할 분리 필요 |
| 2026-08-25 | TDD 도입(`tdd-progression-testing` 스킬 신설, `test_missa_progression.py`↔`test_missa_regression.py` 분리, regression-qa에 승격 절차 추가) + 독립 코드 리뷰 단계 추가(`ooxml-code-reviewer` 에이전트 신설, specialist→reviewer→qa 파이프라인으로 확장) | 에이전트 4명, 스킬 5개 | 프로그레션(신규 동작 명세)과 회귀(기존 동작 보호) 테스트의 목적이 다름을 명확히 분리하고, 구현자 본인이 못 보는 사각지대를 잡을 독립 리뷰 단계 필요 |
| 2026-08-30 | 하네스 첫 실제 기능(화답송 이미지 지원) 완료 후 harness Phase 6(with-skill vs without-skill 비교, `_workspace/04_phase6_validation_report.md`) 실시 → 결과 반영: (1) `ooxml-code-reviewer`에 "검증 우선순위 0"(스펙 자체가 원본 자료와 일치하는지 독립 재검증, 스펙에서 복사된 기대값 신뢰 금지) 추가, (2) `mass-template-architect`에 "실측 검증"의 정의를 통계적 타당성이 아니라 개별 판단 지점의 직접 확인으로 명시, (3) `ooxml-pitfalls`에 "완성 XML 통째 추가"가 append/순서 함정을 구조적으로 피하는 대안이라는 항목과 `validate_pptx_structure()`가 요소 순서를 검사하지 않는다는 주의사항 추가 | ooxml-code-reviewer.md, mass-template-architect.md, ooxml-pitfalls/SKILL.md | with-skill(독립 리뷰 4라운드)조차 1라운드에서 설계 스펙 자체의 오류(바라인 오검출)를 못 잡고 실사용자 육안 검수로 뒤늦게 발견됨 — "스펙과 일치하는가"만 보는 리뷰로는 부족하고 원본 자료 재검증이 필요함을 실측으로 확인. without-skill 베이스라인은 독립 검증 부재로 같은 종류의 결함(3세트 중 2세트가 실제로는 마디 경계 아님)을 "정확함"으로 자체 오판·보고 |
| 2026-10-06 | (1) 글로벌 `~/.claude/CLAUDE.md`에 4단계 문서 체계(PRD·SPECS·ARCHITECTURE·IMPLEMENTATION_PLAN)·요구사항 변경 승인 절차·Sonnet 기본 규칙 추가. (2) `mass-ppt-dev`에 "Phase A 문서 승인 게이트" 신설(PRD/SPEC→ARCHITECTURE→IMPLEMENTATION_PLAN 각 사용자 승인, PLAN 승인 후 구현·리뷰·검증·문서동기화는 자동 연속, 소규모 변경은 체크리스트 경량 경로), 서브에이전트 모델 `opus`→`sonnet`. (3) `docs-sync`를 새 문서 체계 기준으로 재작성(변경 이력 부록 폐지, git 이력 대체). (4) 에이전트 `mass-template-architect`·`ooxml-code-reviewer`에 `model: sonnet` 추가, `ppt-ooxml-specialist`·`boundary-verification`·`mass-template-analysis`의 옛 문서 경로 갱신. (5) 기존 요구사항·구현 계획을 `docs/PRD.md`·`SPECS/`·`ARCHITECTURE.md`·`IMPLEMENTATION_PLAN.md`로 이관(원문은 `docs/archive/legacy-2026-10-06/`), 프로젝트 `CLAUDE.md` 갱신 | `~/.claude/CLAUDE.md`, mass-ppt-dev·docs-sync 스킬, 에이전트 4종, 프로젝트 CLAUDE.md, docs/ | 요구사항 변경 시 문서 선행·단계별 승인으로 범위 확장과 재작업 방지, 어린이미사 도입에 앞서 문서 체계 정비, 기본 모델 Sonnet 통일 |
| 2026-10-06 | `harness:harness` 스킬 절차(Phase 0 감사·7-2 피드백→대상 매핑·7-3 이력·7-5 유지보수)로 같은 날 앞선 변경을 **소급 점검**. 감사: 에이전트 4·스킬 6이 CLAUDE.md 구성과 일치(drift 없음), 잔존 `opus` 지정 없음. 매핑: ①문서 체계·승인 게이트→`mass-ppt-dev`(워크플로우)·`docs-sync`(스킬)·글로벌/프로젝트 CLAUDE.md ②Sonnet 기본→에이전트 4종 frontmatter·스킬 내 서브에이전트 호출 ③이력 기록 의무→프로젝트 CLAUDE.md·mass-ppt-dev·docs-sync. 보완: (a) 글로벌 `~/.claude/CLAUDE.md`에 "하네스 요청은 `harness:harness` 스킬 선호출" 규칙 추가, (b) `mass-ppt-dev` Phase 8에 피드백 요청 단계(진화 7-1) 추가. **편차 기록**: 스킬 기본값은 모든 에이전트 `model: "opus"`이나 사용자 지시(Sonnet 기본)를 따름; 변경 이력 위치는 스킬 기본(CLAUDE.md 표)과 달리 이 문서 표(사용자 지정) | 글로벌 CLAUDE.md, mass-ppt-dev/SKILL.md | 같은 날 앞선 하네스 변경을 harness 스킬 없이 직접 수정해 감사·매핑·이력 절차가 누락됨(사용자 지적) — 원인: 요청 문구("하네스 개선")에 스킬을 호출하지 않고 파일 직접 수정으로 처리, 스킬 선호출 규칙이 없었음 |
| 2026-10-06 | `harness:harness` 스킬 절차(Phase 0 감사→7-5 유지보수)로 하네스 플러그인(`~/.claude/plugins/cache/harness-marketplace/harness/1.2.0`)의 에이전트 모델 기본값을 `opus`→`sonnet`으로 변경(SKILL.md 모델 설정·체크리스트, references/agent-design-patterns.md·orchestrator-template.md). 프로젝트 에이전트 4종·`mass-ppt-dev`는 이미 sonnet이라 변경 없음(감사 확인). 앞선 행의 "스킬 기본값과 편차" 중 모델 편차는 해소됨. 주의: 플러그인 캐시 수정이라 플러그인 업데이트 시 덮어써질 수 있어 글로벌 `~/.claude/CLAUDE.md`의 Sonnet 규칙을 유지(이중 안전장치) | 하네스 플러그인 1.2.0 | 사용자 요청: 하네스에서 모든 에이전트를 Opus로 설정하는 것을 Sonnet으로 변경 |
| 2026-10-18 | `harness:harness` 스킬 절차(Phase 0 감사→7-5)로 **"질문 선행" 단계 도입**: 새 기능/변경 요구 시 ①옵션(권장안 첫 번째) 포함 열린 질문(AskUserQuestion)→②답변→③답변 반영한 요구사항·SPEC 작성(확정 결정 기록, 열린 질문 잔존 금지)→④사용자 리뷰. 감사: 에이전트 4·스킬 6 구성 drift 없음. 매핑: 워크플로우 순서 변경→`mass-ppt-dev`(Phase A 0단계 신설)·harness 스킬 Phase 0-A(local-marketplaces/harness-custom)·글로벌 `~/.claude/CLAUDE.md`(문서 체계 + 플러그인 변경 이력 표). **편차 없음**(모델 Sonnet 유지) | `mass-ppt-dev/SKILL.md`, harness SKILL.md, 글로벌 CLAUDE.md, 프로젝트 CLAUDE.md | 스펙 문서 끝에 열린 질문을 남기고 리뷰를 요청하던 방식이 번거롭다는 사용자 요청 |
| 2026-11-22 | 프롬프트 감사(prompt-audit, 대상 모델 Sonnet 5.5) 결과 반영: 리팩터링 후 낡은 포인터 정정(`find_sections` 위치 `missa_sections.py`, ARCHITECTURE 절 번호 §1.9/§3.4, 삭제된 테스트 파일명, 없어진 심볼 `max_adjust`/`_MAX_SWEEPS`, `missa_to_ppt.py` 줄 수), architect 배경 서술을 현재 지원 범위로 갱신, 전체 pytest는 specialist가 돌리지 않고 qa가 최종 게이트 1회로 통일, ooxml-pitfalls에 rPr fill 순서 항목(8) 추가·exe 전제 문구 정리, docs-sync 이전 버전 전제 문구 삭제 | `ppt-ooxml-specialist`·`mass-template-architect` 에이전트, `ooxml-pitfalls`·`boundary-verification`·`mass-template-analysis`·`tdd-progression-testing`·`docs-sync`·`mass-ppt-dev` 스킬 | 에이전트·스킬 문구가 현재 코드·문서 구조·전체 pytest 정책과 어긋나 잘못된 경로·명령으로 안내하던 문제 |
| 2026-11-26 | `harness:harness` 스킬 절차(0단계 감사→7단계 유지보수, 플러그인 2.1.0-custom)로 **v1→v2 이전**: `mass-ppt-dev`의 `TeamCreate`/`TeamDelete`·팀 정리 단계를 지속형 에이전트(이름 있는 `Agent` 4개 병렬 + `SendMessage` + `TaskCreate`)로 교체하고 단계 경계 산출물 동결(`_workspace/freeze.md` 해시)·재시도 불가 실패(한도·인증·권한) 처리 추가, 에이전트 4개 섹션명 "팀 통신 프로토콜"→"통신 규칙(지속형 에이전트 협업)"+동결 준수 문구. **모델 정책 변경**(Sonnet 일괄 → v2 기준): architect·specialist·reviewer=opus, regression-qa=sonnet(근거를 frontmatter 주석·`mass-ppt-dev` 표에 기록), `.claude/settings.json`의 `"model": "sonnet"` 삭제(메인 세션은 세션 설정 따름), CLAUDE.md·IMPLEMENTATION_PLAN의 "모든 서브에이전트 Sonnet" 문구 교체 | `mass-ppt-dev` 스킬, 에이전트 4개, `.claude/settings.json`, `CLAUDE.md`, `docs/IMPLEMENTATION_PLAN.md` | 업스트림 harness v2에서 `TeamCreate`/`TeamDelete`·실험 플래그가 제거돼 v1 오케스트레이터가 단일 에이전트로 퇴화할 수 있었고, 사용자가 모델 기준을 v2(업무 특성별)로 변경 지시 |
| 2026-11-27 | `harness:harness` 절차로 **매포콕 스킬 연결**(전역 규칙 옵션 A): Phase A에 `grill-with-docs`/`to-spec`/`to-tickets` 안내와 seam 확정 시점 추가, Phase 1에 기준 커밋 기록, **Phase 5-B `mattpocock-skills:code-review` 필수 게이트**(경량 경로 포함, 리더 수행, 최대 2회) 추가, 리뷰어→qa 직접 통지를 리뷰어→리더→qa로 변경, 경량 경로의 문서 동기화 Phase 번호 오기(6→7) 정정 | `mass-ppt-dev` 스킬, `ooxml-code-reviewer`·`regression-qa`·`ppt-ooxml-specialist` 에이전트 | 사용자 지정: 하네스와 매포콕 스킬을 함께 사용, code-review는 매번 필수 |
| 2026-11-27 | `mattpocock-skills:code-review` 필수 게이트를 **경량 경로에서 제외**: 구조적 확장에만 적용하고 국소 버그 수정은 `ooxml-code-reviewer` 리뷰만 수행. 기준 커밋 기록도 구조적 확장으로 한정 (전역 "매번 필수 게이트" 규칙의 프로젝트 예외) | `mass-ppt-dev` 스킬, `ooxml-code-reviewer`·`regression-qa`·`ppt-ooxml-specialist` 에이전트 | 사용자 지정 |
| 2026-12-09 | 경량 경로에 **리더 직접 경로** 추가: PPT·OOXML·COM을 건드리지 않는 수정(크롤러·JSON 생성 `missa_to_json.py` 등)은 리더가 직접 TDD로 구현하고, 독립 리뷰는 `ooxml-code-reviewer` 대신 범용 리뷰 서브에이전트(general-purpose, opus, diff+PLAN만 제공)가 맡는다. 문서 동기화(Phase 7)는 그대로 필수. PPT 모듈에 닿거나 애매하면 기존 경량 경로. 테스트 시나리오 1건 추가 | `mass-ppt-dev` 스킬 | 사용자 지정: 복음 안내문 제거 작업에서 OOXML 전문 에이전트가 JSON 작업과 무관하고, 리더가 이미 쌓은 맥락을 다시 조사하는 비용이 크다는 판단 |
