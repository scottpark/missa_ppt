# 구조·기술 사양 (ARCHITECTURE)

> 2026-10-06 새 문서 체계로 이관(원문 `missa_to_ppt 구현 계획.md`, 현재는 `archive/legacy-2026-10-06/`). "지금 어떻게 동작하는가"만 담는다. 모듈별 요약은 `missa_to_ppt-module-notes.md`, OOXML 함정은 `ooxml-pitfalls-log.md`·루트 `CLAUDE.md`. 요구사항은 `PRD.md`·`SPECS/`. 본문의 `§번호`는 이관 전 원문 절 번호다.

# 1부. 공통 구현

## 1.1 처리 파이프라인 (9단계 + 청년 전용 단계)

`missa_to_ppt.py`의 `main(date_str, hymn_numbers, files, mass_type='adult', ...)`가 아래
순서로 호출한다. 괄호 안은 성인/청년 분기 여부.

1. `get_json_data()` — 미사 JSON 로드/크롤링(청년: `input_date_str`로 출력 폴더를 입력 날짜
   기준으로 계산, §3.7)
2. (청년만) `missa_youth_gospel.get_youth_mass()` 조회 + `merge_youth_gospel_content()`로
   복음 content 교체
3. `resolve_mass_flags(mass_type, date_str)` — §1.2의 4축 계산
4. `find_sections(prs, mass_type)` — 섹션 인덱스 탐지(§1.3)
5. 전례 텍스트 교체(제목/입당송/1독서/2독서/복음환호송/복음/영성체송) — 복음환호송·복음은
   `mass_type` 전달
6. 시작기도문 교체(지정 시)
7. 성가 처리 — 성인 `replace_성가()` vs 청년 `replace_성가_youth()`(§3.5)
8. [6.7] `find_sections(prs)` 재호출 후 공지사항 삽입(성인만 해당 슬롯 존재, 함수 자체는 공통)
9. 검증(`validate()`) → 저장 → PPT2007 호환성 정리(OneDrive 복사는 결과창 버튼, §3.4.2)

## 1.2 `resolve_mass_flags(mass_type, date_str) -> dict`

기존 `is_sunday`(불리언 1개)가 실제로 4개 독립 축(①달력상 일요일 여부 ②표시 형식(평일식
여부) ③2차봉헌 포함 여부 ④성가 악보 실제 복사 여부)을 겸하던 것을 분리했다.

```python
is_calendar_sunday = is_sunday_mass(date_str)          # ①
if mass_type == 'adult':
    use_weekday_display = not is_calendar_sunday        # ② 기존과 동일
    include_2차봉헌      = is_calendar_sunday            # ③ 기존과 동일
    copy_hymn_scores     = is_calendar_sunday            # ④ 기존과 동일
else:  # 'youth'
    use_weekday_display = True                          # ② 고정
    include_2차봉헌      = True                          # ③ 고정
    copy_hymn_scores     = True                          # ④ 고정
```

adult 경로는 4개 값 전부 `is_calendar_sunday`(또는 부정)로만 정의되므로 기존 동작과 100%
동일하다. 호출부 치환: `find_files(..., copy_hymn_scores)`(매개변수명 `is_sunday`→
`copy_hymn_scores`로 리네임), `update_화답송(prs, json_data, sections)`(2026-11-17 `is_sunday`·악보 인자 제거), `replace_성가(..., copy_scores=copy_hymn_scores)`, 미사후기도 처리는
`use_weekday_display`가 참일 때만, `validate(prs2, json_data)`는 `is_sunday` 매개변수 자체가
제거됨(화답송 라벨 체크를 항상 수행).

## 1.3 `find_sections(prs, mass_type='adult') -> dict`

섹션 탐색의 뼈대(입당~영성체송의 골격, 공지사항 슬롯 등)는 공통이다. `mass_type='youth'`일 때
추가로 동작하는 3곳(§3.2)을 제외하면 완전히 동일한 탐지 로직을 쓴다. 성가 5종은 성인 경로에서
`{htype}_divider`/`_content_start`/`_content_end`(flat 키)만 채우고, 청년 경로는 추가로
`{htype}_songs`(곡 리스트) 키를 채운다 — `2차봉헌_content_end` 같은 flat 키는 청년 경로에서도
`songs[0]['content_end']`로 alias돼 하위 호환된다(`insert_공지사항()`이 그대로 참조 가능).

## 1.4 독서·복음 레이아웃 엔진 (`missa_reading_layout.py`)

요구사항 §1.5(공통 알고리즘)를 구현하는 핵심 모듈. 한글(전각 문자 수 기반)과 영문(Pillow
실측 word-wrap 기반)이 페이지 분배 함수만 다르고, 나머지 파이프라인은 완전히 공유한다.

- **파싱**: `parse_into_verse_units()`(절 번호 파싱) → `_merge_continuation_units()`(continuation 병합).
  이 units를 `replace_reading_slides(prs, s, e, units, template_idx, ...)`가 그대로 받는다(2026-10-03:
  사전 분할 결과 `units_pages`가 아니라 units 입력).
- **기록**: `_set_reading_text(tf, units, line_spacing, align=None, normalize_page_size=False)`
  — 절 번호 오렌지 run + 본문 run 생성. `align`(기본 `None`=기존 좌측, 청년 복음만 `'ctr'`)과
  `normalize_page_size`(기본 `False`, 청년 복음만 `True` — 재사용되는 모든 페이지 박스 크기를
  `template_idx` 기준으로 정규화)는 청년 전용 opt-in 파라미터이며 성인 호출부는 이 값을 넘기지
  않아 완전히 무변경으로 동작한다.
- **슬라이드 단위 채우기(2026-10-03, 옛 "추정 일괄 분할→사후 보정" 구조 교체)**:
  `replace_reading_slides()`가 슬라이드마다 `_measure_slide_cut()`으로 정확히 9줄까지를 확정한다.
  1) 남은 본문(`_reading_paras_from_units()`: 문단 텍스트 + 오렌지 절번호 구간 오프셋, 절 번호는 run이
  아니라 오프셋으로 들고 다녀 run 개수를 가정하지 않음)의 앞부분(약 1200자)을 `_write_reading_paras()`/
  `_set_reading_text`로 그 슬라이드의 실제 본문 상자에 임시 기록 → 2) COM 한 번(`_com_measure_line_starts()`
  → `ppt_com_verify.measure_line_starts()`: 줄 수와 앞 10줄의 시작 오프셋)으로 10번째 줄 시작을 얻어
  `_split_paras_at()`으로 자름(10번째 줄이 안 보이면 프리픽스를 2배로 늘려 재측정, 응답이 기록한 텍스트와
  어긋나면 그 슬라이드만 Pillow 폴백) → 3) 앞 9줄 확정, 나머지로 다음 슬라이드(템플릿 복제로 증가)를
  반복, 마지막 슬라이드는 남은 만큼.
  COM 불가/`com_verification_enabled=false`/COM 실패 시 같은 루프를 Pillow 줄바꿈
  (`_pil_line_starts()`, 폰트도 없으면 `_char_line_starts()` 27자 근사)로 수행. 슬라이드 수가 모자라면
  복제, 남으면 정리하며 반환값은 종전과 같은 순삽입 슬라이드 수. 복제한 슬라이드에서 본문 상자를 못
  찾으면 `RuntimeError`.
  **제거된 코드**: `layout_units_on_slides`/`layout_units_on_slides_pil`/`_verify_and_rebalance_pages`/
  `_rebalance_reading_slides_post_write`(+`_try_absorb_underfull`)/`_split_and_adjust_via_com`/
  `_split_para_at_lines`/`_prevent_widow_tails`/`_count_slide_lines_verified`/`_count_slide_lines`/
  `_rendered_wrap_count`/`_PIL_WRAP_SAFETY` 등(경위는 `docs/ooxml-pitfalls-log.md`와
  `docs/missa_to_ppt 구현 계획 변경이력.md`).
- **종료 텍스트 병합 판정**: 마지막 슬라이드를 확정할 때 얻은 줄 수(COM 실측 / Pillow 줄 수 / 폰트 없을
  때만 27자 근사)로 `merge_threshold`(5) 이하이면 통합한다. 단 `allow_ending_merge=False`(청년 영문 복음, `main()`이
  `mass_type != 'youth'`로 전달)이면 줄 수와 무관하게 통합하지 않는다(2026-10-05).
- **종료 슬라이드**: `_align_ending_slides_to_제2독서(prs, sections, align_gospel)`(위치·크기를 제2독서 기준으로 복사 —
  청년은 `align_gospel=False`라 복음 종료 슬라이드가 템플릿 위치를 유지 —
  빈 텍스트 도형(`BlackBg`)은 falsy 함정을 피하려 이름으로 먼저 제외), `_reposition_merged_
  ending_shapes()`(1줄 높이를 `_content_line_height_emu()`로 폰트 실측, 역산 금지),
  `_move_ending_shape_to_next_slide()`(한 슬라이드에 안 들어가면 통째로 이동).
- 안전 마진 상수: `_RENDER_WIDTH_CALIBRATION=1.03`(한글, Pillow 커닝 미지원 보정),
  `_FIT_HEIGHT_SAFETY_MARGIN=1.15`(입당송/복음환호송/영성체송 공용 `_adjust_fit_if_needed()`가 COM을 쓸 수
  없을 때의 추정에 곱하는 값, 아래 "Pillow 줄 높이 14~18% 과소" 실측치 재사용). 검증된 계수만 재사용하고 새 임의
  값을 발명하지 않는다(CLAUDE.md "여러 곳에서 재사용하는 fit-보정 함수..." 원칙).
- **본문 높이 조정(2026-12-11)**: `_adjust_fit_if_needed(slide, shape, prs)`(입당송·복음환호송·영성체송, 성인·청년 공통).
  한계선은 `_find_last_row_top()`(하단 전례문 줄 top). 하단은 `_fit_bottom_emu()`가 재는데, `_measure_fit_bottom_emu()`
  (PowerPoint 실측)가 None이면 기존 추정(`_estimate_text_lines` × 줄간격 × `_FIT_HEIGHT_SAFETY_MARGIN`, 줄간격은 단락 값 중 최댓값)
  으로 대신한다. 침범하면 단락마다 자기 템플릿 spcPct(`_para_line_spacing_pct`)에서 단계당 0.1씩 내린 값을
  `_set_para_line_spacing()`으로 넣고(하한 1.0, 1.0 이하·미지정 단락은 불변) 매 단계 다시 잰다. 모든 단락이 1.0이어도
  침범하면 글자 크기를 1pt씩(하한 16pt) 줄이고, 하한에서도 침범하면 경고한다. 침범하지 않으면 무변경. 글자 축소 대상은
  도형에 `○` 단락이 있으면(복음환호송) **○ 단락의 run만**(라벨·본문을 같은 크기로), 없으면(입당송·영성체송) 전 run이다 —
  ◎ 후렴 단락은 크기를 두고 run은 합치지 않는다(2026-12-11 변경).
- **화답송 넘침 보정의 글자 축소(2026-12-11 변경)**: ○ 단락 줄간격 1.0 이후 ○ 단락의 라벨 run과 본문 run을 **같은 크기**로
  맞춰 1pt씩 줄인다(이전: 본문 run만). ◎ 단락은 불변, run 경계(라벨/탭/본문)는 유지(규칙 28·31).
- **COM 하단 실측 공용 경로**: `_measure_shape_bottom_emu(prs, slide, shape, label)` — `_build_com_probe_pptx()`로 단일
  슬라이드 probe를 만들고 `ppt_com_verify.measure_text_bottom_pt()`로 도형 첫 단락 앞 6자를 찾아 텍스트 하단을 잰다.
  (bottom, 'com') 또는 (None, 'unmeasured'). COM 전체 장애만 `_COM_DISABLED` 전역 스위치를 켜고, probe 생성 실패·도형
  못 찾음은 그 슬라이드만 미측정. 래퍼 `_measure_화답송_bottom_emu`(화답송 넘침 보정)·`_measure_fit_bottom_emu`(높이 조정)가
  테스트 주입 지점이다.

## 1.5 슬라이드 복사·서식 보존 유틸 (`missa_ooxml_utils.py`)

- `duplicate_slide(prs, src_idx)`: 같은 프레젠테이션 내부 복제(shape 트리 + 이미지 rel + 배경 +
  `showMasterSp` 속성 모두 복사). **레이아웃은 `src_slide.slide_layout`을 그대로 재사용**한다
  (이름으로 "빈" 레이아웃을 검색하는 `_blank_layout()` 방식은 같은 프레젠테이션 내부 복제에는
  쓰지 않음 — 이름이 다른 "빈" 레이아웃이 여러 개 공존하면 원본과 다른 레이아웃이 골라질 수
  있음).
- `insert_slide_copy(prs, position, src_idx)`: `duplicate_slide` 후 이동.
- `copy_slide_from_prs(target_prs, position, source_prs, source_idx)`: **다른** 프레젠테이션
  에서 원본 서식(배경 포함) 그대로 복사. 소스/타겟 슬라이드 크기가 다르면 `scale_x`/`scale_y`
  비율로 도형 위치·크기와 폰트 크기·단락 여백(`text_scale = min(scale_x, scale_y)`)을 함께
  보정한다. `_build_com_probe_pptx()`가 크기를 원본과 동일하게 맞춰 호출하므로 COM 실측 경로
  에서는 이 보정이 항상 스킵된다(scale=1).
- `_set_slide_bg_black(slide, prs=None)`: `p:bg` 삽입 + 전체 크기 `BlackBg` 사각형 삽입.
  **같은 프레젠테이션 내부 템플릿 복제(`insert_slide_copy`)에만 걸어도 안전**하고, **다른
  프레젠테이션에서 복사한 슬라이드(`copy_slide_from_prs`)에는 걸면 안 된다**(이미 원본 배경을
  정확히 복사했으므로 덮어쓰면 서식 파괴).
- 텍스트 서식 보존 유틸(모두 기존 run/pPr을 deepcopy 후 텍스트만 교체): `_set_single_para_text`,
  `_replace_para_text_clone`, `_set_reading_text`, `_update_prefix_in_runs(para, segments)`
  (`segments=[(old_text, new_text), ...]` — 세그먼트별 독립 재배치, 옛 run 길이로 통짜
  재배치하지 않음), `_restore_para_from_backup()`.

## 1.6 PPT2007 호환성 처리 (`strip_ppt2007_incompatible`)

저장 직후 호출. `ppt/changesInfos/`(공동 작성 추적) 제거, `<a14:imgProps>`(고화질 이미지
레이어) 제거, 슬라이드 내 외부 비디오 링크 제거, 고아 image/hdphoto Relationship 제거,
`docProps/app.xml` 카운트 수정.

## 1.7 검증 (`missa_sections.py`)

- `validate_pptx_structure(pptx_path)`: 저장된 OOXML이 손상 없이 열리는지.
- `validate(prs, json_data)`: liturgy 텍스트 존재(오류) → 입당송·영성체송·화답송 슬라이드
  존재(경고, 화답송 라벨은 `'화답송'`과 평일 템플릿의 `'화 답 송'` 둘 다 인식) →
  `_missing_orange_verse_numbers()`로 절 번호별 오렌지색 렌더링 대조(경고). `is_sunday`
  매개변수는 제거됐다(화답송 체크를 항상 수행).

## 1.8 회귀 테스트 스위트

```
pytest tests/test_missa_regression.py tests/test_ppt_com_verify.py -v
```

`tests/` 폴더로 이동(2026-10-01 저장소 정리)했으며, 루트 `conftest.py`가
`sys.path`에 저장소 루트를 추가해 `tests/` 안에서 애플리케이션 모듈을 바로 import할 수 있게
한다. **선택 실행 우선, 전체 실행은 최종 게이트 1회** — 개발 중에는 건드린 클래스/파일만
`-k`나 `::클래스명`으로 좁혀 돌리고, 전체 스위트(`pytest tests/ -v`, 총 300개 이상)는 리뷰
통과 후 최종 게이트로 한 번만 돌린다. 알려진 환경 함정(MSAL 행 유발 테스트 3개 deselect 필요,
PowerPoint COM 좀비 프로세스 정리 필요)은 CLAUDE.md "회귀 테스트" 절 참고.

테스트 정책: 새 동작은 `tests/test_missa_progression.py`에 먼저 실패하는 테스트로 명세(TDD
red→green)하고, 안정화되면 `regression-qa`가 `tests/test_missa_regression.py`로 승격한다.

## 1.9 함수 목록 (모듈별 — 2026-10-01 기준)

CLAUDE.md "핵심 파일" 절의 모듈 책임 요약과 함께 본다. 함수 동작 설명은 이 문서의 해당 절을
참고하고, 여기서는 "지금 어느 파일에 있는지"만 정리한다.

**`missa_to_ppt.py`**(진입점): `_build_arg_parser`/`parse_args`/`find_files`/`get_json_data`
(§3.7 `mass_type`/`input_date_str` 파라미터)/`apply_화답송_override`/`_infer_hymn_numbers`,
`_dispatch_cli_or_gui`/`_run_gui_mode`/`_main_should_use_preloaded_or_fallback`/
`_show_children_mass_not_supported_message`(§2.1),
`resolve_mass_flags`/`merge_youth_gospel_content`/`_resolve_mass_type`/
`_youth_content_date_str`(§3.7), `_get_youth_english_mass`(§3.8), 청년 CLI 성가 인자 파싱(`_parse_youth_hymn_cli_entry`/`_args`), `main`,
`_exit_if_integrity_corrupt`(§1.11).

**`missa_ooxml_utils.py`**(leaf, 프로젝트 내부 의존성 없음): §1.5의 슬라이드 복사 유틸 전체 +
`find_slide_with_text`/`find_shape_exact_text`/`_slide_text`/`all_slide_texts`/
`_find_content_shape`/`_has_ending_text`/`_clear_text_frame` + `HYMN_TYPES` 상수(entry·
content_updaters 순환 임포트 방지용) + `_safe_next_slide_partname`(python-pptx 몽키패치).

**`missa_gui.py`**(leaf, Tkinter 팝업 + 설정): `_load_config`/`_save_config`/
`_com_verification_enabled`/`is_sunday_mass`/`output_folder_key`/`_log_dir_for`, 팝업군
(`_ask_date_popup`/`_ask_input_files_popup`/`_ask_combined_input_popup`/`_ask_numbers_popup`/
`_ask_youth_hymn_popup`/`_report_progress`/`_run_with_progress_window`/`_show_result_window`),
`_get_app_version`(§3.1), OneDrive 관련 함수 전체(§3.3·§3.4), 실행 기록(§1.11): `RunLog`/`_TeeStream`/`_begin_run_log`/`_end_run`,
취소 `UserCancelled`/`RUN_CANCELLED`/`_arm_cancel`/`request_cancel`/`_check_cancel`/`_remove_partial_output`, 보관 `archive_folder_name`/
`_read_onedrive_accounts`/`pick_onedrive_id`/`onedrive_account_id`/`_computer_name`/`archive_run_folder`.

**`missa_sections.py`**: §1.3·§1.7 + 청년 전용 탐지 함수(§3.2) + 손상 검사(§1.11): `check_pptx_integrity`/`IntegrityResult`/`PptxMalformed`/
`slide_xml_parts`/`static_order_violations`/`slide_signature(s)`/`diff_signatures`/`integrity_error_message`/`integrity_warning_lines`/`integrity_log_lines`.

**`missa_reading_layout.py`**: §1.4 전체(한글+영문 공유).

**`missa_content_updaters.py`**: 섹션별 업데이트(`update_title_slide`/`update_입당송`/
`update_reading_title_slide`/`update_복음_title_slide`/`update_화답송`/
`update_복음환호송(..., mass_type='adult')`/`update_영성체송`), 본문 자동 맞춤
(`_adjust_fit_if_needed` 등 §1.4), `replace_시작기도문`/`replace_미사후기도`/
`insert_공지사항`/`replace_성가`(성인) + 청년 전용(§3.5) `resolve_youth_hymn_pptx`/
`_update_youth_title_slide`/`replace_성가_youth`/`_replace_one_youth_song`.

**`missa_psalm_score_image.py`**(leaf, `missa_ppt` 계열을 import하지 않는 단방향 의존):
화답송 악보 사진 → 슬라이드. 진입점 `render_화답송_score_slide()`. §2.4(요구사항 문서) 참고.

**`missa_youth_gospel.py`**(leaf): universalis.com 영문 미사 조회. `get_youth_mass(date)`
(§3.6), 하위호환 래퍼 `get_youth_gospel`/`parse_gospel`.

**`missa_youth_hymn_pdf.py`**(leaf): PDF 성가집 → PPT. `build_hymn_pptx()`(§3.5). 자산
`assets/청년미사_성가_template.pptx`, `assets/나주노_copyright_bbox_cache.json`(개발자 1회
OCR 생성, 런타임은 캐시만 읽음).

**`missa_updater.py`**(leaf): §3.1. `check_for_update`/`apply_update`/`get_latest_commit_sha`.

**`ppt_com_verify.py`**(별도 모듈): `is_available`/`count_slide_lines`/`shutdown`, 손상 검사 왕복(§1.11) `powerpoint_roundtrip`/
`roundtrip_supported`/`ComRoundtripUnavailable`·`Failed`·`Timeout`.

## 1.10 의존성 / 빌드

python-pptx, lxml, Pillow, numpy(화답송 악보 사진 배열 연산), pywin32(PowerPoint COM, 미설치
시 Pillow 전용 폴백), requests/beautifulsoup4(크롤링), tkinter(표준
라이브러리), pytest.

빌드는 **exe(PyInstaller) 방식을 폐기하고 Python 인터프리터 + `.bat` 런처**로 전환했다(§3.1; 청년은 2026-10-01,
성인은 2026-10-05) — `run_missa_성인.bat`/`run_missa_청년.bat`가 `pythonw.exe missa_to_ppt.py --미사유형 …`을
실행한다. 배포는 `tools/build_dist_zip.py [성인|청년|all]` 하나가 유형별 zip(`dist/missa_ppt_성인미사.zip`·
`dist/missa_ppt_청년미사.zip`)을 만든다(`KINDS` 표: zip 이름·실행 .bat·`docs/README_*미사_운영자.md`·추가 파일 — 청년만
성가집 PDF 2개). 공용 `install.bat`이 `pip install -r requirements.txt` 후 `create_shortcut.py`(폴더에 있는
`run_missa_*.bat`으로 유형을 판단해 `성인미사 PPT.lnk`/`청년미사 PPT.lnk` 생성)를 호출한다. 삭제된 exe 전용
도구(2026-10-05): `missa_to_ppt.spec`, `tools/build_shortcuts.py`, `tools/build_youth_dist_zip.py`, `run_missa.bat`.
코드의 `sys.frozen` 분기(`_SCRIPT_DIR` 등)는 무해해서 남겨 두었다.

## 1.11 실행 기록·손상 검사 (2026-12-10 구현, `SPECS/SPEC_실행기록_손상검사.md`)

> 설계 근거·실측 수치: `_workspace/feature_실행기록_손상검사/01_architect_design.md`, 구현 노트 `02_specialist_impl_notes.md`.
> 테스트: `tests/test_missa_integrity_runlog.py`(기능 단위), `tests/test_missa_regression.py::test_00_powerpoint_integrity`(회귀 맨 앞).

**손상 검사 `missa_sections.check_pptx_integrity(path, timeout_s=10.0, roundtrip=None, com_status=None)`** → `IntegrityResult`
(`status`: `ok`/`corrupt`/`timeout`/`skipped`, `slides`: 1부터 셈·미특정이면 빈 목록, `reason`, `warnings`: `[(슬라이드 번호, 사유)]`, `elapsed`).
`roundtrip`·`com_status`는 테스트 주입 seam이다. 문구는 `integrity_error_message`·`integrity_warning_lines`·`integrity_log_lines`가 만든다.
먼저 `_integrity_com_status()`(config `_com_verification_enabled()` + `ppt_com_verify.roundtrip_supported()`: pywin32·ProgID 등록, PowerPoint를
띄우지 않음)가 불가이면 세 단계 모두 건너뛰고 `skipped`다(정적 검사도 돌리지 않음, 2026-12-10 사용자 결정).
1. 정적 검사(COM 없음, `static_order_violations`): 슬라이드 XML의 스키마 순서 규칙(`<a:p>`의 pPr 첫째·endParaRPr 마지막, rPr/endParaRPr/defRPr
   자식 순서 = ECMA-376 CT_TextCharacterProperties)을 본다. 위반은 **`warnings`에만** 넣고 판정에는 영향을 주지 않는다(사용자 결정: 경고만).
   zip·XML 파싱 자체가 실패하면(`PptxMalformed`) PowerPoint에 넘기지 않고 `corrupt`다(슬라이드를 알면 번호, zip이 깨졌으면 미특정).
   슬라이드 번호는 `slide_xml_parts()`가 `presentation.xml` sldIdLst + rels로 매긴다. python-pptx는 로드할 때 파트 이름을 다시 붙이므로
   `slide.part.partname`을 쓰지 않는다.
2. PowerPoint 왕복 **`ppt_com_verify.powerpoint_roundtrip(src, timeout_s) -> bytes`**: helper 스레드(`_roundtrip_in_thread`, 자기 CoInitialize)가
   `%TEMP%/missa_integrity_*`에 사본을 만든다(OneDrive 경로는 PowerPoint가 클라우드 문서로 열어 느리고 잠긴다). 그다음
   `Open(ReadOnly, WithWindow=False)` → `SaveCopyAs` → 사본을 읽어 **즉시 bytes로 넘긴다**(Event). 문서 Close·Quit·CoUninitialize·temp 삭제는
   그 뒤 helper가 백그라운드에서 한다. 판정 시간에 Quit(수 초)을 넣지 않기 위해서다.
   - 붙기: `GetActiveObject` → 실패가 MK_E_UNAVAILABLE이면 `Dispatch`로 띄우고 `launched=True`(+ `Visible=True`, 기존 `_ensure_app`과 같은 버전
     호환 제약). Dispatch 실패는 `ComRoundtripUnavailable`.
   - 붙은 인스턴스에 열린 문서가 0개면 빈 keepalive 문서를 하나 만들었다가 닫는다. 프레임 창이 없어 Open이 실패하는 것을 손상으로 오판하지 않으려는 것이다.
   - Quit: helper가 띄웠고(`launched`) temp 접두사가 아닌 문서가 0개일 때만 한다(규칙 29). `DisplayAlerts`는 바꾸지 않는다.
   - 예외 분류(`_is_transient_com_error`: hresult 또는 excepinfo scode가 RPC_E_CALL_REJECTED·RETRYLATER·DISCONNECTED·
     RPC_S_SERVER_UNAVAILABLE·RPC_S_CALL_FAILED이거나 "frame window" 문구): 이런 일시 오류는 Open/SaveCopyAs를 0.5초 뒤 한 번 다시 시도하고,
     그래도 안 되면 `ComRoundtripUnavailable` → `skipped`다. 그 밖의 Open/SaveCopyAs 예외만 `ComRoundtripFailed` → `corrupt`이고,
     나머지 helper 실패도 `Unavailable`이다. 시간을 넘기면 `ComRoundtripTimeout` → `timeout`(손상 아님)이다.
   - 앞선 검사의 helper가 아직 정리 중이면 같은 시간 예산 안에서 먼저 기다린다(죽어 가는 인스턴스에 붙지 않게).
3. 서명 비교(`slide_signature(s)`·`diff_signatures`): 원본과 사본을 슬라이드별로 비교한다. 비교 항목은 도형 수, 공백을 뺀 텍스트, 글자별
   명시 fill 종류다. run 개수는 PowerPoint가 인접 run을 합쳐 달라지므로 비교하지 않는다. 손상 A(fill 순서 위반)는 PowerPoint가 fill을 버려
   글자 fill이 빠진 것으로 잡힌다. 슬라이드 수가 다르거나 Open/Save가 실패해 위치를 못 찾으면 `slides=[]`(미특정)이고, 정적 경고는
   경고로만 남는다(SPEC §2.1·§6).
- `ppt_com_verify.shutdown()`은 진행 중인 helper(`_inflight_threads`)를 최대 30초 기다린 뒤 `_discard_app()`을 한다. `powerpoint_roundtrip`이
  처음 불릴 때 `atexit`에 `shutdown`을 등록한다. `_discard_app()`은 temp 접두사(`INTEGRITY_TEMP_PREFIX`) 문서를 사용자 문서로 세지 않는다.
- 의존 방향: `missa_sections → ppt_com_verify`(함수 안 지연 import)와 `missa_sections → missa_gui`(`_integrity_com_status`의 지연 import,
  `_com_verification_enabled`)가 새로 생겼다. `missa_gui`는 `missa_sections`를 import하지 않으므로 순환이 없다.
- 실측(PowerPoint 16, 구현 후): 생성 중 8.5단계(PowerPoint가 이미 떠 있음) 20260712 1.7초·20260624 0.9~1.3초. 미실행 상태에서
  20260712 4.1~5.3초. 앞 검사의 정리를 기다리는 연속 검사 6~7초. 실제 손상 A(성탄 밤 재현)는 9/9 슬라이드를 맞혔다.
- 배선: `main()` 8.5단계(검증 뒤)에서 실행하고 결과를 `missa_gui._last_integrity`에 남긴다. main은 시작할 때 `_last_integrity`·
  `_pending_output_path`·`_last_output_path`를 비운다. `prs.save()` 직전에 `_pending_output_path`를 남기고, `_last_output_path`는 마지막
  `print('완료!')` **뒤에** 설정한다(print는 취소 지점이라, 먼저 설정하면 그 print에서 걸린 취소가 결과를 완료로 보고 남긴다).
  손상이면 결과 PPT를 그대로 두고, GUI는 결과창을 오류로 띄우며 CLI는 `_exit_if_integrity_corrupt()`로 exit 1이다(`_dispatch_cli_or_gui`).
  `com_verification_enabled=false`나 COM 불가면 `skipped`이고 로그에 한 줄을 남긴다.
  `warnings`가 있으면 결과(완료/오류)는 그대로 두고 결과창과 로그에 "구조 위반 경고: 슬라이드 N번(사유)"을 덧붙인다(CLI는 exit 0 유지).
  회귀 스위트는 맨 앞 `test_00_powerpoint_integrity`(함수 단위 parametrize, COM 불가면 skip)에서 같은 함수를 쓴다.
  `corrupt`만 실패이고, `warnings`는 `warnings.warn`으로 pytest 경고 요약에 남긴다.

**실행 로그 세션 `missa_gui.RunLog`**: `_run_gui_mode`가 입력을 확정한 직후(진행 창 직전) `_begin_run_log(date, key)`로 시작한다
(`RunLog.start`; 만들지 못하면 None → 결과창에 경고 한 줄). 이때 시분초 `ts`를 한 번 정해 `output/{출력 폴더}/log/{날짜}_{ts}.txt`를 바로 만든다.
`_run_with_progress_window(main_func, run_log=None)`의 stdout/stderr는 `_TeeStream`(StringIO + 파일, write마다 flush)으로 바꿔 강제 종료에도
그 시점까지 남게 한다. 예외 트레이스백은 worker가 세션 파일에 직접 쓴다. `_show_result_window(title, text, is_error)`는 로그 파일을 쓰지 않는다
(`log_text` 인자 제거). 끝은 `_end_run(run_log, ending, mass_type, cancelled)`가 맡는다: `[종료] 완료|오류: …|사용자 중단` 한 줄 →
(취소면) `_remove_partial_output()` → `archive_run_folder` → `[보관] …` 줄(append). 반환값은 결과창에 덧붙일 경고 한 줄이다. CLI는 세션을 만들지 않는다.
- 출력 폴더 예외: GUI는 처리 시작 때 `output/{key}/log/`를 만든다. 그래서 JSON 조회가 실패해도 로그만 든 출력 폴더가 남는다. §2.6 ①의
  "빈 출력 폴더는 만들지 않는다"는 크롤러(`fetch_html`)·CLI 경로 규칙이라 이 경우와 충돌하지 않는다(HEAD의 GUI 경로도 조회 전에 폴더를 만들었다).
- 진행 창 X(`WM_DELETE_WINDOW`) → `askyesno('중단 확인', 'PPT 생성을 중단할까요?')` '예' → `request_cancel()`. 취소는 `UserCancelled(BaseException)`로
  협조적으로 한다. `except Exception` 폴백에 삼켜지지 않게 BaseException을 쓴다. `_check_cancel()`(`_report_progress()`와 tee `write()`)은
  `_arm_cancel(worker)`로 지정한 worker 스레드에서 한 번만 던진다. worker는 `('__done__', text, RUN_CANCELLED)`를 보낸다. '중단하는 중'은 상태 변수
  `cancelling`으로 들고 있다(표시 문구와 분리, 규칙 19). 확인 창이 떠 있는 동안(`asking`)에는 완료 처리의 `root.destroy()`를 미룬다.
  취소 시에는 `_pending_output_path`가 있고 `_last_output_path`가 비어 있으면(완료 전) 그 파일을 지운다. 그다음 보관하고 결과창 없이 반환한다.

**실행 기록 보관 `missa_gui.archive_run_folder(mass, date_str, output_key, ts) -> (ok, 대상 경로|사유)`**: 세션을 닫은 뒤
`output/{출력 폴더}/`를 통째로(`shutil.copytree(..., dirs_exist_ok=True, ignore=ignore_patterns('~$*'))`) 복사한다. 예외는 밖으로 내지 않는다.
이름은 `archive_folder_name()`, 컴퓨터 이름은 `_computer_name()`(`COMPUTERNAME` → `platform.node()`)이다.
대상은 `ppt_subdir('{mass}_output', year) / 'log' / '{출력 폴더}_{ts}_{OneDrive 아이디}@{컴퓨터}'`이다. 결과는 로컬 로그에만
`[보관] …` 한 줄로 덧붙인다. 실패하면 결과창에 경고 한 줄만 붙이고 결과는 바꾸지 않는다.
- OneDrive 아이디(`pick_onedrive_id`, 레지스트리 읽기 `_read_onedrive_accounts`와 분리):
  `HKCU\Software\Microsoft\OneDrive\Accounts\*`에서 `UserEmail`이 있는 계정 중, 마운트 경로(`UserFolder`·`ScopeIdToMountPointPathCache`·
  `Tenants` 경로)가 미사 유형 루트의 가장 긴 접두사인 계정을 고른다. 없으면 첫 이메일 계정, 그것도 없으면 Windows 로그인 이름을 쓴다.
  `@` 앞부분만 쓰고, 폴더 이름 금지 문자는 `-`로 바꾼다. 경로는 끝에 구분자를 붙여 비교하므로 `OneDrive`가 `OneDrive - Corp`에 걸리지 않는다.
  `onedrive_account_id(root)`가 둘을 묶고, 폴백 이름은 `getpass.getuser()`다.

---

# 2부. 성인미사 전용 구현

성인미사는 위 1부의 공유 함수들이 `mass_type='adult'`(기본값)로 호출될 때의 동작 전체이며,
`resolve_mass_flags()`가 4개 값을 전부 `is_calendar_sunday`에서 파생시키므로 이 문서 이전
버전(v1.0~2026-09 초)의 성인 전용 동작과 100% 동일하다. 아래는 성인 경로에서만 실행되는
분기·함수를 모아 정리한다.

## 2.1 화답송 — `update_화답송(prs, json_data, sections)` (2026-11-17 악보 폐지)

주일·평일 구분 없이 **텍스트 슬라이드만** 만든다(`needed = len(verses)`). content는 줄 단위로 나누되 첫 줄 이후
`○`로 시작하지 않는 줄은 앞 segment에 띄어쓰기 하나로 이어 붙인다(첫 segment = 후렴, 나머지 = 절, 2026-12-11). 단, 첫 `○` 이전의
`또는` 줄과 그 뒤 대체 후렴 줄은 버린다(첫 후렴만, 2026-12-11) — 후렴 슬라이드는 첫 화답송 장을 복제하므로 따로 처리하지 않는다.
제목은 `missa_to_json.parse_section()`이 화답송에만 `truncate_psalm_title()`(첫 콤마 앞)을 적용한다(입당송·영성체송은
`시편`으로 시작할 때만). 참조 PPT의 화답송 템플릿(악보 없는
구조)을 `insert_slide_copy()`로 복제하고 후렴(◎)도 표시한다. `화답송_pptx_path`·`화답송_img_path`·`is_sunday`
매개변수와 악보 슬라이드 교대 배치·`copy_slide_from_prs` 악보 복사 분기는 제거됐다. 호출부(`missa_to_ppt.py`)의
`--화답송` 인자·`화답송 악보*.pptx` 자동 탐색·사진 입력도 제거. `missa_psalm_score_image.py`·
`assets/화답송_악보_template.pptx`·`tools/build_화답송_template.py`는 청년 성가 PDF 모듈 때문에 **보존**하고
성인 파이프라인에서의 호출만 끊는다(지연 import도 없음). `missa_gui.py`: 화답송 악보 입력 행·`화답송_pptx`
browse 키·`{성인}/14.화답송 악보` 기본 시작 폴더 제거, 옛 config 키(`화답송_pptx`, `last_psalm_dir`)는 읽지 않고 무시.

**후렴 슬라이드(2026-12-01, `SPEC_화답송_후렴슬라이드.md`)**: `update_화답송()`은 실제로 갱신했는지 bool을 반환한다
(구간·JSON 없음, content 공백이면 False). `missa_to_ppt._update_화답송_with_refrain()`이 갱신 후 반환값이 True이고
`_wants_화답송_refrain(mass_type, flags)`(성인 + `is_calendar_sunday` 또는 `is_christmas`)이면
`missa_content_updaters.insert_화답송_refrain_slide(prs, sections)`를 부른다. 이 함수는 갱신된 첫 화답송 슬라이드를
같은 프레젠테이션 안에서 `insert_slide_copy()`로 복제해 그 앞에 두고, 본문 도형(`_화답송_body_shape()`: 제목·전례문·
Responsorial 문구로 제외, 도형 이름은 제목과 본문이 같아 쓰지 않음)에서 `○`로 시작하는 단락만 지운다. 배경 재설정·
넘침 보정은 하지 않는다. ○ 단락을 못 찾으면 복제본을 지우고 경고 후 False. 호출 위치는 화답송 직후 `find_sections()`
재탐색 전이라, 후렴 슬라이드는 화답송 구간 맨 앞에 포함되고 이후 섹션 인덱스는 재탐색으로 맞는다. 이전 결과물을
참조 PPT로 써도 `update_화답송()`이 기존 구간을 전부 다시 만들므로 후렴 슬라이드는 항상 1장이다.

## 2.2 복음환호송 — `update_복음환호송(prs, json_data, sections, mass_type='adult')`

`mass_type='adult'`(기본값): 참조 PPT의 기존 3단락(`para[0]`=◎/`para[1]`=○/`para[2]`=◎)을
템플릿으로 재사용해 각 줄을 deepcopy 후 텍스트만 교체. 청년 분기는 §3.6 참고.

## 2.3 성가 교체 — `replace_성가(prs, 성가_map, hymn_numbers, copy_scores=True)`

5종(입당→봉헌→성체→2차봉헌→파견) 순서대로, 슬라이드 수가 바뀔 때마다 `find_sections()`를
재호출. `copy_scores=True`(주일): 기존 content 삭제 후 성가 PPT 슬라이드를 `copy_slide_
from_prs()`로 삽입. `copy_scores=False`(평일): 삽입 생략, 삭제만(악보 슬라이드 제거,
divider만 남음). 구분 라벨 교정은 `_update_성가_header(slide, expected_type, new_number,
slide_no=None, n_slides=None, label_override=None)`(`CANONICAL_LABEL` 매핑, `label_override`는
청년 가톨릭성가 분기용 — §3.5).

## 2.4 미사 후 기도 — `replace_미사후기도(prs, path, sections) -> int` (평일미사 전용)

파일 미지정 시 아무 것도 하지 않음(오류 아님). 있으면 기존 슬라이드를 삭제하고 새 PPT로
교체. 위치: 파견 콘텐츠 → blank → 미사 후 기도 → blank → (다음 섹션 또는 끝).

## 2.5 공지사항 — `insert_공지사항(prs, path, sections) -> int`

삭제/교체가 아닌 순수 삽입. `sections.get('2차봉헌_content_end')`가 `None`이면(슬롯 없음)
경고 후 `return 0`. 앞쪽 blank를 그대로 재사용하고 뒤쪽 구분선 1장만 `insert_slide_copy()`로
추가. 반환값 = 공지사항 장수 + 1.

## 2.6 주님 성탄 대축일(12/25) 전례 선택 (2026-11-21, `SPECS/SPEC_성탄대축일.md`)

**원칙**: 새 파이프라인을 만들지 않고, 기존 성인 경로에 `liturgy`(None | `밤미사`|`새벽미사`|`낮미사`) 한 값을 폴더 키와 크롤링까지 흘려보낸다.
`liturgy`는 성인미사 + 12/25일 때만 값이 있고 그 외에는 항상 `None`이라 12/25가 아닌 날짜의 경로·파일명·동작은 그대로다(회귀 픽스처 경로 불변).

**① 크롤러 (`missa_to_json.py`)**
- 사이트 12/25 페이지(`/DailyMissa/20261225`)는 목록 `a.missaList`(예: `/DailyMissa/20261225/16525`)로 3전례를 노출하고 기본으로 밤 미사를 보여 준다.
  전례별 상세 번호(idx)는 해마다 달라 하드코딩하지 않고 목록에서 찾는다(실측 2025: 16155/16156/16154, 2026: 16525/16526/16527).
- `LITURGY_SITE_LABEL = {'밤미사': '밤 미사', '새벽미사': '새벽 미사', '낮미사': '낮 미사'}`(leaf 모듈에 둔다 — GUI·CLI가 import).
- `fetch_html(date_str, liturgy=None)`: `liturgy`가 있으면 날짜 페이지를 받아 링크 텍스트에 해당 라벨이 포함된 `a.missaList`의 href로 상세 페이지를 다시 받는다. 라벨 비교는 공백을 제거하고 하며("밤 미사"/"밤미사" 모두 허용), 못 찾으면 명확한 오류(어떤 전례를 찾지 못했는지)를 내고 빈 출력 폴더는 만들지 않는다(폴더 생성은 조회·파싱 성공 후). 이것은 크롤러·CLI 경로의 규칙이다. GUI가 처리 시작 때 만드는 `output/{key}/log/`(실행 로그)는 예외다(§1.11).
- 실측(2026-11-21): 3개 상세 페이지 모두 기존 `parse_missa()`가 그대로 파싱된다. 입당송·제1독서·화답송·제2독서·복음 환호송·복음·영성체송 전부 본문이 있다.
  낮 미사의 복음 환호송은 `title`(출처 표기)만 빈 문자열이고 본문(content)은 있으므로 파서 변경은 필요 없다.
  `liturgy` 값은 `extract_liturgy_name()`이 전례마다 다르게 나온다(예: "주님 성탄 대축일 - 밤 미사") → 결과 PPT 파일명 `{날짜}_{liturgy}.pptx`가 이미 전례별로 구분된다(파일명 변경 없음).

**② 폴더 키 (`missa_gui.output_folder_key`)**
- `output_folder_key(date_str, mass_type='adult', liturgy=None)` — `liturgy`가 있으면 `{date_str}{유형 접미사}_{liturgy}`(예: `20261225_밤미사`). `None`이면 기존 결과와 동일.
- 이 키를 쓰는 모든 곳에 `liturgy`를 넘긴다: `find_files`, `get_json_data`(JSON 캐시 `missa_{date}.json`이 전례별 폴더에 따로 저장되어 서로 안 섞인다), `main()`의 폴더 생성·`_last_output_key`·저장 경로, `_log_dir_for`.
  OneDrive 복사(`copy_result_to_onedrive`)는 연도 폴더 + 결과 파일명을 쓰므로 변경이 없고, 파일명이 전례별로 다르다.

**③ 플래그 (`resolve_mass_flags`)**
- 반환 dict에 `is_christmas`(성인 + `date_str[4:] == '1225'`)를 추가한다. 달력상 일요일 판정(①)과 나머지 축은 그대로다:
  `copy_hymn_scores = is_calendar_sunday or is_christmas`(④만 확장). ②(`use_weekday_display` = 평일이면 미사 후 기도), ③(`include_2차봉헌` = 일요일이면 2차 봉헌)은 기존 식 그대로이므로
  - 12/25 평일인 해: ④=True, ②=True(미사 후 기도), ③=False(2차 봉헌 없음)
  - 12/25 일요일인 해: 일반 주일과 동일(④=True, ②=False, ③=True)
- 청년 경로는 변경 없음(`is_christmas`는 항상 False).
- `is_sunday_mass(date_str)`를 "악보·2차봉헌 필요 여부" 용도로 직접 부르던 호출부를 위 플래그로 치환한다:
  `parse_args`의 필수 번호 검증(이미 `include_2차봉헌` 사용, 오류 문구의 '주일/평일' 라벨만 수정), `find_files` 기본값, `main()`의 OneDrive 악보 검색(2곳)·`_ask_numbers_popup` 인자(2곳)·필수 악보 파일 검증.
  필수 악보 파일 검증은 `copy_hymn_scores` 기준으로 하되 `include_2차봉헌`이 거짓이면 `2차봉헌`을 대상에서 뺀다(번호 popup의 4종/5종 규칙과 일치).

**④ 템플릿 전제**
- 12/25가 평일인 해는 운영자가 **성탄용 별도 템플릿**을 참조 PPT로 고른다(2차 봉헌 슬라이드·삼종기도 슬라이드 없음, 미사 후 기도 슬롯은 평일 템플릿과 같은 구조).
  따라서 코드는 2차 봉헌 슬라이드를 **삭제하지 않는다**(`replace_성가`는 번호가 없는 종류를 건너뛴다). 템플릿 구조가 `find_sections()`가 인식하는 형태여야 한다는 것이 이 기능의 전제다.
- 12/25가 일요일인 해는 기존 주일 템플릿(2차 봉헌·삼종기도 포함)을 그대로 쓰며 미사 후 기도는 삽입하지 않는다.

**⑤ 입력 UI·CLI**
- `missa_gui.py`: `is_christmas_date(date_str)`(순수 함수)와 `_ask_liturgy_popup() -> str`(밤미사/새벽미사/낮미사 라디오(기본 밤미사) + 확인/취소 버튼, Esc·창 닫기도 취소, 취소 시 `RuntimeError`).
- 대화형(`_run_gui_mode`): 통합 입력 팝업이 날짜+파일을 반환한 직후, 성인미사이고 `is_christmas_date`이면 `_ask_liturgy_popup()`을 호출하고 취소(`RuntimeError`)되면 다른 팝업과 같이 `sys.exit(0)`. 결과는 `_preloaded_inputs['liturgy']`로 `main()`에 전달한다.
- CLI: `--전례 {밤미사,새벽미사,낮미사}` 추가. 성인미사+12/25에서 생략하면 `_ask_liturgy_popup()`, `--test`이면 오류 메시지 후 종료(`parse_args`의 `--test` 분기). 12/25가 아니거나 청년미사인 경우 `--전례`는 무시하고 경고만 출력한다.
  `parse_args()`의 반환 튜플에 `liturgy`가 추가되므로 이를 풀어 쓰는 `main()`과 기존 테스트의 언패킹을 함께 갱신한다(CLAUDE.md 규칙 20 — 헤드리스 테스트가 모달 앞에서 멈추지 않게 팝업 호출을 모킹).
- `_build_cli_replay_command`: `liturgy`가 있으면 `--전례 {liturgy}`를 덧붙여 재실행 커맨드가 같은 전례를 만든다.

**⑤-2 직접 호출 경로**: `main()`을 날짜 없이 직접 호출하는 fallback 분기에서도 12/25면 같은 전례 팝업을 띄운다(안 띄우면 기본 밤 미사 내용으로 조용히 만들어지기 때문).

**⑥ 변경하지 않는 것**: 화답송·복음환호송·독서 레이아웃 엔진, 청년 경로, `missa_updater.py` 화이트리스트(새 파일 없음), 성가 악보 복사 로직 자체(`copy_scores` 값만 달라짐).

**⑦ 테스트 계획(개요, 상세는 IMPLEMENTATION_PLAN)**: 프로그레션 테스트 — `output_folder_key` 접미사·`None` 하위호환, `resolve_mass_flags`의 12/25 평일(2026)/일요일(2033) 조합과 12/25가 아닌 날짜 불변, `fetch_html`의 목록 파싱(네트워크 없이 HTML 고정 샘플)과 전례 미발견 오류,
CLI `--전례` 4가지 경우(지정/생략+팝업 모킹/`--test` 생략 오류/무시+경고), 필수 악보 검증이 평일 12/25에서 2차 봉헌을 요구하지 않음. 사이트 실접속 검증은 선택 실행 1회(자동 테스트에서는 제외).

---

# 3부. 청년미사 전용 구현

청년미사(토요일 저녁) 지원은 2단계로 진행됐다: **1단계**(영문 복음 조회 + PDF 성가집→슬라이드,
독립 leaf 모듈 2개) → **2단계**(공유 파이프라인 함수에 `mass_type` 분기 추가 + `main()` 배선 +
배포/OneDrive 인증/전체 통합). 둘 다 완료됐다. 청년 전용 참조 PPT 127슬라이드(`Template_토요일
저녁 청년 주일미사_20260822_연중 제21주일.pptx`) 기준 슬라이드 인덱스 표는 §3.2 참고.

## 3.1 배포 전환

- **업데이트 메커니즘**: `missa_updater.py`(leaf) — `get_latest_commit_sha()`(GitHub API,
  인증 불필요·public repo) → `check_for_update()`(config.json의 `last_update_commit`과 비교)
  → `apply_update(sha)`(zip 다운로드 → 압축 해제 → 화이트리스트(`*.py`, `*.spec`, `VERSION`,
  `assets/`, 그리고 `docs/README_*_운영자.md` → 설치 폴더 최상위(이미 있는 이름만, 2026-10-05))만 복사). `config.json`/`output/`/`reference/`/`cache/`/`.git/`은 절대 덮어쓰지
  않는다. GUI의 "🔄 업데이트 확인" 링크에서 트리거.
- **배포 형태**: PyInstaller exe를 폐기하고 Python 인터프리터 + `.bat` 런처로 전환(§1.10) —
  `.py` 교체만으로 갱신되지 않는 exe 방식으로는 업데이트 메커니즘이 성립하지 않기 때문. 청년이 먼저 전환했고(2026-10-01)
  성인도 같은 방식으로 통일했다(2026-10-05, 요구사항 §3.1). 업데이터 화이트리스트(`*.py`, `*.spec`, `VERSION`, `assets/`)는
  성인·청년 공통이다.

## 3.2 `find_sections()` 청년 전용 3곳

전체 슬라이드 골격은 성인 로직과 공통이고(§1.3), 신규 로직이 필요한 곳은 정확히 3곳이다.

| 문제 | 실측 근거 | 해결 |
|---|---|---|
| 성가 title 탐지 | 진짜 title 6장은 `AUTO_SHAPE`, 우연히 텍스트가 같은 114번("파 견" 인사말)은 `PLACEHOLDER` | `_is_hymn_title_youth()` — shape 타입으로 구분(텍스트 "첫 매칭" 의존 금지) |
| 복음환호송 "가운데" 탐지 | 48/49/50번 전부 라벨 포함, 가운데(49)만 `○`로 시작, 앞뒤는 `©`만 | `_find_복음환호송_middle()` — `○` 포함 여부로 판별. 성인 템플릿에서도 참이라 어댑터 없이 대체 가능(회귀 없음) |
| 성체 2곡 콘텐츠 분리 | 구분 슬라이드 없이 title2가 content1 뒤에 바로 이어짐 | 콘텐츠 스캔 중 `_is_hymn_title_youth()`가 다시 참이 되는 지점을 곡 경계로 처리, `{htype}_songs`를 1~2곡 리스트로 반환 |

참조 PPT 슬라이드 인덱스(0-based, 127장): 12=입당title, 13-16=입당content, 49=복음환호송
가운데, 52=복음title(한글 인트로 유지), 53-55=복음content(영문), 56=복음종료(한글 클로징
자동 보존), 65=봉헌title, 66-69=봉헌content, 103=성체1title, 104-105=성체1content,
106=성체2title(기타), 107=성체2content, 109=2차봉헌title, 110-111=2차봉헌content,
112=2차봉헌 뒤 구분(`insert_공지사항()` 참조 지점), 114=파견 인사(PLACEHOLDER, title
아님), 116=파견title(AUTO_SHAPE), 117-119=파견content.

## 3.3 OneDrive 폴더 루트 3종 (2026-10-18 폴더 구조 개편)

OneDrive 접근은 **로컬 동기화 폴더 전용**이다. Graph API(`missa_onedrive.py`, MSAL 기기 코드 로그인)·원격 파일
브라우저·프리페치·다운로드 캐시·로그인 폴백은 모두 폐지·삭제됐다(`msal` 의존도 제거). 명세는
`SPECS/SPEC_OneDrive_폴더구조_개편.md`. 코드는 `missa_gui.py`의 한 절('OneDrive 폴더 루트 3종')에 모았고 하위 폴더
이름 상수는 이 절에만 있다.

- **루트 3종**: 공용(`00.공용 PPT`, 표지 하위 폴더 `09.가톨릭 성가`) · 성인(`10.성인 미사`, `10.기타 PPT문서`) ·
  청년(`20.청년 미사`, `2.성가`). `_ROOT_SPECS`(role → config 키·폴더명·표지·안내명), `_MASS_ROOT_ROLES`
  (성인=공용+성인, 청년=공용+청년), 프로세스 캐시 `_ROOTS`. 새 미사 유형은 두 표에 한 줄씩 추가한다.
- **조회·확정**: `get_root(role)`은 선택창 없이 캐시 → config(유효할 때만)를 반환한다. 선택창은 GUI 진입점
  `_run_gui_mode()`만 `ensure_ppt_roots(mass_type, ask_if_missing=True)`로 띄운다(CLAUDE.md 규칙 20). 필요한 루트만
  묻는다. 사용자가 상위 'PPT 문서'를 고르면 `_derive_roots()`가 `00./10./20.`을 찾아 모두 저장한다. 무효 선택은 안내
  후 재선택, 취소는 `False` → `_run_gui_mode()`가 안내(`_show_root_required_message`) 후 종료한다.
- **유효성**: `is_valid_ppt_root(role, path)` = 디렉터리 + 표지 하위 폴더 존재(`_find_child_dir`가 공백 유무 무시).
- **이관**: `_migrate_legacy_ppt_folder()`가 옛 `onedrive_ppt_folder`가 새 구조를 품은 경우에만 세 루트를 채우고 옛
  키를 지운다. 옛 구조('PPT 문서' 아래 `09.`/`10.`가 바로 있는 형태)는 유도 결과가 비어 선택창으로 간다.
  `onedrive_hymn_folder`/`onedrive_youth_hymn_folder`는 더 이상 읽지 않는다.
- **경로 규칙**: `ppt_subdir(kind, subfolder, year)`(`catholic_hymn`=`{공용}/09.가톨릭 성가/성가-악보버전`,
  `youth_hymn`=`{청년}/2.성가/{나주노 성가|야훼이레 성가}`, `adult_output`/`youth_output`=`{성인|청년}/{YYYY}`). 이미
  있는 폴더는 공백 차이를 무시한 실제 이름을 쓰고 없는 곳부터는 그대로 이어 붙인다(신규 폴더 생성 겸용). 루트가 없으면
  `RuntimeError`. `get_onedrive_hymn_folder()`는 이를 감싼 성인 호출부용 이름이다.
- **테스트**: 명세는 `tests/test_missa_progression.py`의 `test_fs_*`, 소비 동작은
  `tests/test_missa_youth_local_mode.py`. 루트 `conftest.py`가 모든 테스트의 `CONFIG_FILE`을 임시 파일로 바꾸고
  `_ROOTS`를 격리한다. 서브프로세스 실행(`tests/_gen_helper.py`)은 환경변수 `MISSA_CONFIG_FILE`로 임시 설정을 쓴다.

## 3.4 `config.json` 스키마 (OneDrive 관련)

| 키 | 의미 |
|---|---|
| `onedrive_common_folder` / `onedrive_adult_folder` / `onedrive_youth_folder` | 세 루트의 로컬 절대경로 |
| `browse_dirs` | `{행 id: 폴더}` — 첫 화면 '찾아보기'로 고른 폴더를 행별로 기억(행 id: `시작기도`·`미사후기도`·`공지사항`·`adult.ref_pptx`·`youth.ref_pptx`) |

옛 키(`onedrive_ppt_folder`·`onedrive_hymn_folder`·`onedrive_youth_hymn_folder`·`onedrive_hymn_path`·
`onedrive_youth_hymn_path`·`last_psalm_dir`)는 읽지 않는다(`onedrive_ppt_folder`는 이관 대상, `last_psalm_dir`은
화답송 행의 첫 시작 폴더로만 흡수된 뒤 삭제).

## 3.4.2 찾아보기 시작 폴더·행별 기억·결과창 복사 버튼

- **시작 폴더**: `browse_initial_dir(mass_type, key)` 우선순위 = `browse_dirs`(존재할 때만) → `_BROWSE_DEFAULTS`
  (행 id → 루트 role + 하위 경로: 시작기도·미사후기도 `{공용}/13.기도문`, 공지사항 `{공용}/11.공지사항 PPT문서`, 참조 PPT
  성인 `{성인}/10.기타 PPT문서/PPT 자동화/1.Template`·청년 `{청년}/1.Template`. 없는
  하위 폴더는 `resolve_browse_start_dir`가 있는 곳까지) → 루트 → `None`(OS 기본). `_browse()`가 모든 행에서
  `askopenfilename(initialdir=…)` 후 `remember_browse_dir()`로 선택 파일의 폴더를 저장한다.
- **결과 복사**: `result_copy_dir`/`result_copy_exists`/`copy_result_to_onedrive`(`shutil.copy2`, OneDrive 앱이 동기화) +
  버튼 핸들러 `_copy_result_with_ui`(루트 미설정이면 선택창 → 덮어쓰기 확인 → 복사 → 안내). `_show_result_window()`는
  '파일 열기' 바로 옆에 같은 글꼴의 복사 버튼을 둔다(색은 `_RESULT_BTN_COLORS`). `main()`이 `_last_output_mass[0]`에
  미사 유형을 기록한다.
- **PowerPoint 안내**: `_run_with_progress_window()`가 진행 창 첫머리에 `_POWERPOINT_NOTICE_TEXT` 라벨을 만들어
  `_POWERPOINT_NOTICE_SECONDS`(5)초 뒤 `after()`로 제거한다.

## 3.5 성가 PPT 조회

`find_youth_hymn_file(kind, subfolder, pattern)`가 `ppt_subdir(kind, subfolder)`를 `rglob('*.pptx')`로 검색해 패턴에
맞는 첫 파일을 반환한다(없으면 `None`, 잠금 파일 `~$` 제외). 가톨릭성가는 `catholic_hymn`, 나주노·야훼이레는
`youth_hymn`. 나주노·야훼이레를 새로 만들면 같은 폴더(`{청년}/2.성가/{출처 폴더}`)에 저장한다(업로드 없음). 성인
주일은 `get_onedrive_hymn_folder()`를 `rglob`한다.

## 3.6 성가 5종 × 4출처 — `replace_성가_youth(prs, 성가_선택)`

`resolve_youth_hymn_pptx(entry, htype) -> (Presentation|None, resolved_title)`가 출처별로
분기(`entry = {'출처', '번호', '제목'}`):

- **나주노/야훼이레**: §3.5로 기존 PPT 탐색, 없으면 `missa_youth_hymn_pdf.build_hymn_
  pptx()`로 생성 후 같은 폴더에 저장. 캐시 적중 여부와 무관하게 매번 `build_header_runs()`를
  다시 호출해 헤더를 이번 주 값(htype/제목)으로 강제 갱신.
- **가톨릭성가**: §3.5로 `'성가 {번호}(?!\\d)'` 패턴 검색. 제목 미입력 시 파일명
  (`성가 {번호} {제목}.pptx` 관례)에서 파싱해 폴백(2026-09-24 수정 — PDF 인덱스가 없어
  자동조회 불가능하므로 빈 문자열 방지). 헤더는 `_update_성가_header(..., label_override=
  _YOUTH_HEADER_LABEL.get(htype))`로 처리(청년 템플릿의 '2차봉헌' 콘텐츠 헤더가 공백 없는
  표기라 성인 `CANONICAL_LABEL`의 `'2차 봉헌'`과 다름).
- **기타**: `(None, entry['제목'])` — PPT 없음. 타이틀 슬라이드 텍스트만
  `_update_youth_title_slide(slide, htype, 출처, number, title)`(기존 단락 전부 제거 후
  `sz` 문자열(`'5200'`=라벨/`'3500'`=제목/`'2000'`=출처)로 run 템플릿을 찾아 재조립 — 문단
  순서가 아니라 크기로 식별)로 갱신하고, 가사 placeholder는 채우지 않는다. **콘텐츠 슬라이드는
  "손대지 않는다"가 아니라 "성체2 슬롯과 동일한 빈 placeholder로 강제 교체"한다**
  (`_capture_youth_blank_content_scratch_slide()`로 성체2 슬롯을 scratch로 복제해두고, 각
  '기타' 슬롯을 그 scratch로 교체 — 템플릿 기본 콘텐츠가 실제 악보 그림인 htype(예: 2차봉헌)에
  '기타'를 고르면 "손대지 않는다"가 곧 "지난주 그림이 남는다"가 되는 버그를 막기 위함).

`replace_성가_youth()`는 5개 htype을 처리한 뒤 여분의 곡 슬롯을 삭제하며, **곡 하나 처리할
때마다** `find_sections(mass_type='youth')`를 재호출한다(htype 단위가 아니라 곡 단위 —
슬라이드 삭제/복사로 인덱스가 계속 밀리므로).

## 3.7 영문 복음 레이아웃

- `missa_youth_gospel.get_youth_mass(content_date_str)`(리다이렉트 차단 — 3xx면
  `GospelFetchError`, 최종 경로가 요청 날짜와 다르면 에러) → `merge_youth_gospel_content()`가
  한글 JSON의 `복음.content` 자리에 영문 본문을 끼워 넣음 → 기존 `replace_reading_slides()`
  파이프라인에 그대로 태움.
- 영문 페이지 분배도 §1.4의 슬라이드 단위 채우기(COM 실측, 폴백 Pillow `_pil_line_starts()`)를 그대로
  쓴다. 분할과 검증은 **항상 같은 `box_px`**를 써야 한다 — 과거 페이지네이션에만 적용되던
  `_PIL_WRAP_SAFETY` 안전 마진(0.97)이 실제로 들어가는 단어까지 다음 슬라이드로 밀어내는 반대 방향
  버그를 만들어(20260926 슬라이드 54 "father's" 실사용 사례) 무력화됐고, 슬라이드 단위 구조 전환 뒤
  이 계수 자체가 없어졌다(CLAUDE.md "텍스트 배치를 결정하는 단계와 검증하는 단계는 반드시 같은 박스 폭을
  써야 한다" 원칙; 회귀 `test_y2_G1b_20260926_father_fits_first_page`).
- `get_json_data(content_date_str, mass_type='adult', input_date_str=None)` — 청년 호출부는
  `input_date_str`(사용자가 입력한 토요일)을 넘겨, JSON 캐시 폴더를 `output_folder_key(
  input_date_str or content_date_str, mass_type)`로 계산한다(파일명은 여전히
  `missa_{content_date_str}.json`). `_get_youth_english_mass(content_date_str, output_key)`가
  영문 JSON을 `missa_en_{content_date_str}.json`으로 같은 폴더에 캐시-우선 저장한다(과거엔
  메모리에서만 쓰이고 파일로 저장되지 않았다). 성인 호출부는 `input_date_str=None`이라 100%
  하위호환.

## 3.8 `main()` 청년 배선

- 미사 유형은 `--미사유형` CLI 플래그(`_dispatch_cli_or_gui()`가 `__main__` 최상단에서 처리)로
  정해지고, `_resolve_mass_type()`(`{'성인':'adult','청년':'youth'}`, 미지값은 `'adult'` 폴백)
  이 한글→영문 키를 변환한다.
- `_youth_content_date_str(date_str)`: 사용자 입력(토요일) +1일 → 콘텐츠 조회일(일요일).
  `resolve_mass_flags('youth', date_str)`에는 **토요일 그대로** 넘긴다(달력 판정 오염 방지).
- **청년 전용 방어 게이트**: adult의 "주일 5종 성가 악보 필수" 검증은 `mass_type == 'adult'`로
  좁혀져 있다(청년은 `files['성가']`를 쓰지 않음). 대신 `성가_선택`에 5종 중 하나라도 비어
  있으면 `sys.exit(1)`로 중단한다(`_ask_youth_hymn_popup()` 취소 시 `RuntimeError` — 무경고로
  빈 dict가 반환되면 성가 5종 전부가 조용히 스킵되는 것을 막는 2차 방어선).
- 결과 PPT는 `output/`에만 저장한다. 이전의 `_upload_youth_output_to_onedrive()`(자동 복사·Graph 업로드)는
  2026-10-03 삭제됐고, OneDrive 저장은 결과창 '원드라이브로 복사' 버튼(§3.4.2)이 맡는다.

## 3.10 청년 전용 테스트

`tests/test_missa_regression.py`에 `test_y2_`(25개, F/S/H/G/C군) +
`test_y2m_`(9개, main() 통합) 접두 테스트가 승격되어 있다. E~J그룹(실사용자 검수 후속) 다수는 청년미사 전용 경로라 관련 스코프 테스트로만 검증되고
(사용자 지시로 전체 회귀 실행이 매번 생략된 라운드가 많음), 최종적으로 B/A/C/D 그룹 승격
시점(2026-09-24)에 전체 스위트 322개 중 319 passed·3 deselected로 무회귀가 확인됐다. 상세
목록·리뷰 왕복은 `docs/missa_to_ppt 구현 계획 변경이력.md` 참고.

---

*OOXML 함정 재발 방지 규칙 전체는 `CLAUDE.md` 참고. 날짜순 상세 변경 이력(버그 발견 경위·
리뷰 라운드)은 `docs/missa_to_ppt 구현 계획 변경이력.md`. 원문(구 버전)은 `docs/archive/`.*
