# IMPLEMENTATION_PLAN

## 진행 중: 화답송 제목·절 묶음 + 높이 조정 최대 줄간격 (2026-12-11)

근거: `docs/SPECS/SPEC_성인미사.md` §2.4 화답송(제목·절 묶음)·입당송·복음환호송·영성체송 높이 조정(2026-12-11 승인).
성인·청년 공통(청년도 같은 `update_화답송`·`_adjust_fit_if_needed` 경로를 지남, 2026-12-11 리더 확인).
이전 계획: `docs/archive/IMPLEMENTATION_PLAN_20261210_실행기록손상검사.md`. 기준 커밋 `8121112`.

**진행 방식(사용자 지시 2026-12-11)**: PLAN은 사용자 리뷰 없이 바로 구현. 경량 경로(ppt-ooxml-specialist TDD →
ooxml-code-reviewer 독립 리뷰 **1회**). `mattpocock-skills:code-review` 게이트 없음, 전체 `pytest tests/` 없음
(관련 선택 실행만). 커밋은 사용자에게 묻는다.

- [x] 1. **화답송 제목 첫 콤마** — `missa_to_json.truncate_psalm_title`: `시편` 접두 조건 제거, 모든 제목을 첫 콤마 앞까지
      (콤마 없으면 그대로). 인수: `루카 1,46ㄴ-48.49-50.53-54(◎ 이사 61,10ㄱ 참조)` → `루카 1`, `시편 23(22),1-3ㄱ` → `시편 23(22)`,
      콤마 없음 → 원문. 기존 캐시 JSON(`output/20261213/missa_20261213.json`)은 재생성 시 다시 받아야 반영됨을 보고에 적는다
      (output/은 건드리지 않는다).
- [x] 2. **화답송 절 묶음** — `missa_content_updaters.update_화답송`의 절 분할(`content.split('\n')`): `○`·`◎`로 시작하지 않는
      줄은 앞 절에 띄어쓰기 하나로 이어 붙인다. 인수: 20261213 화답송 content → 절 4개, 넷째 절 = `○ 굶주린 … 돌려보내셨네. 당신
      자비를 … 돌보셨네. ◎`, 슬라이드 수 4장(이어지는 줄 단독 슬라이드 없음). 성인·청년 각각 1케이스. 넘침은 기존 COM 보정(규칙 28).
- [x] 3. **높이 조정 최대 줄간격** — `_adjust_fit_if_needed`(입당송·복음환호송·영성체송 공통): 침범 시 템플릿 줄간격에서 0.1씩
      낮추며 침범하지 않는 최대 줄간격(하한 1.0), 1.0에서도 침범하면 기존 글자 크기 축소. 판정은 COM 실측 우선(한계선 = 하단
      전례문 줄 top, 화답송 넘침 보정과 같은 기준), COM 불가면 기존 추정치(`_FIT_HEIGHT_SAFETY_MARGIN`). 침범 안 하면 무변경.
      인수: (a) 1.2에서 넘치고 1.1에서 맞는 본문 → 1.1(1.0 아님), (b) 1.0에서도 넘침 → 1.0+글자 축소(기존과 같음),
      (c) 안 넘침 → 서식 불변, (d) 청년 템플릿 영성체송 1케이스. 로그 `[높이조정] 줄간격 → 배수 1.1 …`.
- [x] 4. 독립 리뷰(ooxml-code-reviewer, 1회). 지적 반영 후 재리뷰 없음 — 리더가 반영 여부만 확인.
      → 결과: 조건부 통과(차단 0), 중요 2건 반영 — ① 첫 콤마 제목 규칙을 화답송에만(`parse_section`, 입당송·영성체송은 `시편`일 때만),
      ② 높이 조정 줄간격을 단락마다 자기 템플릿 값에서 0.1씩. 사소 1건(따로 떨어진 ◎ 줄) SPEC 문장대로 앞 절에 붙이도록 수정.
      나머지 사소(글자 축소 전 run 일괄, sz 없을 때 반복 probe, spcPts, real 테스트 try/finally)는 후속 과제. 리더가 반영 확인.
- [x] 5. 검증(리더): 관련 선택 실행(새 테스트 + `TestComVerify`·화답송·입당/영성체 관련 회귀 클래스), 20261213 성인·청년
      실제 생성으로 1~3 확인(임시 폴더, 저장소 output/ 불변). 안정된 테스트 회귀 승격.
      → 결과: 20261213 성인·청년 임시 폴더 생성 — 제목 `화 답 송   루카 1`, 넷째 절 한 단락(성인 4장·청년 3장), 영성체송 COM
      344pt < 경계 378pt라 템플릿 1.6/40pt 유지, 구조 검증·손상 검사 통과. `test_psalmgroup_*`·`test_fitlnspc_*`를
      `test_missa_regression.py` 끝으로 승격(전용 autouse 픽스처 `_pg_no_real_powerpoint`, 실측은 `test_fitlnspc_real_*`만).
      회귀 `-k "psalmgroup or fitlnspc or d3_ or refrain or 화답송"` 62 passed 1 skipped, progression `-k "psalmfmt or nopsalm or
      refrain"` 21 passed. `TestComVerify`는 ppt_com_verify를 바꾸지 않아 이번에 돌리지 않음.
- [x] 6. 문서 동기화: SPEC_성인미사 §2.4 상태, 청년 SPEC 교차 참조(필요 시), ARCHITECTURE의 `_adjust_fit_if_needed` 서술,
      module-notes. PLAN 체크.
      → 결과: SPEC_성인미사 §2.4(제목 규칙 화답송 한정, 첫 ○ 이전 줄·따로 떨어진 ◎ 줄 처리, 단락별 줄간격), SPEC_청년_결과PPT
      교차 참조 1줄, ARCHITECTURE §1.4(`_adjust_fit_if_needed`·`_measure_shape_bottom_emu`)·§2.1(절 묶음·제목), module-notes,
      CLAUDE.md 규칙 28에 줄간격 단락별 문장 추가 + `ooxml-pitfalls-log.md` 경위. 저장소 옛 캐시 JSON의 화답송 제목은 재생성 시 반영.

### 추가(2026-12-11, 같은 커밋 단위): 대체 후렴 제거 + ○ 단락 글자 축소
근거: SPEC_성인미사 §2.4 대체 후렴·서식 원칙·높이 조정(2026-12-11 승인). 성인·청년 공통. 진행 방식은 위와 같다(리뷰 1회, 전체 테스트 없음).

- [x] 7. **대체 후렴 제거** — `update_화답송`: 첫 `○` 이전에서 `또는` 줄을 만나면 그 줄과 첫 `○` 전까지의 줄을 버린다.
      인수: 20261102 화답송 content → 모든 장의 ◎ 단락 = `◎	주님은 나의 빛, 나의 구원이시다.`(`또는` 없음), 장 수 4(성인·청년),
      후렴 슬라이드(성인)도 같은 후렴. `또는` 없는 content는 기존과 같음.
- [x] 8. **화답송 글자 축소: ○ 라벨·본문 같은 크기** — 화답송 넘침 보정의 글자 축소 단계에서 ○ 단락의 라벨 run과 본문 run을
      같은 크기로 1pt씩(하한 16pt). ◎ 단락 크기 불변, run 개수·경계 유지. 인수: 줄간격 1.0에서도 넘치는 절 → ○ 단락 모든 run 크기
      동일(<32pt), ◎ 단락 37pt 유지.
- [x] 9. **복음환호송 글자 축소: ○ 단락만** — `_adjust_fit_if_needed`의 글자 축소 단계: 도형에 `○` 단락이 있으면 그 단락들의 run만
      같은 크기로 줄이고 ◎ 단락은 불변, 없으면 기존처럼 전 run. 인수: 성인 복음환호송 긴 ○ → ◎ 36pt 유지, ○ run 동일 크기 축소;
      청년 복음환호송(○만) 축소; 입당송·영성체송 기존 동작 불변.
- [x] 10. 독립 리뷰(ooxml-code-reviewer 1회) → 리더 반영 확인 → 관련 선택 실행·승격 → 문서 동기화(CLAUDE.md 규칙 28 문구에
      '글자 축소 단계는 ○ 라벨·본문 같은 크기' 예외, ARCHITECTURE, module-notes, pitfalls-log).
      → 결과: 리뷰 차단 0·중요 0·사소 5. 사소 1(크기 미상으로 축소를 건너뛸 때 로그가 ◎ 크기를 축소 결과처럼 적던 것) 리더가 수정.
      나머지(run 1개 ○ 단락 분기, endParaRPr sz 잔존, update→축소 통합 테스트)는 후속 과제. `test_altrefrain_*`·복음환호송/입당송
      `test_shrinkcircle_*`를 회귀(`test_psalmgroup_altrefrain_*`·`test_fitlnspc_shrinkcircle_*`)로 승격, 화답송 축소 테스트는
      `_psalmfmt_*` 헬퍼 때문에 progression에 둠. 선택 실행 79 passed 1 skipped(수정 후 44 passed). 문서 반영 완료.

### 테스트 대상 행동 (seam 확정)
| # | 행동 | seam |
|---|---|---|
| T1 | `truncate_psalm_title` 시편·찬가·콤마 없음 | 순수 함수 |
| T2 | 화답송 content(이어지는 줄 포함) → 슬라이드별 ○ 단락 텍스트·장 수 (성인·청년 템플릿) | python-pptx 파일 |
| T3 | `_adjust_fit_if_needed` 줄간격 선택: 실측 함수 주입(가짜 측정)으로 1.1 선택/1.0+축소/무변경 | 측정 함수 주입 |
| T4 | 실제 COM으로 영성체송 긴 본문(성인·청년 템플릿) → 하단 줄 침범 없음, 줄간격 ≥ 1.0 | COM(없으면 skip) |
| T5 | 대체 후렴 content → 슬라이드 ◎ 단락·장 수(성인·청년, 후렴 슬라이드) | python-pptx 파일 |
| T6 | 화답송·복음환호송 글자 축소 run 크기(가짜 측정 주입) | 측정 함수 주입 |
