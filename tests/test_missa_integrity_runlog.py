# -*- coding: utf-8 -*-
"""회귀 테스트 — PowerPoint 손상 검사 · 실행 로그 보존 · 실행 기록 OneDrive 보관.

test_missa_progression.py에서 승격(2026-12-10, regression-qa). 실제 PowerPoint가 필요한 테스트는 COM이 없으면
자동 skip("미검증(환경 제약)")이고, Tk 진행 창 테스트는 서브프로세스에서 돈다. 최상위 PowerPoint 통합 검사는
test_missa_regression.py::test_00_powerpoint_integrity.
"""
import io
import sys
from pathlib import Path

import pytest
import _gen_helper as _gen_fx

BASE = Path(__file__).resolve().parent.parent

# ===========================================================================
# PowerPoint 손상 검사 · 실행 로그 보존 · 실행 기록 OneDrive 보관 (2026-12-10, SPEC_실행기록_손상검사.md,
# ARCHITECTURE §1.11, IMPLEMENTATION_PLAN P1~P26). 손상 표본은 tmp_path에서 정상 생성 PPT를 고쳐 합성한다
# (저장소에 손상 파일을 두지 않는다).
# ===========================================================================

import copy as _ig_copy
import re
import zipfile as _ig_zip

from lxml import etree as _ig_etree

import missa_sections as _ig_sec
import ppt_com_verify as _ig_com

_IG_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_IG_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _ig_q(tag):
    return f"{{{_IG_A}}}{tag}"


@pytest.fixture(scope="module")
def ig_normal():
    """정상 결과 PPT(성인 평일 20260624, 65장) — 회귀 픽스처와 같은 경로로 임시 폴더에 생성한다."""
    import _gen_helper as _gen
    return _gen.generated_path("20260624")


def _ig_corrupt_a(root):
    # 11/23 성탄 밤 손상: rPr 안에서 fill이 effectLst 뒤(font 앞)에 있다.
    n = 0
    for r in root.iter(_ig_q("r")):
        rpr = r.find(_ig_q("rPr"))
        if rpr is None:
            rpr = _ig_etree.Element(_ig_q("rPr"))
            r.insert(0, rpr)
        for tag in ("solidFill", "noFill", "gradFill", "effectLst"):
            for e in rpr.findall(_ig_q(tag)):
                rpr.remove(e)
        font_idx = next((i for i, c in enumerate(rpr)
                         if _ig_etree.QName(c).localname in ("latin", "ea", "cs", "sym", "hlinkClick")), len(rpr))
        fill = _ig_etree.Element(_ig_q("solidFill"))
        _ig_etree.SubElement(fill, _ig_q("srgbClr")).set("val", "FFFFFF")
        rpr.insert(font_idx, fill)
        rpr.insert(font_idx, _ig_etree.Element(_ig_q("effectLst")))
        n += 1
    return n


def _ig_corrupt_b(root):
    # 12/01 성수축복 손상: <a:p>에서 endParaRPr 뒤에 run.
    for p in root.iter(_ig_q("p")):
        r = p.find(_ig_q("r"))
        if r is None:
            continue
        if p.find(_ig_q("endParaRPr")) is None:
            _ig_etree.SubElement(p, _ig_q("endParaRPr")).set("lang", "ko-KR")
        p.append(_ig_copy.deepcopy(r))
        return 1
    return 0


def _ig_make(src, dst, kind, slide_no):
    """src의 slide_no번째(표시 순서) 슬라이드를 kind(A/B/X)로 망가뜨린 사본을 dst에 쓴다."""
    part = _ig_sec.slide_xml_parts(str(src))[slide_no - 1]
    with _ig_zip.ZipFile(src) as zin, _ig_zip.ZipFile(dst, "w", _ig_zip.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                if kind == "X":
                    data = data[: len(data) // 2]
                else:
                    root = _ig_etree.fromstring(data)
                    assert (_ig_corrupt_a(root) if kind == "A" else _ig_corrupt_b(root)), "합성 대상 run 없음"
                    data = _ig_etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    return dst


def _ig_text_of(root):
    return re.sub(r"\s+", "", "".join(t.text or "" for t in root.iter(_ig_q("t"))))


def _ig_slide_with_text(path):
    """텍스트 run이 있는 슬라이드 번호 하나(가운데쯤) — 합성 대상."""
    from pptx import Presentation
    prs = Presentation(str(path))
    cands = [i for i, s in enumerate(prs.slides, 1) if _ig_text_of(s._element)]
    return cands[len(cands) // 2]


# --- P1~P5. 정적 구조 검사 ----------------------------------------------------

def test_integrity_slide_parts_follow_presentation_order(ig_normal):
    from pptx import Presentation
    parts = _ig_sec.slide_xml_parts(str(ig_normal))
    prs = Presentation(str(ig_normal))
    assert len(parts) == len(prs.slides)
    with _ig_zip.ZipFile(ig_normal) as z:
        for i, (part, slide) in enumerate(zip(parts, prs.slides), 1):
            assert _ig_text_of(_ig_etree.fromstring(z.read(part))) == _ig_text_of(slide._element), i
    # 이 표본은 zip 이름이 표시 순서와 다르다(python-pptx가 로드 때 이름을 다시 붙여서 partname으로는 못 찾는다).
    assert any(p != f"ppt/slides/slide{i}.xml" for i, p in enumerate(parts, 1))


def test_integrity_static_clean_on_generated(ig_normal):
    assert _ig_sec.static_order_violations(str(ig_normal)) == {}


def test_integrity_static_detects_rpr_fill_after_effectlst(ig_normal, tmp_path):
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "A.pptx", "A", n)
    v = _ig_sec.static_order_violations(str(bad))
    assert list(v) == [n]
    assert "rPr-order" in v[n]


def test_integrity_static_violation_is_warning_not_corrupt(ig_normal, tmp_path):
    """정적 순서 위반은 경고만 남기고 판정은 PowerPoint 왕복 결과를 따른다(2026-12-10 사용자 결정)."""
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "B.pptx", "B", n)
    called = []

    def _same_back(src, timeout_s):
        called.append(src)
        return Path(src).read_bytes()

    res = _ig_sec.check_pptx_integrity(str(bad), roundtrip=_same_back, com_status=lambda: (True, ""))
    assert called, "정적 위반이 있어도 PowerPoint 왕복은 계속한다"
    assert res.status == "ok"
    assert [w[0] for w in res.warnings] == [n]
    assert "구조 위반 경고" not in res.warnings[0][1]  # 사유 문구만(접두어는 출력 단계에서 붙인다)


def test_integrity_static_detects_run_after_endpararpr(ig_normal, tmp_path):
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "B.pptx", "B", n)
    v = _ig_sec.static_order_violations(str(bad))
    assert list(v) == [n]
    assert "p-endParaRPr-not-last" in v[n]


def test_integrity_malformed_xml_never_reaches_powerpoint(ig_normal, tmp_path):
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "X.pptx", "X", n)
    called = []
    res = _ig_sec.check_pptx_integrity(str(bad), roundtrip=lambda s, t: called.append(s),
                                       com_status=lambda: (True, ""))
    assert res.status == "corrupt"
    assert res.slides == [n]
    assert called == []


def test_integrity_unreadable_zip_is_corrupt_unspecified(tmp_path):
    bad = tmp_path / "zip.pptx"
    bad.write_bytes(b"not a zip")
    res = _ig_sec.check_pptx_integrity(str(bad), roundtrip=lambda s, t: pytest.fail("호출 금지"),
                                       com_status=lambda: (True, ""))
    assert res.status == "corrupt" and res.slides == []


# --- P6~P8. 서명 비교 -----------------------------------------------------------

def _ig_slide_xml(body):
    return _ig_etree.fromstring(
        f'<p:sld xmlns:p="{_IG_P}" xmlns:a="{_IG_A}"><p:cSld><p:spTree>{body}</p:spTree></p:cSld></p:sld>')


def _ig_sp(paras):
    return f'<p:sp><p:txBody><a:bodyPr/>{paras}</p:txBody></p:sp>'


_IG_WHITE = '<a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'


def test_signature_ignores_run_merge():
    two = _ig_slide_xml(_ig_sp(f'<a:p><a:r>{_IG_WHITE}<a:t>주님의 </a:t></a:r><a:r>{_IG_WHITE}<a:t>말씀</a:t></a:r></a:p>'))
    one = _ig_slide_xml(_ig_sp(f'<a:p><a:r>{_IG_WHITE}<a:t>주님의 말씀</a:t></a:r></a:p>'))
    assert _ig_sec.slide_signature(two) == _ig_sec.slide_signature(one)
    assert _ig_sec.diff_signatures([_ig_sec.slide_signature(two)], [_ig_sec.slide_signature(one)]) == []


def test_signature_detects_dropped_fill():
    src = _ig_slide_xml(_ig_sp(f'<a:p><a:r>{_IG_WHITE}<a:t>주님의 말씀</a:t></a:r></a:p>'))
    dropped = _ig_slide_xml(_ig_sp('<a:p><a:r><a:rPr><a:effectLst/></a:rPr><a:t>주님의 말씀</a:t></a:r></a:p>'))
    same = _ig_sec.slide_signature(src)
    assert _ig_sec.diff_signatures([same, same], [same, _ig_sec.slide_signature(dropped)]) == [2]


def test_signature_detects_text_shape_and_count_change():
    base = _ig_slide_xml(_ig_sp('<a:p><a:r><a:t>가나다</a:t></a:r></a:p>'))
    shorter = _ig_slide_xml(_ig_sp('<a:p><a:r><a:t>가나</a:t></a:r></a:p>'))
    more = _ig_slide_xml(_ig_sp('<a:p><a:r><a:t>가나다</a:t></a:r></a:p>') + _ig_sp(''))
    s = _ig_sec.slide_signature
    assert _ig_sec.diff_signatures([s(base)] * 3, [s(base), s(shorter), s(more)]) == [2, 3]
    assert _ig_sec.diff_signatures([s(base)] * 3, [s(base)] * 2) is None  # 슬라이드 수가 다르면 미특정


# --- P9. 조립: 왕복 결과 → 판정 --------------------------------------------------

def _ig_raise(exc):
    def _rt(src, timeout_s):
        raise exc
    return _rt


def test_integrity_result_states_from_roundtrip(ig_normal, tmp_path):
    on = lambda: (True, "")
    r = _ig_sec.check_pptx_integrity(str(ig_normal), roundtrip=_ig_raise(_ig_com.ComRoundtripFailed("열기 실패")),
                                     com_status=on)
    assert (r.status, r.slides) == ("corrupt", [])
    assert _ig_sec.integrity_error_message(r) == "결과 PPT가 PowerPoint에서 손상으로 열립니다(슬라이드 미특정)"
    r = _ig_sec.check_pptx_integrity(str(ig_normal), roundtrip=_ig_raise(_ig_com.ComRoundtripTimeout()), com_status=on)
    assert r.status == "timeout"
    # 왕복 사본의 슬라이드 수가 다르면 미특정 손상
    def _drop_last(src, timeout_s):
        out = tmp_path / "rt.pptx"
        from pptx import Presentation
        prs = Presentation(src)
        sid = prs.slides._sldIdLst[-1]
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
        prs.save(str(out))
        return out.read_bytes()
    r = _ig_sec.check_pptx_integrity(str(ig_normal), roundtrip=_drop_last, com_status=on)
    assert (r.status, r.slides) == ("corrupt", [])


def test_integrity_skipped_runs_no_check_at_all(ig_normal, tmp_path):
    """COM을 못 쓰거나 설정이 꺼져 있으면 정적 검사도 하지 않는다 — 깨진 XML이어도 skipped, 경고 없음."""
    bad = _ig_make(ig_normal, tmp_path / "X.pptx", "X", _ig_slide_with_text(ig_normal))
    r = _ig_sec.check_pptx_integrity(str(bad), roundtrip=lambda s, t: pytest.fail("호출 금지"),
                                     com_status=lambda: (False, "설정에서 COM 검증 꺼짐"))
    assert (r.status, r.reason, r.warnings) == ("skipped", "설정에서 COM 검증 꺼짐", [])
    # 왕복이 붙지 못하면(Dispatch 실패) 정적 경고도 버리고 skipped
    warn = _ig_make(ig_normal, tmp_path / "B.pptx", "B", _ig_slide_with_text(ig_normal))
    r = _ig_sec.check_pptx_integrity(str(warn), roundtrip=_ig_raise(_ig_com.ComRoundtripUnavailable("x")),
                                     com_status=lambda: (True, ""))
    assert r.status == "skipped" and r.warnings == []


def test_integrity_default_com_status_follows_config(ig_normal, monkeypatch):
    import missa_gui as _g
    monkeypatch.setattr(_g, "_com_verification_enabled", lambda: False)
    r = _ig_sec.check_pptx_integrity(str(ig_normal), roundtrip=lambda s, t: pytest.fail("호출 금지"))
    assert r.status == "skipped" and "꺼짐" in r.reason


# --- P12. 정리: 우리 인스턴스만, temp 문서 제외, shutdown은 helper를 기다린다 ----------

class _IgFakePres:
    def __init__(self, name):
        self.FullName = name

    def Close(self):
        pass


class _IgFakeApp:
    def __init__(self, names):
        self.docs = [_IgFakePres(n) for n in names]
        self.quit_called = False
        app = self

        class _Coll:
            @property
            def Count(self):
                return len(app.docs)

            def __call__(self, i):
                return app.docs[i - 1]
        self.Presentations = _Coll()

    def Quit(self):
        self.quit_called = True


@pytest.mark.parametrize("names, launched, expect_quit", [
    ([r"C:\Users\x\AppData\Local\Temp\missa_integrity_ab12\in.pptx"], True, True),   # 검사 사본은 사용자 문서가 아니다
    ([r"C:\Users\x\Documents\사용자 문서.pptx"], True, False),
    ([], False, False),                                                             # 사용자 인스턴스는 절대 Quit 안 함
])
def test_roundtrip_cleanup_respects_user_instance(monkeypatch, names, launched, expect_quit):
    app = _IgFakeApp(names)
    monkeypatch.setattr(_ig_com, "_app", app)
    monkeypatch.setattr(_ig_com, "_keepalive_presentation", None)
    monkeypatch.setattr(_ig_com, "_we_launched_app", launched)
    monkeypatch.setattr(_ig_com, "_unclosed_ours", 0)
    _ig_com._discard_app()
    assert app.quit_called is expect_quit


def test_shutdown_waits_for_inflight_helper(monkeypatch):
    import threading
    import time as _t
    order = []
    th = threading.Thread(target=lambda: (_t.sleep(0.6), order.append("helper")), daemon=True)
    monkeypatch.setattr(_ig_com, "_inflight_threads", [th])
    monkeypatch.setattr(_ig_com, "_discard_app", lambda: order.append("discard"))
    # 앞선 테스트가 이 프로세스에서 띄운 실제 PowerPoint(_app)가 있을 수 있다 — 여기서 CoUninitialize·캐시 초기화를 하면
    # 프로세스 종료 때 그 인스턴스를 Quit하지 못해 좀비가 남는다(실측). 상태를 격리하고 끝나면 되돌린다.
    monkeypatch.setattr(_ig_com, "_com_initialized", False)
    monkeypatch.setattr(_ig_com, "_available_cache", _ig_com._available_cache)
    th.start()
    _ig_com.shutdown()
    assert order == ["helper", "discard"]


# --- P10·P11. 실제 PowerPoint (없으면 skip) -------------------------------------

def _ig_powerpnt_pids():
    import subprocess
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
    return {line.split('","')[1] for line in out.splitlines() if line.startswith('"POWERPNT')}


@pytest.fixture
def ig_real_com():
    if not _ig_com.roundtrip_supported():
        pytest.skip("미검증(환경 제약): PowerPoint COM 없음")
    before = _ig_powerpnt_pids()
    yield before


def test_integrity_real_powerpoint_ok_within_10s(ig_normal, ig_real_com):
    r = _ig_sec.check_pptx_integrity(str(ig_normal), com_status=lambda: (True, ""))
    assert r.status == "ok", r
    assert r.warnings == []
    assert r.elapsed <= 10.0
    if not ig_real_com:
        # 검사가 띄운 PowerPoint는 검사 안에서 스스로 끝낸다(좀비 금지).
        import time as _t
        for _ in range(20):
            if not _ig_powerpnt_pids():
                break
            _t.sleep(0.5)
        assert not _ig_powerpnt_pids()
    else:
        assert ig_real_com <= _ig_powerpnt_pids(), "이미 떠 있던 PowerPoint를 닫으면 안 된다"


def test_integrity_real_powerpoint_detects_dropped_fill_slide(ig_normal, ig_real_com, tmp_path):
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "A.pptx", "A", n)
    r = _ig_sec.check_pptx_integrity(str(bad), com_status=lambda: (True, ""))
    assert r.status == "corrupt", r
    assert r.slides == [n]
    assert [w[0] for w in r.warnings] == [n]
    assert _ig_sec.integrity_error_message(r) == f"결과 PPT의 {n}번째 슬라이드가 손상되었습니다"


# --- P13·P14. main 배선(GUI·CLI) -------------------------------------------------

import missa_gui as _ig_gui
import missa_to_ppt as _ig_mtp


def _ig_main_run(monkeypatch, tmp_path, result, capsys):
    """성인 평일(20260624) main()을 슬라이드 조작 스텁으로 돌리고 손상 검사 결과만 주입한다."""
    import importlib
    import json as _json
    import shutil as _sh
    src = Path(__file__).resolve().parent.parent / "output" / "20260624"
    if not src.is_dir():
        pytest.skip("평일 고정 픽스처 없음")
    folder = tmp_path / "20260624"
    folder.mkdir()
    ref = next(f for f in src.iterdir() if f.suffix == ".pptx" and not f.name.startswith("20260624_")
               and "기도" not in f.name and "악보" not in f.name)
    _sh.copy(str(ref), str(folder / "ref.pptx"))
    _sh.copy(str(src / "missa_20260624.json"), str(folder / "missa_20260624.json"))
    monkeypatch.setattr(_ig_mtp, "OUTPUT_ROOT", str(tmp_path))
    calls = []
    importlib.import_module("test_missa_regression")._y2m_stub_all_mass_calls(monkeypatch, calls)
    checked = []
    monkeypatch.setattr(_ig_mtp, "check_pptx_integrity", lambda p, **k: (checked.append(p), result)[1])
    files = {"ref_pptx": folder / "ref.pptx", "시작기도": None, "미사후기도": None, "공지사항": None, "성가": {}}
    _ig_mtp._preloaded_inputs[0] = {"mass_type": "adult", "date_str": "20260624", "files": files,
                                    "hymn_numbers": {"입당": 1, "봉헌": 2, "성체": 3, "파견": 4}}
    monkeypatch.setattr("sys.argv", ["missa_to_ppt.py"])
    try:
        _ig_mtp.main()
    finally:
        _ig_mtp._preloaded_inputs[0] = None
    out = capsys.readouterr().out
    return folder, checked, out


def test_main_keeps_output_and_reports_corrupt_slide(monkeypatch, tmp_path, capsys):
    res = _ig_sec.IntegrityResult("corrupt", [7], "다름", [(7, "글자 속성(rPr) 자식 순서 위반")])
    folder, checked, out = _ig_main_run(monkeypatch, tmp_path, res, capsys)
    outs = list(folder.glob("20260624_*.pptx"))
    assert len(outs) == 1 and checked == [str(outs[0])]          # 저장된 결과 PPT를 검사하고, 지우지 않는다
    assert _ig_gui._last_integrity[0] is res
    assert "[오류] 결과 PPT의 7번째 슬라이드가 손상되었습니다" in out
    assert "구조 위반 경고: 슬라이드 7번(글자 속성(rPr) 자식 순서 위반)" in out
    # 검사는 구조 검증(8) 뒤에 한다
    assert out.index("[8] 검증") < out.index("[8.5] 손상 검사")


@pytest.mark.parametrize("res, line", [
    (_ig_sec.IntegrityResult("ok", elapsed=2.4), "손상 검사 통과 (2.4초)"),
    (_ig_sec.IntegrityResult("timeout"), "손상 검사 미완료(시간 초과)"),
    (_ig_sec.IntegrityResult("skipped", reason="설정에서 COM 검증 꺼짐"), "손상 검사 건너뜀(설정에서 COM 검증 꺼짐)"),
])
def test_main_logs_one_line_for_noncorrupt_status(monkeypatch, tmp_path, capsys, res, line):
    folder, _, out = _ig_main_run(monkeypatch, tmp_path, res, capsys)
    assert line in out
    assert "[오류]" not in out
    assert _ig_gui._last_integrity[0] is res


@pytest.mark.parametrize("status, warnings, code", [
    ("corrupt", [], 1),
    ("corrupt", [(3, "x")], 1),
    ("timeout", [], None),
    ("skipped", [], None),
    ("ok", [(3, "x")], None),
])
def test_cli_exit_code_by_integrity_status(monkeypatch, capsys, status, warnings, code):
    res = _ig_sec.IntegrityResult(status, [5] if status == "corrupt" else [], "", warnings)
    monkeypatch.setattr("sys.argv", ["missa_to_ppt.py", "20260624"])
    monkeypatch.setattr(_ig_mtp, "main", lambda: _ig_gui._last_integrity.__setitem__(0, res))
    if code is None:
        _ig_mtp._dispatch_cli_or_gui()
    else:
        with pytest.raises(SystemExit) as ei:
            _ig_mtp._dispatch_cli_or_gui()
        assert ei.value.code == code
        assert "결과 PPT의 5번째 슬라이드가 손상되었습니다" in capsys.readouterr().err


def _ig_gui_stubs(monkeypatch, shown, integrity, out_err=("진행 로그", None)):
    monkeypatch.setattr(_ig_mtp, "ensure_ppt_roots", lambda mt, ask_if_missing=False: True)
    monkeypatch.setattr(_ig_mtp, "_ask_combined_input_popup", lambda mass_type: ("20260624", {"성가": {}}))
    monkeypatch.setattr(_ig_mtp, "_ask_numbers_popup", lambda d, s: {})

    def _progress(fn, **k):
        _ig_gui._last_integrity[0] = integrity
        return out_err
    monkeypatch.setattr(_ig_mtp, "_run_with_progress_window", _progress)
    monkeypatch.setattr(_ig_mtp, "_show_result_window", lambda *a, **k: shown.append((a, k)))
    monkeypatch.setattr(_ig_mtp, "_begin_run_log", lambda *a, **k: None)


def test_gui_corrupt_result_shows_error_window_with_slide_and_warnings(monkeypatch):
    shown = []
    res = _ig_sec.IntegrityResult("corrupt", [12], "", [(12, "단락 끝 속성(endParaRPr) 뒤에 다른 요소가 있음")])
    _ig_gui_stubs(monkeypatch, shown, res)
    _ig_mtp._run_gui_mode("성인")
    ((args, kw),) = shown
    assert args[0] == "오류 발생" and kw.get("is_error") is True
    assert "결과 PPT의 12번째 슬라이드가 손상되었습니다" in args[1]
    assert "구조 위반 경고: 슬라이드 12번(단락 끝 속성(endParaRPr) 뒤에 다른 요소가 있음)" in args[1]


def test_gui_warnings_only_keeps_done_window(monkeypatch):
    shown = []
    _ig_gui_stubs(monkeypatch, shown, _ig_sec.IntegrityResult("ok", warnings=[(4, "x")]),
                  out_err=("...\n  [경고] 구조 위반 경고: 슬라이드 4번(x)\n", None))
    _ig_mtp._run_gui_mode("성인")
    ((args, kw),) = shown
    assert args[0] == "완료" and not kw.get("is_error")
    assert "구조 위반 경고: 슬라이드 4번(x)" in args[1]


# --- P15~P17. 실행 로그 세션(RunLog) ---------------------------------------------

def test_runlog_flushes_each_write(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    rl = _ig_gui.RunLog.start("20261225", "20261225_밤미사")
    try:
        assert rl.path == Path("output") / "20261225_밤미사" / "log" / f"20261225_{rl.ts}.txt"
        assert rl.path.is_file()                       # 진행 창이 뜨기 전에 이미 파일이 있다
        assert re.fullmatch(r"\d{6}", rl.ts)
        rl.write("[1] 첫 줄\n")
        assert Path(rl.path).read_text(encoding="utf-8") == "[1] 첫 줄\n"   # 다른 핸들로 바로 보인다
        rl.write("[2] 둘째 줄\n")
        assert Path(rl.path).read_text(encoding="utf-8").endswith("[2] 둘째 줄\n")
    finally:
        rl.finish("[종료] 완료")


def test_runlog_survives_hard_kill(tmp_path):
    import subprocess
    import sys as _sys
    child = (
        "import sys, time\n"
        f"sys.path.insert(0, {str(Path(__file__).resolve().parent.parent)!r})\n"
        "import missa_gui\n"
        "rl = missa_gui.RunLog.start('20260624', '20260624')\n"
        "rl.write('[1] 파일 확인\\n'); rl.write('[2] JSON 로딩\\n')\n"
        "print(rl.path, flush=True)\n"
        "time.sleep(60)\n"
    )
    script = tmp_path / "child.py"
    script.write_text(child, encoding="utf-8")
    p = subprocess.Popen([_sys.executable, str(script)], cwd=tmp_path, stdout=subprocess.PIPE,
                         stderr=subprocess.PIPE, text=True, encoding="utf-8")
    try:
        line = p.stdout.readline().strip()
        assert line, f"자식 프로세스가 로그를 열지 못함: {p.stderr.read() if p.poll() is not None else ''}"
        path = tmp_path / line
    finally:
        p.kill()
        p.wait(10)
    text = path.read_text(encoding="utf-8")
    assert text == "[1] 파일 확인\n[2] JSON 로딩\n"
    assert "[종료]" not in text


def test_runlog_finish_and_append_line(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    rl = _ig_gui.RunLog.start("20260624", "20260624")
    rl.write("진행\n")
    rl.finish("[종료] 사용자 중단")
    rl.write("닫힌 뒤 쓰기는 무시\n")
    rl.append_line("[보관] 복사 실패: 루트 없음")
    assert rl.path.read_text(encoding="utf-8") == "진행\n[종료] 사용자 중단\n[보관] 복사 실패: 루트 없음\n"


def _ig_run_tk_child(tmp_path, body: str) -> dict:
    """Tk 창을 띄우는 시나리오를 새 프로세스에서 돌린다. pytest 출력 캡처 아래에서 한 프로세스가 Tk 창을 여러 번 만들면
    init.tcl을 못 읽는 간헐 실패가 있다(HEAD의 _run_with_progress_window도 같음, 2026-12-10 확인). body는 RESULT(dict)를 채운다."""
    import json as _json
    import subprocess
    import sys as _sys
    script = tmp_path / "tk_child.py"
    script.write_text(
        "import json, sys\n"
        f"sys.path.insert(0, {str(Path(__file__).resolve().parent.parent)!r})\n"
        "import missa_gui as gui\n"
        + body +
        "\nsys.__stdout__.write('@@RESULT@@' + json.dumps(RESULT, ensure_ascii=False) + '\\n')\n",
        encoding="utf-8")
    r = subprocess.run([_sys.executable, str(script)], cwd=tmp_path, capture_output=True, text=True,
                       encoding="utf-8", timeout=120)
    marks = [ln for ln in r.stdout.splitlines() if ln.startswith("@@RESULT@@")]
    assert r.returncode == 0 and marks, f"exit={r.returncode}\n{r.stdout[-2000:]}\n{r.stderr[-2000:]}"
    return _json.loads(marks[-1][len("@@RESULT@@"):])


_IG_TEE_CHILD = '''
from tkinter import messagebox
messagebox.showerror = lambda *a, **k: None
rl = gui.RunLog.start("20260624", "20260624")

def _main():
    print("[1] 파일 확인 중")
    print("경고 한 줄", file=sys.stderr)
    raise ValueError("일부러 낸 오류")
out, err = gui._run_with_progress_window(_main, run_log=rl)
text_before_finish = rl.path.read_text(encoding="utf-8")
rl.finish("[종료] 오류: " + err)
gui._last_date_str[0] = "20260624"
gui._last_output_key[0] = "20260624"
gui._show_result_window("오류 발생", err, is_error=True)
RESULT = {"err": err, "out": out, "text": text_before_finish,
          "logs": sorted(p.name for p in rl.path.parent.iterdir()), "log_name": rl.path.name}
'''


def test_progress_window_tees_log_and_traceback_into_session_file(tmp_path):
    """진행 창의 stdout/stderr가 세션 파일로 바로 가고, 예외 트레이스백도 파일에 남는다. 결과창은 로그 파일을 새로 만들지 않는다."""
    r = _ig_run_tk_child(tmp_path, _IG_TEE_CHILD)
    assert r["err"] == "ValueError: 일부러 낸 오류"
    assert "[1] 파일 확인 중" in r["text"] and "경고 한 줄" in r["text"]
    assert "Traceback" in r["text"] and "ValueError: 일부러 낸 오류" in r["text"]
    assert "[1] 파일 확인 중" in r["out"]                # 결과창용 텍스트는 그대로 돌려준다
    assert r["logs"] == [r["log_name"]]                  # 같은 실행에 로그 파일 하나


@pytest.mark.parametrize("integrity, out_err, ending", [
    (None, ("진행\n", None), "[종료] 완료"),
    (None, ("진행\n", "ValueError: 깨짐\n둘째 줄"), "[종료] 오류: ValueError: 깨짐"),
    (_ig_sec.IntegrityResult("corrupt", [3]), ("진행\n", None),
     "[종료] 오류: 결과 PPT 손상(결과 PPT의 3번째 슬라이드가 손상되었습니다)"),
])
def test_gui_mode_starts_log_before_progress_and_ends_with_one_line(monkeypatch, tmp_path, integrity, out_err, ending):
    monkeypatch.chdir(tmp_path)
    shown, order = [], []
    _ig_gui_stubs(monkeypatch, shown, integrity, out_err)
    monkeypatch.setattr(_ig_mtp, "_ask_combined_input_popup", lambda mass_type: ("20261225", {"성가": {}}))
    monkeypatch.setattr(_ig_mtp, "_ask_liturgy_popup", lambda: "밤미사")
    sessions = []

    def _begin(date_str, key):
        order.append("log")
        rl = _ig_gui.RunLog.start(date_str, key)
        sessions.append(rl)
        return rl
    monkeypatch.setattr(_ig_mtp, "_begin_run_log", _begin)
    inner = _ig_mtp._run_with_progress_window

    def _progress(fn, run_log=None):
        order.append("progress")
        assert run_log is sessions[0]
        run_log.write(out_err[0])
        return inner(fn, run_log=run_log)
    monkeypatch.setattr(_ig_mtp, "_run_with_progress_window", _progress)
    monkeypatch.setattr(_ig_gui, "archive_run_folder", lambda *a, **k: (True, "보관됨"), raising=False)
    _ig_mtp._run_gui_mode("성인")
    assert order == ["log", "progress"]
    (rl,) = sessions
    assert rl.path.parent == Path("output") / "20261225_밤미사" / "log"
    lines = rl.path.read_text(encoding="utf-8").splitlines()
    assert lines[0] == "진행"
    assert ending in lines
    assert len(list(rl.path.parent.iterdir())) == 1


# --- P19~P21. 진행 창 X → 확인 → 협조적 취소 ----------------------------------------

def test_cancel_raises_once_past_except_exception():
    import threading
    assert issubclass(_ig_gui.UserCancelled, BaseException)
    assert not issubclass(_ig_gui.UserCancelled, Exception)
    _ig_gui._arm_cancel(threading.current_thread())
    try:
        _ig_gui.request_cancel()

        def _swallow_like_com_fallback():
            try:
                _ig_gui._report_progress(50, "x")
            except Exception:
                return "삼켜짐"
            return "통과"
        with pytest.raises(_ig_gui.UserCancelled):
            _swallow_like_com_fallback()
        _ig_gui._report_progress(60, "y")                 # 한 번만 던진다(정리 코드의 print를 다시 끊지 않게)
        tee = _ig_gui._TeeStream(io.StringIO(), None)
        tee.write("정리 중\n")
        assert tee.getvalue() == "정리 중\n"
    finally:
        _ig_gui._arm_cancel(None)


def test_cancel_tee_write_raises_only_in_worker_thread():
    import threading
    other = threading.Thread(target=lambda: None)
    _ig_gui._arm_cancel(other)                            # worker가 아닌 스레드(메인·helper)는 던지지 않는다
    try:
        _ig_gui.request_cancel()
        tee = _ig_gui._TeeStream(io.StringIO(), None)
        tee.write("메인 스레드\n")
        _ig_gui._arm_cancel(threading.current_thread())
        _ig_gui.request_cancel()
        with pytest.raises(_ig_gui.UserCancelled):
            tee.write("worker\n")
        tee.write("다음 줄\n")
        assert "다음 줄" in tee.getvalue()
    finally:
        _ig_gui._arm_cancel(None)


def test_cancel_removes_only_partial_output(tmp_path, monkeypatch):
    partial = tmp_path / "20260624_x.pptx"
    partial.write_bytes(b"half")
    monkeypatch.setattr(_ig_gui, "_pending_output_path", [partial])
    monkeypatch.setattr(_ig_gui, "_last_output_path", [None])
    assert _ig_gui._remove_partial_output() is True
    assert not partial.exists()
    # 저장 전에 취소됐으면(대기 경로 없음) 이전 실행의 결과를 건드리지 않는다
    old = tmp_path / "old.pptx"
    old.write_bytes(b"old")
    monkeypatch.setattr(_ig_gui, "_pending_output_path", [None])
    assert _ig_gui._remove_partial_output() is False and old.exists()
    # 완료된 뒤면 지우지 않는다
    monkeypatch.setattr(_ig_gui, "_pending_output_path", [old])
    monkeypatch.setattr(_ig_gui, "_last_output_path", [old])
    assert _ig_gui._remove_partial_output() is False and old.exists()


_IG_CLOSE_CHILD = '''
import time
from tkinter import messagebox
asked = []
messagebox.askyesno = lambda title, msg, **k: (asked.append([title, msg]), ANSWER)[1]
orig_center = gui._center_window

def _center(root):
    orig_center(root)
    cmd = root.protocol("WM_DELETE_WINDOW")
    assert cmd, "진행 창에 닫기 처리기가 없다"
    root.after(300, lambda: root.tk.call(cmd))   # 합성 클릭 대신 닫기 처리기를 직접 부른다(규칙 21)
gui._center_window = _center
steps = []

def _main():
    for i in range(40):
        print(f"단계 {i}")
        steps.append(i)
        time.sleep(0.05)
out, err = gui._run_with_progress_window(_main)
RESULT = {"asked": asked, "steps": len(steps), "cancelled": err is gui.RUN_CANCELLED, "err": None if err is gui.RUN_CANCELLED else err,
          "out_has_first": "단계 0" in out}
'''


def test_progress_window_close_asks_then_cancels(tmp_path):
    r = _ig_run_tk_child(tmp_path, "ANSWER = True\n" + _IG_CLOSE_CHILD)
    assert r["asked"] == [["중단 확인", "PPT 생성을 중단할까요?"]]
    assert r["cancelled"] is True
    assert r["steps"] < 40
    assert r["out_has_first"]


def test_progress_window_close_no_keeps_running(tmp_path):
    r = _ig_run_tk_child(tmp_path, "ANSWER = False\n" + _IG_CLOSE_CHILD)
    assert len(r["asked"]) == 1
    assert r["cancelled"] is False and r["err"] is None and r["steps"] == 40


def test_gui_mode_cancel_logs_removes_partial_and_shows_no_result(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)
    shown = []
    _ig_gui_stubs(monkeypatch, shown, None)
    partial = tmp_path / "partial.pptx"
    sessions = []
    monkeypatch.setattr(_ig_mtp, "_begin_run_log",
                        lambda d, k: (sessions.append(_ig_gui.RunLog.start(d, k)), sessions[-1])[1])

    def _progress(fn, run_log=None):
        run_log.write("[7] 저장\n")
        partial.write_bytes(b"half")
        _ig_gui._pending_output_path[0] = partial
        _ig_gui._last_output_path[0] = None
        return "[7] 저장\n", _ig_gui.RUN_CANCELLED
    monkeypatch.setattr(_ig_mtp, "_run_with_progress_window", _progress)
    archived = []
    monkeypatch.setattr(_ig_gui, "archive_run_folder", lambda *a: (archived.append(a), (True, "x"))[1], raising=False)
    try:
        _ig_mtp._run_gui_mode("성인")
    finally:
        _ig_gui._pending_output_path[0] = None
    assert shown == []                                   # 결과창 없음
    assert not partial.exists()
    assert sessions[0].path.read_text(encoding="utf-8").splitlines()[-2:] == ["[종료] 사용자 중단", "[보관] x에 복사"]
    assert len(archived) == 1


# --- P18·P22~P26. 실행 기록 OneDrive 보관 ---------------------------------------------

def test_archive_folder_name_sanitized():
    assert _ig_gui.archive_folder_name("20261225_밤미사", "052514", "wamoon", "SCOTT-PC") == \
        "20261225_밤미사_052514_wamoon@SCOTT-PC"
    assert _ig_gui.archive_folder_name("20260624", "070102", 'a/b:c*?"<>|\\d', "PC") == \
        "20260624_070102_a-b-c-------d@PC"


_IG_ACCOUNTS = [
    {"name": "Business1", "email": "", "mounts": [r"C:\Users\x\OneDrive"]},             # 이메일 없는 계정은 후보 아님
    {"name": "Personal", "email": "wamoon@example.com", "mounts": [r"C:\Users\x\OneDrive"]},
    {"name": "Business2", "email": "kim@corp.example", "mounts": [r"C:\Users\x\OneDrive - Corp"]},
]


@pytest.mark.parametrize("root, expected", [
    (r"C:\Users\x\OneDrive\PPT 문서\10.성인 미사", "wamoon"),
    (r"C:\Users\x\OneDrive - Corp\PPT\20.청년 미사", "kim"),      # 'OneDrive'가 접두사처럼 보여도 폴더 경계로 판단
    (r"D:\다른 곳\10.성인 미사", "kim"),                          # 매칭 없음 → 이름순 첫 이메일 계정
    (None, "kim"),
])
def test_pick_onedrive_id_rules(root, expected):
    assert _ig_gui.pick_onedrive_id(_IG_ACCOUNTS, root, "Scott") == expected


def test_pick_onedrive_id_falls_back_to_login_name():
    assert _ig_gui.pick_onedrive_id([], r"C:\x", "Scott") == "Scott"
    assert _ig_gui.pick_onedrive_id(_IG_ACCOUNTS[:1], r"C:\Users\x\OneDrive\a", "Scott") == "Scott"


def _ig_archive_env(monkeypatch, tmp_path, with_root=True):
    out_root = tmp_path / "output"
    src = out_root / "20261225_밤미사"
    (src / "log").mkdir(parents=True)
    (src / "20261225_주님 성탄 대축일.pptx").write_bytes(b"ppt")
    (src / "missa_20261225.json").write_text("{}", encoding="utf-8")
    (src / "ref.pptx").write_bytes(b"ref")
    (src / "log" / "20261225_052000.txt").write_text("이전 실행", encoding="utf-8")
    (src / "log" / "20261225_052514.txt").write_text("이번 실행", encoding="utf-8")
    (src / "~$20261225_주님 성탄 대축일.pptx").write_bytes(b"lock")
    monkeypatch.setattr(_ig_gui, "OUTPUT_ROOT", str(out_root))
    adult = tmp_path / "OneDrive" / "10.성인 미사"
    adult.mkdir(parents=True)
    if with_root:
        monkeypatch.setitem(_ig_gui._ROOTS, "adult", adult)
    monkeypatch.setattr(_ig_gui, "onedrive_account_id", lambda root: "wamoon")
    monkeypatch.setattr(_ig_gui, "_computer_name", lambda: "SCOTT-PC")
    return src, adult


def _ig_tree(p):
    return sorted(str(f.relative_to(p)) for f in p.rglob("*") if f.is_file())


def test_archive_copies_whole_output_folder(monkeypatch, tmp_path):
    src, adult = _ig_archive_env(monkeypatch, tmp_path)
    ok, dest = _ig_gui.archive_run_folder("adult", "20261225", "20261225_밤미사", "052514")
    assert ok, dest
    dest = Path(dest)
    assert dest == adult / "2026" / "log" / "20261225_밤미사_052514_wamoon@SCOTT-PC"
    expected = [n for n in _ig_tree(src) if not Path(n).name.startswith("~$")]
    assert _ig_tree(dest) == expected
    assert (dest / "log" / "20261225_052000.txt").read_text(encoding="utf-8") == "이전 실행"
    ok2, dest2 = _ig_gui.archive_run_folder("adult", "20261225", "20261225_밤미사", "061000")
    assert ok2 and Path(dest2) != dest
    assert len(list((adult / "2026" / "log").iterdir())) == 2   # 실행마다 새 보관 폴더


def test_archive_failure_is_warning_only(monkeypatch, tmp_path):
    _ig_archive_env(monkeypatch, tmp_path, with_root=False)
    ok, why = _ig_gui.archive_run_folder("adult", "20261225", "20261225_밤미사", "052514")
    assert ok is False and "설정되지 않음" in why
    src, adult = _ig_archive_env(monkeypatch, tmp_path / "b")
    ok, why = _ig_gui.archive_run_folder("adult", "20261225", "없는폴더", "052514")
    assert ok is False and why


@pytest.mark.parametrize("ending", ["done", "error", "cancel"])
@pytest.mark.parametrize("archive_ok", [True, False])
def test_gui_mode_logs_and_archives_on_every_ending(monkeypatch, tmp_path, ending, archive_ok):
    monkeypatch.chdir(tmp_path)
    shown, events = [], []
    _ig_gui_stubs(monkeypatch, shown, None)
    sessions = []
    monkeypatch.setattr(_ig_mtp, "_begin_run_log",
                        lambda d, k: (sessions.append(_ig_gui.RunLog.start(d, k)), sessions[-1])[1])
    err = {"done": None, "error": "RuntimeError: 깨짐", "cancel": _ig_gui.RUN_CANCELLED}[ending]
    monkeypatch.setattr(_ig_mtp, "_run_with_progress_window",
                        lambda fn, run_log=None: (run_log.write("진행\n"), ("진행\n", err))[1])

    def _archive(mass, date_str, key, ts):
        rl = sessions[0]
        events.append(("archive", rl.closed, rl.path.read_text(encoding="utf-8").splitlines()[-1]))
        assert (mass, date_str, key, ts) == ("adult", "20260624", "20260624", rl.ts)   # P18: 로그 파일과 같은 ts
        return (True, r"C:\OneDrive\10.성인 미사\2026\log\x") if archive_ok else (False, "루트 없음")
    monkeypatch.setattr(_ig_gui, "archive_run_folder", _archive)
    _ig_mtp._run_gui_mode("성인")

    (rl,) = sessions
    assert rl.path.name == f"20260624_{rl.ts}.txt"
    ((_, closed, last),) = events
    assert closed is True and last.startswith("[종료]")          # 로그를 닫은 뒤에 보관한다
    lines = rl.path.read_text(encoding="utf-8").splitlines()
    assert lines[-1] == ("[보관] C:\\OneDrive\\10.성인 미사\\2026\\log\\x에 복사" if archive_ok
                         else "[보관] 복사 실패: 루트 없음")
    if ending == "cancel":
        assert shown == []
        return
    ((args, kw),) = shown
    assert args[0] == ("완료" if ending == "done" else "오류 발생")
    warn = "[경고] 실행 기록을 OneDrive에 보관하지 못했습니다: 루트 없음"
    assert (warn in args[1]) is (not archive_ok)



# --- 리뷰 1차 반영(02b_review_report.md) ------------------------------------------------

class _IgFakeComError(Exception):
    """pywintypes.com_error 흉내: hresult, excepinfo(…, scode) 속성."""

    def __init__(self, hresult, text="", scode=None):
        self.hresult = hresult
        self.excepinfo = (0, "Microsoft PowerPoint", text, None, 0, scode) if scode is not None else None
        super().__init__(hresult, text, self.excepinfo, None)


class _IgRtApp:
    """helper(_roundtrip_in_thread)가 쓰는 PowerPoint Application 표면만 흉내 낸다."""

    def __init__(self, user_docs=(), open_errors=(), save_errors=()):
        self.quit_calls = 0
        self.added = 0
        self.open_calls = 0
        self.Visible = False
        self.open_errors = list(open_errors)
        self.save_errors = list(save_errors)
        app = self

        class _Pres:
            def __init__(s, name):
                s.FullName = name

            def SaveCopyAs(s, out):
                if app.save_errors:
                    e = app.save_errors.pop(0)
                    if e is not None:
                        raise e
                Path(out).write_bytes(b"COPY")

            def Close(s):
                app.docs.remove(s)

        class _Coll:
            @property
            def Count(s):
                return len(app.docs)

            def __call__(s, i):
                return app.docs[i - 1]

            def Add(s, WithWindow=False):
                p = _Pres("Presentation1")
                app.docs.append(p)
                app.added += 1
                return p

            def Open(s, path, **k):
                app.open_calls += 1
                if app.open_errors:
                    e = app.open_errors.pop(0)
                    if e is not None:
                        raise e
                p = _Pres(path)
                app.docs.append(p)
                return p

        self.docs = [_Pres(n) for n in user_docs]
        self.Presentations = _Coll()

    def Quit(self):
        self.quit_calls += 1


def _ig_fake_com(monkeypatch, app, active):
    import sys as _sys
    import types
    pc = types.ModuleType("pythoncom")
    pc.CoInitialize = lambda: None
    pc.CoUninitialize = lambda: None
    client = types.ModuleType("win32com.client")

    def _get_active(name):
        if active:
            return app
        raise _IgFakeComError(-2147221021)          # MK_E_UNAVAILABLE
    client.GetActiveObject = _get_active
    client.Dispatch = lambda name: app
    w = types.ModuleType("win32com")
    w.client = client
    monkeypatch.setitem(_sys.modules, "pythoncom", pc)
    monkeypatch.setitem(_sys.modules, "win32com", w)
    monkeypatch.setitem(_sys.modules, "win32com.client", client)
    monkeypatch.setattr(_ig_com, "_ROUNDTRIP_RETRY_DELAY_S", 0.0, raising=False)


def _ig_rt(tmp_path, monkeypatch, app, active):
    _ig_fake_com(monkeypatch, app, active)
    src = tmp_path / "src.pptx"
    src.write_bytes(b"PK")
    work = tmp_path / "work"
    work.mkdir()
    return _ig_com._roundtrip_in_thread(str(src), str(work))


# 1) 일시적 COM 오류는 손상이 아니다 — 1회 재시도 후에도 실패하면 '검사 못 함'(skipped)

_IG_TRANSIENT = [
    _IgFakeComError(-2147418111),                                    # RPC_E_CALL_REJECTED 0x80010001
    _IgFakeComError(-2147417846),                                    # RPC_E_SERVERCALL_RETRYLATER 0x8001010A
    _IgFakeComError(-2147417848),                                    # RPC_E_DISCONNECTED 0x80010108
    _IgFakeComError(-2147023174),                                    # RPC_S_SERVER_UNAVAILABLE 0x800706BA
    _IgFakeComError(-2147352567, "The PowerPoint Frame window does not exist.", scode=-2147188160),
    _IgFakeComError(-2147352567, "거절됨", scode=-2147418111),        # DISP_E_EXCEPTION 안의 scode가 RPC_E_CALL_REJECTED
]


@pytest.mark.parametrize("err", _IG_TRANSIENT, ids=lambda e: hex(e.hresult & 0xFFFFFFFF))
def test_roundtrip_transient_com_error_retried_once_then_succeeds(tmp_path, monkeypatch, err):
    app = _IgRtApp(open_errors=[err])
    assert _ig_rt(tmp_path, monkeypatch, app, active=True) == b"COPY"
    assert app.open_calls == 2


@pytest.mark.parametrize("err", _IG_TRANSIENT, ids=lambda e: hex(e.hresult & 0xFFFFFFFF))
def test_roundtrip_transient_com_error_twice_is_unavailable_not_corrupt(tmp_path, monkeypatch, err):
    app = _IgRtApp(open_errors=[err, err])
    with pytest.raises(_ig_com.ComRoundtripUnavailable):
        _ig_rt(tmp_path, monkeypatch, app, active=True)
    assert app.open_calls == 2


def test_roundtrip_transient_on_save_is_retried(tmp_path, monkeypatch):
    app = _IgRtApp(save_errors=[_IgFakeComError(-2147418111)])
    assert _ig_rt(tmp_path, monkeypatch, app, active=True) == b"COPY"
    assert app.open_calls == 2 and app.docs == []                   # 첫 시도의 문서도 닫았다


def test_roundtrip_file_open_failure_is_corrupt_without_retry(tmp_path, monkeypatch):
    err = _IgFakeComError(-2147352567, "PowerPoint can't read in.pptx", scode=-2147467259)   # E_FAIL
    app = _IgRtApp(open_errors=[err])
    with pytest.raises(_ig_com.ComRoundtripFailed):
        _ig_rt(tmp_path, monkeypatch, app, active=True)
    assert app.open_calls == 1


# 7) helper의 Quit 조건(규칙 29) — 가짜 COM

def test_roundtrip_attached_instance_never_quits(tmp_path, monkeypatch):
    app = _IgRtApp()                                                 # 붙은 인스턴스, 문서 0개
    _ig_rt(tmp_path, monkeypatch, app, active=True)
    assert app.quit_calls == 0
    assert app.added == 1 and app.docs == []                         # 프레임 창용 빈 문서는 만들었다가 닫는다


def test_roundtrip_launched_with_user_doc_does_not_quit(tmp_path, monkeypatch):
    app = _IgRtApp(user_docs=[r"C:\Users\x\Documents\사용자.pptx"])
    _ig_rt(tmp_path, monkeypatch, app, active=False)
    assert app.quit_calls == 0 and app.added == 0
    assert [d.FullName for d in app.docs] == [r"C:\Users\x\Documents\사용자.pptx"]


def test_roundtrip_launched_and_empty_quits_once(tmp_path, monkeypatch):
    app = _IgRtApp()
    _ig_rt(tmp_path, monkeypatch, app, active=False)
    assert app.added == 1 and app.docs == [] and app.quit_calls == 1
    assert app.Visible is True


# 6) 손상인데 서명 비교로 위치를 못 찾으면 정적 경고 위치를 쓴다

def test_integrity_unspecified_corrupt_keeps_static_warning_only(ig_normal, tmp_path):
    """SPEC §2.1: 위치를 못 찾으면 '미특정'. 순서 위반은 손상이 아니라 경고라서 손상 슬라이드로 올리지 않고, 경고 줄로
    위치 단서만 남긴다(code-review 게이트 1회차, 리뷰 1차 사소 6 되돌림)."""
    n = _ig_slide_with_text(ig_normal)
    bad = _ig_make(ig_normal, tmp_path / "B.pptx", "B", n)
    r = _ig_sec.check_pptx_integrity(str(bad), roundtrip=_ig_raise(_ig_com.ComRoundtripFailed("열기 실패")),
                                     com_status=lambda: (True, ""))
    assert (r.status, r.slides) == ("corrupt", [])
    assert [w[0] for w in r.warnings] == [n]
    assert _ig_sec.integrity_error_message(r) == "결과 PPT가 PowerPoint에서 손상으로 열립니다(슬라이드 미특정)"
    assert any(f"구조 위반 경고: 슬라이드 {n}번" in line for line in _ig_sec.integrity_log_lines(r))

    def _drop_last(src, timeout_s):
        from pptx import Presentation
        out = tmp_path / "rt.pptx"
        prs = Presentation(src)
        sid = prs.slides._sldIdLst[-1]
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
        prs.save(str(out))
        return out.read_bytes()
    r = _ig_sec.check_pptx_integrity(str(bad), roundtrip=_drop_last, com_status=lambda: (True, ""))
    assert (r.status, r.slides) == ("corrupt", [])
    assert [w[0] for w in r.warnings] == [n]


# 3) 결과 경로(완료 표시)는 main의 마지막 print 뒤에 정한다 — 마지막 print에서 취소가 걸려도 미완성으로 지운다

def test_main_sets_last_output_path_after_final_print(monkeypatch, tmp_path, capsys):
    seen = []
    real_print = print

    def _spy_print(*a, **k):
        if a and isinstance(a[0], str) and "완료!" in a[0]:
            seen.append(_ig_gui._last_output_path[0])
        real_print(*a, **k)
    import builtins
    monkeypatch.setattr(builtins, "print", _spy_print)
    _ig_main_run(monkeypatch, tmp_path, _ig_sec.IntegrityResult("ok"), capsys)
    assert seen == [None]
    assert _ig_gui._last_output_path[0] is not None


# 10) 실행 로그를 만들지 못하면 결과창에 한 줄 알린다(표시용)

def test_gui_mode_reports_missing_run_log(monkeypatch):
    shown = []
    _ig_gui_stubs(monkeypatch, shown, None)                          # _begin_run_log → None(만들지 못함)
    _ig_mtp._run_gui_mode("성인")
    ((args, kw),) = shown
    assert "[경고] 실행 로그 파일을 만들지 못했습니다" in args[1]


# 5) 확인 창이 떠 있는 동안 worker가 끝나도 진행 창(확인 창의 부모)을 먼저 부수지 않는다

_IG_DIALOG_CHILD = '''
import time
from tkinter import messagebox
state = {}

def _ask(title, msg, parent=None, **k):
    t0 = time.time()
    while time.time() - t0 < 1.5:          # 모달 대화상자처럼 이벤트 루프를 돌리는 동안 worker가 끝난다
        parent.update()
        time.sleep(0.02)
    try:
        state["parent_alive"] = bool(parent.winfo_exists())
    except Exception as exc:
        state["parent_alive"] = "destroyed: " + type(exc).__name__
    return False
messagebox.askyesno = _ask
orig_center = gui._center_window

def _center(root):
    orig_center(root)
    cmd = root.protocol("WM_DELETE_WINDOW")
    root.after(100, lambda: root.tk.call(cmd))
gui._center_window = _center

def _main():
    print("짧은 작업")
    time.sleep(0.3)
out, err = gui._run_with_progress_window(_main)
RESULT = {"parent_alive": state.get("parent_alive"), "err": err}
'''


def test_progress_window_not_destroyed_while_close_dialog_open(tmp_path):
    r = _ig_run_tk_child(tmp_path, _IG_DIALOG_CHILD)
    assert r["parent_alive"] is True
    assert r["err"] is None


# --- code-review 게이트 1회차 -----------------------------------------------------------

def test_gen_helper_failure_message_shows_integrity_lines_first(monkeypatch, tmp_path):
    """회귀 픽스처 생성(CLI)이 손상 검사로 exit 1이 되면, 실패 메시지 첫머리에 손상 검사 줄(슬라이드 번호)이 보인다."""
    import subprocess
    import types
    import _gen_helper as _gen
    monkeypatch.setattr(_gen, "_CACHE", {})
    monkeypatch.setattr(_gen, "_ROOT", [tmp_path])
    long_log = "\n".join(f"진행 {i}" for i in range(3000))
    fake = types.SimpleNamespace(
        returncode=1,
        stdout=long_log + "\n[8.5] 손상 검사...\n  [오류] 결과 PPT의 42번째 슬라이드가 손상되었습니다\n",
        stderr="오류: 결과 PPT의 42번째 슬라이드가 손상되었습니다\n")
    monkeypatch.setattr(subprocess, "run", lambda *a, **k: fake)
    with pytest.raises(AssertionError) as ei:
        _gen.generate_case("20260624")
    msg = str(ei.value)
    head = msg.splitlines()[:4]
    assert any("42번째 슬라이드가 손상" in line for line in head), head
    assert len(msg) < 8000                               # 긴 진행 로그는 끝부분만


def test_progress_window_cancel_state_not_read_from_label():
    """규칙 19: '중단하는 중' 여부를 표시 문구(label_var)에서 읽지 않고 상태 변수로 든다."""
    import inspect
    src = inspect.getsource(_ig_gui._run_with_progress_window)
    assert "label_var.get()" not in src
    assert "cancelling[0] = True" in src and "not cancelling[0]" in src
