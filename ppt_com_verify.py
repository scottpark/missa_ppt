"""
ppt_com_verify.py

PowerPoint COM 자동화로 슬라이드의 실제 렌더링 줄 수(TextRange.Lines.Count)를
측정하는 "그라운드 트루스" 검증 모듈.

배경
----
`missa_to_ppt.py`의 `_get_slide_render_params()`는 Pillow로 폰트 폭을 측정해
PowerPoint가 실제로 몇 줄로 렌더링할지 추정한다. 이 추정에는 TTC 폰트 인덱스
오해, libraqm(커닝) 미지원 등으로 오프바이원 같은 오차가 생길 수 있다
(자세한 배경은 CLAUDE.md "한글 줄 수 계산: TTC 폰트 인덱스와 Pillow 커닝 한계"
참조). 이 모듈은 실제 PowerPoint 인스턴스를 통해 그 추정값을 검증하는 용도로
쓰인다 — Pillow 추정을 대체하는 것이 아니라, 의심스러운 케이스를 실제
PowerPoint 렌더링과 대조하는 보조 수단이다.

설계 제약 (변경 금지)
--------------------
- late-binding만 사용한다: `win32com.client.Dispatch("PowerPoint.Application")`.
  `win32com.client.gencache.EnsureDispatch`는 절대 쓰지 않는다 — 이건 최초
  실행한 PowerPoint 버전에 고정된 typelib 래퍼를 캐싱하는데, 빌드된 exe가
  다른 PowerPoint 버전(2007~365)의 최종 사용자 PC에서 실행될 때 깨진다.
- 프로세스 내에서 `count_slide_lines()`를 여러 번 호출해도 PowerPoint
  Application 인스턴스 하나를 재사용한다(모듈 전역 상태). 호출마다 새로
  PowerPoint를 띄우면 이미 감수하기로 한 실행당 10~80초 오버헤드가 분 단위로
  불어난다.
- `app.Visible = True`로 둔다 — PowerPoint COM 자동화는 모든 버전에서
  안정적으로 완전히 숨겨서 돌릴 수 없다(버그가 아니라 받아들인 제약). 다만
  이건 **Application 자체**의 얘기고, **개별 프레젠테이션 창**은 별개다 —
  `Presentations.Add`/`Presentations.Open` 둘 다 `WithWindow=False`로 열어서
  검증 대상 프레젠테이션마다 창이 뜨고 닫히는 것(사용자 보고: 화면이 떴다
  닫혔다 반복되는 플리커, 2026-09-18)을 막는다. `Application.Visible=True`는
  유지되므로 최초 Dispatch 시점에 PowerPoint 프로세스/작업표시줄 아이콘이
  나타날 수 있다 — 그래서 `_ensure_app()`이 최초 1회 콘솔에 안내 메시지를
  출력해, 처음 쓰는 사용자가 놀라지 않게 한다.
- 여는 프레젠테이션은 항상 읽기 전용으로 열고(`ReadOnly=True`), 저장은 절대
  하지 않는다.
- `Presentations.Open(...)`으로 연 프레젠테이션은 측정 성공/실패와 무관하게
  반드시 `finally`에서 `.Close()`한다.
"""
from __future__ import annotations

# 재사용되는 단일 PowerPoint.Application COM 객체. None이면 아직 생성되지 않음.
_app = None

# PowerPoint는 열려 있는 프레젠테이션이 0개가 되면 프레임(메인) 창 자체가
# 사라진다 — 그 상태에서 Presentations.Open을 호출하면 "The PowerPoint Frame
# window does not exist" 오류가 난다(실측으로 확인됨). count_slide_lines()가
# 매번 열고-닫는 measurement용 프레젠테이션과 별개로, 빈 프레젠테이션 하나를
# Application 생성 시점부터 shutdown()까지 계속 열어 둬서 프레임이 항상
# 존재하도록 보장한다.
_keepalive_presentation = None

# 이 Application을 우리가 새로 띄웠는지. True는 "Dispatch 직전 실행 중인 PowerPoint가 없다고 확실히
# 확인된 경우"뿐이다 — 이미 떠 있던(사용자의) 인스턴스이거나 확인이 불확실하면 False이고, False면 절대
# Quit()하지 않는다(사용자의 작업 중인 PowerPoint 보호, 2026-11-18).
_we_launched_app = False

# Close()가 실패해 PowerPoint 쪽에 남았을 수 있는 "우리가 만든" 프레젠테이션(keepalive/probe) 수. Quit 판단에서
# 사용자 문서로 세지 않는다 — 안 세면 우리가 띄운 PowerPoint가 좀비로 남는다(2026-11-18 실측).
_unclosed_ours = 0

# 이 프로세스에서 CoInitialize()를 이미 호출했는지 여부.
_com_initialized = False

# is_available()의 메모이즈된 결과. None이면 아직 판정하지 않음.
_available_cache = None

# 손상 검사 왕복(powerpoint_roundtrip)의 helper 스레드들. helper가 COM 참조를 쥔 채 프로세스가 끝나면 우리가 띄운
# PowerPoint가 Quit 뒤에도 남는다(실측) — shutdown()이 이들을 기다린 뒤 정리한다.
_inflight_threads = []
_ROUNDTRIP_JOIN_LIMIT_S = 30.0

# 손상 검사 사본이 들어가는 임시 폴더 접두사. _discard_app()이 이 경로의 문서를 사용자 문서로 세지 않는다.
INTEGRITY_TEMP_PREFIX = 'missa_integrity_'

_MK_E_UNAVAILABLE = -2147221021
# 인스턴스 상태 오류(부호 있는 32비트): RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, RPC_E_DISCONNECTED,
# RPC_S_SERVER_UNAVAILABLE, RPC_S_CALL_FAILED.
_TRANSIENT_COM_HRESULTS = {-2147418111, -2147417846, -2147417848, -2147023174, -2147023170}
_ROUNDTRIP_RETRY_DELAY_S = 0.5
_roundtrip_atexit_registered = [False]


class ComShapeNotFound(Exception):
    """COM 자체는 정상인데 probe 슬라이드에서 요청한 텍스트의 도형이 없을 때. ComVerificationUnavailable이
    아니라서 호출부가 COM 전역 비활성화 없이 그 슬라이드만 처리할 수 있다."""


class ComVerificationUnavailable(Exception):
    """pywin32가 없거나, Dispatch 실패, 혹은 COM 사용 중 발생한 모든 오류.

    호출자는 이 예외 하나만 잡으면 된다 — 원인이 ImportError든 com_error든
    다른 무엇이든 여기로 통일해서 올라온다.
    """


class ComRoundtripUnavailable(Exception):
    """손상 검사 왕복에서 PowerPoint에 붙지 못함(pywin32 없음, Dispatch 실패). 손상이 아니라 '검사 못 함'이다."""


class ComRoundtripFailed(Exception):
    """PowerPoint가 결과 PPT를 열거나 다시 저장하지 못함 — 손상 판정 근거."""


class ComRoundtripTimeout(Exception):
    """제한 시간 안에 왕복이 끝나지 않음 — 손상이 아니다(SPEC §2.1(나))."""


def _ensure_app():
    """모듈 전역 `_app`을 lazily 생성해서 반환한다.

    이미 생성돼 있으면 그대로 재사용한다. 이 함수는 실패 시 원래 예외를 그대로
    올린다(래핑은 호출부인 is_available()/count_slide_lines()의 책임).
    """
    global _app, _com_initialized, _keepalive_presentation, _we_launched_app

    import pythoncom
    import win32com.client

    if not _com_initialized:
        pythoncom.CoInitialize()
        _com_initialized = True

    if _app is None:
        # §J7(2026-09-26) 실측: EnumWindows로 PP12FrameClass 프레임 창을 직접 찾아
        # GetForegroundWindow()와 비교(Dispatch 직후·Presentations.Open() 측정 도중 각각
        # 2회 반복) — Application.Visible=True로 프레임 창이 실제로 IsWindowVisible=1
        # (작업표시줄에 나타남) 상태가 되지만, 두 시점 모두 포그라운드는 바뀌지 않았다.
        # 창이 전혀 뜨지 않는다는 예전 주장은 이 실측과 어긋나므로 쓰지 않는다 — 창은
        # 실제로 나타나지만 지금 쓰고 있는 창의 포커스를 가져가지는 않는다는 사실만 말한다.
        print('  [알림] 줄 수를 정확히 확인하려고 PowerPoint를 백그라운드에서 실행합니다 '
              '(작업표시줄에 잠깐 나타날 수 있지만, 지금 쓰고 있는 창의 포커스를 '
              '가져가지는 않습니다).')
        # Dispatch는 이미 실행 중인 PowerPoint가 있으면 그 인스턴스에 붙는다. 먼저 실행 중인지 확인해 우리가
        # 띄운 것인지 기록한다 — "실행 중 아님(MK_E_UNAVAILABLE)"이 확실할 때만 우리 것으로 본다.
        existing = None
        launched = False
        try:
            existing = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception as exc:
            if getattr(exc, 'hresult', None) == -2147221021:
                launched = True
        if existing is not None:
            app = existing
        else:
            app = win32com.client.Dispatch("PowerPoint.Application")
        _we_launched_app = launched
        app.Visible = True
        _app = app

    if _keepalive_presentation is None:
        # WithWindow=False — 프레임을 살려두는 용도일 뿐 사용자에게 보여줄 필요가
        # 없다(위 "설계 제약" 참고, 2026-09-18 플리커 수정).
        _keepalive_presentation = _app.Presentations.Add(WithWindow=False)

    return _app


def is_available() -> bool:
    """pywin32를 임포트할 수 있고 PowerPoint.Application을 Dispatch할 수
    있으면 True. 어떤 이유로든 실패하면(임포트 실패, com_error, 그 밖의 모든
    예외) False. 예외를 절대 밖으로 내보내지 않는다. 결과는 메모이즈된다.
    """
    global _available_cache

    if _available_cache is not None:
        return _available_cache

    try:
        _ensure_app()
        _available_cache = True
    except Exception:
        _available_cache = False

    return _available_cache


def _open_and_measure(temp_pptx_path: str, shape_index: int, want_bounds: bool = False,
                      line_starts_max: int = None):
    app = _ensure_app()
    presentation = app.Presentations.Open(
        temp_pptx_path,
        ReadOnly=True,
        Untitled=False,
        WithWindow=False,
    )
    try:
        shape = presentation.Slides(1).Shapes(shape_index)
        # TextRange.Lines는 PowerPoint 객체 모델에서 선택적 인자(Start, Length)를
        # 받는 파라미터화된 속성이라, late-bound COM에서는 일반 속성이 아니라
        # 인자 없이 호출해야 하는 메서드로 노출된다(`Lines()` → TextRange 컬렉션).
        tr = shape.TextFrame.TextRange
        lines = int(tr.Lines().Count)
        if line_starts_max is not None:
            # Lines(i,1).Start는 전체 텍스트 기준 1-based 문자 위치(문단 구분 '\r'은 앞 줄 Length에 포함)라
            # 줄들이 텍스트를 빈틈 없이 분할한다 — 슬라이드 단위 채우기가 "10번째 줄이 시작하는 오프셋"에서 자른다.
            k = min(lines, line_starts_max)
            starts, texts = [], []
            for i in range(1, k + 1):
                ln = tr.Lines(i, 1)
                starts.append(int(ln.Start) - 1)
                texts.append(str(ln.Text))
            return {'lines': lines, 'starts': starts, 'texts': texts}
        if want_bounds:
            # BoundHeight(pt)는 실제 렌더된 텍스트 전체의 세로 폭 — Pillow 글리프
            # 메트릭(ascent+descent)은 이보다 14~18% 작게 나오는 것으로 이미 확인돼
            # 있다(CLAUDE.md). 1줄 오차가 바로 시각적 결함(종료 텍스트박스가 본문과
            # 거의 겹침)으로 드러나는 measure_text_metrics() 용도로 함께 반환한다.
            return {'lines': lines, 'bound_height_pt': float(tr.BoundHeight)}
        return lines
    finally:
        _close_ours(presentation)


def _close_ours(presentation) -> None:
    """우리가 연 프레젠테이션을 닫는다. 닫기에 실패하면(예외를 밖으로 내지 않는다) 남은 것으로 세어 두어
    _discard_app()이 이를 사용자 문서와 구분한다."""
    global _unclosed_ours
    try:
        presentation.Close()
    except Exception:
        _unclosed_ours += 1


def _discard_app():
    """캐시된 Application/keepalive 상태를 버린다(Quit 시도는 하되 실패는 무시).

    count_slide_lines()가 "The PowerPoint Frame window does not exist"류의
    드문 COM 상태 이상을 만났을 때, 원인을 정확히 진단하는 대신 캐시된 연결을
    통째로 버리고 다음 시도에서 완전히 새로 Dispatch하기 위한 것이다."""
    global _app, _keepalive_presentation, _we_launched_app, _unclosed_ours

    if _keepalive_presentation is not None:
        _close_ours(_keepalive_presentation)
    _keepalive_presentation = None

    if _app is not None:
        # 우리가 띄운 인스턴스이고 열린 프레젠테이션이 0개임이 확인될 때만 Quit한다. 이미 떠 있던 사용자의
        # PowerPoint이거나, Count 조회가 실패해 확실하지 않으면 Quit하지 않는다(2026-11-18).
        if _we_launched_app:
            try:
                # 우리가 만들었지만 닫히지 않은 프레젠테이션(keepalive/probe/손상 검사 사본)은 사용자 문서가 아니다.
                others = _count_non_integrity_docs(_app) - _unclosed_ours
            except Exception:
                others = None
            if others is not None and others <= 0:
                try:
                    _app.Quit()
                except Exception:
                    pass
    _app = None
    _we_launched_app = False
    _unclosed_ours = 0


def count_slide_lines(temp_pptx_path: str, shape_index: int) -> int:
    """temp_pptx_path를 읽기 전용으로 열어 슬라이드 1의 Shapes(shape_index)
    (1-based, COM 관례) `.TextFrame.TextRange.Lines.Count`를 반환한다.

    프레젠테이션은 절대 저장하지 않고, 측정 성공/실패와 무관하게 항상 닫는다.
    어떤 예외가 나든 ComVerificationUnavailable 하나로 통일해서 올린다.

    첫 시도가 COM 상태 이상으로 실패하면, 캐시된 Application을 버리고 완전히
    새로 Dispatch해서 한 번만 재시도한다(원인 진단보다 복구를 우선한다).
    """
    try:
        return _open_and_measure(temp_pptx_path, shape_index)
    except Exception:
        pass

    try:
        _discard_app()
        return _open_and_measure(temp_pptx_path, shape_index)
    except Exception as exc:
        raise ComVerificationUnavailable(
            f"PowerPoint COM 줄 수 측정 실패: {exc}"
        ) from exc


def measure_text_metrics(temp_pptx_path: str, shape_index: int) -> dict:
    """temp_pptx_path를 읽기 전용으로 열어 슬라이드 1의 Shapes(shape_index)
    TextRange의 실제 줄 수와 세로 범위(BoundHeight, pt)를 함께 반환한다.

    {'lines': int, 'bound_height_pt': float} — (bound_height_pt/lines)가 실측
    1줄 높이(pt)다. count_slide_lines()와 동일한 재시도/예외 변환 규칙을 따른다
    (한 번 실패하면 캐시된 Application을 버리고 1회 재시도, 그래도 실패하면
    ComVerificationUnavailable 하나로 통일)."""
    try:
        return _open_and_measure(temp_pptx_path, shape_index, want_bounds=True)
    except Exception:
        pass

    try:
        _discard_app()
        return _open_and_measure(temp_pptx_path, shape_index, want_bounds=True)
    except Exception as exc:
        raise ComVerificationUnavailable(
            f"PowerPoint COM 텍스트 메트릭 측정 실패: {exc}"
        ) from exc


def measure_line_starts(temp_pptx_path: str, shape_index: int, max_lines: int = 10) -> dict:
    """슬라이드 1의 Shapes(shape_index) TextRange의 총 줄 수와 앞쪽 max_lines줄의 시작 문자 오프셋(0-based)·줄
    텍스트를 한 번의 프레젠테이션 열기로 돌려준다: {'lines': int, 'starts': [int], 'texts': [str]}.
    재시도/예외 변환 규칙은 count_slide_lines()와 동일."""
    try:
        return _open_and_measure(temp_pptx_path, shape_index, line_starts_max=max_lines)
    except Exception:
        pass

    try:
        _discard_app()
        return _open_and_measure(temp_pptx_path, shape_index, line_starts_max=max_lines)
    except Exception as exc:
        raise ComVerificationUnavailable(
            f"PowerPoint COM 줄 시작 측정 실패: {exc}"
        ) from exc


def _open_and_measure_bottoms(temp_pptx_path: str, text_prefix: str):
    """모든 슬라이드에서 텍스트가 text_prefix로 시작하는 도형의 텍스트 하단(BoundTop+BoundHeight, pt)을
    [(슬라이드 번호(1-based), 하단pt)]로 돌려준다(슬라이드 하나당 첫 도형만)."""
    app = _ensure_app()
    presentation = app.Presentations.Open(
        temp_pptx_path, ReadOnly=True, Untitled=False, WithWindow=False,
    )
    try:
        out = []
        for si in range(1, int(presentation.Slides.Count) + 1):
            slide = presentation.Slides(si)
            for k in range(1, int(slide.Shapes.Count) + 1):
                shape = slide.Shapes(k)
                if not shape.HasTextFrame:
                    continue
                tr = shape.TextFrame.TextRange
                if str(tr.Text).startswith(text_prefix):
                    out.append((si, float(tr.BoundTop) + float(tr.BoundHeight)))
                    break
        return out
    finally:
        _close_ours(presentation)


def measure_text_bottoms_pt(temp_pptx_path: str, text_prefix: str) -> list:
    """temp_pptx_path의 모든 슬라이드에서 텍스트가 text_prefix로 시작하는 도형의 실제 렌더 하단(pt)을
    [(슬라이드 번호, 하단pt)]로 돌려준다(PowerPoint 실측 — 화답송 넘침 검증용). 재시도/예외 변환 규칙은
    count_slide_lines()와 동일."""
    try:
        return _open_and_measure_bottoms(temp_pptx_path, text_prefix)
    except Exception:
        pass

    try:
        _discard_app()
        return _open_and_measure_bottoms(temp_pptx_path, text_prefix)
    except Exception as exc:
        raise ComVerificationUnavailable(
            f"PowerPoint COM 텍스트 하단 측정 실패: {exc}"
        ) from exc


def measure_text_bottom_pt(temp_pptx_path: str, text_prefix: str) -> float:
    """단일 슬라이드 probe pptx에서 text_prefix로 시작하는 첫 도형의 텍스트 하단(pt). 도형이 없으면
    ComShapeNotFound(COM 장애가 아니므로 ComVerificationUnavailable이 아니다)."""
    res = measure_text_bottoms_pt(temp_pptx_path, text_prefix)
    if not res:
        raise ComShapeNotFound(f"'{text_prefix}'로 시작하는 도형을 probe에서 찾지 못함")
    return res[0][1]


def shutdown() -> None:
    """생성했던 Application이 있으면 Quit()하고, COM을 uninitialize하고,
    내부 상태를 초기화한다. cleanup/finally 경로에서 호출되므로 어떤 예외도
    절대 밖으로 내보내지 않는다.
    """
    global _com_initialized, _available_cache

    _join_inflight_roundtrips(_ROUNDTRIP_JOIN_LIMIT_S)
    _discard_app()

    if _com_initialized:
        try:
            import pythoncom

            pythoncom.CoUninitialize()
        except Exception:
            pass
    _com_initialized = False

    _available_cache = None


# ─────────────────────────────────────────────────────────────────────────────
# 결과 PPT 손상 검사용 왕복(ARCHITECTURE §1.11 단계 2). 생성 단계의 모듈 전역 _app과 별개로 helper 스레드에서
# 자기 CoInitialize로 붙는다 — 시간 제한을 걸려면 호출 스레드가 join(timeout)으로 기다려야 하기 때문이다.
# ─────────────────────────────────────────────────────────────────────────────

def _count_non_integrity_docs(app) -> int:
    n = 0
    for i in range(1, int(app.Presentations.Count) + 1):
        try:
            name = str(app.Presentations(i).FullName)
        except Exception:
            name = ''
        if INTEGRITY_TEMP_PREFIX not in name:
            n += 1
    return n


def _join_inflight_roundtrips(limit_s: float) -> None:
    import time
    deadline = time.monotonic() + limit_s
    for th in list(_inflight_threads):
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            break
        try:
            th.join(remaining)
        except Exception:
            pass
    _inflight_threads[:] = [t for t in _inflight_threads if t.is_alive()]


def roundtrip_supported() -> bool:
    """pywin32가 있고 PowerPoint가 COM 서버로 등록돼 있는지. PowerPoint를 띄우지 않는다."""
    import importlib.util
    try:
        if importlib.util.find_spec('win32com') is None:
            return False
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'PowerPoint.Application'))
        return True
    except Exception:
        return False


def _is_transient_com_error(exc) -> bool:
    """파일이 아니라 PowerPoint 인스턴스 상태 때문에 난 COM 오류인가. Office는 자기 오류를 DISP_E_EXCEPTION에 싸서
    excepinfo의 scode로 주므로 둘 다 본다."""
    codes = {getattr(exc, 'hresult', None)}
    info = getattr(exc, 'excepinfo', None)
    if info and len(info) > 5:
        codes.add(info[5])
    if codes & _TRANSIENT_COM_HRESULTS:
        return True
    return 'frame window' in str(exc).lower()


def _roundtrip_in_thread(src: str, work: str, on_result=None) -> bytes:
    import os
    import shutil
    import time
    try:
        import pythoncom
        import win32com.client
    except Exception as exc:
        raise ComRoundtripUnavailable(f'pywin32 없음: {exc}')

    pythoncom.CoInitialize()
    try:
        inp = os.path.join(work, 'in.pptx')
        out = os.path.join(work, 'ppt.pptx')
        # OneDrive 폴더 안 파일은 PowerPoint가 클라우드 문서로 열어 Close가 수 초~18초 걸리고 그동안 파일이 잠긴다(실측).
        try:
            shutil.copy2(src, inp)
        except OSError as exc:
            raise ComRoundtripUnavailable(f'검사 사본을 만들지 못함: {exc}')
        app = keep = pres = None
        launched = False
        try:
            try:
                app = win32com.client.GetActiveObject('PowerPoint.Application')
            except Exception as exc:
                launched = getattr(exc, 'hresult', None) == _MK_E_UNAVAILABLE
                try:
                    app = win32com.client.Dispatch('PowerPoint.Application')
                except Exception as exc2:
                    raise ComRoundtripUnavailable(f'PowerPoint를 실행하지 못함: {exc2}')
                if launched:
                    app.Visible = True
            # 열린 프레젠테이션이 0개면 프레임 창이 없어 Open이 실패한다 — 그 실패를 손상으로 오판하지 않게 빈 문서를 둔다.
            if int(app.Presentations.Count) == 0:
                keep = app.Presentations.Add(WithWindow=False)
            for attempt in (1, 2):
                try:
                    # DisplayAlerts는 바꾸지 않는다: 사용자 인스턴스일 수 있고, 바꾸지 않아도 모달로 멈춘 적이 없다(실측).
                    pres = app.Presentations.Open(inp, ReadOnly=True, Untitled=False, WithWindow=False)
                    pres.SaveCopyAs(out)
                    break
                except Exception as exc:
                    # 호출 거절·연결 끊김·프레임 창 없음은 인스턴스 상태 문제다(사용자 PowerPoint가 모달 상태 등). pywin32에는
                    # 메시지 필터가 없어 바로 예외가 되므로 한 번 다시 해 보고, 그래도 안 되면 손상이 아니라 '검사 못 함'이다.
                    if not _is_transient_com_error(exc):
                        raise ComRoundtripFailed(str(exc))
                    if attempt == 2:
                        raise ComRoundtripUnavailable(f'PowerPoint가 호출을 받지 못함: {exc}')
                    time.sleep(_ROUNDTRIP_RETRY_DELAY_S)
                finally:
                    if pres is not None:
                        try:
                            pres.Close()
                        except Exception:
                            pass
                        pres = None
            with open(out, 'rb') as f:
                data = f.read()
            # 판정에 필요한 것은 여기까지다. 아래 정리(Quit·CoUninitialize)는 수 초 걸릴 수 있어 호출 스레드를 기다리게 하지 않는다.
            if on_result is not None:
                on_result(data)
            return data
        finally:
            if keep is not None:
                try:
                    keep.Close()
                except Exception:
                    pass
            # 문서 프록시는 Quit 전에 놓는다 — Quit 뒤 해제하면 끊긴 서버(RPC_E_DISCONNECTED)에 Release가 간다.
            pres = keep = None
            # 규칙 29: helper가 띄웠다고 확실하고 남은 문서가 0개일 때만 Quit.
            if launched and app is not None:
                try:
                    if _count_non_integrity_docs(app) == 0:
                        app.Quit()
                except Exception:
                    pass
            app = None
    finally:
        pythoncom.CoUninitialize()


def powerpoint_roundtrip(src_path: str, timeout_s: float) -> bytes:
    """결과 PPT를 PowerPoint로 열어 다시 저장(SaveCopyAs)한 사본의 내용을 돌려준다. 원본은 건드리지 않는다.

    PowerPoint가 열거나 저장하지 못하면 ComRoundtripFailed, timeout_s 안에 끝나지 않으면 ComRoundtripTimeout(helper는
    계속 돌다가 스스로 정리하고, shutdown()이 기다린다), PowerPoint에 붙지 못하면 ComRoundtripUnavailable."""
    import atexit
    import shutil
    import tempfile
    import threading

    if not _roundtrip_atexit_registered[0]:
        atexit.register(shutdown)
        _roundtrip_atexit_registered[0] = True

    work = tempfile.mkdtemp(prefix=INTEGRITY_TEMP_PREFIX)
    box = {}
    ready = threading.Event()

    def _deliver(data):
        box['data'] = data
        ready.set()

    def _helper():
        try:
            _roundtrip_in_thread(src_path, work, on_result=_deliver)
        except BaseException as exc:
            # 예외 객체를 그대로 넘기면 traceback의 프레임이 COM 참조를 붙든다 — 종류와 문구만 넘긴다.
            if 'data' not in box:
                box['error'] = (type(exc), str(exc))
        finally:
            shutil.rmtree(work, ignore_errors=True)
            ready.set()

    import time
    deadline = time.monotonic() + timeout_s
    # 앞선 검사의 helper가 아직 Quit 중이면 그 인스턴스에 붙어 버릴 수 있다 — 같은 시간 예산 안에서 끝나기를 기다린다.
    for prev in [t for t in _inflight_threads if t.is_alive()]:
        prev.join(max(0.0, deadline - time.monotonic()))
    th = threading.Thread(target=_helper, name='missa-integrity-roundtrip', daemon=True)
    _inflight_threads[:] = [t for t in _inflight_threads if t.is_alive()] + [th]
    th.start()
    if not ready.wait(max(0.0, deadline - time.monotonic())):
        raise ComRoundtripTimeout(f'{timeout_s:.1f}초 초과')
    if 'error' in box:
        etype, msg = box['error']
        if etype in (ComRoundtripUnavailable, ComRoundtripFailed):
            raise etype(msg)
        # Open/SaveCopyAs 밖의 실패(COM 인스턴스 이상 등)는 파일 손상 근거가 아니다 — 손상으로 오판하지 않는다.
        raise ComRoundtripUnavailable(f'{etype.__name__}: {msg}')
    return box['data']
