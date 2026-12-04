# -*- coding: utf-8 -*-
"""한글(HWPX) COM 렌더 공용 헬퍼 — 자가치유형 보안모듈 등록 + gen_py 캐시 복구.

목적: 한글 COM 자동화 시 "파일 접근 허용" 보안창을 영구히 없앤다.
원리: 유효한 FilePathCheckerModule.dll을 등록하면 RegisterModule이 True가 되어
      창이 뜨지 않는다. 이 헬퍼는 등록이 안 돼 있으면(새 PC·레지스트리 초기화 등)
      DLL을 안정 경로로 복사 + 레지스트리 등록까지 **자동 복구**한 뒤 재시도한다.

사용:
    import os, sys; sys.path.insert(0, "<repo>/agent/tools")
    from hwp_render import make_hwp, render_pdf
    render_pdf("문서.hwpx", "출력.pdf")          # 가장 간단
    # 또는
    h = make_hwp(); h.Open(...); h.SaveAs(...); h.Quit()

⚠️ 한글 COM 렌더는 반드시 이 make_hwp()를 경유할 것(직접 RegisterModule 호출 금지).

고친 뒤에는 hwp_diff.py 옛판 새판 으로 글자·렌더를 비교한다.
.hwp 를 COM 으로 «고칠» 때의 함정 (2026-11-05 수련기록부 실측, 전부 에러 없이 틀렸다):
- 저장: h.Save() 가 False 를 돌려주고 파일을 안 바꾼 적이 있다. h.SaveAs(path, "HWP", "") 뒤에
  hwp5-reading 으로 파일을 다시 읽어 바뀐 글자를 확인한다. 화면 상태만 읽으면 못 잡는다.
- 실패 경로: make_hwp 의 자동 응답 때문에 Quit 이 수정분을 저장할 수 있다. finally 에서 h.Clear(1) 먼저.
- 문단 선택: 빈 문단이 끼어 있으면 p+1 이 다음 글이 아니다(MoveNextParaBegin 도 그 칸을 밟아 옛 글이
  남는다). GetPos 의 위치는 조판부호가 8칸이지만 MoveSelRight 는 한 번에 넘어가므로, 횟수가 아니라
  위치로 멈추고 선택한 글을 확인한 뒤 지운다. 글머리 문단은 추출 글자 앞에 「● 」가 붙는다.
- 목록 번호: 칸이 커지면 list 번호가 바뀔 수 있다. 문단마다 칸을 다시 찾아 들어간다.
- 표 복사: 양식 한 건이 제목 문단 + 표 문단이면 SelectText(p,0,p+2,0) 처럼 다음 문단 첫머리까지 잡는다.
  표 문단 첫머리(p+1,0)까지만 잡아도 표는 잡히지만 문단 끝이 빠져 다음 제목이 앞 쪽 끝에 붙는다.
- 액션 이름: 문단 모양은 "ParagraphShape"(HParaShape). "ParaShape" 는 True 없이 효과가 없다.
  GetDefault 의 값은 선택 영역의 현재값이 아니다(줄 간격이 0 으로 읽혔다).
- 행 높이: TableResizeLineUp 은 경계선만 옮겨 아래 행이 그만큼 늘고, TableResizeUp 이라야 표가 줄어든다.
  행 추가·삭제는 TableAppendRow·TableSubtractRow.
- 서식 번짐: 칸을 비우고 쓰면 끝 글자의 기울임·굵기·정렬이 새 글로 번진다. CharShape 와
  ParagraphShapeAlignCenter 로 맞추거나, 첫 문단 글자만 바꿔 모양을 살린다.
- 표 안 그림: 칸을 지워도 떠 있는 그림은 남는다. h.HeadCtrl 순회, CtrlID=="gso" 이고
  GetAnchorPos(0).Item("List") 가 칸의 list 인 것을 h.DeleteCtrl.
"""
import atexit
import os
import shutil
import time

MODULE_NAME = "FilePathCheckerModule"
REG_KEY = r"Software\HNC\HwpAutomation\Modules"
_LOCAL = os.environ.get("LOCALAPPDATA", os.path.expanduser(r"~\AppData\Local"))
STABLE_DLL = os.path.join(_LOCAL, "HwpSecurityModule", "FilePathCheckerModule.dll")
SYNCED_DLL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "FilePathCheckerModule.dll")   # 저장소에 동봉한 백업본


def _find_dll():
    """우선순위: 안정경로 > 동기화 백업 > pyhwpx 번들. 없으면 None."""
    for p in (STABLE_DLL, SYNCED_DLL):
        if os.path.exists(p):
            return p
    try:
        import pyhwpx
        cand = os.path.join(os.path.dirname(pyhwpx.__file__), "FilePathCheckerModule.dll")
        if os.path.exists(cand):
            return cand
    except Exception:
        pass
    return None


def _install():
    """DLL을 안정 경로로 복사 + 레지스트리 등록. 등록한 DLL 경로 반환(실패 시 None)."""
    src = _find_dll()
    if not src:
        return None
    try:
        os.makedirs(os.path.dirname(STABLE_DLL), exist_ok=True)
        if not os.path.exists(STABLE_DLL):
            shutil.copyfile(src, STABLE_DLL)
    except Exception:
        pass
    dll = STABLE_DLL if os.path.exists(STABLE_DLL) else src
    try:  # 다른 기기용 동기화 백업도 확보
        if not os.path.exists(SYNCED_DLL):
            shutil.copyfile(dll, SYNCED_DLL)
    except Exception:
        pass
    try:
        import winreg
        k = winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_KEY)
        winreg.SetValueEx(k, MODULE_NAME, 0, winreg.REG_SZ, dll)
        winreg.CloseKey(k)
    except Exception:
        return None
    return dll


class HwpSecurityModuleError(RuntimeError):
    """보안모듈 등록 실패. 경고가 아니라 «예외»인 이유는 아래 make_hwp() 참고."""


def _ensure_dispatch(progid="HWPFrame.HwpObject"):
    """gencache.EnsureDispatch + **gen_py 캐시 손상 자가치유**.

    pywin32는 타입라이브러리를 `%LOCALAPPDATA%\\Temp\\gen_py`에 파이썬 모듈로 구워 둔다.
    그게 깨지면(중단된 생성·파이썬 판올림·동시 실행) 다음처럼 터진다:

        AttributeError: module 'win32com.gen_py.7D2B6F3C-...x0x1x0'
                        has no attribute 'CLSIDToClassMap'

    ⚠ **이걸 「한글이 없다/COM이 깨졌다」로 읽지 말 것.** 한글은 멀쩡하고 캐시만 썩은 것이다.
    2026-09-11 실측: `audit_layout.py`가 이 예외로 죽어 「렌더 못 하니 --pdf를 넘기라」고
    안내했고, 그대로 믿었으면 조판을 눈으로 못 본 채 문서를 보낼 뻔했다. 캐시를 지우니
    같은 명령이 바로 렌더됐다. CORE §3의 「Word COM이 깨져 렌더 못 한다를 물려받지 마라」와
    같은 병이라, 산문 규칙 대신 **코드로** 옮긴다.
    """
    import win32com
    import win32com.client as win32
    try:
        return win32.gencache.EnsureDispatch(progid)
    except (AttributeError, ImportError):
        path = getattr(win32com, "__gen_path__", "")
        if not path or not os.path.isdir(path):
            raise
        import sys
        shutil.rmtree(path, ignore_errors=True)
        # ① 이미 import된 캐시 모듈이 남아 있으면 디렉터리를 지워도 그 객체를 계속 쓴다.
        #    ⚠ **`win32com.gen_py` «자신»은 지우지 말 것 — 하위 모듈만 지운다.**
        #    그 패키지는 디스크에 없다. `win32com/__init__.py`가 import 시점에
        #    `types.ModuleType("win32com.gen_py")`로 «합성»해 sys.modules에 꽂는다(119~127행).
        #    그래서 한 번 지우면 이 프로세스에서는 두 번 다시 import되지 않고, 재생성이
        #    `ModuleNotFoundError: No module named 'win32com.gen_py'`로 죽는다.
        for name in [m for m in sys.modules if m.startswith("win32com.gen_py.")]:
            del sys.modules[name]
        # ② ⚠ `os.makedirs`로 빈 폴더만 만들면 안 된다 — gen_py는 «패키지»라 `__init__.py`가
        #    없으면 재생성이 `ModuleNotFoundError: No module named 'win32com.gen_py'`로 죽는다.
        #    (2026-09-11: 처음 짠 복구가 정확히 여기서 깨졌고, 예외를 주입한 시험에서 잡혔다.
        #     시험을 안 했으면 «실사고 때만 실패하는» 복구 코드가 남을 뻔했다.)
        #    `GetGeneratePath()`가 폴더와 `__init__.py`를 함께 만든다 — pywin32의 정규 경로다.
        win32.gencache.GetGeneratePath()
        return win32.gencache.EnsureDispatch(progid)


#####  띄운 한글은 띄운 쪽이 끝낸다 — 프로세스 소유  #########################
#
# 2026-11-05 한 원고: 새벽 02:34 에 render_pdf 로 띄운 한글이 문서를 문 채 하루 종일 남았고(Quit 이 try/finally 밖
# 이었다), 오후 16:28 에는 기동 도중 실패한 인스턴스가 「빈 문서 1」로 남았다. 그 둘 때문에 새 자동화가 전부
# `com_error -2146959355 서버 실행이 실패했습니다` 로 죽었고, 변환이 반쯤 된 폴더가 생겼다. 연구자: 「컴퓨터가 다운될뻔
# 했잖아 너때문에 … 재발방지책 만들었어?」 2026-09-11 에도 같은 식으로 인스턴스 10개가 남았다(아래 make_hwp 주석).
# 원인은 하나다 — **이 모듈이 «자기가 띄운 프로세스»를 몰랐다.** 그래서:
#   ① make_hwp() 가 돌려주는 객체의 «창 핸들»에서 그 인스턴스의 PID 를 읽어 _OWNED 와 장부(REGISTRY)에 적는다.
#   ② release(h) = Clear → Quit → «정말 끝났는지 확인» → 안 끝났으면 그 PID 만 끝낸다. 파이썬이 끝날 때(atexit)도 돈다 —
#      호출자가 Quit 을 잊거나 예외로 건너뛰어도 남지 않는다.
#   ③ 파이썬이 강제 종료돼 atexit 이 못 돌면 장부에 «주인이 죽은 한글»이 남는다. 다음 make_hwp() 가 그것만 끝낸다.
#   ④ 기동 도중 실패했는데 그 사이에 새 자동화 인스턴스가 «정확히 하나» 떴으면 그것을 끝낸다(둘 이상이면 누구 것인지 모른다 — 알리기만).
#
# ⛔⛔ **이 컴퓨터에서는 여러 세션이 동시에 한글을 쓴다.** 2026-11-05 이 절을 만들던 중에 「자동화로 뜬 창 없는 한글은 전부
#    끝낸다」(나이 무관)는 함수를 넣고 시험을 돌렸는데, 그때 다른 세션이 몇 초 간격으로 한글 자동화를 쓰고 있었다 — 남의
#    인스턴스를 「끝낸 뒤 다시 뜬 것」으로 오인했고 몇 개를 끝냈을 수 있다. 그래서 규칙은 이것 하나다:
#    **끝내는 대상은 ⓐ 이 파이썬이 띄운 것 ⓑ 장부에 올라 있고 주인 파이썬이 죽은 것 — 둘뿐이다.**
#    장부에 없는 자동화 인스턴스(다른 세션·다른 도구)는 나이가 얼마든 건드리지 않고 `--orphans` 가 보여 주기만 한다.
#    `taskkill /IM Hwp.exe` 는 쓰지 않는다 — 사람이 열어 둔 문서와 다른 세션의 변환까지 닫는다.
# 진단: `python hwp_render.py --orphans`(읽기 전용) · 정리: `python hwp_render.py --reap`(주인이 죽은 것만)

_OWNED = set()            # 이 파이썬 프로세스가 띄운 Hwp.exe 의 PID
REGISTRY = os.path.join(_LOCAL, "HwpSecurityModule", "hwp_owned.json")     # {한글 PID: {owner, owner_ct, hwp_ct}}


def _registry_load():
    import json
    try:
        with open(REGISTRY, encoding="utf-8") as f:
            return {int(k): v for k, v in json.load(f).items()}
    except Exception:
        return {}


def _registry_save(reg):
    import json
    try:
        os.makedirs(os.path.dirname(REGISTRY), exist_ok=True)
        tmp = REGISTRY + ".%d.tmp" % os.getpid()
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({str(k): v for k, v in reg.items()}, f)
        os.replace(tmp, REGISTRY)
    except Exception:
        pass


def _proc_ct(pid):
    """그 PID 의 시작 시각. 없으면 None(같은 번호의 다른 프로세스와 구분하려고 시각을 같이 본다)."""
    try:
        import psutil
        return psutil.Process(pid).create_time()
    except Exception:
        return None


def orphan_pids(registry, hwp_ct, owner_ct):
    """장부에서 «주인이 죽은 한글»의 PID 를 고른다(순수 함수 — 시험에서 주입한다).
    registry = {한글 PID: {"owner", "owner_ct", "hwp_ct"}} · hwp_ct(pid)/owner_ct(pid) = 지금 그 PID 의 시작 시각 또는 None."""
    out = []
    for pid, e in sorted(registry.items()):
        now_ct = hwp_ct(pid)
        if now_ct is None or abs(now_ct - e.get("hwp_ct", -1)) > 2:
            continue                      # 그 한글은 이미 없다(번호가 다른 프로세스에 재사용됐을 수도 있다)
        o = owner_ct(e.get("owner"))
        if o is not None and abs(o - e.get("owner_ct", -1)) <= 2:
            continue                      # 주인이 살아 있다 — 다른 세션이 쓰는 중
        out.append(pid)
    return out


def _hwp_procs():
    """{pid: (시작 시각, 명령줄)} — 지금 떠 있는 Hwp.exe 전부. psutil 이 없으면 빈 dict(소유 추적 없이 옛 동작)."""
    try:
        import psutil
    except ImportError:
        return {}
    out = {}
    for p in psutil.process_iter(["name", "cmdline", "create_time"]):
        try:
            if (p.info["name"] or "").lower() == "hwp.exe":
                out[p.pid] = (p.info["create_time"], " ".join(p.info["cmdline"] or []))
        except Exception:
            pass
    return out


def _is_automation(cmdline):
    c = (cmdline or "").lower()
    return "-automation" in c or "/automation" in c or "-embedding" in c


def _visible_window(pid):
    """그 PID 에 «보이는» 제목 있는 창이 있는가 — 있으면 사람이 쓰는 한글이다."""
    try:
        import win32gui
        import win32process
    except ImportError:
        return True                      # 확인할 수 없으면 «사람 것»으로 본다 — 끝내지 않는다
    found = []

    def cb(hwnd, _):
        try:
            if (win32gui.IsWindowVisible(hwnd) and win32gui.GetWindowText(hwnd)
                    and win32process.GetWindowThreadProcessId(hwnd)[1] == pid):
                found.append(hwnd)
        except Exception:
            pass
        return True

    win32gui.EnumWindows(cb, None)
    return bool(found)


def automation_instances(min_age_s=0, procs=None, now=None, visible=None):
    """자동화로 뜬(-Automation/-Embedding) 창 없는 Hwp.exe 의 [(pid, 나이(초), 명령줄)].
    사람이 연 한글(명령줄에 그 표지가 없거나 보이는 창이 있다)은 들어가지 않는다. procs·now·visible 은 시험용 주입."""
    procs = _hwp_procs() if procs is None else procs
    now = time.time() if now is None else now
    visible = _visible_window if visible is None else visible
    return [(pid, now - ct, cmd) for pid, (ct, cmd) in sorted(procs.items())
            if _is_automation(cmd) and (now - ct) >= min_age_s and not visible(pid)]


def _terminate(pids, why):
    try:
        import psutil
    except ImportError:
        return []
    done = []
    for pid in pids:
        try:
            p = psutil.Process(pid)
            if p.name().lower() != "hwp.exe":
                continue
            p.terminate()
            try:
                p.wait(3)
            except psutil.TimeoutExpired:
                p.kill()
            done.append(pid)
        except Exception:
            pass
    _OWNED.difference_update(done)
    if done:
        print("[hwp_render] 한글 자동화 프로세스 %d개를 끝냈다 — %s: PID %s" % (len(done), why, done))
    return done


def reap_orphans():
    """장부에 올라 있고 «주인 파이썬이 죽은» 한글만 끝낸다. 장부에 없는 것·주인이 살아 있는 것은 건드리지 않는다."""
    reg = _registry_load()
    dead = orphan_pids(reg, _proc_ct, _proc_ct)
    done = _terminate([p for p in dead if p not in _OWNED], "주인 파이썬이 죽은 것(장부)")
    live = {pid: e for pid, e in reg.items() if _proc_ct(pid) is not None and pid not in done
            and abs(_proc_ct(pid) - e.get("hwp_ct", -1)) <= 2}
    if live != reg:
        _registry_save(live)
    return done


def kill_owned():
    """멈춘 변환을 정리할 때 — «이 파이썬이 띄운» 한글만 끝낸다. 다른 세션·사람의 한글은 그대로 둔다."""
    done = _terminate(list(_OWNED), "멈춘 변환 정리")
    _registry_forget(done)
    return done


def _registry_forget(pids):
    if pids:
        reg = _registry_load()
        if any(p in reg for p in pids):
            _registry_save({k: v for k, v in reg.items() if k not in set(pids)})


def _pid_of(h):
    """그 COM 객체가 물고 있는 한글의 PID — 창 핸들에서 읽는다(기동 전후 비교는 다른 세션의 인스턴스를 섞는다)."""
    try:
        import win32process
        hwnd = h.XHwpWindows.Active_XHwpWindow.WindowHandle
        return win32process.GetWindowThreadProcessId(hwnd)[1]
    except Exception:
        return None


_HANDLES = []             # make_hwp 가 돌려준 객체 — 호출자가 release 를 잊으면 atexit 이 이것으로 «정상 종료»부터 시도한다


def _quit_gracefully(h):
    for call in (lambda: h.Clear(1), lambda: h.Quit()):      # 문서를 버리고(저장 물음 없이) 끝낸다
        try:
            call()
        except Exception:
            pass


def release(h=None):
    """한글을 닫고 «정말 끝났는지» 본다. Clear(문서 버림) → Quit → 5초 안에 안 끝나면 이 프로세스가 띄운 PID 만 끝낸다.
    h 없이 부르면(atexit) make_hwp 가 내준 객체 전부에 같은 일을 한다. Quit 만 부르고 끝내던 호출부는 전부 이것으로 바꾼다.
    끝내는 것은 _OWNED(이 파이썬이 띄운 PID)뿐이다 — 그 사이에 뜬 다른 자동화 인스턴스는 다른 세션의 것이다."""
    if h is None:
        pairs, _HANDLES[:] = list(_HANDLES), []
    else:
        pairs = [(x, pid) for x, pid in _HANDLES if x is h] or [(h, None)]
        _HANDLES[:] = [(x, pid) for x, pid in _HANDLES if x is not h]
    for x, _ in pairs:
        _quit_gracefully(x)
    mine = [pid for _, pid in pairs if pid is not None]
    if h is None:
        mine = sorted(set(mine) | _OWNED)
    if not mine:
        return
    try:
        import psutil
    except ImportError:
        return
    deadline = time.time() + 5
    while time.time() < deadline and any(psutil.pid_exists(p) for p in mine):
        time.sleep(0.25)
    alive = [p for p in mine if psutil.pid_exists(p)]
    _OWNED.difference_update(set(mine) - set(alive))
    if alive:
        _terminate(alive, "Quit 뒤에도 남아 있었다")
    _registry_forget(mine)


atexit.register(release)


def make_hwp(register=True, strict=True, auto_answer=True):
    """등록까지 마친 HwpObject 를 돌려준다(세부는 _make_hwp_unowned 의 주석). 여기서 더하는 것은 «프로세스 소유»다 —
    장부에서 주인이 죽은 한글을 먼저 끝내고, 이번에 뜬 인스턴스의 PID 를 창 핸들에서 읽어 적어 두며, 기동에 실패했는데
    그 사이 새 자동화 인스턴스가 정확히 하나 떴으면 그것을 끝낸다. 다 쓴 뒤에는 `release(h)` 를 부른다
    (잊어도 파이썬이 끝날 때 정리된다)."""
    try:
        reap_orphans()
    except Exception:
        pass
    before = set(_hwp_procs())
    t0 = time.time()
    try:
        h = _make_hwp_unowned(register, strict, auto_answer)
    except Exception:
        new = [pid for pid, (ct, cmd) in _hwp_procs().items()
               if pid not in before and ct >= t0 - 1 and _is_automation(cmd) and not _visible_window(pid)]
        if len(new) == 1:
            _terminate(new, "기동에 실패한 인스턴스")
        elif new:
            print("[hwp_render] 기동에 실패했고 그 사이 새 자동화 한글이 %d개 떴다(PID %s) — 누구 것인지 알 수 없어 "
                  "끝내지 않았다. python hwp_render.py --orphans 로 본다" % (len(new), new))
        raise
    pid = _pid_of(h)
    if pid is None:                      # 창 핸들을 못 읽으면 기동 전후 비교로 — 새 자동화 인스턴스가 «하나»일 때만 내 것으로 본다
        new = [p for p, (ct, cmd) in _hwp_procs().items() if p not in before and ct >= t0 - 1 and _is_automation(cmd)]
        pid = new[0] if len(new) == 1 else None
    if pid is not None:
        _OWNED.add(pid)
        reg = _registry_load()
        reg[pid] = {"owner": os.getpid(), "owner_ct": _proc_ct(os.getpid()), "hwp_ct": _proc_ct(pid)}
        _registry_save(reg)
    else:
        print("[hwp_render] 경고: 이번에 뜬 한글의 PID 를 알아내지 못했다 — 끝난 뒤 남을 수 있다(--orphans 로 확인)")
    _HANDLES.append((h, pid))
    return h


def _make_hwp_unowned(register=True, strict=True, auto_answer=True):
    """등록까지 마친 HwpObject 반환. RegisterModule True면 접근허용 창이 안 뜬다.

    ⚠️ **등록 실패는 경고가 아니라 기본적으로 예외다(strict=True).** 2026-08-18 실측:
    등록이 안 된 채로 Open()을 부르면 «파일 접근 허용» 모달이 뜨는데, 자동화 세션에서는
    그 창이 **화면에 보이지도 않는다**(창 클래스 HNC_DIALOG, IsWindowVisible=0). 그래서
    Open()이 **영원히 블록**되고, 호출자는 "왜 멈췄는지" 알 방법이 없다 -- 타임아웃도
    예외도 없이 그냥 안 끝난다. 예전 버전은 여기서 print 경고만 하고 객체를 그대로
    돌려줬는데, 그 경고는 (a) 배치 로그에 묻히고 (b) 바로 다음 줄에서 무한 대기가
    시작되므로 사실상 아무도 못 본다. 멈추는 대신 **즉시 죽는 쪽**이 훨씬 낫다.

    같은 날 실증된 흔한 원인: 호출자가 이 헬퍼를 안 쓰고 손으로
    `RegisterModule("FilePathCheckDLL", "FilePathCheckerModuleExample")`를 부른 경우 --
    한컴 «예제 코드»에 나오는 이름이라 흔히 복사되는데, 실제 레지스트리에 등록된 이름은
    `FilePathCheckerModule`이다. 이름이 다르면 등록이 조용히 False가 되고 위 무한 대기로
    이어진다. **직접 RegisterModule을 부르지 말고 이 함수를 경유할 것.**
    """
    h = _ensure_dispatch()
    if auto_answer:
        # ⭐ 대화상자를 «자동 응답»하게 해 둔다. 이 값의 효능은 아래 MESSAGEBOX_AUTO_ANSWER
        #   에 2026-08-19부터 적혀 있었는데 **암호 해제 경로에서만 쓰였다.** 그래서 일반
        #   렌더는 여전히 보이지 않는 모달에 걸려 무한 대기할 수 있었다(2026-09-11 실제로
        #   걸렸다 — 새 문서를 만들어 저장하려다 멈췄고, 한글 인스턴스 10개가 남았다).
        #   해법을 파일 안에 적어 두고 정작 기본 경로에 안 건 것이 문제였다.
        try:
            h.SetMessageBoxMode(MESSAGEBOX_AUTO_ANSWER)
        except Exception:
            pass
    if not register:
        return h
    ok = h.RegisterModule("FilePathCheckDLL", MODULE_NAME)
    if not ok:                       # 자가치유: 등록 복구 후 새 인스턴스로 재시도
        if _install():
            try:
                h.Quit()
            except Exception:
                pass
            h = _ensure_dispatch()
            ok = h.RegisterModule("FilePathCheckDLL", MODULE_NAME)
    if not ok:
        msg = ("[hwp_render] 보안모듈(%s) 등록 실패 → 이 상태로 Open()을 부르면 "
               "«파일 접근 허용» 창이 보이지 않는 채로 뜨고 무한 대기한다.\n"
               "  복구: pip install pyhwpx  (그 뒤 재호출 시 자동 등록)" % MODULE_NAME)
        if strict:
            try:
                h.Quit()
            except Exception:
                pass
            raise HwpSecurityModuleError(msg)
        print(msg)
    return h


def hnc_windows(pid=None):
    """한컴 관련 창 목록 [(보임, pid, 프로세스명, 클래스, 제목), ...].

    ⭐ **보이지 않는 창도 잡힌다**(`IsWindowVisible`=0). 「모달이 떠서 멈췄는데 화면엔
    아무것도 안 보인다」에서 **무엇이 막고 있는지 볼 수 있다는 뜻이다.** 2026-09-11
    이전에는 이 능력이 있는데도 안 썼다 — 동기 COM 호출이 멈추면 «들여다볼 기회»
    자체가 없었기 때문이다. 그래서 아래 워치독이 이 함수를 부른다.
    """
    import win32gui
    import win32process
    import psutil
    out = []

    def cb(h, _):
        try:
            wpid = win32process.GetWindowThreadProcessId(h)[1]
            name = psutil.Process(wpid).name()
        except Exception:
            return
        if pid is not None and wpid != pid:
            return
        low = name.lower()
        if not (low.startswith("hwp") or low.startswith("hnc")):
            return
        out.append((bool(win32gui.IsWindowVisible(h)), wpid, name,
                    win32gui.GetClassName(h), win32gui.GetWindowText(h)))

    win32gui.EnumWindows(cb, None)
    return out


def dismiss_hnc_popups(kill_updater=False):
    """한컴 «업데이트 알림»류 창을 닫는다. 닫은 창 수를 돌려준다.

    업데이트 창은 COM 모달이 아니라 `HncUpdateTray.exe`가 띄우는 **별개 프로세스의
    창**이다. 그래서 SetMessageBoxMode로는 안 없어지고 자동화 중에 포커스를 훔쳐 간다.
    `kill_updater=True`면 트레이 프로세스째 종료한다 — 사용자 «설정»은 건드리지 않으므로
    다음 로그인에 다시 뜬다(설정을 말없이 바꾸지 않는다).

    ⚠ **대상은 `Hnc*` 프로세스의 창뿐이고 `Hwp.exe`(한글 본체)의 창은 절대 닫지 않는다.**
      사용자가 보고 있는 문서나 진짜 대화상자를 닫아 버리면 안 된다.
    ⚠ 실측(2026-09-11): 트레이의 주 창에 WM_CLOSE 를 보내면 **트레이 프로세스가 종료된다.**
      의도한 동작이지만(업데이트 알림이 자동화 중 포커스를 훔친다) 조용히 일어나면 안 되므로
      호출자가 몇 개를 닫았는지 돌려받아 «보고»할 수 있게 한다.
    """
    import subprocess
    import win32con
    import win32gui
    handles = _hnc_visible_handles()
    n = 0
    for h in handles:
        try:
            win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
            n += 1
        except Exception:
            pass
    if kill_updater:
        subprocess.run(["taskkill", "/F", "/IM", "HncUpdateTray.exe"],
                       capture_output=True, timeout=30)
    return n


def _hnc_visible_handles():
    import win32gui
    import win32process
    import psutil
    hits = []

    def cb(h, _):
        if not win32gui.IsWindowVisible(h):
            return
        try:
            name = psutil.Process(win32process.GetWindowThreadProcessId(h)[1]).name()
        except Exception:
            return
        if name.lower().startswith("hnc"):
            hits.append(h)

    win32gui.EnumWindows(cb, None)
    return hits


def _watchdog(seconds, label):
    """COM 호출이 `seconds` 안에 안 끝나면 **막고 있는 창을 찍고 닫아 본다.**

    멈춤을 «보이게» 만드는 장치다. 2026-08-25 사고(셸 3개·파이썬 4개가 250 CPU-시간을
    태움)의 원인이 「보이지 않는 모달 + 타임아웃 없는 동기 호출」이었다. COM 호출 자체를
    밖에서 끊을 수는 없다 — 대신 멈춤이 «침묵하지» 않게 한다.
    호출자는 with 로 감싸고, 블록이 끝나면 워치독은 스스로 꺼진다.
    """
    import threading

    done = threading.Event()

    def watch():
        if done.wait(seconds):
            return
        print("\n[hwp_render] %s 가 %d초째 안 끝난다. 지금 떠 있는 한컴 창:" % (label, seconds))
        wins = hnc_windows()
        if not wins:
            print("  (없음 — 모달이 아니라 다른 이유로 느린 것일 수 있다)")
        for vis, wpid, name, cls, title in wins:
            print("  보임=%d pid=%-6d %-18s %-24s %s" % (vis, wpid, name, cls, title[:40]))
        if dismiss_hnc_popups():
            print("  → 한컴 알림 창을 닫아 봤다.")
        print("  안 풀리면: taskkill /F /IM Hwp.exe")

    threading.Thread(target=watch, daemon=True).start()

    class _Ctx:
        def __enter__(self):
            return self

        def __exit__(self, *a):
            done.set()
            return False

    return _Ctx()


def render_pdf(hwpx_path, pdf_path, fmt=None, timeout=90):
    """한글 문서 → PDF. 창 없이 렌더.

    `fmt`를 안 주면 확장자로 정한다. ⚠️ 형식을 틀리게 주면 한글이 **조용히 빈 문서를
    열고** 백지 1쪽짜리 PDF가 나온다(예외가 안 난다). 예전에는 "HWPX"가 박혀 있어서
    `.hwp`를 넘기면 그렇게 됐다 — 렌더 결과의 쪽수·글자 수를 항상 확인할 것.

    `timeout`은 «중단» 시한이 아니라 «진단» 시한이다. 그 안에 안 끝나면 무엇이 막고
    있는지 창 목록을 찍고 알림 창을 닫아 본다(`_watchdog`).
    """
    src = os.path.abspath(hwpx_path)
    if fmt is None:
        fmt = "HWP" if src.lower().endswith(".hwp") else "HWPX"
    h = make_hwp()
    ## ⛔ try/finally — 예전에는 Open/SaveAs 가 예외를 내면 Quit 까지 못 갔고, Quit 을 불러도 문서를 문 채 안 끝나는 일이
    ##    있었다(2026-11-05: plan2018.hwp 를 문 인스턴스가 15시간 남았다). release 가 Clear→Quit→종료 확인까지 한다.
    try:
        with _watchdog(timeout, "Open/SaveAs(%s)" % os.path.basename(src)):
            h.Open(src, fmt, "forceopen:true")
            h.SaveAs(os.path.abspath(pdf_path), "PDF", "")
    finally:
        release(h)
    return os.path.abspath(pdf_path)


MESSAGEBOX_AUTO_ANSWER = 0x00011011
"""SetMessageBoxMode에 넣으면 한글이 대화상자에 «자동 응답»한다.

이게 왜 중요한가 (2026-08-19 실증): **암호 걸린 문서를 연 직후 모든 COM 호출이
반환하지 않는 현상**의 해법이다. SaveAs도 GetTextFile도 예외 없이 그냥 안 끝나고,
그때 이름 없는 HNC_DIALOG가 떠 있는데 창을 찾아 눌러도 안 풀린다(버튼이 '설정'
하나뿐이거나 아예 없음). 이 값을 Open() «전에» 걸면 통과한다. 0x20이나 미설정은 실패.
"""


def open_with_password(hwp, path, passwords, fmt=None, timeout=60):
    """암호 걸린 .hwp를 연다. 성공하면 True.

    ⚠️ **반드시 메인 스레드에서 호출**하고, `hwp`는 다른 스레드에서 만든 것이 아니어야
    한다 -- 아래 대화상자 조작(pywinauto uia)이 보조 스레드에서는 창을 찾기까지만 되고
    조작이 조용히 실패한다(2026-08-19 실측).

    한컴은 Open()에 암호를 넘기는 API를 «의도적으로» 제공하지 않는다(개발자포럼 공식
    답변). 그래서 «자동화 불가»라고 결론내기 쉬운데, 사실은 대화상자를 대신 채우면 된다:
      ① 보안모듈이 정상 등록돼야 '문서 암호' 창이 «보인다»(make_hwp가 보장).
      ② 입력칸은 WPF라 네이티브 자식이 없다 -> uia 백엔드로 접근.
      ③ **확인 버튼의 invoke()/click은 안 먹는다. Edit에 {ENTER}를 보내야 제출된다.**
      ④ 연 다음을 위해 SetMessageBoxMode(MESSAGEBOX_AUTO_ANSWER)가 필요하다.
    """
    import threading
    import time
    from pywinauto import Desktop
    import win32gui
    import win32process
    import psutil

    fmt = fmt or ("HWP" if str(path).lower().endswith(".hwp") else "HWPX")
    try:
        hwp.SetMessageBoxMode(MESSAGEBOX_AUTO_ANSWER)
    except Exception:
        pass

    state = {}

    def _open():
        import pythoncom
        pythoncom.CoInitialize()
        try:
            state["ok"] = bool(hwp.Open(str(path), fmt, "forceopen:true"))
        except Exception as e:
            state["error"] = e
        finally:
            pythoncom.CoUninitialize()

    t = threading.Thread(target=_open, daemon=True)
    t.start()

    def _dialog():
        found = []

        def cb(h, _):
            try:
                _, pid = win32process.GetWindowThreadProcessId(h)
                if psutil.Process(pid).name().lower() != "hwp.exe":
                    return
            except Exception:
                return
            if win32gui.IsWindowVisible(h) and win32gui.GetWindowText(h) == "문서 암호":
                found.append(h)
        win32gui.EnumWindows(cb, None)
        return found[0] if found else None

    deadline, attempt = time.monotonic() + timeout, 0
    while t.is_alive() and time.monotonic() < deadline:
        h = _dialog()
        if h is not None and attempt < len(passwords):
            try:
                dlg = Desktop(backend="uia").window(handle=h)
                edits = dlg.descendants(control_type="Edit")
                if edits:
                    edits[0].set_focus()
                    edits[0].set_edit_text(passwords[attempt])
                    edits[0].type_keys("{ENTER}")
                    attempt += 1
                    time.sleep(1.2)
                    continue
            except Exception:
                pass
        time.sleep(0.3)
    t.join(1)
    return bool(state.get("ok"))


def convert_batch(files, timeout=60, on_progress=None):
    """여러 .hwp/.hwpx를 «같은 자리에» .pdf로 일괄 변환. (경로, 성공여부, 사유) 리스트 반환.

    왜 render_pdf()를 for로 도는 것으로 충분하지 않은가 -- 2026-08-18 실측(5,187개
    배치)에서 얻은 세 가지:

    ① **한 파일이 멈추면 배치 전체가 멈춘다.** 암호 걸린 .hwp가 대표적이다(한컴은 COM
       자동화로 암호 문서를 여는 API를 «의도적으로» 제공하지 않는다 -- 개발자포럼 공식
       답변). 그런 파일은 예외도 False도 아니고 그냥 안 끝난다. 그래서 파일마다 워커
       스레드 + 타임아웃으로 감싸고, 넘기면 실패로 기록하고 다음으로 간다.
    ② **멈춘 뒤에는 그 COM 객체를 재사용할 수 없다.** taskkill로 Hwp.exe를 정리하고
       다음 파일은 새 객체로 연다. COM 객체는 만든 스레드에 묶이므로(apartment) 워커가
       자기 것을 만들어야 한다 -- 메인에서 만든 걸 넘기면 'HWPFrame.HwpObject.Open'
       오류가 난다.
    ③ **OneDrive 동기화 폴더의 원본을 직접 열지 않는다.** 임시폴더로 복사해서 그 사본을
       열고 결과만 원본 옆에 돌려놓는다(원본 무변경). 플레이스홀더 상태 파일에서 나던
       불안정을 피하기 위한 것으로, 비용은 복사 한 번뿐이다.

    Args:
        files: 변환할 경로들
        timeout: 파일당 상한(초). 넘으면 실패로 기록하고 계속.
        on_progress: 있으면 (i, n, path)로 매 파일 호출.
    """
    import shutil
    import subprocess
    import tempfile
    import threading

    def _worker(src, dst, result):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            h = make_hwp()          # 등록 실패면 여기서 예외 -> 무한대기 대신 즉시 실패
            try:
                fmt = "HWP" if str(src).lower().endswith(".hwp") else "HWPX"
                if not h.Open(str(src), fmt, "forceopen:true"):
                    result["error"] = "Open() returned False"
                    return
                h.SaveAs(str(dst), "PDF", "")
                h.Clear(1)
                result["ok"] = True
            finally:
                release(h)
        except Exception as e:
            result["error"] = repr(e)
        finally:
            pythoncom.CoUninitialize()

    files = [os.path.abspath(str(f)) for f in files]
    stage = tempfile.mkdtemp(prefix="hwp_batch_")
    out = []
    try:
        for i, src in enumerate(files, 1):
            if on_progress:
                on_progress(i, len(files), src)
            dst = os.path.splitext(src)[0] + ".pdf"
            s_src = os.path.join(stage, os.path.basename(src))
            s_dst = os.path.splitext(s_src)[0] + ".pdf"
            shutil.copy2(src, s_src)

            res = {}
            t = threading.Thread(target=_worker, args=(s_src, s_dst, res), daemon=True)
            t.start()
            t.join(timeout)
            if t.is_alive():
                out.append((src, False, "timeout(%ds) -- 암호 문서일 수 있음" % timeout))
                kill_owned()           # ⛔ taskkill /IM Hwp.exe 는 사람의 문서와 다른 세션의 변환까지 닫는다 — 내가 띄운 것만
            elif res.get("ok"):
                shutil.move(s_dst, dst)
                out.append((src, True, ""))
            else:
                out.append((src, False, res.get("error", "unknown")))
            for p in (s_src, s_dst):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except OSError:
                        pass
    finally:
        shutil.rmtree(stage, ignore_errors=True)
    return out


def _lineseg_count(path):
    """hwpx의 조판 캐시(linesegarray/lineseg) 개수. .hwp는 셀 수 없어 None."""
    if not path.lower().endswith(".hwpx"):
        return None
    import re
    import zipfile
    n = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if re.fullmatch(r"Contents/section\d+\.xml", name):
                n += z.read(name).count(b"<hp:lineseg ")
    return n


def save_paginated(src, out=None, also=(), tries=3):
    """한글로 열어 **조판까지 끝낸 뒤** 저장한다. 발송본을 만들 때 쓴다.

    왜 필요한가 — 스크립트로 구조를 편집하면 `linesegarray`(줄 배치 캐시)를 지운다
    (안 지우면 자간·줄간격이 깨진다). 그 상태로 내보내면 받는 쪽에서 파일을 뜯었을 때
    「사람이 한글에서 저장한 게 아니다」가 바로 보인다. 기능상 문제는 없지만(한글이 열 때
    다시 계산한다) 남에게 보내는 문서라면 지우고 갈 이유가 없다.

    실측으로 알아낸 세 가지 (2026-08-03, 가습기살균제 취합본):
      ① 한글은 **있는 캐시는 보존하지만 없으면 만들지 않는다.** 그냥 열고 저장하면 0 → 0.
      ② **조판을 끝까지 시킨 뒤** 저장해야 생긴다 (0 → 1,696). 쪽수를 읽는 것이 가장
         확실하다 — 페이지를 다 세려면 조판이 끝나야 하므로.
      ③ **비동기라 한 번에 안 될 때가 있다.** 같은 코드가 1,696을 냈다가 0을 냈다.
         그래서 결과를 «세어» 확인하고 재시도한다.
      ④ 열려 있는 **그 경로로 덮어쓰면 반영되지 않는다** → 새 경로에 저장한 뒤 바꿔치기.

    Args:
        src:  원본 .hwpx
        out:  저장 경로(기본: src를 제자리에서 교체)
        also: 함께 낼 다른 형식들 — [(경로, "HWP"), …]. 확장자만 주면 형식을 추론한다.
    Returns:
        (out 경로, 조판 캐시 개수)
    """
    import shutil
    import tempfile
    src = os.path.abspath(src)
    out = os.path.abspath(out or src)
    extra = [(os.path.abspath(p), f or ("HWP" if p.lower().endswith(".hwp") else "HWPX"))
             for p, *rest in ((a if isinstance(a, (list, tuple)) else (a,)) for a in also)
             for f in [rest[0] if rest else None]]
    tmp = os.path.join(tempfile.gettempdir(), "_hwp_paginated.hwpx")
    pages = None
    for attempt in range(1, tries + 1):
        kill_owned()                   # 앞 시도에서 내가 띄운 것만 — 예전의 taskkill /IM Hwp.exe 는 사람·다른 세션의 한글까지 닫았다
        if os.path.exists(tmp):
            os.remove(tmp)
        h = make_hwp()
        h.Open(src, "HWP" if src.lower().endswith(".hwp") else "HWPX", "forceopen:true")
        try:
            h.HAction.Run("MoveDocEnd")
        except Exception:
            pass
        try:                                   # 쪽수를 읽으면 조판이 끝난다
            pages = h.XHwpDocuments.Active_XHwpDocument.XHwpDocumentInfo.PageCount
        except Exception:
            pages = None
        h.SaveAs(tmp, "HWPX", "")
        for path, fmt in extra:
            h.SaveAs(path, fmt, "")
        release(h)
        if (_lineseg_count(tmp) or 0) > 0:
            break
    n = _lineseg_count(tmp) or 0
    shutil.move(tmp, out)
    if n == 0:
        print("[hwp_render] 경고: 조판 캐시가 여전히 0이다 (%d회 시도). 한글에서 직접 "
              "열어 저장해야 할 수 있다." % tries)
    return out, n


if __name__ == "__main__":
    # Windows 콘솔은 cp949 라 한글·긴줄표(—)·기호 출력에서 UnicodeEncodeError 로 죽는다.
    # 결과를 다 만들어 놓고 «찍는 순간» 죽으므로, 부르는 쪽에는 도구가 고장난 것처럼 보인다.
    # ⚠ 모듈 최상단이 아니라 여기 두는 이유: 이 파일이 import 되기도 하면 최상단
    #    reconfigure 가 «호출자»의 인코딩을 바꾼다. 스크립트로 실행할 때만 돌게 한다.
    try:
        import sys as _s
        _s.stdout.reconfigure(encoding='utf-8', errors='replace')
        _s.stderr.reconfigure(encoding='utf-8', errors='replace')
    except AttributeError:
        pass
    import sys
    if "--orphans" in sys.argv or "--reap" in sys.argv:
        reg = _registry_load()
        dead = set(orphan_pids(reg, _proc_ct, _proc_ct))
        rows = automation_instances(0)
        for pid, age, cmd in rows:
            tag = ("주인 파이썬이 죽었다 — 정리 대상" if pid in dead else
                   "주인 PID %s 가 쓰는 중" % reg[pid].get("owner") if pid in reg else
                   "장부에 없다(다른 도구·다른 세션) — 건드리지 않는다")
            print("  PID %-6d  %5.1f분 전 시작  %s" % (pid, age / 60, tag))
        print("자동화로 뜬 창 없는 한글 %d개 · 그중 정리 대상 %d개" % (len(rows), len(dead)))
        if "--reap" in sys.argv:
            reap_orphans()
        sys.exit(0)
    h = make_hwp()
    mine = sorted(_OWNED)
    print("RegisterModule OK, dll=", _find_dll(), "· 이 실행이 띄운 PID:", mine)
    release(h)
    print("닫은 뒤 그 PID 가 남았는가:", [p for p in mine if _proc_ct(p) is not None] or "아니오")
