"""Native Windows „choose a folder" dialog, driven by the local exe via ctypes.

DESKTOP-ONLY. The browser build never imports this: a tab has no filesystem and
no OS on which to raise a dialog. It lives behind the same 127.0.0.1 boundary as
`server._open_in_system` — the server and the browser share one machine, so a
dialog raised here is the user's own dialog.

Zero external dependencies: pure Win32 COM through ctypes. It uses the MODERN
`IFileOpenDialog` with the pick-folders option — the dialog that looks like
Explorer (address bar, left-hand places pane, type-to-search), not the cramped
`SHBrowseForFolder` tree. That is the whole point (folder navigation that
does not feel like Windows).

Best-effort and FAIL-SOFT: anything unexpected (not Windows, COM refuses to
start, the frozen exe behaves differently, the user cancels) returns None, and
the caller falls back to the in-page folder picker rather than erroring. The
dialog is MODAL and BLOCKS the calling thread until the user picks or cancels;
that is acceptable because the server is threaded (one blocked request thread)
and single-user on the loopback.
"""

from __future__ import annotations

from pathlib import Path


def pick_folder(initial: Path | None = None, title: str = "") -> Path | None:
    """Raise the native folder dialog and return the chosen directory, or None.

    None means „no choice was made or the dialog is unavailable" — including a
    plain cancel. The caller treats every None the same way: leave the current
    working directory untouched and fall back to the web picker.
    """
    import os
    if os.name != "nt":
        return None
    try:
        return _pick_folder_win(initial, title)
    except Exception:
        # Never let a dialog failure escape into the HTTP handler: the whole
        # feature is an enhancement over the web picker, which stays as the floor.
        return None


# ------------------------------------------------------------------- Win32 --
# The modern common file dialog is a COM object with no ctypes wrapper in the
# stdlib, so we call its vtable by hand. Everything below is Windows-only and is
# only ever reached through the `os.name == "nt"` guard above.

def _pick_folder_win(initial: Path | None, title: str) -> Path | None:
    import ctypes
    from ctypes import wintypes, POINTER, byref, c_void_p, c_wchar_p

    ole32 = ctypes.windll.ole32
    shell32 = ctypes.windll.shell32
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    class GUID(ctypes.Structure):
        _fields_ = [("Data1", ctypes.c_ulong),
                    ("Data2", ctypes.c_ushort),
                    ("Data3", ctypes.c_ushort),
                    ("Data4", ctypes.c_ubyte * 8)]

    def guid(text: str) -> GUID:
        g = GUID()
        if ole32.CLSIDFromString(c_wchar_p(text), byref(g)) != 0:
            raise OSError(f"bad GUID {text}")
        return g

    CLSID_FileOpenDialog = guid("{DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7}")
    IID_IFileOpenDialog = guid("{d57c7288-d4ad-4768-be02-9d969532d960}")
    IID_IShellItem = guid("{43826D1E-E718-42EE-BC55-A1E261C37BFE}")

    CLSCTX_INPROC_SERVER = 0x1
    COINIT_APARTMENTTHREADED = 0x2
    FOS_PICKFOLDERS = 0x20
    FOS_FORCEFILESYSTEM = 0x40
    SIGDN_FILESYSPATH = 0x80058000
    S_OK = 0

    def call(ptr, index, restype, argtypes, *args):
        """Invoke method `index` on the COM interface at `ptr` (its `this`).

        A COM interface pointer points at a vtable pointer; the method is the
        index-th function pointer in that vtable. We build a WINFUNCTYPE at the
        resolved address, always passing `this` first."""
        vtable = ctypes.cast(ptr, POINTER(c_void_p))[0]
        fn_addr = ctypes.cast(vtable, POINTER(c_void_p))[index]
        proto = ctypes.WINFUNCTYPE(restype, c_void_p, *argtypes)
        return proto(fn_addr)(ptr, *args)

    def release(ptr):
        if ptr:
            call(ptr, 2, ctypes.c_ulong, [])          # IUnknown::Release

    # Vtable indices (IUnknown 0..2; IModalWindow 3; IFileDialog 4..26; and the
    # IShellItem::GetDisplayName at 5). Fixed by the COM ABI.
    IDX_SHOW = 3
    IDX_SETOPTIONS = 9
    IDX_GETOPTIONS = 10
    IDX_SETFOLDER = 12
    IDX_SETTITLE = 17
    IDX_GETRESULT = 20
    IDX_GETDISPLAYNAME = 5

    hr = ole32.CoInitializeEx(None, COINIT_APARTMENTTHREADED)
    # S_FALSE (1) means „already initialised on this thread" — still ours to
    # balance with CoUninitialize. A real failure (negative) means no COM.
    initialised = hr in (0, 1)
    if hr < 0:
        return None

    dialog = c_void_p()
    item = c_void_p()
    initial_item = c_void_p()
    try:
        if ole32.CoCreateInstance(byref(CLSID_FileOpenDialog), None,
                                  CLSCTX_INPROC_SERVER,
                                  byref(IID_IFileOpenDialog),
                                  byref(dialog)) != S_OK or not dialog:
            return None

        # Turn the file dialog into a FOLDER dialog, restricted to real
        # filesystem paths (no virtual shell locations we could not hand back).
        opts = wintypes.DWORD()
        if call(dialog, IDX_GETOPTIONS, ctypes.c_long,
                [POINTER(wintypes.DWORD)], byref(opts)) == S_OK:
            opts.value |= FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM
            call(dialog, IDX_SETOPTIONS, ctypes.c_long, [wintypes.DWORD],
                 opts)

        if title:
            call(dialog, IDX_SETTITLE, ctypes.c_long, [c_wchar_p],
                 c_wchar_p(title))

        # Start the dialog in the current working directory when we can build a
        # shell item for it. Best-effort: a failure just opens the default view.
        if initial is not None:
            try:
                if shell32.SHCreateItemFromParsingName(
                        c_wchar_p(str(initial)), None,
                        byref(IID_IShellItem),
                        byref(initial_item)) == S_OK and initial_item:
                    call(dialog, IDX_SETFOLDER, ctypes.c_long, [c_void_p],
                         initial_item)
            except Exception:
                pass

        # The server thread owns no window, so a raised dialog can land behind the
        # browser. Two cures, together, with a SAFE failure mode (never a minimized,
        # invisible window — that regressed a first attempt):
        #   1) OWNER = the current foreground window (the browser the user just
        #      clicked in). A dialog shown with a real owner comes up ON TOP of it,
        #      instead of behind, and stays visible even if the focus nudge below is
        #      refused. Falls back to the console window, then none.
        #   2) A helper thread (because Show() BLOCKS this one) that, once the dialog
        #      is up, nudges it to the foreground via AttachThreadInput — the input
        #      queues are joined so SetForegroundWindow is allowed. NO minimize, so a
        #      lost race just leaves the dialog visible-but-unfocused, never hidden.
        try:
            user32.AllowSetForegroundWindow(-1)
        except Exception:
            pass
        try:
            owner = user32.GetForegroundWindow() or kernel32.GetConsoleWindow()
        except Exception:
            owner = 0

        import threading
        import time as _time
        own_pid = kernel32.GetCurrentProcessId()
        stop = {"done": False}

        def _raise_to_front() -> None:
            proto = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND,
                                       wintypes.LPARAM)

            def find() -> int:
                hit = []

                def visit(hwnd, _lp):
                    pid = wintypes.DWORD()
                    user32.GetWindowThreadProcessId(hwnd, byref(pid))
                    if pid.value != own_pid or not user32.IsWindowVisible(hwnd):
                        return True
                    cls = ctypes.create_unicode_buffer(64)
                    user32.GetClassNameW(hwnd, cls, 64)
                    if cls.value == "#32770":        # the common dialog class
                        hit.append(hwnd)
                        return False
                    return True

                user32.EnumWindows(proto(visit), 0)
                return hit[0] if hit else 0

            for _ in range(40):                      # ~6 s; then give up quietly
                if stop["done"]:
                    return
                hwnd = find()
                if hwnd:
                    try:
                        # Windows persists the common dialog's last size; if it comes
                        # up cramped (a tiny remembered size), give it a comfortable
                        # default centred on screen. Only when clearly too small, so a
                        # size the user chose themselves is left alone.
                        rect = wintypes.RECT()
                        if user32.GetWindowRect(hwnd, byref(rect)):
                            w = rect.right - rect.left
                            h = rect.bottom - rect.top
                            if w < 720 or h < 480:
                                nw, nh = 940, 620
                                sw = user32.GetSystemMetrics(0)   # SM_CXSCREEN
                                sh = user32.GetSystemMetrics(1)   # SM_CYSCREEN
                                x = max(0, (sw - nw) // 2)
                                y = max(0, (sh - nh) // 2)
                                user32.SetWindowPos(hwnd, 0, x, y, nw, nh,
                                                    0x0004)       # SWP_NOZORDER
                    except Exception:
                        pass
                    try:
                        # Join our input queue to the foreground window's thread so
                        # SetForegroundWindow is permitted (Windows refuses it from a
                        # background process otherwise). A TOPMOST flick pulls the
                        # dialog above the browser; then we activate. No minimize.
                        fg = user32.GetForegroundWindow()
                        fg_tid = user32.GetWindowThreadProcessId(fg, None)
                        our_tid = kernel32.GetCurrentThreadId()
                        attached = bool(fg_tid) and fg_tid != our_tid
                        if attached:
                            user32.AttachThreadInput(our_tid, fg_tid, True)
                        try:
                            HWND_TOPMOST, HWND_NOTOPMOST = -1, -2
                            SWP = 0x0001 | 0x0002              # NOMOVE | NOSIZE
                            user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP)
                            user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP)
                            user32.BringWindowToTop(hwnd)
                            user32.ShowWindow(hwnd, 5)         # SW_SHOW (never hide)
                            user32.SetForegroundWindow(hwnd)
                        finally:
                            if attached:
                                user32.AttachThreadInput(our_tid, fg_tid, False)
                    except Exception:
                        pass
                    return
                _time.sleep(0.15)

        try:
            threading.Thread(target=_raise_to_front, daemon=True).start()
        except Exception:
            pass

        # IModalWindow::Show — blocks until the user picks or cancels. Cancel
        # returns HRESULT_FROM_WIN32(ERROR_CANCELLED) (0x800704C7), our None.
        try:
            shown = call(dialog, IDX_SHOW, ctypes.c_long, [wintypes.HWND], owner)
        finally:
            stop["done"] = True
        if shown != S_OK:
            return None

        if call(dialog, IDX_GETRESULT, ctypes.c_long, [POINTER(c_void_p)],
                byref(item)) != S_OK or not item:
            return None

        name_ptr = c_wchar_p()
        if call(item, IDX_GETDISPLAYNAME, ctypes.c_long,
                [ctypes.c_ulong, POINTER(c_wchar_p)],
                SIGDN_FILESYSPATH, byref(name_ptr)) != S_OK:
            return None
        try:
            chosen = name_ptr.value
        finally:
            ole32.CoTaskMemFree(name_ptr)

        if not chosen:
            return None
        path = Path(chosen)
        return path if path.is_dir() else None
    finally:
        release(item)
        release(initial_item)
        release(dialog)
        if initialised:
            ole32.CoUninitialize()
