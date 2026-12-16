"""Opens a .log in GaussView for the add-in's GaussView mode (double-click on a name in column A).

    pythonw open_in_gaussview.py --gview C:\\G16W\\gview.exe --log X.log

GaussView runs only once per computer: a second `gview.exe X.log` hands X.log to the running copy and quits, and files
that arrive that way show up but their Results > Summary shows the first file's results. So when GaussView is already
open, this does what a person would do there: bring it to the front, File > Open (Ctrl+O), type the path, Enter.
One double-click at a time (a lock); while GaussView is starting or one of its own boxes is open, it waits for the
user to close it. When it still can't, it says so in a message box instead of handing the file over.
"""
import argparse
import ctypes
import os
import re
import subprocess
import sys
import time
from ctypes import wintypes

import win32api
import win32con
import win32event
import win32gui
import win32process

OPEN_DIALOG_TITLE = "Open Files"
MOLECULE_WINDOW = re.compile(r"G\d+:")      # "G2:M1:V1 - name.log (...)", "G2:M1:V1 - Gaussian Calculation Summary"
DIALOG_TIMEOUT = 5.0     # seconds to wait for the Open Files window
READY_TIMEOUT = 60.0     # seconds to wait for GaussView to start or for the user to close its boxes
LOCK_NAME = "Local\\LabToolsOpenInGaussView"
LOCK_TIMEOUT = 120.0     # seconds a double-click waits for the previous one
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
MB_ICONWARNING, MB_TOPMOST, MB_SETFOREGROUND = 0x30, 0x40000, 0x10000

user32 = ctypes.windll.user32


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class INPUT(ctypes.Structure):
    class _Union(ctypes.Union):
        _fields_ = [("ki", KEYBDINPUT), ("padding", ctypes.c_byte * 32)]
    _anonymous_ = ("u",)
    _fields_ = [("type", wintypes.DWORD), ("u", _Union)]


def program_of(pid):
    """Full path of the process's program, or "" if Windows won't say."""
    handle = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return ""
    try:
        size = wintypes.DWORD(1024)
        buffer = ctypes.create_unicode_buffer(size.value)
        ok = ctypes.windll.kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size))
        return buffer.value if ok else ""
    finally:
        ctypes.windll.kernel32.CloseHandle(handle)


def gview_windows(include_hidden=False):
    """(handle, title) of the visible (or all) top-level windows of every running gview.exe."""
    found, programs = [], {}

    def visit(hwnd, _):
        if not include_hidden and not win32gui.IsWindowVisible(hwnd):
            return
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        if pid not in programs:
            programs[pid] = program_of(pid).lower().endswith("\\gview.exe")
        if programs[pid]:
            found.append((hwnd, win32gui.GetWindowText(hwnd)))

    win32gui.EnumWindows(visit, None)
    return found


def press(vk, up=False):
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP if up else 0, 0)


def type_text(text):
    """Types text as Unicode characters, so the keyboard layout and [ ] + in file names don't matter."""
    keys = []
    for ch in text:
        for flags in (4, 4 | 2):      # KEYEVENTF_UNICODE, then with KEYEVENTF_KEYUP
            item = INPUT(type=1)
            item.ki = KEYBDINPUT(0, ord(ch), flags, 0, 0)
            keys.append(item)
    user32.SendInput(len(keys), (INPUT * len(keys))(*keys), ctypes.sizeof(INPUT))


def wait_for_front(hwnds, seconds=1.0):
    """True once one of hwnds is the foreground window (keystrokes go there)."""
    deadline = time.time() + seconds
    while True:
        if win32gui.GetForegroundWindow() in hwnds:
            return True
        if time.time() >= deadline:
            return False
        time.sleep(0.05)


def bring_to_front(hwnd):
    """Moves hwnd to the front and returns True only when it really got there. Windows often refuses a background
    process (Excel keeps the front after the double-click): first an Alt tap, then borrowing the front window's
    keyboard (AttachThreadInput), which Windows allows."""
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    if wait_for_front({hwnd}, 0):
        return True
    press(win32con.VK_MENU)
    press(win32con.VK_MENU, True)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    if wait_for_front({hwnd}, 0.3):
        return True
    front_thread = win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())[0]
    this_thread = win32api.GetCurrentThreadId()
    attached = front_thread != this_thread and user32.AttachThreadInput(this_thread, front_thread, True)
    try:
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
    finally:
        if attached:
            user32.AttachThreadInput(this_thread, front_thread, False)
    return wait_for_front({hwnd}, 1.0)


EVENT_OBJECT_CREATE = 0x8000
EVENT_OBJECT_DESTROY = 0x8001
EVENT_OBJECT_SHOW = 0x8002
WS_EX_LAYERED = 0x80000
LWA_ALPHA = 0x2
WinEventProc = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD, wintypes.HWND, wintypes.LONG, wintypes.LONG,
                                  wintypes.DWORD, wintypes.DWORD)


def set_invisible(hwnd, invisible):
    """Fully transparent (still there, still takes the keyboard) or back to normal."""
    style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
    if invisible:
        win32gui.SetWindowLong(hwnd, win32con.GWL_EXSTYLE, style | WS_EX_LAYERED)
        user32.SetLayeredWindowAttributes(hwnd, 0, 0, LWA_ALPHA)
    elif style & WS_EX_LAYERED:
        user32.SetLayeredWindowAttributes(hwnd, 0, 255, LWA_ALPHA)
        win32gui.SetWindowLong(hwnd, win32con.GWL_EXSTYLE, style & ~WS_EX_LAYERED)


class HideOpenDialog:
    """While active, GaussView's Open Files window is transparent, so the user doesn't see it flash. GaussView keeps
    that window (hidden) after its first use, so from then on it is made transparent before Ctrl+O and never shows.
    The first time it doesn't exist yet: Windows reports its creation and showing (SetWinEventHook), and it is made
    transparent then, which can leave one quick flicker. The reports arrive through this thread's messages, so wait
    with pump() instead of time.sleep."""

    def __init__(self, gview_pid):
        self.hidden = None
        for hwnd, title in gview_windows(include_hidden=True):
            if title == OPEN_DIALOG_TITLE:
                self._hide(hwnd)
        self._callback = WinEventProc(self._on_event)     # kept, or Windows would call freed memory
        self._hook = user32.SetWinEventHook(EVENT_OBJECT_CREATE, EVENT_OBJECT_SHOW, 0, self._callback, gview_pid, 0, 0)

    def _hide(self, hwnd):
        try:
            set_invisible(hwnd, True)
            self.hidden = hwnd
        except Exception:
            pass

    def _on_event(self, hook, event, hwnd, id_object, id_child, thread, time_ms):
        if event == EVENT_OBJECT_DESTROY or hwnd == self.hidden:
            return
        if id_object == 0 and hwnd and win32gui.GetWindowText(hwnd) == OPEN_DIALOG_TITLE:
            self._hide(hwnd)

    def pump(self, seconds):
        deadline = time.time() + seconds
        while time.time() < deadline:
            win32gui.PumpWaitingMessages()
            time.sleep(0.01)

    def close(self):
        """Stops watching and makes the window visible again: GaussView may reuse it for the user's own File > Open,
        and if it is still open (something went wrong) the user must be able to see it."""
        if self._hook:
            user32.UnhookWinEvent(self._hook)
            self._hook = None
        if self.hidden and win32gui.IsWindow(self.hidden):
            try:
                set_invisible(self.hidden, False)
            except Exception:
                pass


def open_through_dialog(main_window, log):
    _, pid = win32process.GetWindowThreadProcessId(main_window)
    hider = HideOpenDialog(pid)
    try:
        return _open_through_dialog(main_window, log, hider)
    finally:
        hider.close()


def _open_through_dialog(main_window, log, hider):
    """File > Open in the running GaussView. Keys are only pressed while a GaussView window is in front, so they never
    land in Excel. False (nothing pressed) if GaussView couldn't be brought to the front or its Open Files window
    didn't appear; True once the window appeared (if it then can't be brought to the front, it is left open for the
    user)."""
    if not bring_to_front(main_window):
        return False
    gaussview = {h for h, _ in gview_windows()}
    if not wait_for_front(gaussview, 0.3):
        return False
    press(win32con.VK_CONTROL)
    press(ord("O"))
    press(ord("O"), True)
    press(win32con.VK_CONTROL, True)
    deadline = time.time() + DIALOG_TIMEOUT
    while time.time() < deadline:
        hider.pump(0.05)
        dialog = next((h for h, title in gview_windows() if title == OPEN_DIALOG_TITLE), None)
        if dialog:
            hider.pump(0.5)           # the file name box gets the keyboard once the window is drawn
            if bring_to_front(dialog):
                type_text(log)
                hider.pump(0.1)
                if wait_for_front({dialog}, 0):
                    press(win32con.VK_RETURN)
                    press(win32con.VK_RETURN, True)
            # Wait for it to close before it is made visible again (close()), so it doesn't flash then.
            closing = time.time() + DIALOG_TIMEOUT
            while time.time() < closing and win32gui.IsWindow(dialog) and win32gui.IsWindowVisible(dialog):
                hider.pump(0.05)
            return True
    return False


def gview_running():
    for pid in win32process.EnumProcesses():
        if program_of(pid).lower().endswith("\\gview.exe"):
            return True
    return False


def gaussview_boxes(windows):
    """Titles of GaussView's own boxes that are open ("Warning" and "Gaussian Job Execution" at start-up, "Unable to
    Orient Dipole Derivatives" when reading some logs, ...): every window but the main one, the G1:M1:V1 molecule
    and summary windows, and the Open Files window. GaussView doesn't react to Ctrl+O while one is open."""
    return [title for _, title in windows
            if title and not title.startswith("GaussView") and not MOLECULE_WINDOW.match(title)
            and title != OPEN_DIALOG_TITLE]


def wait_until_ready(seconds):
    """GaussView's main window once it is up and none of its boxes is open (the user closes them), or (None, the open
    boxes' titles) after seconds."""
    deadline = time.time() + seconds
    while True:
        windows = gview_windows()
        main_window = next((h for h, title in windows if title.startswith("GaussView")), None)
        boxes = gaussview_boxes(windows)
        if main_window and not boxes:
            return main_window, []
        if time.time() >= deadline:
            return None, boxes
        time.sleep(0.25)


def open_log(gview, log):
    """Opens log in GaussView; returns None, or a message for the user when it couldn't."""
    name = os.path.basename(log)
    if not gview_running():
        subprocess.Popen([gview, log], close_fds=True)     # starts with the file: nothing handed over
        return None
    main_window, boxes = wait_until_ready(READY_TIMEOUT)
    if not main_window:
        if boxes:
            return (f"GaussView has a window open ('{boxes[0]}'). Close it, then double-click {name} again.")
        return f"GaussView didn't finish starting. Double-click {name} again once it is open."
    if open_through_dialog(main_window, log):
        return None
    return (f"{name} could not be opened in GaussView automatically. Open it there with File > Open:\n\n{log}")


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--gview", required=True)
    parser.add_argument("--log", required=True)
    args = parser.parse_args(argv)

    # One at a time: a second double-click while this one is typing would mix the keystrokes. It waits here.
    lock = win32event.CreateMutex(None, False, LOCK_NAME)
    if win32event.WaitForSingleObject(lock, int(LOCK_TIMEOUT * 1000)) not in (win32event.WAIT_OBJECT_0,
                                                                              win32event.WAIT_ABANDONED):
        return 1
    try:
        problem = open_log(args.gview, args.log)
    finally:
        win32event.ReleaseMutex(lock)
    if problem:
        user32.MessageBoxW(None, problem, "Lab Tools - GaussView", MB_ICONWARNING | MB_TOPMOST | MB_SETFOREGROUND)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
