"""Window placement for the two split dialogs."""

import ctypes
import sys
from ctypes import wintypes


def centered_frame(work_area, width, height):
    left, top, right, bottom = work_area
    width = min(width, right - left)
    height = min(height, bottom - top)
    return left + (right - left - width) // 2, top + (bottom - top - height) // 2, width, height


class _MonitorInfo(ctypes.Structure):
    _fields_ = [('cbSize', wintypes.DWORD), ('rcMonitor', wintypes.RECT),
                ('rcWork', wintypes.RECT), ('dwFlags', wintypes.DWORD)]


def _center_on_windows_monitor(dialog):
    user32 = ctypes.windll.user32
    user32.MonitorFromPoint.argtypes = (wintypes.POINT, wintypes.DWORD)
    user32.MonitorFromPoint.restype = wintypes.HANDLE
    user32.GetMonitorInfoW.argtypes = (wintypes.HANDLE, ctypes.POINTER(_MonitorInfo))
    user32.GetAncestor.argtypes = (wintypes.HWND, wintypes.UINT)
    user32.GetAncestor.restype = wintypes.HWND
    user32.GetWindowRect.argtypes = (wintypes.HWND, ctypes.POINTER(wintypes.RECT))
    user32.GetClientRect.argtypes = (wintypes.HWND, ctypes.POINTER(wintypes.RECT))
    user32.SetWindowPos.argtypes = (wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                    ctypes.c_int, ctypes.c_int, wintypes.UINT)
    pointer = wintypes.POINT()
    info = _MonitorInfo()
    info.cbSize = ctypes.sizeof(info)
    frame = wintypes.RECT()
    client = wintypes.RECT()
    window = user32.GetAncestor(dialog.winfo_id(), 2)
    if (not user32.GetCursorPos(ctypes.byref(pointer)) or not window
            or not user32.GetMonitorInfoW(user32.MonitorFromPoint(pointer, 2), ctypes.byref(info))
            or not user32.GetWindowRect(window, ctypes.byref(frame))
            or not user32.GetClientRect(window, ctypes.byref(client))):
        return False

    work = info.rcWork
    x, y, width, height = centered_frame(
        (work.left, work.top, work.right, work.bottom),
        frame.right - frame.left, frame.bottom - frame.top)
    min_width, min_height = dialog.minsize()
    dialog.minsize(min(min_width, max(1, width - (frame.right - frame.left - client.right))),
                   min(min_height, max(1, height - (frame.bottom - frame.top - client.bottom))))
    # Native positioning takes absolute virtual-desktop coordinates, including negative ones.
    return bool(user32.SetWindowPos(window, None, x, y, width, height, 0x0014))


def show_centered(dialog):
    dialog.deiconify()
    dialog.update_idletasks()
    if sys.platform == 'win32' and _center_on_windows_monitor(dialog):
        return
    x, y, width, height = centered_frame(
        (0, 0, dialog.winfo_screenwidth(), dialog.winfo_screenheight()),
        dialog.winfo_reqwidth(), dialog.winfo_reqheight())
    dialog.geometry('%dx%d+%d+%d' % (width, height, x, y))
