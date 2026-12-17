"""Win32 UI automation for Statistica 13 Probability Calculator (WM_COMMAND 10338)."""

from __future__ import annotations

import ctypes
import re
import struct
import time
import zlib
from pathlib import Path
from typing import Any

import win32api
import win32con
import win32gui
import win32process
import win32ui

CMD_PROBABILITY_CALCULATOR = 10338

CTRL_LISTBOX_DIST = 26104
CTRL_CHK_FIXED_SCALE = 26105
CTRL_CHK_COMPUTE_X = 26106
CTRL_CHK_TWO_TAILED = 26107
CTRL_CHK_ONE_MINUS_P = 26108
CTRL_BTN_SEND_REPORT = 26109
CTRL_BTN_CREATE_GRAPH = 26110
CTRL_BTN_COMPUTE = 26111
CTRL_BTN_CLOSE = 2

CTRL_EDIT_X = 26113
CTRL_EDIT_P = 26114
CTRL_LBL_PARAM1 = 26115
CTRL_EDIT_PARAM1 = 26116
CTRL_LBL_PARAM2 = 26118
CTRL_EDIT_PARAM2 = 26119
CTRL_LBL_PARAM3 = 52112
CTRL_EDIT_PARAM3 = 52116

CTRL_RES_DENSITY = 26122
CTRL_RES_PROBABILITY = 26123

DISTRIBUTION_ALIASES: dict[str, tuple[str, ...]] = {
    "beta": ("beta",),
    "binomial": ("dwumian", "binomial"),
    "cauchy": ("cauchy",),
    "chi2": ("chi^2", "chi-square", "chi"),
    "exponential": ("wykład", "wyklad", "exponential"),
    "extreme": ("ekstrem", "extreme"),
    "f": ("f (fishera)", "f (fisher)", "fishera", "fisher"),
    "gamma": ("gamma",),
    "hypergeometric": ("hipergeom", "hypergeom"),
    "laplace": ("laplace",),
    "lognormal": ("lognormal",),
    "logistic": ("logist", "logistic"),
    "pareto": ("pareto",),
    "poisson": ("poisson",),
    "rayleigh": ("rayleigh",),
    "t": ("t (studenta)", "t (student)", "student"),
    "weibull": ("weibull",),
    "normal": ("z (normalny)", "gauss"),
    "z": ("z (normalny)",),
}


def _format_num(val: float | str, decimal_sep: str = ",") -> str:
    """Format a numeric value using the target decimal separator."""
    if isinstance(val, str):
        s = val.strip()
    else:
        s = f"{val:g}"
    if decimal_sep == ",":
        return s.replace(".", ",")
    return s.replace(",", ".")


def _find_statistica_main_hwnd() -> tuple[int, int]:
    """Return (hwnd, pid) for the visible Statistica XTPMainFrame window."""
    matches: list[tuple[int, int]] = []

    def cb(hwnd: int, _: Any) -> bool:
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "XTPMainFrame":
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            matches.append((hwnd, pid))
        return True

    win32gui.EnumWindows(cb, None)
    if not matches:
        raise RuntimeError(
            "Visible Statistica main window (XTPMainFrame) not found. "
            "Call connect_statistica and set_visibility(True) first."
        )
    return matches[0]


def _find_prob_calc_dialog(pid: int, main_hwnd: int) -> int | None:
    """Find an open Probability Calculator #32770 dialog owned by pid."""
    found: list[int] = []

    def cb(hwnd: int, _: Any) -> bool:
        _, wpid = win32process.GetWindowThreadProcessId(hwnd)
        if wpid == pid and hwnd != main_hwnd and win32gui.IsWindowVisible(hwnd):
            if win32gui.GetClassName(hwnd) == "#32770":
                title = win32gui.GetWindowText(hwnd).lower()
                if "kalkulator" in title or "probability" in title:
                    found.append(hwnd)
        return True

    win32gui.EnumWindows(cb, None)
    return found[0] if found else None


def _get_listbox_items(lb_hwnd: int) -> list[str]:
    count = win32api.SendMessage(lb_hwnd, win32con.LB_GETCOUNT, 0, 0)
    items: list[str] = []
    for i in range(count):
        length = win32api.SendMessage(lb_hwnd, win32con.LB_GETTEXTLEN, i, 0)
        buf = ctypes.create_unicode_buffer(length + 1)
        ctypes.windll.user32.SendMessageW(lb_hwnd, win32con.LB_GETTEXT, i, buf)
        items.append(buf.value)
    return items


def _resolve_distribution_index(items: list[str], distribution: str) -> tuple[int, str]:
    key = distribution.strip().lower()
    # 1. Exact label match
    for idx, label in enumerate(items):
        if label.lower() == key:
            return idx, label
    # 2. Exact alias key match (prevents 'normal' matching 'Lognormalny')
    if key in DISTRIBUTION_ALIASES:
        patterns = DISTRIBUTION_ALIASES[key]
        for idx, label in enumerate(items):
            low = label.lower()
            if any(p in low for p in patterns):
                return idx, label
    # 3. Word-boundary match against ListBox labels
    word_re = re.compile(rf"(?<!\w){re.escape(key)}(?!\w)")
    for idx, label in enumerate(items):
        if word_re.search(label.lower()):
            return idx, label
    # 4. Alias pattern match
    for patterns in DISTRIBUTION_ALIASES.values():
        if any(p in key for p in patterns):
            for idx, label in enumerate(items):
                low = label.lower()
                if any(p in low for p in patterns):
                    return idx, label
    # 5. Fallback substring match
    for idx, label in enumerate(items):
        if key in label.lower():
            return idx, label
    raise ValueError(f"Unknown distribution {distribution!r}. Available: {items}")


def _set_real_edit(dh: int, ctrl_id: int, value: float | str, decimal_sep: str = ",") -> None:
    wrapper = win32gui.GetDlgItem(dh, ctrl_id)
    edit = win32gui.GetDlgItem(wrapper, 1)
    win32gui.SendMessage(edit, win32con.WM_SETTEXT, 0, _format_num(value, decimal_sep))
    win32api.SendMessage(wrapper, win32con.WM_COMMAND, (win32con.EN_CHANGE << 16) | 1, edit)


def _get_real_edit(dh: int, ctrl_id: int) -> str:
    wrapper = win32gui.GetDlgItem(dh, ctrl_id)
    edit = win32gui.GetDlgItem(wrapper, 1)
    length = win32gui.SendMessage(edit, win32con.WM_GETTEXTLENGTH, 0, 0)
    buf = ctypes.create_unicode_buffer(length + 1)
    ctypes.windll.user32.SendMessageW(edit, win32con.WM_GETTEXT, length + 1, buf)
    return buf.value


def _set_checkbox(dh: int, ctrl_id: int, checked: bool) -> None:
    btn = win32gui.GetDlgItem(dh, ctrl_id)
    if not win32gui.IsWindowEnabled(btn):
        return
    state = win32gui.SendMessage(btn, win32con.BM_GETCHECK, 0, 0)
    if (state == win32con.BST_CHECKED) != checked:
        win32gui.SendMessage(btn, win32con.BM_CLICK, 0, 0)


def _check_and_dismiss_error_popup(pid: int, main_hwnd: int, dh: int) -> str | None:
    """If Statistica popped up a modal #32770 error box, read its text, close it, and return the message."""
    popups: list[int] = []

    def cb(hwnd: int, _: Any) -> bool:
        _, wpid = win32process.GetWindowThreadProcessId(hwnd)
        if wpid == pid and hwnd not in (main_hwnd, dh) and win32gui.IsWindowVisible(hwnd):
            if win32gui.GetClassName(hwnd) == "#32770":
                popups.append(hwnd)
        return True

    win32gui.EnumWindows(cb, None)
    if not popups:
        return None
    popup = popups[0]
    texts: list[str] = []

    def child_cb(ch: int, _: Any) -> bool:
        if win32gui.GetClassName(ch) == "Static":
            t = win32gui.GetWindowText(ch).strip()
            if t:
                texts.append(t)
        return True

    win32gui.EnumChildWindows(popup, child_cb, None)
    win32api.PostMessage(popup, win32con.WM_COMMAND, win32con.IDOK, 0)
    return " ".join(texts) or win32gui.GetWindowText(popup)


def _get_static(dh: int, ctrl_id: int) -> str:
    return win32gui.GetWindowText(win32gui.GetDlgItem(dh, ctrl_id))


def _save_png(path: Path, width: int, height: int, bgra_bytes: bytes) -> None:
    """Encode BGRA bitmap bytes into a PNG file without external dependencies."""
    rows = []
    stride = width * 4
    for y in range(height):
        row_start = y * stride
        row = bytearray([0])  # filter type 0
        for x in range(0, stride, 4):
            b, g, r, _ = bgra_bytes[row_start + x : row_start + x + 4]
            row.extend((r, g, b, 255))
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b"")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(png)


def _capture_window_png(hwnd: int, output_path: str) -> str:
    """Capture the target window (HWND) to a PNG file using PrintWindow."""
    # Ensure physical pixel coordinates under Windows DPI scaling.
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    if width <= 0 or height <= 0:
        raise RuntimeError(f"Invalid window dimensions: {width}x{height}")

    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(mfc_dc, width, height)
    save_dc.SelectObject(bmp)
    try:
        # PW_RENDERFULLCONTENT = 2
        res = ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 2)
        if res == 0:
            save_dc.BitBlt((0, 0), (width, height), mfc_dc, (0, 0), win32con.SRCCOPY)
        bgra = bmp.GetBitmapBits(True)
    finally:
        win32gui.DeleteObject(bmp.GetHandle())
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)

    out = Path(output_path).resolve()
    _save_png(out, width, height, bgra)
    return str(out)


def run_probability_calculator(
    distribution: str = "t",
    x: float | str | None = None,
    p: float | str | None = None,
    param1: float | str | None = None,
    param2: float | str | None = None,
    param3: float | str | None = None,
    compute_x_from_p: bool = False,
    two_tailed: bool = False,
    one_minus_p: bool = False,
    fixed_scaling: bool | None = None,
    send_to_report: bool = False,
    create_graph: bool = False,
    screenshot_path: str | None = None,
    close_after: bool = False,
) -> dict[str, Any]:
    """Automate Statistica 13 Probability Calculator dialog via WM_COMMAND 10338."""
    main_hwnd, pid = _find_statistica_main_hwnd()
    dh = _find_prob_calc_dialog(pid, main_hwnd)
    if dh is None:
        win32api.PostMessage(main_hwnd, win32con.WM_COMMAND, CMD_PROBABILITY_CALCULATOR, 0)
        for _ in range(30):
            time.sleep(0.1)
            dh = _find_prob_calc_dialog(pid, main_hwnd)
            if dh is not None:
                break
    if dh is None:
        raise RuntimeError("Timed out waiting for Probability Calculator dialog to open.")

    lb = win32gui.GetDlgItem(dh, CTRL_LISTBOX_DIST)
    items = _get_listbox_items(lb)
    dist_idx, dist_label = _resolve_distribution_index(items, distribution)
    win32gui.SendMessage(lb, win32con.LB_SETCURSEL, dist_idx, 0)
    win32api.SendMessage(dh, win32con.WM_COMMAND, (win32con.LBN_SELCHANGE << 16) | CTRL_LISTBOX_DIST, lb)
    time.sleep(0.15)

    _set_checkbox(dh, CTRL_CHK_COMPUTE_X, compute_x_from_p)
    _set_checkbox(dh, CTRL_CHK_TWO_TAILED, two_tailed)
    _set_checkbox(dh, CTRL_CHK_ONE_MINUS_P, one_minus_p)
    if fixed_scaling is not None:
        _set_checkbox(dh, CTRL_CHK_FIXED_SCALE, fixed_scaling)

    dec_sep = "," if "kalkulator" in win32gui.GetWindowText(dh).lower() else "."
    if param1 is not None:
        _set_real_edit(dh, CTRL_EDIT_PARAM1, param1, dec_sep)
    if param2 is not None:
        _set_real_edit(dh, CTRL_EDIT_PARAM2, param2, dec_sep)
    if param3 is not None:
        _set_real_edit(dh, CTRL_EDIT_PARAM3, param3, dec_sep)
    if x is not None:
        _set_real_edit(dh, CTRL_EDIT_X, x, dec_sep)
    if p is not None:
        _set_real_edit(dh, CTRL_EDIT_P, p, dec_sep)

    win32api.PostMessage(win32gui.GetDlgItem(dh, CTRL_BTN_COMPUTE), win32con.BM_CLICK, 0, 0)
    time.sleep(0.3)
    err_msg = _check_and_dismiss_error_popup(pid, main_hwnd, dh)
    if err_msg:
        raise ValueError(f"Statistica Probability Calculator error: {err_msg}")

    if send_to_report:
        win32gui.SendMessage(win32gui.GetDlgItem(dh, CTRL_BTN_SEND_REPORT), win32con.BM_CLICK, 0, 0)
        time.sleep(0.15)
    if create_graph:
        win32gui.SendMessage(win32gui.GetDlgItem(dh, CTRL_BTN_CREATE_GRAPH), win32con.BM_CLICK, 0, 0)
        time.sleep(0.25)

    saved_png: str | None = None
    if screenshot_path:
        saved_png = _capture_window_png(dh, screenshot_path)

    result = {
        "status": "ok",
        "distribution": dist_label,
        "x": _get_real_edit(dh, CTRL_EDIT_X),
        "p": _get_real_edit(dh, CTRL_EDIT_P),
        "param1_label": _get_static(dh, CTRL_LBL_PARAM1),
        "param1": _get_real_edit(dh, CTRL_EDIT_PARAM1),
        "param2_label": _get_static(dh, CTRL_LBL_PARAM2),
        "param2": _get_real_edit(dh, CTRL_EDIT_PARAM2),
        "param3_label": _get_static(dh, CTRL_LBL_PARAM3),
        "param3": _get_real_edit(dh, CTRL_EDIT_PARAM3),
        "density": _get_static(dh, CTRL_RES_DENSITY),
        "probability": _get_static(dh, CTRL_RES_PROBABILITY),
        "screenshot_path": saved_png,
        "dialog_left_open": not close_after,
    }

    if close_after:
        win32api.PostMessage(dh, win32con.WM_COMMAND, CTRL_BTN_CLOSE, 0)

    return result
