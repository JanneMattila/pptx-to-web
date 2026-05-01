"""Microsoft PowerPoint COM automation wrapper.

Renders each slide and each click-step of its animation timeline by driving
PowerPoint's actual slideshow (no file mutation) and capturing the slideshow
window's pixels with PrintWindow. This works on read-only / sensitivity-labeled
/ Marked-as-Final decks where ``Slide.Export`` and Timing edits are blocked.

Only imported on Windows when actually rendering.
"""

from __future__ import annotations

import ctypes
import logging
import shutil
import sys
import tempfile
import time
from contextlib import contextmanager
from ctypes import wintypes
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator

from .animations import EffectInfo, TriggerType, count_click_steps

log = logging.getLogger(__name__)

# Enable per-monitor DPI awareness so all Win32 coordinate APIs (GetClientRect,
# GetWindowRect, …) return *physical* pixels.  Without this, on HiDPI / scaled
# displays (e.g. 150 %) GetClientRect returns logical pixels that are smaller
# than the physical resolution PrintWindow renders at, silently clipping the
# bottom-right of every captured slide.  Must be set before any UI/windowing
# call; module import is the right time.
if sys.platform == "win32":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PROCESS_PER_MONITOR_DPI_AWARE
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

# PowerPoint MsoAnimTriggerType enum values
_PP_TRIGGER_NONE = 0
_PP_TRIGGER_ON_PAGE_CLICK = 1
_PP_TRIGGER_WITH_PREVIOUS = 2
_PP_TRIGGER_AFTER_PREVIOUS = 3
_PP_TRIGGER_ON_SHAPE_CLICK = 4
_PP_TRIGGER_ON_MEDIA_BOOKMARK = 5

# PrintWindow flags
_PW_RENDERFULLCONTENT = 0x00000002


def _find_slideshow_hwnd() -> int:
    """Locate the PowerPoint slideshow window by Win32 class name.

    PowerPoint's slideshow window uses class ``screenClass`` (and is owned by
    ``POWERPNT.EXE``). We try a few known class names and return the first
    visible match. Returns 0 if not found.
    """
    import win32gui
    import win32process
    candidates = ["screenClass", "PPTFrameClass"]
    found: list[int] = []

    def enum_cb(hwnd: int, _lparam):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        try:
            cls = win32gui.GetClassName(hwnd)
        except Exception:
            return True
        if cls in candidates:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(enum_cb, 0)
    if not found:
        return 0
    # Prefer the largest (i.e. fullscreen) window if multiple match.
    def _area(h):
        l, t, r, b = win32gui.GetWindowRect(h)
        return (r - l) * (b - t)
    found.sort(key=_area, reverse=True)
    return found[0]


def _require_pywin32():
    if sys.platform != "win32":
        raise RuntimeError(
            "PowerPoint COM automation requires Windows. "
            "Run pptx2web on a Windows machine with PowerPoint installed."
        )
    try:
        import win32com.client  # noqa: F401
        import pywintypes  # noqa: F401
    except ImportError as exc:  # pragma: no cover - import guard
        raise RuntimeError(
            "pywin32 is not installed. Install dependencies with `uv sync`."
        ) from exc


def _trigger_from_pp(value: int) -> TriggerType:
    if value == _PP_TRIGGER_ON_PAGE_CLICK:
        return TriggerType.ON_PAGE_CLICK
    if value == _PP_TRIGGER_WITH_PREVIOUS:
        return TriggerType.WITH_PREVIOUS
    if value == _PP_TRIGGER_AFTER_PREVIOUS:
        return TriggerType.AFTER_PREVIOUS
    return TriggerType.OTHER


@dataclass
class RenderResult:
    """Mapping of one rendered file to its source slide+step."""

    file_path: Path
    slide_index: int  # 1-based, original deck slide index
    step_index: int  # 0-based; 0 = pre-animation state


@contextmanager
def _powerpoint_app():
    """Yield a PowerPoint Application, ensuring Quit() runs on exit."""
    _require_pywin32()
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            app.Visible = True  # required for slideshow rendering
        except Exception:
            pass
        yield app
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:  # pragma: no cover - best effort
                log.warning("PowerPoint Quit() failed", exc_info=True)
        pythoncom.CoUninitialize()


def _read_slide_effects(slide) -> list[EffectInfo]:
    """Snapshot the main animation sequence of a slide as plain dataclasses.

    Read-only: does not modify the deck.
    """
    seq = slide.TimeLine.MainSequence
    out: list[EffectInfo] = []
    for i in range(1, seq.Count + 1):
        eff = seq.Item(i)
        try:
            trig = int(eff.Timing.TriggerType)
        except Exception:  # pragma: no cover - defensive
            trig = _PP_TRIGGER_NONE
        out.append(EffectInfo(index=i, trigger=_trigger_from_pp(trig)))
    return out


def _capture_hwnd_to_image(hwnd: int):
    """Capture the client area of ``hwnd`` to a PIL Image via PrintWindow."""
    from PIL import Image
    import win32gui
    import win32ui

    left, top, right, bot = win32gui.GetClientRect(hwnd)
    w, h = right - left, bot - top
    if w <= 0 or h <= 0:
        raise RuntimeError(f"HWND {hwnd} has zero-sized client area")

    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    save_bitmap = win32ui.CreateBitmap()
    save_bitmap.CreateCompatibleBitmap(mfc_dc, w, h)
    save_dc.SelectObject(save_bitmap)

    try:
        result = ctypes.windll.user32.PrintWindow(
            hwnd, save_dc.GetSafeHdc(), _PW_RENDERFULLCONTENT
        )
        if not result:
            raise RuntimeError("PrintWindow returned 0 (capture failed)")

        bmpinfo = save_bitmap.GetInfo()
        bmpstr = save_bitmap.GetBitmapBits(True)
        img = Image.frombuffer(
            "RGB",
            (bmpinfo["bmWidth"], bmpinfo["bmHeight"]),
            bmpstr,
            "raw",
            "BGRX",
            0,
            1,
        )
        return img
    finally:
        win32gui.DeleteObject(save_bitmap.GetHandle())
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)


def _get_transition_duration(slide) -> float:
    """Return the slide-transition animation duration in seconds.

    Tries the modern ``SlideShowTransition.Duration`` property (PowerPoint 2013+)
    first; falls back to the legacy ``Speed`` enum for older files.
    Returns 0.0 when no transition is set or the property is inaccessible.
    """
    try:
        dur = float(slide.SlideShowTransition.Duration)
        if dur > 0:
            return dur
    except Exception:
        pass
    try:
        speed = int(slide.SlideShowTransition.Speed)
        # ppTransitionSpeedSlow=1, ppTransitionSpeedMedium=2, ppTransitionSpeedFast=3
        return {1: 2.0, 2: 1.0, 3: 0.5}.get(speed, 0.5)
    except Exception:
        return 0.0


def _crop_to_aspect(img, slide_width_pts: float, slide_height_pts: float):
    """Crop ``img`` to the slide's true aspect ratio.

    The slideshow window fills the screen and letterboxes/pillarboxes the slide
    with black bars when the slide aspect ratio doesn't match the screen.  We
    crop away those bars so the output image exactly represents slide content,
    then the caller resizes to the requested output dimensions.
    """
    from PIL import Image

    if slide_width_pts <= 0 or slide_height_pts <= 0:
        return img  # can't compute — return as-is

    slide_ratio = slide_width_pts / slide_height_pts
    screen_ratio = img.width / img.height

    if abs(slide_ratio - screen_ratio) < 0.01:
        return img  # already matches

    if screen_ratio > slide_ratio:
        # Screen is wider than slide — pillarbox: black bars on left/right
        crop_h = img.height
        crop_w = round(img.height * slide_ratio)
        left = (img.width - crop_w) // 2
        return img.crop((left, 0, left + crop_w, crop_h))
    else:
        # Screen is taller than slide — letterbox: black bars on top/bottom
        crop_w = img.width
        crop_h = round(img.width / slide_ratio)
        top = (img.height - crop_h) // 2
        return img.crop((0, top, crop_w, top + crop_h))


def _save_resized(
    img,
    out_path: Path,
    width: int,
    height: int,
    image_format: str,
    *,
    slide_width_pts: float = 0.0,
    slide_height_pts: float = 0.0,
) -> None:
    from PIL import Image

    img = _crop_to_aspect(img, slide_width_pts, slide_height_pts)
    if (img.width, img.height) != (width, height):
        img = img.resize((width, height), Image.LANCZOS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(out_path, image_format.upper())


def render_pptx(
    src: Path,
    out_dir: Path,
    *,
    width: int,
    height: int,
    file_for: callable,  # (slide_index_1b, step_index_0b, total_index_1b) -> Path
    image_format: str = "PNG",
    settle_seconds: float = 0.6,
) -> list[RenderResult]:
    """Render every (slide, click-step) combination of ``src`` to ``out_dir``.

    Drives PowerPoint's slideshow on a read-only working copy and captures the
    slideshow window pixels with PrintWindow. The original file is never
    modified, and this works on sensitivity-labeled / IRM / Marked-as-Final
    decks where Timing edits and ``Slide.Export`` are refused.

    ``file_for(slide_index, step_index, total_index)`` decides each output path.
    ``settle_seconds`` is the wait between ``GotoClick`` and capture so that
    animation transitions complete before we grab pixels.
    """
    _require_pywin32()
    src = src.resolve()
    out_dir = out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    results: list[RenderResult] = []

    with tempfile.TemporaryDirectory(prefix="pptx2web-") as tmpdir:
        work_path = Path(tmpdir) / src.name
        shutil.copy2(src, work_path)
        # Strip Mark-of-the-Web so PowerPoint doesn't open in Protected View.
        try:
            ads = Path(str(work_path) + ":Zone.Identifier")
            if ads.exists():
                ads.unlink()
        except OSError:
            pass
        log.info("Working copy: %s", work_path)

        with _powerpoint_app() as app:
            pres = app.Presentations.Open(
                str(work_path),
                ReadOnly=True,
                Untitled=False,
                WithWindow=False,
            )
            try:
                slide_count = pres.Slides.Count
                step_counts: list[int] = []
                trans_durations: list[float] = []
                try:
                    slide_w_pts = float(pres.PageSetup.SlideWidth)
                    slide_h_pts = float(pres.PageSetup.SlideHeight)
                except Exception:
                    slide_w_pts = slide_h_pts = 0.0
                log.info("Slide dimensions: %.1f x %.1f pts", slide_w_pts, slide_h_pts)
                for slide_idx in range(1, slide_count + 1):
                    slide = pres.Slides(slide_idx)
                    effects = _read_slide_effects(slide)
                    steps = count_click_steps(effects) + 1  # +1 for pre-animation
                    step_counts.append(steps)
                    trans_durations.append(_get_transition_duration(slide))
                    log.info(
                        "Slide %d/%d: %d animation effect(s), %d step(s) to render, transition=%.2fs",
                        slide_idx,
                        slide_count,
                        len(effects),
                        steps,
                        trans_durations[-1],
                    )

                ss_window = _start_slideshow(pres, app)
                try:
                    view = _com_retry(lambda: ss_window.View, what="View")
                    hwnd = _find_slideshow_hwnd()
                    if not hwnd:
                        raise RuntimeError("Could not locate PowerPoint slideshow window via Win32")
                    log.info("Slideshow window HWND=%d", hwnd)
                    # First capture often needs a moment for the window to compose.
                    time.sleep(max(settle_seconds, 0.8))

                    total = 0
                    for slide_idx, (steps, trans_dur) in enumerate(
                        zip(step_counts, trans_durations), start=1
                    ):
                        _com_retry(lambda: view.GotoSlide(slide_idx, 1), what="GotoSlide")
                        # Wait long enough for the slide transition animation to finish
                        # before capturing.  settle_seconds is the minimum; if the
                        # transition duration is longer we extend the wait accordingly.
                        time.sleep(max(settle_seconds, trans_dur + 0.3))
                        for step_idx in range(steps):
                            if step_idx > 0:
                                # Use Next() rather than GotoClick(step_idx) because
                                # GotoClick(1) = "before first click" (same as the
                                # initial state after GotoSlide), causing step 0 and
                                # step 1 to be identical and the final state to be
                                # missing.  Next() unambiguously advances one click.
                                _com_retry(lambda: view.Next(), what="View.Next")
                                time.sleep(settle_seconds)
                            total += 1
                            target = Path(file_for(slide_idx, step_idx, total)).resolve()
                            img = _capture_hwnd_to_image(hwnd)
                            _save_resized(
                                img, target, width, height, image_format,
                                slide_width_pts=slide_w_pts,
                                slide_height_pts=slide_h_pts,
                            )
                            log.debug(
                                "Captured slide %d step %d -> %s",
                                slide_idx,
                                step_idx,
                                target,
                            )
                            results.append(
                                RenderResult(
                                    file_path=target,
                                    slide_index=slide_idx,
                                    step_index=step_idx,
                                )
                            )
                finally:
                    try:
                        _com_retry(lambda: view.Exit(), what="View.Exit")
                    except Exception:  # pragma: no cover - best effort
                        log.warning("SlideShowView.Exit() failed", exc_info=True)
            finally:
                try:
                    pres.Close()
                except Exception:
                    log.debug("Presentation.Close() failed (often expected after slideshow exit)", exc_info=True)

    return results


def _com_retry(callable_, *, attempts: int = 30, delay: float = 0.3, what: str = "COM call"):
    """Retry a COM call when PowerPoint returns RPC_E_CALL_REJECTED (busy)."""
    import pywintypes
    last = None
    for i in range(attempts):
        try:
            return callable_()
        except pywintypes.com_error as exc:
            last = exc
            hr = exc.hresult & 0xFFFFFFFF
            if hr in (0x80010001, 0x8001010A):  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
                time.sleep(delay)
                continue
            raise
    raise RuntimeError(f"{what} kept being rejected by PowerPoint") from last


def _start_slideshow(pres, app):
    """Start the slideshow for ``pres`` and return its SlideShowWindow.

    ``Run()`` returns a late-bound COM object that often misses properties
    like ``HWND``; fetching via ``Application.SlideShowWindows`` gives a
    properly-typed object that exposes the full SlideShowWindow interface.
    """
    sss = pres.SlideShowSettings
    sss.ShowType = 1  # ppShowTypeSpeaker
    try:
        sss.AdvanceMode = 1  # ppSlideShowManualAdvance
    except Exception:
        pass
    sss.Run()
    # Wait for the slideshow window to register and be responsive.
    deadline = time.monotonic() + 15.0
    while time.monotonic() < deadline:
        try:
            if app.SlideShowWindows.Count >= 1:
                ssw = app.SlideShowWindows(1)
                # Probe View access -- may raise RPC_E_CALL_REJECTED while busy.
                _com_retry(lambda: ssw.View, what="SlideShowWindow.View")
                return ssw
        except Exception:
            pass
        time.sleep(0.2)
    raise RuntimeError("PowerPoint did not open a slideshow window within 15 seconds")


def iter_slide_effect_snapshots(src: Path) -> Iterator[list[EffectInfo]]:
    """Open ``src`` read-only and yield each slide's effect list. Useful for dry-runs."""
    _require_pywin32()
    src = src.resolve()
    with _powerpoint_app() as app:
        pres = app.Presentations.Open(
            str(src), ReadOnly=True, Untitled=False, WithWindow=False
        )
        try:
            for i in range(1, pres.Slides.Count + 1):
                yield _read_slide_effects(pres.Slides(i))
        finally:
            pres.Close()
