"""Headers / footers — the footer, slide-number, and date placeholders.

A shared wrapper over a COM `HeadersFooters` object, mounted at two scopes that
mirror the background split (`Slide.headers_footers` for a per-slide override,
`Master.headers_footers` for the deck-wide default). Three elements:

- **footer** — `Footer.Visible` + `Footer.Text`
- **slide_number** — `SlideNumber.Visible` (the auto page number; no text)
- **date** — `DateAndTime.Visible` + a fixed `Text` *or* an auto-updating
  `Format`/`UseFormat`

The batch2 spike pinned the one sharp edge: reading `Footer.Text` / `UseFormat`
while the element is **not visible** raises `"Invalid request"`, so every text read
is guarded (`_com.safe_read`) and degrades to `None` rather than failing. Setting
text auto-shows the element (you don't get a footer by setting hidden text).

**Master scope means "Apply to All".** The 2026-12-14 smoke-test spike
(`scripts/desktop_smoke_spike.py` B1-B3) pinned why a bare master write looked
like a silent no-op: `SlideMaster.HeadersFooters` does **not** propagate to
existing slides (each slide carries its own visibility), and a slide added later
inherits from its **layout**, not the master (the master's footer text never
reaches it). So a master-scoped set fans out, by default, to the master + every
layout + every existing slide — PowerPoint's own "Apply to All". Title-layout
slides are skipped when showing an element while `DisplayOnTitleSlide` is off
(the dialog's "Don't show on title slide"). Pass `apply_to_all=False` to write
the master alone.

A read is polite (no view move); a set is a mutation — wrap in `deck.edit(...)`.
"""

from __future__ import annotations

from typing import Any

from . import _com
from .constants import MsoTriState, PpSlideLayout, is_true

_safe = _com.safe_read


def _tri(value: bool) -> int:
    return int(MsoTriState.TRUE) if value else int(MsoTriState.FALSE)


class HeadersFooters:
    """Wraps a COM `HeadersFooters` (a slide's or the master's).

    `deck_com` (the raw COM `Presentation`) marks the **master scope** and is what
    lets a set fan out to every layout + slide (`apply_to_all`, default on there).
    """

    def __init__(self, com_hf: Any, *, deck_com: Any = None) -> None:
        self._hf = com_hf
        self._deck = deck_com

    @property
    def com(self) -> Any:
        return self._hf

    @property
    def is_master(self) -> bool:
        return self._deck is not None

    def _fan_out(self, apply_to_all: bool | None) -> bool:
        """Resolve `apply_to_all` for this scope (ValueError before any COM write)."""
        if not self.is_master:
            if apply_to_all:
                raise ValueError(
                    "apply_to_all is master-scope only; this is one slide's headers/footers"
                )
            return False
        return True if apply_to_all is None else bool(apply_to_all)

    def _targets(self, fan_out: bool, showing: bool) -> tuple[list[Any], int]:
        """`(HeadersFooters COM objects to write, slides among them)`.

        Always this object first. With `fan_out`: every layout of the master (what
        a slide added later inherits from) and every existing slide — minus
        title-layout slides when `showing` an element while the master's
        `DisplayOnTitleSlide` is off.
        """
        targets = [self._hf]
        if not fan_out:
            return targets, 0
        deck = self._deck
        for layout in _safe(lambda: list(deck.SlideMaster.CustomLayouts), []):
            hf = _safe(lambda layout=layout: layout.HeadersFooters, None)
            if hf is not None:
                targets.append(hf)
        skip_title = showing and not _safe(lambda: is_true(self._hf.DisplayOnTitleSlide), True)
        slides = 0
        for slide in list(deck.Slides):
            if skip_title and _safe(lambda slide=slide: int(slide.Layout), None) == int(
                PpSlideLayout.TITLE
            ):
                continue
            targets.append(slide.HeadersFooters)
            slides += 1
        return targets, slides

    def _result(self, fan_out: bool, slides: int) -> dict[str, Any]:
        out = self.read()
        if self.is_master:
            out["applied_to_slides"] = slides if fan_out else 0
        return out

    def read(self) -> dict[str, Any]:
        """`{footer, slide_number, date, display_on_title_slide}` — guarded.

        `footer` is `{visible, text}`; `slide_number` is `{visible}`; `date` is
        `{visible, text, format, use_format}`. Per the spike, `text`/`use_format`
        are only readable while their element is visible, so they degrade to `None`
        when hidden. `display_on_title_slide` is master-scoped (None on a slide).
        A read — no view move.
        """
        hf = self._hf
        footer = hf.Footer
        date = hf.DateAndTime
        footer_visible = _safe(lambda: is_true(footer.Visible), False)
        date_visible = _safe(lambda: is_true(date.Visible), False)
        # A slide raises on a hidden element's Text; the MASTER happily returns it
        # (e.g. today's date for a hidden date). Gate on visibility here so both
        # scopes honor the documented "text is null while hidden".
        return {
            "footer": {
                "visible": footer_visible,
                "text": _safe(lambda: str(footer.Text), None) if footer_visible else None,
            },
            "slide_number": {
                "visible": _safe(lambda: is_true(hf.SlideNumber.Visible), False),
            },
            "date": {
                "visible": date_visible,
                "text": _safe(lambda: str(date.Text), None) if date_visible else None,
                "format": _safe(lambda: int(date.Format), None),
                "use_format": _safe(lambda: is_true(date.UseFormat), None),
            },
            "display_on_title_slide": _safe(lambda: is_true(hf.DisplayOnTitleSlide), None),
        }

    def set_footer(
        self,
        *,
        text: str | None = None,
        visible: bool | None = None,
        apply_to_all: bool | None = None,
    ) -> dict[str, Any]:
        """Set the footer text and/or visibility; return the resulting read.

        Passing `text` auto-shows the footer (unless `visible=False` is explicit) —
        a hidden footer's text doesn't render, so setting text implies showing it.
        Pass `visible=False` to hide the footer. At master scope the change is
        applied to every layout + existing slide too (`apply_to_all`, default on;
        see the module docstring) and the result carries `applied_to_slides`.
        A mutation: wrap in `deck.edit(...)`.
        """
        fan_out = self._fan_out(apply_to_all)
        show = visible if visible is not None else (True if text is not None else None)
        with _com.translate_com_errors():
            targets, slides = self._targets(fan_out, showing=show is True)
            for hf in targets:
                footer = hf.Footer
                if show is not None:
                    footer.Visible = _tri(show)
                if text is not None and show is not False:
                    footer.Text = str(text)
        return self._result(fan_out, slides)

    def set_slide_number(
        self, visible: bool, *, apply_to_all: bool | None = None
    ) -> dict[str, Any]:
        """Show or hide the auto slide-number placeholder; return the resulting read.

        At master scope, applied to every layout + existing slide too
        (`apply_to_all`, default on). A mutation: wrap in `deck.edit(...)`.
        """
        fan_out = self._fan_out(apply_to_all)
        with _com.translate_com_errors():
            targets, slides = self._targets(fan_out, showing=bool(visible))
            for hf in targets:
                hf.SlideNumber.Visible = _tri(visible)
        return self._result(fan_out, slides)

    def set_date(
        self,
        *,
        visible: bool | None = None,
        text: str | None = None,
        fmt: int | None = None,
        apply_to_all: bool | None = None,
    ) -> dict[str, Any]:
        """Set the date/time placeholder; return the resulting read.

        Pass `text` for a **fixed** date string (sets `UseFormat=msoFalse`), or
        `fmt` (a raw `PpDateTimeFormat` int) for an **auto-updating** date (sets
        `UseFormat=msoTrue`); they're mutually exclusive. Passing either auto-shows
        the element unless `visible=False` is explicit. At master scope, applied to
        every layout + existing slide too (`apply_to_all`, default on). A mutation:
        wrap in `deck.edit(...)`.
        """
        if text is not None and fmt is not None:
            raise ValueError("set_date() takes either text (fixed) or fmt (auto), not both")
        fan_out = self._fan_out(apply_to_all)
        given = text is not None or fmt is not None
        show = visible if visible is not None else (True if given else None)
        with _com.translate_com_errors():
            targets, slides = self._targets(fan_out, showing=show is True)
            for hf in targets:
                date = hf.DateAndTime
                if show is not None:
                    date.Visible = _tri(show)
                if show is False:
                    continue  # a hidden element rejects Text / UseFormat writes on a slide
                if text is not None:
                    date.UseFormat = _tri(False)
                    date.Text = str(text)
                if fmt is not None:
                    date.UseFormat = _tri(True)
                    date.Format = int(fmt)
        return self._result(fan_out, slides)
