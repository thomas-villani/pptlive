"""Pin the COM semantics behind the 2026-12-14 Claude Desktop smoke-test report.

The report (`pptlive-issues.md`, driven through the MCP tools) lists four groups
of issues. Each hinges on live-PowerPoint behavior the fake COM can't answer:

  A — a failed chart `shape_add` leaves an orphan chart + an open data grid
  A1  After a bare `AddChart2` (no data write), is the chart data grid left OPEN?
      (Probe: a SECOND chart's `ChartData.Activate()` raises "already open" if so.)
  A2  Does `ChartData.Activate()` + `Workbook.Close()` on the first chart release it?
  A3  Does deleting the orphan release it?
  A4  Through the library: bad `series` -> is a chart left behind?

  B — master-scope headers/footers don't show on existing slides
  B1  Set master Footer/SlideNumber visible: do EXISTING slides read visible?
  B2  Does a slide added AFTERWARDS inherit it?
  B3  Does a per-slide loop make them all visible (the "Apply to All" route)?
  B4  Master `DateAndTime.Text` while hidden — readable (the null-when-hidden drift)?

  C — deck `Name` changes mid-session
  C1  Does an unsaved deck's `Name` change after the title slide gets a title?
      Does `FullName`? (Decides whether `doc=` matching needs a stabler key.)

  D — `set_text_frame(word_wrap=False)` side effects
  D1  On an autoshape and a textbox: does writing WordWrap change AutoSize?

  E — the `-2147483648` sentinel in fill/line reads
  E1  Which shape kinds report it, and for which properties?

Net-zero: works in its OWN scratch presentation (never the user's deck), closed
without saving at the end. Run with
    uv run python scripts/desktop_smoke_spike.py
"""

from __future__ import annotations

import json
import sys
from typing import Any

import pptlive as pl

XL_COLUMN_CLUSTERED = 51


def _try(fn: Any) -> Any:
    try:
        return fn()
    except Exception as exc:  # noqa: BLE001 - a probe reports, never raises
        return f"RAISED {type(exc).__name__}: {str(exc)[:160]}"


def probe_chart(deck: Any, out: dict[str, Any]) -> None:
    slide = deck.slides.add(layout="blank")
    shapes = slide.com.Shapes
    c1 = shapes.AddChart2(-1, XL_COLUMN_CLUSTERED, 20, 20, 300, 200)
    c2 = shapes.AddChart2(-1, XL_COLUMN_CLUSTERED, 340, 20, 300, 200)
    out["A1_second_chart_activate_after_bare_add"] = _try(
        lambda: (c2.Chart.ChartData.Activate(), "ok")[1]
    )
    out["A1_second_workbook_close"] = _try(lambda: (c2.Chart.ChartData.Workbook.Close(), "ok")[1])
    out["A2_first_activate_then_close"] = _try(
        lambda: (c1.Chart.ChartData.Activate(), c1.Chart.ChartData.Workbook.Close(), "ok")[2]
    )
    # Leave chart 1's grid deliberately OPEN, then try chart 2.
    out["A3_open_first"] = _try(lambda: (c1.Chart.ChartData.Activate(), "ok")[1])
    out["A3_second_while_first_open"] = _try(lambda: (c2.Chart.ChartData.Activate(), "ok")[1])
    c1.Delete()
    out["A3_second_after_first_deleted"] = _try(
        lambda: (c2.Chart.ChartData.Activate(), c2.Chart.ChartData.Workbook.Close(), "ok")[2]
    )
    c2.Delete()

    # A4: the library path with the wrong (list-of-objects) series form.
    before = int(shapes.Count)
    cats = ["1950s", "1960s"]
    out["A4_library_bad_series"] = _try(
        lambda: (
            slide.shapes.add_chart(
                "column",
                cats,
                [{"name": "Avg BPM", "values": [170, 130]}],  # type: ignore[list-item]
            ).anchor_id
        )
    )
    out["A4_shapes_left_behind"] = int(shapes.Count) - before
    out["A4_valid_add_after_failure"] = _try(
        lambda: slide.shapes.add_chart("column", cats, {"Avg BPM": [170, 130]}).anchor_id
    )
    out["A4_shapes_total_now"] = int(shapes.Count) - before


def _hf(com_obj: Any) -> dict[str, Any]:
    hf = com_obj.HeadersFooters
    return {
        "footer": _try(lambda: int(hf.Footer.Visible)),
        "footer_text": _try(lambda: str(hf.Footer.Text)),
        "num": _try(lambda: int(hf.SlideNumber.Visible)),
        "date": _try(lambda: int(hf.DateAndTime.Visible)),
        "date_text": _try(lambda: str(hf.DateAndTime.Text)),
    }


def probe_headers_footers(deck: Any, out: dict[str, Any]) -> None:
    s_title = deck.slides.add(layout="title")
    s_body = deck.slides.add(layout="title_and_content")
    master = deck.com.SlideMaster
    out["B0_master_before"] = _hf(master)
    out["B0_slide_before"] = _hf(s_body.com)
    mhf = master.HeadersFooters
    mhf.Footer.Visible = -1
    mhf.Footer.Text = "spike footer"
    mhf.SlideNumber.Visible = -1
    out["B1_master_after"] = _hf(master)
    out["B4_master_date_text_while_hidden"] = _try(lambda: str(mhf.DateAndTime.Text))
    out["B1_existing_body_slide"] = _hf(s_body.com)
    out["B1_existing_title_slide"] = _hf(s_title.com)
    out["B1_layout_of_body_slide"] = _hf(s_body.com.CustomLayout)
    s_new = deck.slides.add(layout="title_and_content")
    out["B2_slide_added_after"] = _hf(s_new.com)
    for s in (s_title, s_body, s_new):
        hf = s.com.HeadersFooters
        hf.Footer.Visible = -1
        hf.Footer.Text = "spike footer"
        hf.SlideNumber.Visible = -1
    out["B3_after_loop_body"] = _hf(s_body.com)
    out["B3_after_loop_title"] = _hf(s_title.com)
    out["B3_display_on_title_slide"] = _try(lambda: int(mhf.DisplayOnTitleSlide))
    out["B3_footer_placeholder_shapes_on_body"] = [
        str(sh.Name) for sh in s_body.com.Shapes if int(sh.Type) == 14
    ]


def probe_name(deck: Any, out: dict[str, Any]) -> None:
    out["C1_name_before"] = (str(deck.com.Name), str(deck.com.FullName))
    s = deck.slides.add(layout="title", index=1)
    s.com.Shapes.Title.TextFrame.TextRange.Text = "Rock and Roll"
    out["C1_name_after_title"] = (str(deck.com.Name), str(deck.com.FullName))
    out["C1_window_caption"] = _try(lambda: str(deck.com.Windows(1).Caption))
    out["C1_library_name_path"] = (deck.name, deck.path)


def probe_wrap(deck: Any, out: dict[str, Any]) -> None:
    slide = deck.slides.add(layout="blank")
    for label, sh in (
        ("autoshape", slide.com.Shapes.AddShape(1, 20, 20, 200, 80)),
        ("textbox", slide.com.Shapes.AddTextbox(1, 20, 150, 200, 40)),
    ):
        tf = sh.TextFrame
        tf.TextRange.Text = "some words that are here"
        before = (int(tf.AutoSize), int(tf.WordWrap), round(float(sh.Width), 1))
        tf.WordWrap = 0
        after = (int(tf.AutoSize), int(tf.WordWrap), round(float(sh.Width), 1))
        out[f"D1_{label}_autosize_wrap_width"] = {"before": before, "after": after}


def probe_sentinel(deck: Any, out: dict[str, Any]) -> None:
    slide = deck.slides.add(layout="title_and_content")
    slide.com.Shapes.AddShape(1, 20, 300, 100, 60)
    chart = slide.com.Shapes.AddChart2(-1, XL_COLUMN_CLUSTERED, 400, 300, 200, 150)
    _try(lambda: (chart.Chart.ChartData.Activate(), chart.Chart.ChartData.Workbook.Close()))
    rows = {}
    for sh in slide.com.Shapes:
        rows[str(sh.Name)] = {
            "fill.Type": _try(lambda sh=sh: int(sh.Fill.Type)),
            "fill.Visible": _try(lambda sh=sh: int(sh.Fill.Visible)),
            "fill.Transparency": _try(lambda sh=sh: float(sh.Fill.Transparency)),
            "fill.RGB": _try(lambda sh=sh: int(sh.Fill.ForeColor.RGB)),
            "line.Visible": _try(lambda sh=sh: int(sh.Line.Visible)),
            "line.Weight": _try(lambda sh=sh: float(sh.Line.Weight)),
            "line.Transparency": _try(lambda sh=sh: float(sh.Line.Transparency)),
            "line.RGB": _try(lambda sh=sh: int(sh.Line.ForeColor.RGB)),
            "line.DashStyle": _try(lambda sh=sh: int(sh.Line.DashStyle)),
        }
    out["E1"] = rows


def main() -> None:
    out: dict[str, Any] = {}
    with pl.connect() as ppt:
        com_pres = ppt.com.Presentations.Add()
        try:
            deck = next(d for d in ppt.presentations if d.com.Name == com_pres.Name)
            probes = (probe_name, probe_chart, probe_headers_footers, probe_wrap, probe_sentinel)
            wanted = set(sys.argv[1:])
            for probe in probes:
                if wanted and probe.__name__.removeprefix("probe_") not in wanted:
                    continue
                try:
                    probe(deck, out)
                except Exception as exc:  # noqa: BLE001
                    out[f"{probe.__name__}_CRASHED"] = f"{type(exc).__name__}: {exc}"
        finally:
            for step in (lambda: setattr(com_pres, "Saved", -1), com_pres.Close):
                try:
                    step()
                except Exception:  # noqa: BLE001 - best-effort teardown
                    pass
    print(json.dumps(out, indent=2, default=str))


if __name__ == "__main__":
    main()
