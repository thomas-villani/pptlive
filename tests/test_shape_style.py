"""Shape fill / line read hygiene — values that must never leak into a listing."""

from __future__ import annotations

# -- the "mixed / undefined" sentinel never leaks into a read (2026-12-14 round)


def test_fill_line_reads_map_the_unset_sentinel_to_none() -> None:
    # Live values off a default title placeholder (desktop_smoke_spike.py E1).
    from types import SimpleNamespace

    from pptlive._shapes import _fill_to_dict, _line_to_dict

    unset = -2147483648.0
    placeholder = SimpleNamespace(
        Fill=SimpleNamespace(
            Type=-2, Visible=0, Transparency=1.0, ForeColor=SimpleNamespace(RGB=0xFFFFFF)
        ),
        Line=SimpleNamespace(
            Visible=0,
            Weight=unset,
            Transparency=unset,
            DashStyle=-2,
            ForeColor=SimpleNamespace(RGB=0xFFFFFF),
            BeginArrowheadStyle=1,
            EndArrowheadStyle=1,
        ),
    )
    line = _line_to_dict(placeholder)
    assert line is not None
    assert line["weight"] is None and line["transparency"] is None
    assert line["visible"] is False and line["color"] is None  # hidden -> no fake color
    fill = _fill_to_dict(placeholder)
    assert fill is not None and fill["visible"] is False and fill["color"] is None

    content = SimpleNamespace(
        Fill=SimpleNamespace(
            Type=-2, Visible=-1, Transparency=unset, ForeColor=SimpleNamespace(RGB=0)
        )
    )
    fill = _fill_to_dict(content)
    assert fill is not None and fill["transparency"] is None
    assert fill["type"] == "mixed" and fill["color"] is None  # not a fake #000000

    real = SimpleNamespace(
        Line=SimpleNamespace(
            Visible=-1,
            Weight=1.5,
            Transparency=0.0,
            DashStyle=1,
            ForeColor=SimpleNamespace(RGB=0x0000FF),
            BeginArrowheadStyle=1,
            EndArrowheadStyle=1,
        )
    )
    line = _line_to_dict(real)
    assert line is not None
    assert (line["weight"], line["transparency"], line["color"]) == (1.5, 0.0, "#FF0000")
