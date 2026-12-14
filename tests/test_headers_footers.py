"""Headers / footers (v0.6.0 batch-2) — footer / slide-number / date.

The shared `HeadersFooters` wrapper at both scopes (slide override + master
default), with the batch2-spike footgun modeled in the fake: text/use_format read
back None while the element is hidden, and round-trip once shown.
"""

from __future__ import annotations

import json

import pytest
from click.testing import CliRunner

from pptlive._batch import BatchOpError, EditOp, ReadOp, _edit_core, _read_core
from pptlive.cli.main import main

# -- library: slide scope ---------------------------------------------------


def test_read_default_all_hidden(deck) -> None:  # type: ignore[no-untyped-def]
    hf = deck.slides[1].headers_footers.read()
    assert hf["footer"]["visible"] is False
    assert hf["footer"]["text"] is None  # guarded: not readable while hidden
    assert hf["slide_number"]["visible"] is False
    assert hf["date"]["visible"] is False
    assert hf["display_on_title_slide"] is None  # master-only -> None on a slide


def test_set_footer_auto_shows_and_text_reads_back(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        hf = deck.slides[1].headers_footers.set_footer(text="Confidential")
    assert hf["footer"]["visible"] is True
    assert hf["footer"]["text"] == "Confidential"


def test_set_footer_hide(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        deck.slides[1].headers_footers.set_footer(text="x")
        hf = deck.slides[1].headers_footers.set_footer(visible=False)
    assert hf["footer"]["visible"] is False
    assert hf["footer"]["text"] is None  # hidden again -> guarded


def test_set_slide_number(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        hf = deck.slides[1].headers_footers.set_slide_number(True)
    assert hf["slide_number"]["visible"] is True


def test_set_date_fixed_text(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        hf = deck.slides[1].headers_footers.set_date(text="June 2026")
    assert hf["date"]["visible"] is True
    assert hf["date"]["text"] == "June 2026"
    assert hf["date"]["use_format"] is False


def test_set_date_auto_format(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        hf = deck.slides[1].headers_footers.set_date(fmt=14)
    assert hf["date"]["visible"] is True
    assert hf["date"]["format"] == 14
    assert hf["date"]["use_format"] is True


def test_set_date_text_and_format_conflict(deck) -> None:  # type: ignore[no-untyped-def]
    with pytest.raises(ValueError, match="not both"):
        deck.slides[1].headers_footers.set_date(text="x", fmt=14)


# -- library: master scope --------------------------------------------------


def test_master_headers_footers_read_and_set(deck) -> None:  # type: ignore[no-untyped-def]
    hf = deck.master.headers_footers.read()
    assert hf["footer"]["visible"] is False
    assert hf["display_on_title_slide"] is True  # master scope exposes it
    with deck.edit("hf"):
        out = deck.master.headers_footers.set_footer(text="ACME Corp")
    assert out["footer"]["text"] == "ACME Corp"


# -- batch ops --------------------------------------------------------------


def test_batch_set_headers_footers_slide(deck, ppt) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        out = _edit_core(
            deck,
            EditOp.SET_HEADERS_FOOTERS,
            {"slide": 1, "footer_text": "Draft", "slide_number_visible": True},
        )
    assert out["scope"] == "slide"
    assert out["headers_footers"]["footer"]["text"] == "Draft"
    assert out["headers_footers"]["slide_number"]["visible"] is True
    read = _read_core(ppt, ReadOp.HEADERS_FOOTERS, {"slide": 1})
    assert read["scope"] == "slide"
    assert read["headers_footers"]["footer"]["text"] == "Draft"


def test_batch_set_headers_footers_master(deck, ppt) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        out = _edit_core(deck, EditOp.SET_HEADERS_FOOTERS, {"footer_text": "Master FT"})
    assert out["scope"] == "master"
    read = _read_core(ppt, ReadOp.HEADERS_FOOTERS, {})
    assert read["scope"] == "master"
    assert read["headers_footers"]["footer"]["text"] == "Master FT"


def test_batch_set_headers_footers_needs_a_field(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"), pytest.raises(BatchOpError, match="at least one"):
        _edit_core(deck, EditOp.SET_HEADERS_FOOTERS, {"slide": 1})


# -- CLI --------------------------------------------------------------------


def test_cli_slide_set_footer_and_read(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    runner = CliRunner()
    res = runner.invoke(main, ["--json", "slide", "set-footer", "--slide", "1", "--text", "Hi"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["headers_footers"]["footer"]["text"] == "Hi"
    read = runner.invoke(main, ["--json", "slide", "headers-footers", "1"])
    assert json.loads(read.output)["footer"]["text"] == "Hi"


def test_cli_slide_set_footer_no_args_usage_error(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    res = CliRunner().invoke(main, ["slide", "set-footer", "--slide", "1"])
    assert res.exit_code == 2  # click UsageError


def test_cli_master_set_footer(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    res = CliRunner().invoke(main, ["--json", "master", "set-footer", "--text", "Co"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["headers_footers"]["footer"]["text"] == "Co"


def test_cli_slide_number_toggle(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    res = CliRunner().invoke(main, ["--json", "slide", "slide-number", "--slide", "1", "--show"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["headers_footers"]["slide_number"]["visible"] is True


# -- master scope = "Apply to All" (the 2026-12-14 smoke-test round) --------


def test_master_set_fans_out_to_existing_slides(deck) -> None:  # type: ignore[no-untyped-def]
    # Regression: a master write reported success but no existing slide showed it.
    n = len(deck.slides)
    with deck.edit("hf"):
        out = deck.master.headers_footers.set_footer(text="ACME Corp")
        deck.master.headers_footers.set_slide_number(True)
    assert out["applied_to_slides"] == n
    for slide in deck.slides:
        hf = slide.headers_footers.read()
        assert hf["footer"] == {"visible": True, "text": "ACME Corp"}
        assert hf["slide_number"]["visible"] is True
    # Layouts too — they are what a slide added later inherits from.
    for layout in deck.com.SlideMaster.CustomLayouts:
        assert layout.HeadersFooters.Footer.Text == "ACME Corp"


def test_master_only_leaves_slides_alone(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        out = deck.master.headers_footers.set_footer(text="ACME", apply_to_all=False)
    assert out["applied_to_slides"] == 0
    assert out["footer"]["text"] == "ACME"
    assert deck.slides[1].headers_footers.read()["footer"]["visible"] is False


def test_master_fan_out_skips_title_slides_when_hidden_on_title(  # type: ignore[no-untyped-def]
    deck,
) -> None:
    deck.com.SlideMaster.HeadersFooters.DisplayOnTitleSlide = 0
    titles = [s.index for s in deck.slides if s.com.Layout == 1]
    assert titles  # the fixture deck opens with a title slide
    with deck.edit("hf"):
        out = deck.master.headers_footers.set_slide_number(True)
    assert out["applied_to_slides"] == len(deck.slides) - len(titles)
    assert deck.slides[titles[0]].headers_footers.read()["slide_number"]["visible"] is False
    # Hiding is never skipped.
    with deck.edit("hf"):
        out = deck.master.headers_footers.set_slide_number(False)
    assert out["applied_to_slides"] == len(deck.slides)


def test_apply_to_all_on_a_slide_is_a_value_error(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"), pytest.raises(ValueError, match="master-scope only"):
        deck.slides[1].headers_footers.set_footer(text="x", apply_to_all=True)
    assert deck.slides[1].headers_footers.read()["footer"]["visible"] is False


def test_master_read_nulls_text_while_hidden() -> None:
    # Live, the MASTER returns a hidden date's text (today's date) where a slide
    # raises; the read gates on visibility so both honor "null while hidden".
    from types import SimpleNamespace

    from pptlive._headersfooters import HeadersFooters

    hidden = SimpleNamespace(Visible=0, Text="12/14/2026", Format=1, UseFormat=-1)
    com_hf = SimpleNamespace(
        Footer=SimpleNamespace(Visible=0, Text="stale"),
        SlideNumber=SimpleNamespace(Visible=0),
        DateAndTime=hidden,
        DisplayOnTitleSlide=-1,
    )
    out = HeadersFooters(com_hf).read()
    assert out["date"]["visible"] is False and out["date"]["text"] is None
    assert out["footer"]["text"] is None
    hidden.Visible = -1
    assert HeadersFooters(com_hf).read()["date"]["text"] == "12/14/2026"


def test_batch_master_reports_applied_to_slides(deck, ppt) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"):
        out = _edit_core(
            deck,
            EditOp.SET_HEADERS_FOOTERS,
            {"footer_text": "Deck FT", "slide_number_visible": True},
        )
    assert out["scope"] == "master" and out["applied_to_slides"] == len(deck.slides)
    read = _read_core(ppt, ReadOp.HEADERS_FOOTERS, {"slide": 2})
    assert read["headers_footers"]["footer"] == {"visible": True, "text": "Deck FT"}
    with deck.edit("hf"):
        out = _edit_core(
            deck, EditOp.SET_HEADERS_FOOTERS, {"footer_visible": False, "apply_to_all": False}
        )
    assert out["applied_to_slides"] == 0
    assert _read_core(ppt, ReadOp.HEADERS_FOOTERS, {"slide": 2})["headers_footers"]["footer"][
        "visible"
    ]


def test_batch_apply_to_all_with_slide_is_rejected(deck) -> None:  # type: ignore[no-untyped-def]
    with deck.edit("hf"), pytest.raises(ValueError, match="deck-wide only"):
        _edit_core(
            deck,
            EditOp.SET_HEADERS_FOOTERS,
            {"slide": 1, "footer_text": "x", "apply_to_all": True},
        )


def test_cli_master_set_footer_apply_and_master_only(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    res = CliRunner().invoke(main, ["master", "set-footer", "--text", "Co"])
    out = json.loads(res.output)
    assert res.exit_code == 0 and out["applied_to_slides"] > 0
    assert "applied_to_slides" not in out["headers_footers"]
    res = CliRunner().invoke(main, ["master", "slide-number", "--hide", "--master-only"])
    assert json.loads(res.output)["applied_to_slides"] == 0
