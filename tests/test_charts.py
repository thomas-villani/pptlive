"""Charts (v0.7): add_chart, the has_chart gate, and the Chart wrapper.

Against the fake, a chart shape carries a `_FakeChart` whose embedded workbook is
a {(row,col): value} dict; `SetSourceData(string)` records the plotted range and
`SeriesCollection` parses it back — so the real write sequence (ClearContents →
Cells writes → SetSourceData) round-trips, and shrink/grow re-writes leave no
stale data, exactly as the live spike found.
"""

from __future__ import annotations

import json

import pytest
from click.testing import CliRunner

from pptlive.cli.main import main
from pptlive.constants import parse_color
from pptlive.exceptions import AnchorNotFoundError


def _json(result):  # type: ignore[no-untyped-def]
    return json.loads(result.output)


# -- add_chart + gate (wrapper) ---------------------------------------------


def test_add_chart_appends_and_has_chart(deck) -> None:  # type: ignore[no-untyped-def]
    shapes = deck.slides[3].shapes
    before = len(shapes)
    ch = shapes.add_chart("column")
    assert len(shapes) == before + 1
    assert ch.index == before + 1  # top of z-order
    assert ch.shape_type == "chart"
    assert ch.has_chart is True


def test_add_chart_default_data(deck) -> None:  # type: ignore[no-untyped-def]
    # No categories/series -> PowerPoint's default placeholder data (3 series x 4).
    info = deck.slides[3].shapes.add_chart("bar").chart.read()
    assert info["chart_type"] == "bar_clustered"
    assert len(info["series"]) == 3
    assert info["categories"] == ["Category 1", "Category 2", "Category 3", "Category 4"]


def test_add_chart_with_data(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart(
        "line", ["Q1", "Q2", "Q3"], {"Revenue": [10, 20, 30], "Profit": [3, 6, 9]}
    )
    info = ch.chart.read()
    assert info["chart_type"] == "line"
    assert info["categories"] == ["Q1", "Q2", "Q3"]
    assert [s["name"] for s in info["series"]] == ["Revenue", "Profit"]
    assert info["series"][0]["values"] == [10.0, 20.0, 30.0]


def test_add_chart_unknown_type_raises(deck) -> None:  # type: ignore[no-untyped-def]
    with pytest.raises(ValueError, match="unknown chart type"):
        deck.slides[3].shapes.add_chart("piechart")


def test_add_chart_categories_without_series_raises(deck) -> None:  # type: ignore[no-untyped-def]
    with pytest.raises(ValueError, match="both categories and series"):
        deck.slides[3].shapes.add_chart("pie", ["A", "B"])


def test_has_chart_false_for_plain_shape(deck) -> None:  # type: ignore[no-untyped-def]
    assert deck.slides[2].shapes[3].has_chart is False  # the picture


def test_chart_on_non_chart_shape_raises(deck) -> None:  # type: ignore[no-untyped-def]
    with pytest.raises(AnchorNotFoundError):
        deck.slides[2].shapes[3].chart


def test_shape_listing_emits_has_chart(deck) -> None:  # type: ignore[no-untyped-def]
    deck.slides[3].shapes.add_chart("column")
    rows = deck.slides[3].shapes.list()
    assert rows[-1]["has_chart"] is True
    assert rows[0]["has_chart"] is False


# -- Chart wrapper: set_type / set_data -------------------------------------


def test_set_type_round_trips(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    ch.set_type("pie")
    assert ch.chart_type == "pie"


def test_set_data_shrink_then_grow(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    # shrink to 1 series x 2 categories
    ch.set_data(["A", "B"], {"Only": [7, 8]})
    info = ch.read()
    assert info["categories"] == ["A", "B"]
    assert [s["name"] for s in info["series"]] == ["Only"]
    assert info["series"][0]["values"] == [7.0, 8.0]
    # grow to 3 series x 4 categories -> no stale data from the shrink
    ch.set_data(
        ["Jan", "Feb", "Mar", "Apr"],
        {"N": [1, 2, 3, 4], "S": [5, 6, 7, 8], "E": [9, 10, 11, 12]},
    )
    info = ch.read()
    assert info["categories"] == ["Jan", "Feb", "Mar", "Apr"]
    assert [s["name"] for s in info["series"]] == ["N", "S", "E"]
    assert info["series"][2]["values"] == [9.0, 10.0, 11.0, 12.0]


def test_set_data_accepts_pair_sequence(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    ch.set_data(["A", "B"], [("X", [1, 2]), ("Y", [3, 4])])
    assert [s["name"] for s in ch.read()["series"]] == ["X", "Y"]


def test_set_data_length_mismatch_raises(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    with pytest.raises(ValueError, match="values but there are"):
        ch.set_data(["A", "B", "C"], {"Bad": [1, 2]})


def test_set_data_empty_raises(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    with pytest.raises(ValueError, match="at least one category"):
        ch.set_data([], {"X": []})


def test_set_data_non_numeric_value_names_series(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    # A non-numeric value points at the offending series + value, not a bare
    # "could not convert string to float" message.
    with pytest.raises(ValueError, match="series 'Revenue' value 'oops' is not a number"):
        ch.set_data(["A", "B"], {"Revenue": [1, "oops"]})


def test_set_data_references_worksheet_by_actual_name(deck) -> None:  # type: ignore[no-untyped-def]
    # Regression: the plotted-range reference must use the embedded sheet's real
    # `.Name`, not a hardcoded "Sheet1" — that name is localized on non-English
    # Office ("Feuil1"/"Tabelle1"/"Hoja1"), where "Sheet1!" would point at nothing.
    shape = deck.slides[3].shapes.add_chart("column")
    shape.com._chart._ws.Name = "Hoja1"
    shape.chart.set_data(["A", "B"], {"Only": [7, 8]})
    assert shape.com._chart._last_source.startswith("'Hoja1'!")
    # And the write still round-trips against the (renamed) sheet.
    assert shape.chart.read()["categories"] == ["A", "B"]


def test_set_data_retries_silent_commit_race(deck, monkeypatch) -> None:  # type: ignore[no-untyped-def]
    # Regression: the embedded-Excel commit can SILENTLY race — the write no-ops
    # (SetSourceData binds an empty range) with no COM exception, leaving the chart
    # blank. Observed live as a ~50% flake (a first-chance RPC_S_CALL_FAILED during
    # the workbook teardown). set_data reads the data back and, if it didn't land,
    # raises a retryable busy so retry_on_busy re-runs the idempotent write. Here we
    # make the FIRST SetSourceData drop the commit, then succeed — set_data must
    # recover, not leave an empty chart.
    shape = deck.slides[3].shapes.add_chart("column", ["seed"], {"S": [1.0]})
    fake_chart = shape.com._chart
    real_set_source = fake_chart.SetSourceData
    calls = {"n": 0}

    def flaky_set_source(source: str) -> None:
        calls["n"] += 1
        if calls["n"] == 1:
            fake_chart._nrows, fake_chart._ncols = 1, 1  # empty range == lost commit
        else:
            real_set_source(source)

    monkeypatch.setattr(fake_chart, "SetSourceData", flaky_set_source)

    shape.chart.set_data(["A", "B", "C"], {"Only": [1.0, 2.0, 3.0]})  # must not raise / no-op
    info = shape.chart.read()
    assert info["categories"] == ["A", "B", "C"]
    assert info["series"][0]["name"] == "Only"
    assert calls["n"] >= 2  # the raced first write was detected and retried


def test_set_data_formats_category_column_as_text(deck) -> None:  # type: ignore[no-untyped-def]
    # Numeric-looking category labels must stay text, else Excel coerces "2026" to
    # a number that reads back as "2026.0". set_data forces the category column
    # (column A, rows 2..n) to the Text NumberFormat ("@"); value cells stay General.
    shape = deck.slides[3].shapes.add_chart("column")
    shape.chart.set_data(["2026", "2027", "2028"], {"Revenue": [1, 2, 3]})
    ws = shape.com._chart._ws
    assert ws._formats[(2, 1)] == "@"  # first category cell
    assert ws._formats[(4, 1)] == "@"  # last category cell
    assert ws._formats.get((2, 2), "General") != "@"  # a value cell is untouched
    # And the labels round-trip as the strings we gave (no float coercion).
    assert shape.chart.read()["categories"] == ["2026", "2027", "2028"]


def test_set_data_closes_workbook(deck) -> None:  # type: ignore[no-untyped-def]
    # Politeness/cleanup: the embedded workbook is Close()d after a write.
    shape = deck.slides[3].shapes.add_chart("column")
    shape.chart.set_data(["A"], {"X": [1]})
    assert shape.com._chart._wb.closed is True


# -- CLI --------------------------------------------------------------------


def test_cli_shape_add_chart(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    result = CliRunner().invoke(
        main,
        [
            "shape",
            "add",
            "--slide",
            "3",
            "--kind",
            "chart",
            "--chart-type",
            "line",
            "--categories",
            "Q1,Q2,Q3",
            "--series",
            '{"Revenue":[10,20,30]}',
        ],
    )
    assert result.exit_code == 0, result.output
    payload = _json(result)
    assert payload["type"] == "chart"
    assert payload["has_chart"] is True


def test_cli_chart_read(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    add = CliRunner().invoke(
        main,
        [
            "shape",
            "add",
            "--slide",
            "3",
            "--kind",
            "chart",
            "--chart-type",
            "pie",
            "--categories",
            "A,B",
            "--series",
            '{"S":[1,2]}',
        ],
    )
    n = int(_json(add)["anchor_id"].split(":")[2])
    result = CliRunner().invoke(main, ["chart", "read", "--slide", "3", "--shape", str(n)])
    assert result.exit_code == 0
    info = _json(result)
    assert info["chart_type"] == "pie"
    assert info["categories"] == ["A", "B"]
    assert info["series"][0]["values"] == [1.0, 2.0]


def test_cli_chart_set_type(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    add = CliRunner().invoke(main, ["shape", "add", "--slide", "3", "--kind", "chart"])
    n = int(_json(add)["anchor_id"].split(":")[2])
    result = CliRunner().invoke(
        main, ["chart", "set-type", "--slide", "3", "--shape", str(n), "--chart-type", "bar"]
    )
    assert result.exit_code == 0
    assert _json(result)["chart_type"] == "bar_clustered"


def test_cli_chart_set_data(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    add = CliRunner().invoke(main, ["shape", "add", "--slide", "3", "--kind", "chart"])
    n = int(_json(add)["anchor_id"].split(":")[2])
    result = CliRunner().invoke(
        main,
        [
            "chart",
            "set-data",
            "--slide",
            "3",
            "--shape",
            str(n),
            "--categories",
            '["X","Y"]',
            "--series",
            '[["A",[1,2]],["B",[3,4]]]',
        ],
    )
    assert result.exit_code == 0
    info = _json(result)
    assert info["categories"] == ["X", "Y"]
    assert [s["name"] for s in info["series"]] == ["A", "B"]


def test_cli_chart_read_non_chart_exit_2(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    # slide 2 shape 3 is a picture, not a chart.
    result = CliRunner().invoke(main, ["chart", "read", "--slide", "2", "--shape", "3"])
    assert result.exit_code == 2


def test_cli_shape_add_chart_one_of_data_opts_errors(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    result = CliRunner().invoke(
        main, ["shape", "add", "--slide", "3", "--kind", "chart", "--categories", "A,B"]
    )
    assert result.exit_code != 0
    assert "both --categories and --series" in result.output


# -- recolor_text (PPTLIVE-009) ---------------------------------------------


def test_chart_recolor_text_recolors_shown_elements(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column", ["Q1", "Q2"], {"R": [1, 2], "P": [3, 4]})
    info = ch.chart.recolor_text("#FFFFFF")
    assert info["ok"] is True
    assert info["color"] == "#FFFFFF"
    # The legend shows by default; the title and data labels don't, so they're
    # left untouched (recolor never adds chrome the deck didn't show).
    assert info["recolored"] == ["chart_area", "legend", "category_axis", "value_axis"]
    assert info["series_data_labels"] == 0
    white = parse_color("#FFFFFF")
    fake = ch.com.Chart
    assert int(fake.Legend.Font.Color) == white
    assert int(fake.ChartArea.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB) == white
    assert int(fake._axis_fonts[1].Color) == white
    assert int(fake._axis_fonts[2].Color) == white


def test_chart_recolor_text_includes_title_when_shown(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column", ["Q1"], {"R": [1]})
    ch.com.Chart.HasTitle = True
    info = ch.chart.recolor_text("#102030")
    assert "title" in info["recolored"]
    assert int(ch.com.Chart.ChartTitle.Font.Color) == parse_color("#102030")


def test_chart_recolor_text_counts_data_labels_when_shown(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column", ["Q1", "Q2"], {"R": [1, 2], "P": [3, 4]})
    ch.com.Chart._series_labels_on = True  # both series now show data labels
    info = ch.chart.recolor_text("#00FF00")
    assert info["series_data_labels"] == 2
    assert "data_labels" in info["recolored"]
    assert int(ch.com.Chart._label_fonts[1].Color) == parse_color("#00FF00")


def test_chart_recolor_text_skips_absent_axes(deck) -> None:  # type: ignore[no-untyped-def]
    # A pie chart has no axes: Axes() raises, and recolor skips them silently.
    ch = deck.slides[3].shapes.add_chart("pie", ["A", "B"], {"S": [1, 2]})
    ch.com.Chart._axes_present = False
    info = ch.chart.recolor_text("#FFFFFF")
    assert "chart_area" in info["recolored"]
    assert "category_axis" not in info["recolored"]
    assert "value_axis" not in info["recolored"]


def test_chart_recolor_text_bad_color_raises(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column", ["Q1"], {"R": [1]})
    with pytest.raises(ValueError):
        ch.chart.recolor_text("not-a-color")


def test_cli_chart_recolor_text(fake_powerpoint) -> None:  # type: ignore[no-untyped-def]
    add = CliRunner().invoke(main, ["shape", "add", "--slide", "3", "--kind", "chart"])
    n = int(_json(add)["anchor_id"].split(":")[2])
    result = CliRunner().invoke(
        main,
        ["chart", "recolor-text", "--slide", "3", "--shape", str(n), "--color", "#FFFFFF"],
    )
    assert result.exit_code == 0
    info = _json(result)
    assert info["color"] == "#FFFFFF"
    assert "chart_area" in info["recolored"]


# -- the 2026-12-14 smoke-test round: a failed chart add must not leave an orphan


def test_add_chart_bad_series_creates_nothing(deck) -> None:  # type: ignore[no-untyped-def]
    # Regression: data was validated only inside set_data, i.e. AFTER AddChart2 —
    # so a malformed request raised but left a default-data chart behind.
    shapes = deck.slides[3].shapes
    before = len(shapes)
    with pytest.raises(ValueError, match="not a number"):
        shapes.add_chart("column", ["A", "B"], {"Revenue": [1, "oops"]})
    with pytest.raises(ValueError, match="values but there are"):
        shapes.add_chart("column", ["A", "B"], {"Revenue": [1]})
    with pytest.raises(ValueError, match=r"series must be \{name: \[values\]\}"):
        shapes.add_chart("column", ["A", "B"], ["Revenue", "Cost"])
    assert len(shapes) == before


def test_add_chart_accepts_list_of_series_objects(deck) -> None:  # type: ignore[no-untyped-def]
    # The shape Chart.read() returns (and the one an agent reaches for first).
    ch = deck.slides[3].shapes.add_chart(
        "column", ["1950s", "1960s"], [{"name": "Avg BPM", "values": [170, 130]}]
    )
    info = ch.chart.read()
    assert info["categories"] == ["1950s", "1960s"]
    assert info["series"] == [{"name": "Avg BPM", "values": [170.0, 130.0]}]
    # ...so a read round-trips straight back into a write.
    ch.chart.set_data(info["categories"], info["series"])
    assert ch.chart.read()["series"] == info["series"]


def test_series_object_missing_key_names_the_shape(deck) -> None:  # type: ignore[no-untyped-def]
    ch = deck.slides[3].shapes.add_chart("column").chart
    with pytest.raises(ValueError, match="needs both 'name' and 'values'"):
        ch.set_data(["A"], [{"name": "X"}])
    with pytest.raises(ValueError, match="values must be a list of numbers"):
        ch.set_data(["A"], {"X": "12"})


def test_add_chart_com_failure_discards_the_half_built_chart(  # type: ignore[no-untyped-def]
    deck, monkeypatch
) -> None:
    # A data write that fails AFTER creation (a COM failure — bad input is refused
    # earlier) must not leave the chart behind holding an open data grid.
    from pptlive._charts import Chart
    from pptlive.exceptions import PptliveError

    def boom(self, categories, series):  # type: ignore[no-untyped-def]
        raise PptliveError("embedded Excel went away")

    monkeypatch.setattr(Chart, "set_data", boom)
    shapes = deck.slides[3].shapes
    before = len(shapes)
    with pytest.raises(PptliveError, match="went away"):
        shapes.add_chart("column", ["A"], {"X": [1]})
    assert len(shapes) == before
