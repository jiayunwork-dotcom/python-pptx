# pyright: reportPrivateUsage=false

"""Integration tests for ``Chart.replace_data()`` with a shared workbook.

The shared-workbook scenario is built from the repository acceptance fixture
``features/steps/test_files/shp-access-chart.pptx``: its first slide carries a
bar chart backed by ``ppt/embeddings/Microsoft_Excel_Sheet1.xlsx`` and its
second slide carries a table. A second chart is added to the second slide and
its ``c:externalData`` relationship is repointed at the same
``EmbeddedXlsxPart`` as the first chart, reproducing the situation where two
chart parts share one embedded Excel workbook.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from types import SimpleNamespace
from xml.etree import ElementTree as ET

import pytest

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

REPO_ROOT = Path(__file__).resolve().parents[2]
FIXTURE_PATH = REPO_ROOT / "features" / "steps" / "test_files" / "shp-access-chart.pptx"

# Cached series values of the chart shipped in shp-access-chart.pptx.
FIXTURE_CHART_VALUES = (
    (4.3, 2.5, 3.5, 4.5),
    (2.4, 4.4, 1.8, 2.8),
    (2.0, 2.0, 3.0, 5.0),
)

CORRECTED_CATEGORIES = ("Q1", "Q2", "Q3", "Q4")
CORRECTED_SERIES = (
    ("Corrected A", (11.0, 22.0, 33.0, 44.0)),
    ("Corrected B", (55.0, 66.0, 77.0, 88.0)),
    ("Corrected C", (99.0, 88.0, 77.0, 66.0)),
)
CORRECTED_VALUES = tuple(tuple(values) for _, values in CORRECTED_SERIES)

SECOND_CATEGORIES = ("Jan", "Feb", "Mar", "Apr")
SECOND_SERIES = (
    ("Second Edit 1", (101.0, 102.0, 103.0, 104.0)),
    ("Second Edit 2", (201.0, 202.0, 203.0, 204.0)),
)
SECOND_VALUES = tuple(tuple(values) for _, values in SECOND_SERIES)

SECOND_CHART_INITIAL = (
    ("Newcomer 1", (1.0, 2.0, 3.0, 4.0)),
    ("Newcomer 2", (5.0, 6.0, 7.0, 8.0)),
    ("Newcomer 3", (9.0, 10.0, 11.0, 12.0)),
)
SECOND_CHART_INITIAL_VALUES = tuple(tuple(values) for _, values in SECOND_CHART_INITIAL)

_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _all_charts(prs):
    """Return every chart shape in *prs*, in slide and shape order."""
    return [
        shape.chart
        for slide in prs.slides
        for shape in slide.shapes
        if getattr(shape, "has_chart", False)
    ]


def _series_values(chart):
    """Live series values read from the chart XML through an existing chart."""
    return tuple(tuple(float(value) for value in series.values) for series in chart.series)


def _workbook_blob(chart):
    xlsx_part = chart._workbook.xlsx_part
    assert xlsx_part is not None
    return xlsx_part.blob


def _xlsx_numeric_cells(blob):
    """Return ``{cell_ref: float}`` for numeric cells in the first worksheet."""
    with zipfile.ZipFile(io.BytesIO(blob)) as zf:
        sheet_name = next(name for name in zf.namelist() if name.startswith("xl/worksheets/sheet"))
        root = ET.fromstring(zf.read(sheet_name))
    cells = {}
    for cell in root.findall(f".//{{{_XLSX_NS}}}c"):
        value_elm = cell.find(f"{{{_XLSX_NS}}}v")
        if value_elm is None or cell.get("t") == "s":
            continue
        cells[cell.get("r")] = float(value_elm.text)
    return cells


def _chart_data(categories, series):
    chart_data = CategoryChartData()
    chart_data.categories = list(categories)
    for name, values in series:
        chart_data.add_series(name, tuple(values))
    return chart_data


class _SaveOnGetXlsxBlob(CategoryChartData):
    """A CategoryChartData subclass whose ``xlsx_blob`` getter saves *prs*."""

    def __init__(self, prs, save_path):
        super().__init__()
        self._prs = prs
        self._save_path = save_path

    @property
    def xlsx_blob(self):
        self._prs.save(self._save_path)
        return super().xlsx_blob


class _RaisingXlsxBlob(CategoryChartData):
    """A CategoryChartData subclass whose ``xlsx_blob`` getter raises."""

    error = RuntimeError("synthetic getter failure")

    @property
    def xlsx_blob(self):
        raise self.error


@pytest.fixture
def shared_workbook_prs(tmp_path):
    """Open the fixture and add a second chart sharing chart 1's workbook.

    Returns a SimpleNamespace with the live presentation, the two charts and
    snapshots of the pre-replacement state of the shared workbook.
    """
    prs = Presentation(str(FIXTURE_PATH))
    chart_a = _all_charts(prs)[0]
    assert _series_values(chart_a) == FIXTURE_CHART_VALUES

    chart_b = (
        prs.slides[1]
        .shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(0.4),
            Inches(0.4),
            Inches(7.0),
            Inches(4.2),
            _chart_data(("C1", "C2", "C3", "C4"), SECOND_CHART_INITIAL),
        )
        .chart
    )

    shared_part = chart_a._workbook.xlsx_part
    assert shared_part is not None
    # Both chart parts now relate to the very same EmbeddedXlsxPart instance.
    chart_b._workbook.xlsx_part = shared_part
    assert chart_a._workbook.xlsx_part is chart_b._workbook.xlsx_part

    return SimpleNamespace(
        prs=prs,
        chart_a=chart_a,
        chart_b=chart_b,
        shared_part=shared_part,
        old_shared_blob=shared_part.blob,
        old_b_values=_series_values(chart_b),
        tmp_path=tmp_path,
    )


class DescribeReplaceDataWithSharedWorkbook:
    """Behavior of Chart.replace_data() when chart parts share an XLSX part."""

    def it_corrects_only_the_edited_chart_and_splits_its_workbook(
        self, shared_workbook_prs, tmp_path
    ):
        scenario = shared_workbook_prs
        chart_a, chart_b = scenario.chart_a, scenario.chart_b
        old_blob = scenario.old_shared_blob

        new_data = _chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES)
        new_blob = new_data.xlsx_blob

        assert chart_a.replace_data(new_data) is None

        # The caller's already-held chart object reflects the correction.
        assert _series_values(chart_a) == CORRECTED_VALUES
        assert tuple(series.name for series in chart_a.series) == tuple(
            name for name, _ in CORRECTED_SERIES
        )
        # The other chart keeps its pre-correction XML values ...
        assert _series_values(chart_b) == scenario.old_b_values
        # ... and still references the unchanged shared workbook bytes.
        assert _workbook_blob(chart_b) == old_blob
        assert scenario.shared_part.blob == old_blob

        # The edited chart now owns a distinct workbook part with new bytes.
        assert chart_a._workbook.xlsx_part is not scenario.shared_part
        assert _workbook_blob(chart_a) == new_blob
        new_cells = _xlsx_numeric_cells(_workbook_blob(chart_a))
        assert new_cells["B2"] == 11.0
        assert new_cells["D5"] == 66.0
        old_cells = _xlsx_numeric_cells(old_blob)
        assert old_cells["B2"] == 4.3

        saved = tmp_path / "shared-saved.pptx"
        scenario.prs.save(str(saved))

        reopened = Presentation(str(saved))
        chart_a2, chart_b2 = _all_charts(reopened)
        assert _series_values(chart_a2) == CORRECTED_VALUES
        assert _workbook_blob(chart_a2) == new_blob
        assert _series_values(chart_b2) == scenario.old_b_values
        assert _workbook_blob(chart_b2) == old_blob
        # Every workbook reference in the saved package resolves.
        assert chart_a2._workbook.xlsx_part is not None
        assert chart_b2._workbook.xlsx_part is not None

    def it_preserves_the_first_correction_when_editing_the_other_chart_in_memory(
        self, shared_workbook_prs
    ):
        scenario = shared_workbook_prs
        blob_d1 = _chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES).xlsx_blob
        blob_d2 = _chart_data(SECOND_CATEGORIES, SECOND_SERIES).xlsx_blob

        scenario.chart_a.replace_data(_chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES))
        scenario.chart_b.replace_data(_chart_data(SECOND_CATEGORIES, SECOND_SERIES))

        assert _series_values(scenario.chart_a) == CORRECTED_VALUES
        assert _workbook_blob(scenario.chart_a) == blob_d1
        assert _series_values(scenario.chart_b) == SECOND_VALUES
        assert _workbook_blob(scenario.chart_b) == blob_d2
        # The originally shared part was never overwritten.
        assert scenario.shared_part.blob == scenario.old_shared_blob

        saved = scenario.tmp_path / "two-edits-in-memory.pptx"
        scenario.prs.save(str(saved))
        chart_a, chart_b = _all_charts(Presentation(str(saved)))
        assert _series_values(chart_a) == CORRECTED_VALUES
        assert _workbook_blob(chart_a) == blob_d1
        assert _series_values(chart_b) == SECOND_VALUES
        assert _workbook_blob(chart_b) == blob_d2

    def it_preserves_the_first_correction_when_editing_the_other_after_reopen(
        self, shared_workbook_prs
    ):
        scenario = shared_workbook_prs
        blob_d1 = _chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES).xlsx_blob
        blob_d2 = _chart_data(SECOND_CATEGORIES, SECOND_SERIES).xlsx_blob

        scenario.chart_a.replace_data(_chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES))
        first_save = scenario.tmp_path / "after-first-edit.pptx"
        scenario.prs.save(str(first_save))

        reopened = Presentation(str(first_save))
        chart_a, chart_b = _all_charts(reopened)
        chart_b.replace_data(_chart_data(SECOND_CATEGORIES, SECOND_SERIES))

        # First correction survives the second edit on the reopened文稿.
        assert _series_values(chart_a) == CORRECTED_VALUES
        assert _workbook_blob(chart_a) == blob_d1
        assert _series_values(chart_b) == SECOND_VALUES
        assert _workbook_blob(chart_b) == blob_d2

        second_save = scenario.tmp_path / "after-second-edit.pptx"
        reopened.save(str(second_save))
        chart_a2, chart_b2 = _all_charts(Presentation(str(second_save)))
        assert _series_values(chart_a2) == CORRECTED_VALUES
        assert _workbook_blob(chart_a2) == blob_d1
        assert _series_values(chart_b2) == SECOND_VALUES
        assert _workbook_blob(chart_b2) == blob_d2

    def it_keeps_unedited_charts_sharing_one_workbook_after_one_split(self, shared_workbook_prs):
        scenario = shared_workbook_prs
        prs = scenario.prs
        chart_c = (
            prs.slides[1]
            .shapes.add_chart(
                XL_CHART_TYPE.LINE,
                Inches(0.4),
                Inches(4.7),
                Inches(7.0),
                Inches(2.6),
                _chart_data(("X1", "X2", "X3", "X4"), (("C-series", (7.0, 7.0, 7.0, 7.0)),)),
            )
            .chart
        )
        chart_c._workbook.xlsx_part = scenario.shared_part
        c_old_values = _series_values(chart_c)

        scenario.chart_a.replace_data(_chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES))

        # B and C are unedited and still share the original workbook part.
        assert scenario.chart_b._workbook.xlsx_part is scenario.shared_part
        assert chart_c._workbook.xlsx_part is scenario.shared_part
        assert _workbook_blob(scenario.chart_b) == scenario.old_shared_blob
        assert _workbook_blob(chart_c) == scenario.old_shared_blob
        assert _series_values(scenario.chart_b) == scenario.old_b_values
        assert _series_values(chart_c) == c_old_values

        saved = scenario.tmp_path / "three-charts.pptx"
        prs.save(str(saved))
        charts = _all_charts(Presentation(str(saved)))
        assert _series_values(charts[0]) == CORRECTED_VALUES
        assert _series_values(charts[1]) == scenario.old_b_values
        assert _series_values(charts[2]) == c_old_values
        assert _workbook_blob(charts[1]) == scenario.old_shared_blob
        assert _workbook_blob(charts[2]) == scenario.old_shared_blob

    def it_preserves_pre_replace_state_when_xlsx_blob_getter_saves_the_presentation(
        self, shared_workbook_prs
    ):
        scenario = shared_workbook_prs
        getter_save_path = scenario.tmp_path / "saved-inside-getter.pptx"
        data = _SaveOnGetXlsxBlob(scenario.prs, str(getter_save_path))
        data.categories = list(CORRECTED_CATEGORIES)
        for name, values in CORRECTED_SERIES:
            data.add_series(name, tuple(values))

        assert scenario.chart_a.replace_data(data) is None

        # The file written by the getter's ordinary prs.save() predates the
        # replacement: every sharing chart keeps old values and old XLSX bytes.
        assert getter_save_path.exists()
        getter_prs = Presentation(str(getter_save_path))
        getter_a, getter_b = _all_charts(getter_prs)
        assert _series_values(getter_a) == FIXTURE_CHART_VALUES
        assert _series_values(getter_b) == scenario.old_b_values
        assert _workbook_blob(getter_a) == scenario.old_shared_blob
        assert _workbook_blob(getter_b) == scenario.old_shared_blob

        # The replacement itself still landed on the live charts.
        assert _series_values(scenario.chart_a) == CORRECTED_VALUES
        assert _series_values(scenario.chart_b) == scenario.old_b_values

    def it_propagates_getter_runtime_error_unchanged_and_leaves_no_partial_update(
        self, shared_workbook_prs
    ):
        scenario = shared_workbook_prs
        data = _RaisingXlsxBlob()
        data.categories = list(CORRECTED_CATEGORIES)
        for name, values in CORRECTED_SERIES:
            data.add_series(name, tuple(values))

        with pytest.raises(RuntimeError) as exc_info:
            scenario.chart_a.replace_data(data)
        # The exact exception object raised by the getter reaches the caller.
        assert exc_info.value is _RaisingXlsxBlob.error

        # Existing chart objects still show the pre-correction series values.
        assert _series_values(scenario.chart_a) == FIXTURE_CHART_VALUES
        assert _workbook_blob(scenario.chart_a) == scenario.old_shared_blob
        assert _series_values(scenario.chart_b) == scenario.old_b_values
        assert _workbook_blob(scenario.chart_b) == scenario.old_shared_blob

        # An ordinary save + reopen also reflects the untouched pre-state.
        failed_save = scenario.tmp_path / "after-getter-error.pptx"
        scenario.prs.save(str(failed_save))
        chart_a, chart_b = _all_charts(Presentation(str(failed_save)))
        assert _series_values(chart_a) == FIXTURE_CHART_VALUES
        assert _workbook_blob(chart_a) == scenario.old_shared_blob
        assert _series_values(chart_b) == scenario.old_b_values
        assert _workbook_blob(chart_b) == scenario.old_shared_blob

        # The caller can retry with normal chart data.
        scenario.chart_a.replace_data(_chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES))
        retry_save = scenario.tmp_path / "retry.pptx"
        scenario.prs.save(str(retry_save))
        chart_a2, chart_b2 = _all_charts(Presentation(str(retry_save)))
        assert _series_values(chart_a2) == CORRECTED_VALUES
        assert _series_values(chart_b2) == scenario.old_b_values
        assert _workbook_blob(chart_b2) == scenario.old_shared_blob


class DescribeReplaceDataWithExclusiveWorkbook:
    """The original behavior for a chart that alone owns its workbook."""

    def it_updates_the_workbook_blob_in_place(self, tmp_path):
        prs = Presentation(str(FIXTURE_PATH))
        chart = _all_charts(prs)[0]
        xlsx_part = chart._workbook.xlsx_part
        assert xlsx_part is not None
        original_partname = xlsx_part.partname
        original_blob = xlsx_part.blob

        new_data = _chart_data(CORRECTED_CATEGORIES, CORRECTED_SERIES)
        new_blob = new_data.xlsx_blob
        chart.replace_data(new_data)

        assert _series_values(chart) == CORRECTED_VALUES
        assert chart._workbook.xlsx_part.partname == original_partname
        assert _workbook_blob(chart) == new_blob
        assert new_blob != original_blob

        saved = tmp_path / "exclusive-saved.pptx"
        prs.save(str(saved))
        reopened_chart = _all_charts(Presentation(str(saved)))[0]
        assert _series_values(reopened_chart) == CORRECTED_VALUES
        assert reopened_chart._workbook.xlsx_part.partname == original_partname
        assert _workbook_blob(reopened_chart) == new_blob
