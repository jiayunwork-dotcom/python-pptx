"""Step implementations for replacing data in charts sharing one workbook."""

from __future__ import annotations

import io
import os
import uuid
import zipfile
from xml.etree import ElementTree as ET

from behave import given, then, when
from helpers import scratch_dir, test_pptx

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

FIXTURE = test_pptx("shp-access-chart")

ORIGINAL_A_VALUES = (
    (4.3, 2.5, 3.5, 4.5),
    (2.4, 4.4, 1.8, 2.8),
    (2.0, 2.0, 3.0, 5.0),
)
CORRECTED_CATS = ("Q1", "Q2", "Q3", "Q4")
CORRECTED_SERIES = (
    ("Corrected A", (11.0, 22.0, 33.0, 44.0)),
    ("Corrected B", (55.0, 66.0, 77.0, 88.0)),
    ("Corrected C", (99.0, 88.0, 77.0, 66.0)),
)
CORRECTED_VALUES = tuple(tuple(vals) for _, vals in CORRECTED_SERIES)
SECOND_CATS = ("Jan", "Feb", "Mar", "Apr")
SECOND_SERIES = (
    ("Second Edit 1", (101.0, 102.0, 103.0, 104.0)),
    ("Second Edit 2", (201.0, 202.0, 203.0, 204.0)),
)
SECOND_VALUES = tuple(tuple(vals) for _, vals in SECOND_SERIES)
CHART_B_INITIAL = (
    ("Newcomer 1", (1.0, 2.0, 3.0, 4.0)),
    ("Newcomer 2", (5.0, 6.0, 7.0, 8.0)),
    ("Newcomer 3", (9.0, 10.0, 11.0, 12.0)),
)
CHART_B_OLD_VALUES = tuple(tuple(vals) for _, vals in CHART_B_INITIAL)

_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


class _GetterSavingData(CategoryChartData):
    """CategoryChartData whose xlsx_blob getter saves the presentation."""

    def __init__(self, prs, save_path):
        super().__init__()
        self._prs = prs
        self._save_path = save_path

    @property
    def xlsx_blob(self):
        self._prs.save(self._save_path)
        return super().xlsx_blob


class _RaisingData(CategoryChartData):
    """CategoryChartData whose xlsx_blob getter raises a sentinel RuntimeError."""

    error = RuntimeError("shared-workbook getter failure")

    @property
    def xlsx_blob(self):
        raise self.error


def _charts(prs):
    return [
        shape.chart
        for slide in prs.slides
        for shape in slide.shapes
        if getattr(shape, "has_chart", False)
    ]


def _values(chart):
    return tuple(tuple(float(v) for v in series.values) for series in chart.series)


def _blob(chart):
    return chart._workbook.xlsx_part.blob


def _data(cats, series):
    chart_data = CategoryChartData()
    chart_data.categories = list(cats)
    for name, values in series:
        chart_data.add_series(name, tuple(values))
    return chart_data


def _scratch_path(name):
    return os.path.join(scratch_dir, "%s-%s.pptx" % (name, uuid.uuid4().hex[:8]))


def _xlsx_cell(blob, ref):
    with zipfile.ZipFile(io.BytesIO(blob)) as zf:
        sheet = next(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet"))
        root = ET.fromstring(zf.read(sheet))
    for cell in root.findall(".//{%s}c" % _XLSX_NS):
        if cell.get("r") == ref:
            value_elm = cell.find("{%s}v" % _XLSX_NS)
            return None if value_elm is None else float(value_elm.text)
    raise KeyError(ref)


# given ===================================================


@given("a presentation with two charts sharing one embedded workbook")
def given_a_shared_workbook_presentation(context):
    prs = Presentation(FIXTURE)
    chart_a = _charts(prs)[0]
    assert _values(chart_a) == ORIGINAL_A_VALUES

    chart_b = (
        prs.slides[1]
        .shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(0.4),
            Inches(0.4),
            Inches(7.0),
            Inches(4.2),
            _data(("C1", "C2", "C3", "C4"), CHART_B_INITIAL),
        )
        .chart
    )
    shared_part = chart_a._workbook.xlsx_part
    chart_b._workbook.xlsx_part = shared_part
    assert chart_a._workbook.xlsx_part is chart_b._workbook.xlsx_part

    context.prs = prs
    context.chart_a = chart_a
    context.chart_b = chart_b
    context.shared_part = shared_part
    context.old_shared_blob = shared_part.blob
    context.chart_b_old_values = CHART_B_OLD_VALUES
    context.saved_path = _scratch_path("shared")


@given("the fixture presentation with its single exclusive chart")
def given_the_fixture_presentation_with_its_single_chart(context):
    prs = Presentation(FIXTURE)
    chart = _charts(prs)[0]
    context.prs = prs
    context.chart_a = chart
    context.old_shared_blob = _blob(chart)
    context.old_partname = chart._workbook.xlsx_part.partname
    context.saved_path = _scratch_path("exclusive")


# when ====================================================


@when("I replace the first chart's data with the corrected dataset")
def when_i_replace_chart_a_with_corrected_data(context):
    context.corrected_blob = _data(CORRECTED_CATS, CORRECTED_SERIES).xlsx_blob
    context.chart_a.replace_data(_data(CORRECTED_CATS, CORRECTED_SERIES))


@when("I replace the second chart's data with the second dataset")
def when_i_replace_chart_b_with_second_data(context):
    context.second_blob = _data(SECOND_CATS, SECOND_SERIES).xlsx_blob
    context.chart_b.replace_data(_data(SECOND_CATS, SECOND_SERIES))


@when(
    "I replace the first chart's data with a dataset whose xlsx_blob getter saves the presentation"
)
def when_i_replace_with_a_save_getter_data(context):
    context.getter_save_path = _scratch_path("getter-save")
    chart_data = _GetterSavingData(context.prs, context.getter_save_path)
    chart_data.categories = list(CORRECTED_CATS)
    for name, values in CORRECTED_SERIES:
        chart_data.add_series(name, tuple(values))
    context.chart_a.replace_data(chart_data)


@when("I replace the first chart's data with a dataset whose xlsx_blob getter raises RuntimeError")
def when_i_replace_with_a_raising_getter_data(context):
    chart_data = _RaisingData()
    chart_data.categories = list(CORRECTED_CATS)
    for name, values in CORRECTED_SERIES:
        chart_data.add_series(name, tuple(values))
    try:
        context.chart_a.replace_data(chart_data)
    except RuntimeError as exc:
        context.caught_error = exc


@when("I save and reopen the presentation")
def when_i_save_and_reopen(context):
    context.prs.save(context.saved_path)
    context.prs = Presentation(context.saved_path)
    charts = _charts(context.prs)
    context.chart_a = charts[0]
    if len(charts) > 1:
        context.chart_b = charts[1]


@when("I save and reopen the presentation a second time")
def when_i_save_and_reopen_second_time(context):
    context.saved_path = _scratch_path("shared-2")
    context.prs.save(context.saved_path)
    charts = _charts(Presentation(context.saved_path))
    context.chart_a = charts[0]
    context.chart_b = charts[1]


# then ====================================================


@then("the first chart series values are the corrected values")
def then_chart_a_has_corrected_values(context):
    assert _values(context.chart_a) == CORRECTED_VALUES, _values(context.chart_a)


@then("the first chart references the corrected workbook bytes")
def then_chart_a_has_corrected_blob(context):
    assert _blob(context.chart_a) == context.corrected_blob


@then("the first chart's referenced XLSX contains the corrected values")
def then_chart_a_xlsx_contains_corrected_values(context):
    blob = _blob(context.chart_a)
    assert _xlsx_cell(blob, "B2") == 11.0
    assert _xlsx_cell(blob, "D5") == 66.0


@then("the second chart series values are unchanged")
def then_chart_b_values_unchanged(context):
    assert _values(context.chart_b) == context.chart_b_old_values, _values(context.chart_b)


@then("the second chart references the original workbook bytes")
def then_chart_b_blob_unchanged(context):
    assert _blob(context.chart_b) == context.old_shared_blob


@then("the second chart series values are the second dataset values")
def then_chart_b_has_second_dataset_values(context):
    assert _values(context.chart_b) == SECOND_VALUES, _values(context.chart_b)


@then("the second chart references the second dataset workbook bytes")
def then_chart_b_has_second_dataset_blob(context):
    assert _blob(context.chart_b) == context.second_blob


@then("the originally shared workbook part still contains the original bytes")
def then_shared_part_unchanged(context):
    assert context.shared_part.blob == context.old_shared_blob


@then("the reopened first chart has the corrected values and workbook bytes")
def then_reopened_chart_a_corrected(context):
    assert _values(context.chart_a) == CORRECTED_VALUES
    assert _blob(context.chart_a) == context.corrected_blob


@then("the reopened second chart has the unchanged values and workbook bytes")
def then_reopened_chart_b_unchanged(context):
    assert _values(context.chart_b) == context.chart_b_old_values
    assert _blob(context.chart_b) == context.old_shared_blob


@then("the reopened second chart has the second dataset values and workbook bytes")
def then_reopened_chart_b_has_second_dataset(context):
    assert _values(context.chart_b) == SECOND_VALUES, _values(context.chart_b)
    assert _blob(context.chart_b) == context.second_blob


@then("the reopened first chart still has the corrected dataset")
def then_reopened_chart_a_keeps_first_correction(context):
    assert _values(context.chart_a) == CORRECTED_VALUES
    assert _blob(context.chart_a) == context.corrected_blob


@then("the file saved by the getter holds pre-replacement values and bytes for both charts")
def then_getter_saved_file_is_pristine(context):
    assert os.path.exists(context.getter_save_path)
    charts = _charts(Presentation(context.getter_save_path))
    chart_a, chart_b = charts[0], charts[1]
    assert _values(chart_a) == ORIGINAL_A_VALUES
    assert _values(chart_b) == context.chart_b_old_values
    assert _blob(chart_a) == context.old_shared_blob
    assert _blob(chart_b) == context.old_shared_blob


@then("a RuntimeError from the xlsx_blob getter reaches the caller unchanged")
def then_runtime_error_propagates(context):
    caught = getattr(context, "caught_error", None)
    assert caught is _RaisingData.error, repr(caught)


@then("the first chart still shows its original values")
def then_chart_a_still_original(context):
    assert _values(context.chart_a) == ORIGINAL_A_VALUES, _values(context.chart_a)


@then("both charts still show the original values and workbook bytes after save and reopen")
def then_both_charts_pristine_after_failure(context):
    charts = _charts(context.prs)
    chart_a, chart_b = charts[0], charts[1]
    assert _values(chart_a) == ORIGINAL_A_VALUES
    assert _values(chart_b) == context.chart_b_old_values
    assert _blob(chart_a) == context.old_shared_blob
    assert _blob(chart_b) == context.old_shared_blob


@then("the chart keeps its original workbook partname and references corrected bytes")
def then_exclusive_chart_updated_in_place(context):
    assert context.chart_a._workbook.xlsx_part.partname == context.old_partname
    assert _blob(context.chart_a) == context.corrected_blob
