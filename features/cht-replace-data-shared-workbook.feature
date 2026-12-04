Feature: Replace chart data when charts share an embedded workbook
  In order to correct one chart without corrupting the data source of another
  chart that points at the same embedded Excel workbook
  As a developer using python-pptx
  I need Chart.replace_data() to give the edited chart its own workbook copy
  when the workbook part is shared, while leaving the other charts and their
  referenced XLSX bytes untouched

  The shared-workbook scenario is built from
  features/steps/test_files/shp-access-chart.pptx: its first slide carries the
  fixture bar chart and a second chart is added to the second slide and
  repointed at the same EmbeddedXlsxPart.


  Scenario: Correcting one chart splits its workbook without affecting the sharing chart
    Given a presentation with two charts sharing one embedded workbook
    When I replace the first chart's data with the corrected dataset
    Then the first chart series values are the corrected values
     And the first chart references the corrected workbook bytes
     And the first chart's referenced XLSX contains the corrected values
     And the second chart series values are unchanged
     And the second chart references the original workbook bytes
     And the originally shared workbook part still contains the original bytes
    When I save and reopen the presentation
    Then the reopened first chart has the corrected values and workbook bytes
     And the reopened second chart has the unchanged values and workbook bytes


  Scenario: Correcting the other chart after reopening preserves the first correction
    Given a presentation with two charts sharing one embedded workbook
    When I replace the first chart's data with the corrected dataset
    When I save and reopen the presentation
    When I replace the second chart's data with the second dataset
    Then the reopened first chart still has the corrected dataset
     And the second chart series values are the second dataset values
     And the second chart references the second dataset workbook bytes
    When I save and reopen the presentation a second time
    Then the reopened first chart still has the corrected dataset
     And the reopened second chart has the second dataset values and workbook bytes


  Scenario: A save performed inside an overridden xlsx_blob getter captures the pre-update state
    Given a presentation with two charts sharing one embedded workbook
    When I replace the first chart's data with a dataset whose xlsx_blob getter saves the presentation
    Then the file saved by the getter holds pre-replacement values and bytes for both charts
     And the first chart series values are the corrected values


  Scenario: A RuntimeError from the xlsx_blob getter propagates and leaves the package unchanged
    Given a presentation with two charts sharing one embedded workbook
    When I replace the first chart's data with a dataset whose xlsx_blob getter raises RuntimeError
    Then a RuntimeError from the xlsx_blob getter reaches the caller unchanged
     And the first chart still shows its original values
    When I save and reopen the presentation
    Then both charts still show the original values and workbook bytes after save and reopen
    When I replace the first chart's data with the corrected dataset
    Then the first chart series values are the corrected values


  Scenario: A chart with an exclusive embedded workbook keeps in-place replacement
    Given the fixture presentation with its single exclusive chart
    When I replace the first chart's data with the corrected dataset
    Then the chart keeps its original workbook partname and references corrected bytes
     And the first chart series values are the corrected values
    When I save and reopen the presentation
    Then the reopened first chart has the corrected values and workbook bytes
