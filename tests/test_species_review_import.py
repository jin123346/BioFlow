import os
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd
from PySide6.QtWidgets import QApplication, QTableWidgetItem

from services.species_sql_service import NEW_ID_COLUMN, export_species_outputs, prepare_species_outputs
from ui.tabs.species_review_tab import DISPLAY_COLUMNS, IMPORT_COLUMN_ALIASES, TEMPLATE_COLUMNS, SpeciesReviewTab
from ui.widgets.column_mapping_dialog import auto_map


class _ClassificationStub:
    @staticmethod
    def key(value):
        return str(value or "").strip().casefold()

    @staticmethod
    def match(values):
        return ({
            "clssc_sstem_info_id": "999",
            "taxonomy_name": "자동 국문 분류",
            "taxonomy_latin": "Automatic taxonomy",
        }, "일치")


def _review_tab_without_ui():
    tab = SpeciesReviewTab.__new__(SpeciesReviewTab)
    tab.classification_service = _ClassificationStub()
    return tab


def test_species_review_maps_class_id_alias_to_clss_id():
    mapping = auto_map(
        ["class_id", "update_clss_id"],
        DISPLAY_COLUMNS,
        IMPORT_COLUMN_ALIASES,
        {},
    )

    assert mapping["class_id"] == "clss_id"
    assert mapping["update_clss_id"] == "update_clss_id"


def test_imported_classification_ids_survive_when_rank_columns_are_empty():
    tab = _review_tab_without_ui()
    values = {"clss_id": "123", "update_clss_id": "456"}

    classified = tab.classify_values(values, preserve_existing_ids=True)

    assert classified["clss_id"] == "123"
    assert classified["update_clss_id"] == "456"


def test_imported_classification_ids_win_over_automatic_rank_match():
    tab = _review_tab_without_ui()
    values = {
        "과 국문": "테스트과",
        "clss_id": "123",
        "update_clss_id": "456",
        "clssc_sstem_kor": "엑셀 국문 분류",
        "clssc_sstem_latin": "Excel taxonomy",
    }

    classified = tab.classify_values(values, preserve_existing_ids=True)

    assert classified["clss_id"] == "123"
    assert classified["update_clss_id"] == "456"
    assert classified["clssc_sstem_kor"] == "엑셀 국문 분류"
    assert classified["clssc_sstem_latin"] == "Excel taxonomy"


def test_current_scientific_name_finds_existing_species_even_when_marked_new():
    tab = _review_tab_without_ui()
    tab._master_df = pd.DataFrame([
        {"종고유ID": "38520", "종학명정보ID": "1", "국명": "마디꽃지의", "학명": "Cladonia gracilis (L.) Willd."},
    ])
    tab._master_fingerprint = None
    tab._ensure_master_loaded = lambda: tab._master_df

    match = tab.match_current_scientific("  cladonia gracilis (L.) Willd. ")

    assert tab.matched_species_id(match) == "38520"


def test_current_scientific_lookup_builds_master_index_only_once():
    class CountingFrame(pd.DataFrame):
        _metadata = ["to_dict_calls"]

        @property
        def _constructor(self):
            return CountingFrame

        def to_dict(self, *args, **kwargs):
            self.to_dict_calls += 1
            return super().to_dict(*args, **kwargs)

    tab = _review_tab_without_ui()
    tab._master_df = CountingFrame([
        {"종고유ID": str(index), "종학명정보ID": "", "국명": f"종{index}", "학명": f"Species {index}"}
        for index in range(100)
    ])
    tab._master_df.to_dict_calls = 0
    tab._ensure_master_loaded = lambda: tab._master_df

    assert tab.match_current_scientific("Species 1") is not None
    assert tab.match_current_scientific("Species 99") is not None
    assert tab.match_current_scientific("Missing species") is None
    # 인덱스 생성 중 53개 전체 컬럼을 레코드로 변환하지 않는다.
    assert tab._master_df.to_dict_calls == 0


def test_previous_unspecified_korean_name_matches_only_by_scientific_name():
    tab = _review_tab_without_ui()
    tab._master_df = pd.DataFrame([
        {"종고유ID": "1", "종학명정보ID": "", "국명": "국명미정", "학명": "Species alpha"},
        {"종고유ID": "2", "종학명정보ID": "", "국명": "국명미정", "학명": "Species beta"},
    ])
    tab._ensure_master_loaded = lambda: tab._master_df

    match = tab.match_master("국명미정", "Species beta")

    assert tab.matched_species_id(match) == "2"


def test_bulk_new_id_assignment_fills_only_rows_without_existing_id():
    app = QApplication.instance() or QApplication([])

    class UploadStub:
        @staticmethod
        def configure_status_label(_label):
            pass

    tab = SpeciesReviewTab(UploadStub())
    tab.add_species_row("신규1", "Species one")
    tab.add_species_row("신규2", "Species two")
    tab.add_species_row("기존", "Species old")
    existing_column = TEMPLATE_COLUMNS.index("기존ID값") + 1
    tab.table.item(2, existing_column).setText("100")
    tab._ensure_master_loaded = lambda: pd.DataFrame([
        {"종고유ID": "0", "종학명정보ID": "100"},
    ])

    with patch("ui.tabs.species_review_tab.QInputDialog.getInt", return_value=(101, True)):
        tab.assign_new_ids()

    new_id_column = TEMPLATE_COLUMNS.index(NEW_ID_COLUMN) + 1
    assert [tab.table.item(row, new_id_column).text() for row in range(3)] == ["101", "102", ""]
    assert "2건" in tab.status_label.text()
    tab.close()
    app.processEvents()


def test_missing_classification_ids_can_be_retried_after_reference_update():
    app = QApplication.instance() or QApplication([])

    class UploadStub:
        @staticmethod
        def configure_status_label(_label):
            pass

    tab = SpeciesReviewTab(UploadStub())
    tab.classification_service = _ClassificationStub()
    tab.add_species_row("신규", "Species new")
    tab.add_species_row("기존", "Species existing")
    blocked = tab.table.blockSignals(True)
    try:
        family_column = TEMPLATE_COLUMNS.index("과 국문") + 1
        existing_id_column = TEMPLATE_COLUMNS.index("기존ID값") + 1
        tab.table.setItem(0, family_column, QTableWidgetItem("테스트과"))
        tab.table.setItem(1, family_column, QTableWidgetItem("테스트과"))
        tab.table.setItem(1, existing_id_column, QTableWidgetItem("100"))
    finally:
        tab.table.blockSignals(blocked)

    result = tab.refresh_missing_classification_ids(show_dialog=False)

    clss_column = TEMPLATE_COLUMNS.index("clss_id") + 1
    update_column = TEMPLATE_COLUMNS.index("update_clss_id") + 1
    assert result == {"targets": 2, "matched": 2, "unmatched": 0, "missing_rank": 0}
    assert tab.table.item(0, clss_column).text() == "999"
    assert tab.table.item(1, update_column).text() == "999"
    tab.close()
    app.processEvents()


def _sql_record(**overrides):
    record = {
        "기존ID값": "",
        NEW_ID_COLUMN: "50001",
        "국명": "국명미지정",
        "학명": "Buellia testii Author",
        "clss_id": "3104",
        "update_clss_id": "",
        "속 영명(동정되는 부분까지 입력)": "Buellia",
        "속 국문": "",
        "종 영명(동정되는 부분까지 입력)": "testii",
        "종 국문": "",
        "일반적특징(크기,체색과무늬,주요형질 등)": "O'Brien 표본",
        "생태적특징(서식지,먹이습성,행동습성,국내분포,국외분포 등)": "",
    }
    record.update(overrides)
    return record


def test_species_sql_splits_new_insert_and_existing_update():
    new_records, existing_records = prepare_species_outputs([
        _sql_record(),
        _sql_record(**{"기존ID값": "38520", NEW_ID_COLUMN: "", "학명": "Cladonia gracilis (L.) Willd."}),
    ])

    assert len(new_records) == len(existing_records) == 1
    assert "INSERT INTO TB_SBD_SPECS_SCNM_INFO" in new_records[0]["SQL_SCNM_INFO"]
    assert "O''Brien 표본" in new_records[0]["SQL_SPECS_INFO"]
    assert "UPDATE TB_SBD_SPECS_SCNM_INFO" in existing_records[0]["SQL_SCNM_INFO"]
    assert "WHERE SPECS_ESSNT_INFO_ID = 38520" in existing_records[0]["SQL_SCNM_INFO"]


def test_species_sql_export_writes_split_sheets_and_sql_file(tmp_path):
    output = tmp_path / "species.xlsx"
    records = [_sql_record(), _sql_record(**{"기존ID값": "38520", NEW_ID_COLUMN: ""})]

    result = export_species_outputs(output, records, list(records[0]))

    assert pd.ExcelFile(output).sheet_names == ["신규_INSERT", "기존_업데이트"]
    assert result["sql"].read_text(encoding="utf-8").count("INSERT INTO") == 2
    assert "UPDATE TB_SBD_SPECS_SCNM_INFO" in result["sql"].read_text(encoding="utf-8")


def test_species_sql_rejects_missing_or_existing_new_id():
    try:
        prepare_species_outputs([_sql_record(**{NEW_ID_COLUMN: ""})])
        assert False, "missing ID must fail"
    except ValueError as exc:
        assert NEW_ID_COLUMN in str(exc)

    try:
        prepare_species_outputs([_sql_record()], existing_ids=["50001"])
        assert False, "existing ID must fail"
    except ValueError as exc:
        assert "기존 종 ID와 중복" in str(exc)
