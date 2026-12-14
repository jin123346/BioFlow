"""Versioned classification reference and exact matching through family."""

import hashlib
import json
from pathlib import Path

import pandas as pd

from config.paths import DATA_DIR

CLASSIFICATION_DIR = DATA_DIR / "classification"
CLASSIFICATION_FILE = CLASSIFICATION_DIR / "master.json"
CLASSIFICATION_VERSION_FILE = CLASSIFICATION_DIR / "version.json"
REQUIRED_COLUMNS = ["clssc_sstem_info_id", "taxon_phlm_sn", "taxon_kingdom_sn", "taxonomy_name", "taxonomy_latin"]
NARIS_COLUMNS = {
    "id": "분류체계정보ID",
    "phylum_sequence": "분류군순번",
    "base_latin": "분류군명(라틴)",
    "base_korean": "분류군명(국문)",
    "class_latin": "강명라틴명",
    "class_korean": "강명국문명",
    "order_latin": "목명라틴명",
    "order_korean": "목명국문명",
    "family_latin": "과명라틴명",
    "family_korean": "과명국문명",
}
RANK_FIELDS = [("계 국문", "계 영명"), ("문 국문", "문 영명"), ("강 국문", "강 영명"),
               ("목 국문", "목 영명"), ("과 국문", "과 영명")]


class ClassificationService:
    def __init__(self):
        self._fingerprint = None
        self._records = []

    @staticmethod
    def key(value):
        return " ".join(str(value or "").split()).casefold()

    @staticmethod
    def records():
        """Return validated reference rows for read-only browsing."""
        try:
            payload = json.loads(CLASSIFICATION_FILE.read_text(encoding="utf-8"))
            return [dict(record) for record in validate_records(payload)]
        except OSError:
            raise ValueError("분류군 기준자료 파일이 없습니다.") from None
        except (json.JSONDecodeError, TypeError, KeyError):
            raise ValueError("분류군 기준자료를 읽을 수 없습니다.") from None

    @classmethod
    def search_records(cls, records, keyword):
        keyword = cls.key(keyword)
        if not keyword:
            return list(records)
        return [
            record for record in records
            if any(keyword in cls.key(record.get(column)) for column in REQUIRED_COLUMNS)
        ]

    def match(self, values):
        if not any(self.key(values.get(field)) for field in RANK_FIELDS[-1]):
            return None, "과 정보 없음"
        try:
            stat = CLASSIFICATION_FILE.stat()
            fingerprint = (stat.st_mtime_ns, stat.st_size)
            if fingerprint != self._fingerprint:
                records = validate_records(json.loads(CLASSIFICATION_FILE.read_text(encoding="utf-8")))
                self._records = [(record,
                                  [self.key(v) for v in record["taxonomy_name"].split(">")],
                                  [self.key(v) for v in record["taxonomy_latin"].split(">")]) for record in records]
                self._fingerprint = fingerprint
        except (OSError, ValueError, TypeError, KeyError):
            return None, "분류군 기준자료 확인 필요"
        matches = []
        for record, korean, latin in self._records:
            if len(korean) != 5 or len(latin) != 5:
                continue
            if all((not self.key(values.get(kr)) or self.key(values[kr]) == korean[index]) and
                   (not self.key(values.get(en)) or self.key(values[en]) == latin[index])
                   for index, (kr, en) in enumerate(RANK_FIELDS)):
                matches.append(record)
        if len(matches) == 1:
            return matches[0], "과·상위 분류 일치"
        return None, "후보가 여러 개: 상위 분류 확인" if matches else "일치하는 분류군 없음"


def validate_records(records):
    if not isinstance(records, list) or not records:
        raise ValueError("분류군 기준자료가 비어 있습니다.")
    ids = set()
    for record in records:
        if not isinstance(record, dict) or any(column not in record for column in REQUIRED_COLUMNS):
            raise ValueError("분류군 기준자료의 필수 컬럼이 없습니다.")
        identifier = str(record["clssc_sstem_info_id"])
        if not identifier.isdigit() or int(identifier) <= 0 or identifier in ids:
            raise ValueError("분류군 ID가 비어 있거나 중복되어 있습니다.")
        if not record["taxonomy_name"] or not record["taxonomy_latin"]:
            raise ValueError("분류군 이름이 비어 있습니다.")
        ids.add(identifier)
    return records


def read_version():
    try:
        data = json.loads(CLASSIFICATION_VERSION_FILE.read_text(encoding="utf-8"))
        return str(data.get("version", ""))
    except (OSError, ValueError, AttributeError):
        return ""


def install_reference(payload, version, expected_sha256=None):
    if not str(version).strip():
        raise ValueError("분류군 자료 버전을 입력해 주세요.")
    digest = hashlib.sha256(payload).hexdigest()
    if expected_sha256 and expected_sha256 != digest:
        raise ValueError("분류군 자료의 체크섬이 일치하지 않습니다.")
    records = validate_records(json.loads(payload.decode("utf-8")))
    CLASSIFICATION_DIR.mkdir(parents=True, exist_ok=True)
    temporary = CLASSIFICATION_FILE.with_suffix(".tmp")
    temporary.write_bytes(payload)
    temporary.replace(CLASSIFICATION_FILE)
    manifest = {"version": str(version).strip(), "sha256": digest, "rows": len(records), "matching_rank": "family", "genus_matching": False}
    temporary = CLASSIFICATION_VERSION_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temporary.replace(CLASSIFICATION_VERSION_FILE)
    return manifest


def _header_key(value):
    return "".join(str(value or "").replace("\n", "").split()).casefold()


def _clean(value):
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _join_taxonomy(*values):
    return " > ".join(_clean(value) for value in values if _clean(value))


def _kingdom_sequences():
    """Reuse known kingdom IDs; the NARIS export does not include this field."""
    try:
        records = json.loads(CLASSIFICATION_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError, TypeError):
        return {}
    result = {}
    ambiguous = set()
    for record in records if isinstance(records, list) else []:
        prefix = _clean(record.get("taxonomy_latin", "")).split(">")[0].strip().casefold()
        sequence = _clean(record.get("taxon_kingdom_sn", ""))
        if not prefix or not sequence:
            continue
        if prefix in result and result[prefix] != sequence:
            ambiguous.add(prefix)
        else:
            result[prefix] = sequence
    return {key: value for key, value in result.items() if key not in ambiguous}


def read_reference_excel_records(path):
    """Read either the internal schema or a two-row NARIS classification export."""
    with pd.ExcelFile(path) as workbook:
        selected = None
        header_row = None
        for sheet_name in workbook.sheet_names:
            preview = workbook.parse(sheet_name, header=None, nrows=20)
            for row_index, row in preview.iterrows():
                keys = {_header_key(value) for value in row if not pd.isna(value)}
                if _header_key(REQUIRED_COLUMNS[0]) in keys or _header_key(NARIS_COLUMNS["id"]) in keys:
                    selected, header_row = sheet_name, int(row_index)
                    break
            if selected is not None:
                break
        if selected is None:
            raise ValueError("분류체계정보ID 헤더 행을 찾을 수 없습니다.")
        frame = workbook.parse(selected, header=header_row)

    actual = {_header_key(column): column for column in frame.columns}
    if all(_header_key(column) in actual for column in REQUIRED_COLUMNS):
        records = [
            {column: _clean(row[actual[_header_key(column)]]) for column in REQUIRED_COLUMNS}
            for row in frame.to_dict("records")
        ]
        return records, {"sheet": selected, "header_row": header_row + 1, "source_rows": len(frame), "skipped_rows": 0}

    missing = [label for label in NARIS_COLUMNS.values() if _header_key(label) not in actual]
    if missing:
        raise ValueError("분류군정보 엑셀의 필수 컬럼이 없습니다: " + ", ".join(missing))

    source_columns = {key: actual[_header_key(label)] for key, label in NARIS_COLUMNS.items()}
    kingdoms = _kingdom_sequences()
    records = []
    skipped = 0
    for row in frame.to_dict("records"):
        identifier = _clean(row[source_columns["id"]])
        if not identifier.isdigit() or int(identifier) <= 0:
            skipped += 1
            continue
        taxonomy_latin = _join_taxonomy(
            row[source_columns["base_latin"]], row[source_columns["class_latin"]],
            row[source_columns["order_latin"]], row[source_columns["family_latin"]],
        )
        taxonomy_name = _join_taxonomy(
            row[source_columns["base_korean"]], row[source_columns["class_korean"]],
            row[source_columns["order_korean"]], row[source_columns["family_korean"]],
        )
        # 과 기준 매칭 자료는 계·문·강·목·과의 5단계가 모두 있어야 한다.
        if len(taxonomy_latin.split(" > ")) != 5 or len(taxonomy_name.split(" > ")) != 5:
            skipped += 1
            continue
        kingdom = taxonomy_latin.split(" > ")[0].casefold()
        records.append({
            "clssc_sstem_info_id": identifier,
            "taxon_phlm_sn": _clean(row[source_columns["phylum_sequence"]]),
            "taxon_kingdom_sn": kingdoms.get(kingdom, ""),
            "taxonomy_name": taxonomy_name,
            "taxonomy_latin": taxonomy_latin,
        })
    return records, {"sheet": selected, "header_row": header_row + 1, "source_rows": len(frame), "skipped_rows": skipped}


def import_reference_excel(path, version):
    records, details = read_reference_excel_records(path)
    payload = (json.dumps(records, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    result = install_reference(payload, version)
    result.update(details)
    return result
