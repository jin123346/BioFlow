"""SQL and split-workbook output for new and existing species records."""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from utils.text_utils import clean_master_value


NEW_ID_COLUMN = "신규ID값"
SCNM_TABLE = "TB_SBD_SPECS_SCNM_INFO"
SPECS_TABLE = "TB_SBD_SPECS_INFO"


def _text(record, field):
    return clean_master_value(record.get(field, ""))


def _literal(value):
    value = clean_master_value(value)
    return "NULL" if not value else "'" + value.replace("'", "''") + "'"


def _identifier(value, label):
    value = clean_master_value(value)
    if not value.isdigit() or int(value) <= 0:
        raise ValueError(f"{label}은(는) 0보다 큰 숫자여야 합니다: {value or '빈값'}")
    return str(int(value))


def _classification_id(record):
    value = _text(record, "update_clss_id") or _text(record, "clss_id")
    return _identifier(value, "분류체계 ID")


def _scnm_values(record):
    return {
        "CNNM": _text(record, "국명"),
        "SCNM": _text(record, "학명"),
        "CLSSC_SSTEM_INFO_ID": _classification_id(record),
        "GENUS_LATIN": _text(record, "속 영명(동정되는 부분까지 입력)"),
        "GENUS_KOR": _text(record, "속 국문"),
        "TTNM_LATIN": _text(record, "종 영명(동정되는 부분까지 입력)"),
        "TTNM_KOR": _text(record, "종 국문"),
    }


def _specs_values(record):
    return {
        "GNRAL_SPFTR_KOR": _text(record, "일반적특징(크기,체색과무늬,주요형질 등)"),
        "ECLG_SPFTR_KOR": _text(record, "생태적특징(서식지,먹이습성,행동습성,국내분포,국외분포 등)"),
    }


def insert_sql(record):
    identifier = _identifier(record.get(NEW_ID_COLUMN), NEW_ID_COLUMN)
    scnm = _scnm_values(record)
    columns = ["SPECS_ESSNT_INFO_ID", *scnm, "INDNT_TYPE", "FRST_REGISTER_ID", "FRST_REGIST_PNTTM"]
    values = [identifier, *(_literal(value) if key != "CLSSC_SSTEM_INFO_ID" else value for key, value in scnm.items()),
              "'01'", "'narisorg'", "NOW()"]
    first = f"INSERT INTO {SCNM_TABLE} ({', '.join(columns)}) VALUES ({', '.join(values)});"

    specs = _specs_values(record)
    columns = ["SPECS_ESSNT_ID", "SPECS_ESSNT_INFO_ID", *specs, "FRST_REGISTER_ID", "FRST_REGIST_PNTTM"]
    values = [identifier, identifier, *(_literal(value) for value in specs.values()), "'narisorg'", "NOW()"]
    second = f"INSERT INTO {SPECS_TABLE} ({', '.join(columns)}) VALUES ({', '.join(values)});"
    return first, second


def _update_statement(table, values, identifier):
    # 빈 셀은 기존 DB 값을 지우지 않도록 UPDATE 대상에서 제외한다.
    assignments = []
    for column, value in values.items():
        if clean_master_value(value):
            literal = value if column == "CLSSC_SSTEM_INFO_ID" else _literal(value)
            assignments.append(f"{column} = {literal}")
    if not assignments:
        return ""
    assignments.extend(["LAST_UPDUSR_ID = 'narisorg'", "LAST_UPDT_PNTTM = NOW()"])
    return f"UPDATE {table} SET {', '.join(assignments)} WHERE SPECS_ESSNT_INFO_ID = {identifier};"


def update_sql(record):
    identifier = _identifier(record.get("기존ID값"), "기존ID값")
    return (
        _update_statement(SCNM_TABLE, _scnm_values(record), identifier),
        _update_statement(SPECS_TABLE, _specs_values(record), identifier),
    )


def prepare_species_outputs(records, existing_ids=()):
    new_records, existing_records, used_new_ids = [], [], set()
    existing_ids = {clean_master_value(value) for value in existing_ids if clean_master_value(value)}
    for row_number, source in enumerate(records, 1):
        record = dict(source)
        if _text(record, "기존ID값"):
            statements = update_sql(record)
            record["SQL_SCNM_INFO"], record["SQL_SPECS_INFO"] = statements
            existing_records.append(record)
            continue

        new_id = _identifier(record.get(NEW_ID_COLUMN), f"{row_number}행 {NEW_ID_COLUMN}")
        if new_id in used_new_ids:
            raise ValueError(f"신규ID값이 중복되었습니다: {new_id}")
        if new_id in existing_ids:
            raise ValueError(f"신규ID값이 기존 종 ID와 중복되었습니다: {new_id}")
        used_new_ids.add(new_id)
        record[NEW_ID_COLUMN] = new_id
        first, second = insert_sql(record)
        record["SQL_SCNM_INFO"], record["SQL_SPECS_INFO"] = first, second
        new_records.append(record)
    return new_records, existing_records


def export_species_outputs(path, records, columns, existing_ids=()):
    path = Path(path)
    new_records, existing_records = prepare_species_outputs(records, existing_ids)
    output_columns = list(columns) + ["SQL_SCNM_INFO", "SQL_SPECS_INFO"]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(new_records, columns=output_columns).to_excel(writer, sheet_name="신규_INSERT", index=False)
        pd.DataFrame(existing_records, columns=output_columns).to_excel(writer, sheet_name="기존_업데이트", index=False)

    sql_path = path.with_suffix(".sql")
    lines = ["-- 신규 종 INSERT", "BEGIN;"]
    for record in new_records:
        lines.extend([record["SQL_SCNM_INFO"], record["SQL_SPECS_INFO"]])
    lines.extend(["", "-- 기존 종 UPDATE"])
    for record in existing_records:
        lines.extend(statement for statement in (record["SQL_SCNM_INFO"], record["SQL_SPECS_INFO"]) if statement)
    lines.extend(["COMMIT;", ""])
    sql_path.write_text("\n".join(lines), encoding="utf-8")
    return {"excel": path, "sql": sql_path, "new": len(new_records), "existing": len(existing_records)}
