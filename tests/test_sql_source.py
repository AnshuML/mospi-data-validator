from pathlib import Path

from mospi_validator.sql_source import parse_sql_dump, sql_rows_to_plfs_records


def test_parse_insert_and_copy_sql_dump(tmp_path: Path) -> None:
    sql_file = tmp_path / "plfs_dump.sql"
    sql_file.write_text(
        """
        INSERT INTO public.plfs_data (year, month, state, sector, age_group, gender, value) VALUES
        ('2025', 'April', 'All India', 'rural', '15-29 years', 'male', 55.3),
        ('2025', 'April', 'All India', 'rural', '15-29 years', 'female', 21.2);

        COPY public.plfs_copy (year, state, sector, age_group, gender, value) FROM stdin;
        2023-24\tBihar\trural\tAll ages\tmale\t44.0
        \\.
        """,
        encoding="utf-8",
    )

    tables = parse_sql_dump(sql_file)
    assert "plfs_data" in tables
    assert "plfs_copy" in tables
    assert len(tables["plfs_data"]) == 2
    assert len(tables["plfs_copy"]) == 1

    recs = sql_rows_to_plfs_records(tables["plfs_data"])
    assert recs[0].year == "2025"
    assert recs[0].month == "April"
    assert recs[0].value == 55.3
    assert recs[1].gender == "female"
    assert recs[1].value == 21.2
