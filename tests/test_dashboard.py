import app


def test_demo_records_cover_four_periods():
    records = app.build_demo_records()
    assert len(records) == 32
    assert {record["period_key"] for record in records} == {
        "2026-T1",
        "2026-T2",
        "2026-T3",
        "2026-T4",
    }


def test_demo_records_have_valid_metrics():
    records = app.build_demo_records()
    assert len({record["analista"] for record in records}) == 8
    assert all(record["total_seguimientos"] > 0 for record in records)
    assert all(record["horas_conectado"] > 0 for record in records)
    assert all(0 <= record["efectividad"] <= 1 for record in records)


def test_period_name_parser():
    assert app.period_from_sheet_name("2026-3") == app.build_period(2026, 3)
    assert app.period_from_sheet_name("resumen") is None
