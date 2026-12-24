import json
from pathlib import Path

import pytest

from budget import deficit

FIX = Path(__file__).parent / "fixtures"
ROOT = Path(__file__).parents[1]
YEARS = range(2019, 2027)


def lines(y):
    return (FIX / f"financing_{y}.txt").read_text().splitlines()


def chart_words():
    return [tuple(w) for w in json.loads((FIX / "debt_trend_2026.json").read_text())]


@pytest.mark.parametrize("year", YEARS)
def test_rows_add_up_and_match_stored(year):
    out = deficit.parse_lines(lines(year))
    assert len(out["rows"]) >= 6
    for c in deficit.COLS:
        assert abs(sum(r[c] for r in out["rows"]) - out["total"][c]) <= 10
    stored = json.loads((ROOT / "data" / "parsed" / f"{year}_detail.json").read_text())
    assert stored["financing"] == out


def test_provisional_column_is_dropped():
    out = deficit.parse_lines(lines(2024))
    assert out["total"] == {"actual": 1737755, "be": 1786816, "re": 1734773, "be_next": 1613312}


def test_misread_row_is_rejected():
    bad = [l.replace("15385", "95385") for l in lines(2026)]
    with pytest.raises(ValueError):
        deficit.parse_lines(bad)


def test_debt_trend_from_chart():
    trend = deficit.parse_chart(chart_words())
    assert [d["fy"] for d in trend] == list(range(2017, 2027))
    assert trend[-1] == {"fy": 2026, "kind": "BE", "frbm": 55.6, "liabilities": 54.7}
    assert trend[-2]["kind"] == "RE" and trend[3]["frbm"] == 61.4
    assert deficit.parse_chart([w for w in chart_words() if w[0] != "55.6%"]) == []


def test_points():
    detail = json.loads((ROOT / "data" / "parsed" / "2026_detail.json").read_text())
    text = " ".join(t for *_, t in deficit.points(detail, 2026, "FY27", "FY26"))
    assert "77% of the deficit" in text
    assert "55.6% of GDP in FY27" in deficit.debt_points(detail["debt_trend"], 2026)[0][2]
    kinds, labels, data = deficit.history({2026: detail})
    assert data["market"][2026] == 1173210 + 130000 and kinds[2024] == "Actual"
