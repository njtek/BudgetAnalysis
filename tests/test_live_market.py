from datetime import date

from budget import live_market as L

CSV = """Index Name,Index Date,Open Index Value,High Index Value,Low Index Value,Closing Index Value,Points Change,Change(%)
Nifty 50,01-02-2030,1,1,1,{n},-2,{p}
Nifty Capital Markets,01-02-2030,1,1,1,90,-10,-10
Nifty Odd,01-02-2030,1,1,1,-,-,-
Nifty 10 yr Benchmark G-Sec (Clean Price),01-02-2030,1,1,1,880,0,{b}
"""


def test_parse_and_moves(monkeypatch):
    days = {date(2030, 2, 1): L.parse_nse(CSV.format(n=98, p=-2, b=0)), date(2030, 2, 4): L.parse_nse(CSV.format(n=99, p=1.02, b=-.4)),
            date(2030, 2, 8): L.parse_nse(CSV.format(n=105, p=1, b=0))}
    assert "Nifty Odd" not in days[date(2030, 2, 1)]
    monkeypatch.setattr(L, "closes", lambda d, timeout=10: days.get(d, {}))
    monkeypatch.setattr(L.session, "__defaults__", (1, 5, None, lambda d: days.get(d, {})))
    monkeypatch.setattr(L, "rupee", lambda d: None)
    got = L.fetch(2030, today=date(2030, 3, 1))
    assert (got["date"], got["next_date"], got["week_date"]) == (date(2030, 2, 1), date(2030, 2, 4), date(2030, 2, 8))
    assert L.move(got, "Nifty 50") == -2 and L.bonds(got) == (date(2030, 2, 4), -.4)
    assert round(L.since(got, "Nifty 50"), 1) == 5.0  # 100 before the Budget
    assert L.fetch(2030, today=date(2030, 1, 5)) is None  # Budget not presented yet


def test_budget_day_after_an_election():
    assert L.budget_day(2024) == date(2024, 7, 23) and L.budget_day(2031) == date(2031, 2, 1)


def test_intraday_uses_nse_previous_close(monkeypatch):
    now = L.datetime(2030, 2, 1, 11, 0, tzinfo=L.IST).timestamp()

    class R:
        def json(self):
            return {"chart": {"result": [{"meta": {"regularMarketTime": now, "regularMarketPrice": 102.0, "regularMarketChangePercent": 0.4}}]}}

    monkeypatch.setattr(L, "_get", lambda url, timeout: R())
    got = L.intraday(date(2030, 2, 1), before={"Nifty Auto": (100.0, 1.0)})
    assert round(got["Nifty Auto"][1], 6) == 2.0 and got["Sensex"][1] == 0.4  # NSE close first, Yahoo's own figure if NSE has none
    assert L.intraday(date(2030, 2, 2), before={}) == {}  # yesterday's prices are not today's
