"""Verify native journal chart caches and independent statistical controls."""

from math import isclose
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E

from excel_dashboards import rows
from supports import Lot, capability, outside


def test_limits():
    assert capability([], 0, 1) == capability([2], 0, 1) == (None, None)
    assert capability([1, 1], 0, 2) == (None, None)
    assert capability([1, 2, 3], None, None) == (None, None)
    assert capability([1, 2, 3], 0, 5) == (5 / 6, 2 / 3)
    assert capability([1, 2, 3], None, 5) == (None, 1)
    assert capability([1, 2, 3], 3, None) == (None, -1 / 3)
    assert outside(-1, 0, None) and outside(2, None, 1)
    assert not outside(None, 0, 1) and not outside(1, 0, 1)
    lot = Lot()
    for x, status in [(None, "Ok"), (2, "Ok"), (0, "Nok"), (1, "Nok")]:
        lot.observe(
            [None, 1, None, None, "Aux:G", "Diametro", x, "Apoyos", status, 0, 1, None]
        )
    assert (lot.n, lot.nok, len(lot.rejected), lot.out) == (3, 2, 1, 1)

    lot.observe(
        [None, 2, None, None, "Aux:G", "Diametro", None, "Apoyos", "Nok", 0, 1, None]
    )
    assert lot.rejected == lot.pieces == {1, 2}
    assert (lot.n, lot.nok, lot.ranking()[0][3]) == (4, 3, 3)


def test_sample():
    with ZipFile(Path(__file__).parent / "examples/Engicom_Acumulado.xlsx") as z:

        def xml(name):
            return E.fromstring(z.read("xl/" + name + ".xml"))

        assert z.testzip() is None
        assert len(xml("workbook").find("{*}sheets")) == 11
        assert not any("/media/" in name for name in z.namelist())
        sheet = xml("worksheets/sheet8")

        def value(ref):
            c = sheet.find(f'.//{{*}}c[@r="{ref}"]')
            return c.findtext("{*}is/{*}t") or float(c.findtext("{*}v"))

        assert [value(c + "4") for c in "ACEGIK"] == [15, 5, 10 / 15, 570, 5, 15]
        assert sum(value(f"I{i}") for i in range(25, 33)) == 105
        assert sum(value(f"E{i}") for i in range(26, 33)) == 15
        assert [value(f"A{i}") for i in range(26, 33)] == [
            "Aux:G",
            "1:A L",
            "1:A R",
            "2:C",
            "3:D",
            "4:E",
            "5:B",
        ]
        assert "ISNUMBER" in sheet.findtext('.//{*}c[@r="AA55"]/{*}f')
        with z.open("xl/worksheets/sheet1.xml") as stream:
            detail = list(rows(stream))[1:]
        ppk = []
        for r in range(15, 23):
            char = value(f"H{r}")
            lo, hi = map(float, value(f"I{r}").split(" / "))
            xs = [x[6] for x in detail if x[5] == char and x[9:11] == [lo, hi]]
            assert len(xs) == value(f"J{r}")
            mu = sum(xs) / len(xs)
            sd = (sum((x - mu) ** 2 for x in xs) / (len(xs) - 1)) ** 0.5
            assert isclose(value(f"K{r}"), (hi - lo) / (6 * sd))
            assert isclose(value(f"L{r}"), min(mu - lo, hi - mu) / (3 * sd))
            ppk.append(value(f"L{r}"))
        assert ppk == sorted(ppk, reverse=True)
        bars = xml("charts/capability")
        target = bars.findall(".//{*}lineChart/{*}ser/{*}val//{*}pt")
        assert [float(pt[0].text) for pt in target] == [1.33] * 8
        series = xml("charts/profile").findall(".//{*}lineChart/{*}ser")
        assert len(series) == 4
        red = series[-1]
        assert red.find(".//{*}marker//{*}srgbClr").get("val") == "FF3659"
        assert [int(pt.get("idx")) for pt in red.findall("{*}val//{*}pt")] == list(
            range(0, 105, 7)
        )
        assert all(x[8] == "Ok" for x in detail if x[5] == "Diametro")
        assert all(
            x[5] == "Roundness" and x[9] <= x[6] <= x[10]
            for x in detail
            if x[8] == "Nok"
        )


if __name__ == "__main__":
    test_limits()
    test_sample()
    print("OK Apoyos: statistics, source status, profile, distribution, Ppk")
