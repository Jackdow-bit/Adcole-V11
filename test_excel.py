"""Integration checks for generated workbooks. Never save them with openpyxl."""

import posixpath
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile
from lxml import etree as E
from reportlab.pdfgen.canvas import Canvas
from openpyxl import load_workbook
from bench_excel import seed, backend
from excel_dashboards import rows


def verify(base, native, n):
    with ZipFile(base) as old, ZipFile(native) as z:

        def xml(p):
            return E.fromstring(z.read("xl/" + p + ".xml"))

        assert z.testzip() is None
        assert len(z.namelist()) == len(set(z.namelist()))
        for p in old.namelist():
            if p.startswith(("xl/worksheets/", "xl/tables/")):
                assert z.read(p) == old.read(p)
        for p in z.namelist():
            if p.endswith(".rels"):
                links = E.fromstring(z.read(p))
                assert len(set(x.get("Id") for x in links)) == len(links)
                folder = posixpath.dirname(posixpath.dirname(p))
                for link in links:
                    target = posixpath.normpath(
                        posixpath.join(folder, link.get("Target"))
                    ).lstrip("/")
                    assert target in z.namelist(), target
            if p.endswith(".xml"):
                assert b"#REF!" not in z.read(p)
        wb = xml("workbook")
        assert len(wb.find("{*}sheets")) == 11
        assert len(wb.find(".//{*}slicerCaches")) == 23
        assert len(wb.find("{*}pivotCaches")) == 4
        caches = {
            c.get("name"): c
            for c in [xml(f"slicerCaches/slicerCache{i}") for i in range(1, 24)]
        }
        for i in range(1, 5):
            d = xml(f"pivotCache/pivotCacheDefinition{i}")
            assert d.get("refreshOnLoad") == "0"
            assert d.get("saveData") == "1"
            for j in (6, 9, 10):
                shared = d.find("{*}cacheFields")[j][0]
                assert shared.get("containsNumber") == "1"
                assert shared.get("containsString") == "0"
            assert d.find(".//{*}worksheetSource").get("name") == xml(
                f"tables/table{i}"
            ).get("displayName")
            fields = d.find("{*}cacheFields")
            records = xml(f"pivotCache/pivotCacheRecords{i}")
            assert len(records) == int(d.get("recordCount")) == 2 * n

            def decode(cell, j):
                if cell.tag.endswith("}x"):
                    cell = fields[j][0][int(cell.get("v"))]
                return (
                    float(cell.get("v")) if cell.tag.endswith("}n") else cell.get("v")
                )

            with z.open(f"xl/worksheets/sheet{i}.xml") as stream:
                it = rows(stream)
                assert next(it) == [f.get("name") for f in fields]
                seen = set()
                for record, row in zip(records, it, strict=True):
                    assert [decode(cell, j) for j, cell in enumerate(record)] == row
                    key = (row[1], row[4 if i in (1, 4) else 3])
                    assert key not in seen
                    seen.add(key)
                    assert row[0] == f"run{n}_{int(row[1])}.pdf"
                    assert row[8] == (
                        "Nok" if row[1] % 5 == 1 and key[1] in ("1", 1) else "Ok"
                    )
            p = xml(f"pivotTables/pivotTable{i}")
            assert [int(x.get("x")) for x in p.find("{*}rowFields")] == [
                1,
                4 if i in (1, 4) else 3,
            ]
            assert [x.get("subtotal") for x in p.find("{*}dataFields")] == [
                "average",
                "max",
                "min",
            ]
            chart = xml(f"charts/chart{i+10}")
            if i != 1:
                assert chart.findtext("{*}pivotSource/{*}name").endswith(
                    wb.find("{*}sheets")[6 + i].get("name") + "!" + p.get("name")
                )
            else:
                assert chart.find("{*}pivotSource") is None
            series = chart.findall(".//{*}lineChart/{*}ser")
            if i==1:
                assert len(chart.findall(".//{*}scatterChart/{*}ser"))==11
            else:
                assert len(series)==3
                assert len(series[2].findall("{*}val//{*}pt")) == (0 if i >= 3 else 2 * n)
            panel = xml(f"slicers/slicer{i}")
            assert len(panel) == (5 if i == 1 else 6)
            draw = xml(f"drawings/drawing{i+10}")
            assert {x.get("name") for x in draw.findall(".//{*}slicer")} == {
                x.get("name") for x in panel
            }
            for x in panel:
                cache = caches[x.get("cache")]
                assert cache.find(".//{*}pivotTable").get("name") == p.get("name")
                assert cache.find(".//{*}pivotTable").get("tabId") == str(7 + i)
                assert cache.find(".//{*}tabular").get("pivotCacheId") == d.find(
                    ".//{*}pivotCacheDefinition"
                ).get("pivotCacheId")
                shared = next(
                    f[0] for f in fields if f.get("name") == cache.get("sourceName")
                )
                assert sorted(
                    int(x.get("x")) for x in cache.find(".//{*}items")
                ) == list(range(len(shared)))
        with z.open("xl/worksheets/sheet5.xml") as stream:
            assert sum(1 for _ in rows(stream)) == 1 + 4 * ((n + 4) // 5)


def test_export():
    db = seed(15)
    base = backend.export_excel(db, "Acumulado", dashboards=False)
    native = backend.export_excel(db, "Acumulado")
    verify(BytesIO(base), BytesIO(native), 15)
    wb = load_workbook(BytesIO(native))
    assert [len(s._pivots) for s in wb.worksheets[7:]] == [2,2,1,1]
    assert [sum(c.pivotSource is not None for c in s._charts) for s in wb.worksheets[7:]] == [0,1,1,1]
    messages = []
    with patch("excel_dashboards.integrate", side_effect=RuntimeError("forced")):
        fallback = backend.export_excel(db, "Acumulado", on_warning=messages.append)
    assert len(load_workbook(BytesIO(fallback)).worksheets) == 7 and messages
    db.execute("UPDATE measurements SET characteristic='Cambio' WHERE line='Línea 1'")
    with ZipFile(BytesIO(backend.export_excel(db, "Línea 1"))) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml")
        assert (
            b"Cambio" in cache
            and b"Test" not in cache
            and "Línea 2".encode() not in cache
        )


def test_pdf():
    with TemporaryDirectory() as folder:
        path = Path(folder) / "pair.db"
        db = backend.initialize(path)
        paths = []
        for gage in (8377, 8375):
            pdf = Path(folder) / f"{gage}.pdf"
            c = Canvas(str(pdf))
            for i, line in enumerate(
                [
                    f"Gage ID: {gage}",
                    "MAIN JOURNALS:",
                    "1:A L 20 9.1 0.001# 0.002 0.003 0.004",
                    "LOBES:",
                ]
            ):
                c.drawString(50, 750 - i * 20, line)
            c.save()
            paths.append(pdf)
        assert backend.process(paths[:1], db)["accepted"] == 1
        db.close()
        db = backend.initialize(path)
        result = backend.process(paths, db)
        assert result["accepted"] == result["duplicates"] == 1
        assert db.execute(
            "SELECT line,measurement,result FROM measurements WHERE measurement IN (9.1,0.001) ORDER BY line,measurement"
        ).fetchall() == [
            (line, v, r)
            for line in ("Línea 1", "Línea 2")
            for v, r in [(0.001, "Nok"), (9.1, "Ok")]
        ]
        assert (
            len(
                load_workbook(BytesIO(backend.export_excel(db, "Acumulado"))).worksheets
            )
            == 11
        )
        db.close()


if __name__ == "__main__":
    test_export()
    test_pdf()
    for n in (1, 15, 60, 500, 1000, 2500):
        verify(f"/tmp/base{n}.xlsx", f"/tmp/native{n}.xlsx", n)
        print("OK", n, flush=True)

