"""Cross-check industrial details, caches and chart points without saving in Excel."""

from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile
import posixpath
import os
import sys

from lxml import etree as E
from bench_industrial import COUNTS, backend, core, measurements, seed
from excel_dashboards import rows, S, RID


def atom(x):
    return float(x.get("v")) if x.tag.endswith("}n") else x.get("v")


def records(stream, shared, count):
    context = E.iterparse(stream, events=("start", "end"))
    event, root = next(context)
    assert (
        root.tag == "{" + S + "}pivotCacheRecords" and int(root.get("count")) == count
    )
    for event, node in context:
        if event == "end" and node.tag.endswith("}r"):
            yield [
                shared[j][int(x.get("v"))] if x.tag.endswith("}x") else atom(x)
                for j, x in enumerate(node)
            ]
            node.clear()
            while node.getprevious() is not None:
                del node.getparent()[0]


def expected(pieces, family):
    for i in pieces:
        status = "Nok" if i % 3 == 1 else "Ok"
        for (
            piece,
            file,
            line,
            fam,
            cam,
            support,
            char,
            val,
            area,
            result,
            lo,
            hi,
        ) in measurements(i):
            if fam == family:
                yield [
                    file,
                    piece,
                    line,
                    int(cam) if cam else None,
                    support,
                    char,
                    val,
                    area,
                    result,
                    lo,
                    hi,
                    status,
                ]


def verify_connections(z):
    """Follow actual package links from workbook to controls and shared cache."""

    def links(path):
        folder, name = posixpath.split(path)
        rels = E.fromstring(z.read(f"{folder}/_rels/{name}.rels"))
        by_id = {}
        for rel in rels:
            target = posixpath.normpath(
                posixpath.join(folder, rel.get("Target"))
            ).lstrip("/")
            assert target in z.namelist()
            by_id[rel.get("Id")] = (rel.get("Type").rsplit("/", 1)[1], target)
        assert len(by_id) == len(rels)
        return by_id

    wb = E.fromstring(z.read("xl/workbook.xml"))
    refs = links("xl/workbook.xml")
    assert {refs[x.get(RID)] for x in wb.find(".//{*}slicerCaches")} == {
        ("slicerCache", f"xl/slicerCaches/slicerCache{i}.xml") for i in range(1, 24)
    }
    cap = links("xl/worksheets/sheet7.xml")
    drawing = next(target for kind, target in cap.values() if kind == "drawing")
    graph = next(target for kind, target in links(drawing).values() if kind == "chart")
    assert E.fromstring(z.read(graph)).find(".//{*}barChart") is not None
    assert len(z.namelist()) == len(set(z.namelist()))
    sheet_base = len(wb.find("{*}sheets")) - 4
    for n in range(1, 5):
        sheet = wb.find("{*}sheets")[sheet_base - 1 + n]
        tab = sheet_base + n
        assert int(sheet.get("sheetId")) == tab
        path = f"xl/worksheets/sheet{tab}.xml"
        assert refs[sheet.get(RID)] == ("worksheet", path)
        rels = links(path)
        pivot = f"xl/pivotTables/pivotTable{n}.xml"
        drawing = f"xl/drawings/drawing{n+10}.xml"
        expected_rels = {
            ("pivotTable", pivot),
            ("drawing", drawing),
            ("slicer", f"xl/slicers/slicer{n}.xml"),
        }
        if n in (1,2):
            expected_rels.add(("pivotTable",f"xl/pivotTables/rejections{n}.xml"))
        assert set(rels.values()) == expected_rels
        graphs = [("chart", f"xl/charts/chart{n+10}.xml")]
        if n == 1:
            graphs.append(("chart", "xl/charts/histogram.xml"))
            graphs.append(("chart", "xl/charts/capability.xml"))
            graphs.append(("chart", "xl/charts/direction.xml"))
            graphs.append(("image", "xl/media/engicom_header_apoyos.jpg"))
        assert list(links(drawing).values()) == graphs
        definition = f"xl/pivotCache/pivotCacheDefinition{n}.xml"
        ref = wb.find(f".//{{*}}pivotCache[@cacheId='{n}']")
        assert refs[ref.get(RID)] == ("pivotCacheDefinition", definition)
        assert list(links(pivot).values()) == [refs[ref.get(RID)]]
        assert list(links(definition).values()) == [
            ("pivotCacheRecords", f"xl/pivotCache/pivotCacheRecords{n}.xml")
        ]


def check_labels(series, pieces, points):
    """Check every category and the piece boundary labels in each chart series."""
    for item in series:
        levels = item.findall("{*}cat//{*}lvl")
        assert len(levels) == 2
        assert [(int(pt.get("idx")), pt[0].text) for pt in levels[0]] == [
            (idx * len(points) + pos, str(point))
            for idx, _ in enumerate(pieces)
            for pos, point in enumerate(points)
        ]
        assert [(int(pt.get("idx")), pt[0].text) for pt in levels[1]] == [
            (idx * len(points), str(piece)) for idx, piece in enumerate(pieces)
        ]


def verify(path, pieces):
    with ZipFile(path) as z:

        def xml(name):
            return E.fromstring(z.read("xl/" + name + ".xml"))

        verify_connections(z)
        wb = xml("workbook")
        sheet_base = len(wb.find("{*}sheets")) - 4
        assert sheet_base in (7,8)
        if sheet_base==8:
            assert wb.find("{*}sheets")[7].get("name") == "Daily Quality Report"
        assert len(wb.find(".//{*}slicerCaches")) == 23
        caches = {
            node.get("name"): node
            for node in (xml(f"slicerCaches/slicerCache{i}") for i in range(1, 24))
        }
        used = set()
        ids = set()
        total = 0
        for n, per_piece in enumerate(COUNTS, 1):
            count = per_piece * len(pieces)
            family = backend.FAMILIES[n - 1]
            axis = 4 if n in (1, 4) else 3
            source = xml(f"tables/table{n}")
            d = xml(f"pivotCache/pivotCacheDefinition{n}")
            assert (
                d.find(".//{*}worksheetSource").get("name")
                == source.get("displayName")
                == "Tbl_" + family.replace(" ", "_")
            )
            assert source.get("ref") == f"A1:L{1+count}"
            assert int(d.get("recordCount")) == count
            fields = d.find("{*}cacheFields")
            names = [f.get("name") for f in fields]
            shared = [[atom(x) for x in f[0]] for f in fields]
            assert shared[1] == list(pieces)
            cache_id = d.find(".//{*}pivotCacheDefinition").get("pivotCacheId")
            assert cache_id not in ids
            ids.add(cache_id)
            p = xml(f"pivotTables/pivotTable{n}")
            assert p.get("cacheId") == str(n)
            assert [int(x.get("x")) for x in p.find("{*}rowFields")] == [1, axis]
            dimensions = [5] if n == 1 else [5, 7]
            assert [int(x.get("x")) for x in p.find("{*}colFields")] == dimensions + [
                -2
            ]
            assert [x.get("subtotal") for x in p.find("{*}dataFields")] == [
                "average",
                "max",
                "min",
            ]
            points = (
                core.APOYO_IDS
                if n == 1
                else core.APOYO_IDS[1:6] if n == 4 else list(range(1, 17))
            )
            for j, values in ((1, list(pieces)), (axis, points)):
                items = p.find("{*}pivotFields")[j].find("{*}items")
                assert [shared[j][int(x.get("x"))] for x in items] == values
            panel = xml(f"slicers/slicer{n}")
            draw = xml(f"drawings/drawing{n+10}")
            assert {x.get("name") for x in draw.findall(".//{*}slicer")} == {
                x.get("name") for x in panel
            }
            assert len(panel) == len(dimensions) + 4
            selected = {}
            for control, j in zip(panel, dimensions + [1, axis, 2, 8], strict=True):
                key = control.get("cache")
                assert key not in used
                used.add(key)
                sc = caches[key]
                assert sc.get("sourceName") == names[j]
                targets = sc.findall(".//{*}pivotTable")
                assert (
                    len(targets) == (2 if n in (1,2) else 1)
                    and targets[0].get("name") == p.get("name")
                    and targets[0].get("tabId") == str(n + sheet_base)
                )
                if n in (1,2):
                    assert targets[1].get("name")==f"Rechazos{n}"
                    assert targets[1].get("tabId")==str(n+sheet_base)
                assert sc.find(".//{*}tabular").get("pivotCacheId") == cache_id
                items = sc.find(".//{*}items")
                indices = [int(item.get("x")) for item in items]
                assert sorted(indices) == list(range(len(shared[j])))
                if j in (axis, 1):
                    assert [shared[j][k] for k in indices] == (
                        points if j == axis else list(pieces)
                    )
                if j in dimensions or (n==1 and j==2):
                    active = [k for k, x in zip(indices, items) if x.get("s") == "1"]
                    visible = [
                        int(x.get("x"))
                        for x in p.find("{*}pivotFields")[j][0]
                        if x.get("h") != "1"
                    ]
                    assert active == visible and len(active) == 1
                    selected[j] = shared[j][active[0]]
            # Compare every decoded field with the detail and deterministic inputs.
            initial = []
            with z.open(f"xl/worksheets/sheet{n}.xml") as detail, z.open(
                f"xl/pivotCache/pivotCacheRecords{n}.xml"
            ) as cache:
                source_rows = rows(detail)
                assert next(source_rows) == names
                last = None
                seen = set()
                for r, row, ref in zip(
                    records(cache, shared, count),
                    source_rows,
                    expected(pieces, family),
                    strict=True,
                ):
                    assert r == row == ref, (r, row, ref)
                    total += 1
                    if last != r[1]:
                        last = r[1]
                        seen.clear()
                    group = (r[axis], r[5], r[7])
                    assert group not in seen
                    seen.add(group)
                    if all(r[j] == v for j, v in selected.items()):
                        initial.append((r[1], r[axis], r[6], r[10], r[9]))
            initial_pieces=[i for i in pieces if n!=1 or backend.SCOPES[1+(i-1)%2]==selected[2]]
            assert [(x[0], x[1]) for x in initial] == [
                (i, k) for i in initial_pieces for k in points
            ]
            chart = xml(f"charts/chart{n+10}")
            if n != 1:
                assert chart.findtext("{*}pivotSource/{*}name").endswith(
                    wb.find("{*}sheets")[sheet_base - 1 + n].get("name") + "!" + p.get("name")
                )
            if n==1:
                assert chart.find("{*}pivotSource") is None
                series=chart.findall(".//{*}scatterChart/{*}ser")
                assert len(series)==11
                page=xml(f"worksheets/sheet{sheet_base+n}")
                for row_index,expected_row in enumerate(initial,55):
                    values=[]
                    for col in "ABCDE":
                        c=page.find(f'.//{{*}}c[@r="{col}{row_index}"]')
                        value=c.findtext("{*}v")
                        values.append(float(value) if value is not None else c.findtext("{*}is/{*}t"))
                    assert values==list(expected_row), (values,expected_row)
                assert page.find('.//{*}c[@r="BF4"]/{*}f').text==f"COUNT(C55:C{54+7*max(30,len(pieces))})"
            else:
                series = chart.findall(".//{*}lineChart/{*}ser")
                assert len(series)==3
                check_labels(series,pieces,points)
                for k, ser in enumerate(series,2):
                    values=ser.findall("{*}val//{*}pt")
                    assert [(int(x.get("idx")),float(x[0].text)) for x in values]==[(i,v[k]) for i,v in enumerate(initial) if v[k] is not None]
        assert len(used) == len(caches) == 23
        assert total == len(pieces) * 398
        with z.open("xl/worksheets/sheet5.xml") as stream:
            nok = rows(stream)
            next(nok)
            assert sum(1 for row in nok if row[8] == "Nok") == 4 * sum(
                i % 3 == 1 for i in pieces
            )
        print("OK", len(pieces), total, "23 slicers", flush=True)


def test_incremental():
    db = backend.initialize(":memory:")
    seed(db, 1, 2)
    verify(BytesIO(backend.export_excel(db, "Acumulado")), [1, 2])
    seed(db, 3, 4)
    for scope, pieces in [
        ("Acumulado", [1, 2, 3, 4]),
        ("Línea 1", [1, 3]),
        ("Línea 2", [2, 4]),
    ]:
        verify(BytesIO(backend.export_excel(db, scope)), pieces)
    db.close()


def test_memory():
    db = backend.initialize(":memory:")
    seed(db, 1, 2)
    messages = []
    with patch.dict(os.environ, ENGICOM_DASHBOARD_MIB="1"), patch(
        "excel_dashboards.integrate"
    ) as integrate:
        result = backend.export_excel(db, "Acumulado", on_warning=messages.append)
        integrate.assert_not_called()
    assert "Memoria" in messages[0]
    with ZipFile(BytesIO(result)) as z:
        assert len(E.fromstring(z.read("xl/workbook.xml")).find("{*}sheets")) == 7
        assert not any("pivot" in name for name in z.namelist())
    db.close()


def industrial_pdf(path, i):
    """Two pages with the Adcole sections consumed by parse_pdf."""
    from reportlab.pdfgen.canvas import Canvas

    pdf = Canvas(str(path), pagesize=(1200, 1000))
    values = {}
    for _, _, _, family, cam, point, _, val, area, status, *_ in measurements(i):
        token = f"{val:.8f}" + ("#" if status == "Nok" else "")
        values.setdefault((family, cam or point, area), []).append(token)
    lines = ["Gage ID: " + ("8377" if i % 2 else "8375"), "MAIN JOURNALS:"]
    for point in core.APOYO_IDS:
        lines.append(point + " 20 " + " ".join(values["Apoyos", point, "Apoyos"]))
    lines.append("LOBES:")
    for k in range(1, 17):
        lines.append(f"{k}: EXH-{k} " + " ".join(values["Levas", str(k), "Levas"]))
    lines.append("CHATTER:")
    for k in range(1, 17):
        tokens = [
            x + " 0"
            for area in ("Base Circle", "Lift Area")
            for x in values["chatter Levas", str(k), area]
        ]
        lines.append(f"{k}: " + " ".join(tokens))
    for k, line in enumerate(lines):
        pdf.drawString(20, 970 - k * 20, line)
    pdf.showPage()
    pdf.drawString(20, 965, "CHATTER: ---- Journals ----")
    for k, point in enumerate(core.APOYO_IDS[1:6], 1):
        tokens = [x + " 0" for x in values["Chatter apoyos", point, "Chatter apoyos"]]
        pdf.drawString(20, 965 - k * 20, f"{k}: " + " ".join(tokens))
    pdf.save()


def test_pdf_incremental():
    from tempfile import TemporaryDirectory

    with TemporaryDirectory() as folder:
        paths = []
        for i in (1, 2):
            path = Path(folder) / f"ADCOLE_{i:06d}.pdf"
            industrial_pdf(path, i)
            paths.append(path)
        database = str(Path(folder) / "session.sqlite")
        db = backend.initialize(database)
        assert backend.process(paths[:1], db)["accepted"] == 1
        verify(BytesIO(backend.export_excel(db, "Acumulado")), [1])
        db.close()
        db = backend.initialize(database)
        stats = backend.process(paths, db)
        assert stats["duplicates"] == stats["accepted"] == 1
        assert (
            db.execute(
                "SELECT COUNT(*) FROM measurements WHERE family!='Chatter Journal Ford'"
            ).fetchone()[0]
            == 796
        )
        verify(BytesIO(backend.export_excel(db, "Acumulado")), [1, 2])
        db.close()


if __name__ == "__main__":
    if len(sys.argv) == 1:
        test_pdf_incremental()
        test_incremental()
        test_memory()
    else:
        for arg in sys.argv[1:]:
            folder = Path(arg)
            verify(folder / "Engicom_Acumulado.xlsx", range(1, (int(folder.name) if folder.name.isdecimal() else 15) + 1))
            from test_daily_quality_report import verify_daily_package
            verify_daily_package(folder / "Engicom_Acumulado.xlsx")
        from test_daily_quality_report import test_daily
        test_daily()

