"""Regression for Excel repair when a measurement family has no records."""
from io import BytesIO
from zipfile import ZipFile
import posixpath
from lxml import etree as E
from openpyxl import load_workbook
from bench_industrial import backend, seed
from excel_dashboards import slicer_cache

FAMILIES = ("Apoyos", "Levas", "chatter Levas", "Chatter apoyos")
DASHBOARDS = ("Dashboard Apoyos", "Dashboard Levas", "Dashboard Chatter Levas", "Dashboard Chatter Apoyos")
SLICER_COUNTS = (5, 6, 6, 6)

def verify(book, empty, daily, all_ok=False):
    with ZipFile(BytesIO(book)) as z:
        assert z.testzip() is None
        names = set(z.namelist())
        def xml(name): return E.fromstring(z.read(name))
        for name in names:
            if name.endswith((".xml",".rels")):
                root=xml(name)
                if name.endswith(".rels"):
                    for rel in root:
                        if rel.get("TargetMode")=="External": continue
                        t=rel.get("Target")
                        dest=t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(name)), t))
                        assert dest in names, (name,dest)
        wb=xml("xl/workbook.xml")
        assert [s.get("name") for s in wb.find("{*}sheets")][-4:]==list(DASHBOARDS)
        # No header-only structured table or its autofilter is permitted.
        data_tables={}
        for name in names:
            if name.startswith("xl/tables/") and name.endswith(".xml"):
                table=xml(name)
                assert int(table.get("ref").split(":")[-1].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))>1
                assert table.find("{*}autoFilter").get("ref")==table.get("ref")
                data_tables[table.get("name")]=name
        for n,family in enumerate(FAMILIES,1):
            source=xml(f"xl/worksheets/sheet{n}.xml")
            key="Tbl_"+family.replace(" ","_")
            assert (key in data_tables)==(n not in empty)
            assert (source.find("{*}tableParts") is not None)==(n not in empty)
        if all_ok:
            assert "Tbl_Nok" not in data_tables
            assert xml("xl/worksheets/sheet5.xml").find("{*}tableParts") is None
        base=8 if daily else 7
        for n in range(1,5):
            sheet=xml(f"xl/worksheets/sheet{base+n}.xml")
            assert (f"xl/pivotTables/pivotTable{n}.xml" in names)==(n not in empty)
            assert (f"xl/slicers/slicer{n}.xml" in names)==(n not in empty)
            assert (f"xl/pivotCache/pivotCacheDefinition{n}.xml" in names)==(n not in empty)
            assert (f"xl/drawings/drawing{10+n}.xml" in names)==(n not in empty)
            if n in empty:
                assert sheet.find("{*}drawing") is None and sheet.find("{*}extLst") is None
                assert "Sin mediciones" in "".join(sheet.xpath("//*[local-name()='t']/text()"))
                assert not any(x.startswith(f"Filtro_{n}_") for x in wb.xpath("//*[local-name()='definedName']/@name"))
            else:
                assert sheet.find("{*}drawing") is not None
        caches=[xml(name) for name in names if name.startswith("xl/slicerCaches/") and name.endswith(".xml")]
        assert len(caches)==sum(SLICER_COUNTS[n-1] for n in range(1,5) if n not in empty)
        for cache in caches:
            items=cache.find(".//{*}items")
            assert len(items)>0 and int(items.get("count"))==len(items)
            assert cache.get("name").split("_")[1] not in {str(n) for n in empty}
        if 2 not in empty:
            pivot=xml("xl/pivotTables/rejections2.xml")
            for page in pivot.find("{*}pageFields"):
                f=pivot.find("{*}pivotFields")[int(page.get("fld"))]
                assert f.get("multipleItemSelectionAllowed")=="1" and page.get("item") is None
            assert pivot.find("{*}dataFields")[0].get("baseField")=="0"
    wb=load_workbook(BytesIO(book),read_only=True)
    try:
        assert wb.sheetnames[-4:]==list(DASHBOARDS)
    finally: wb.close()

def run():
    # Same missing family as the reported repair; then no Apoyos/Levas;
    # then only Apoyos. Exercise daily and regular export.
    for empty,daily in [({3},True),({1,2},False),({2,3,4},False)]:
        db=backend.initialize(":memory:")
        seed(db,1,3)
        for n in empty:
            db.execute("DELETE FROM measurements WHERE family=?",(FAMILIES[n-1],))
        all_ok=empty=={2,3,4}
        if all_ok:db.execute("UPDATE measurements SET result='Ok'")
        db.execute("UPDATE pieces SET nrows=(SELECT COUNT(*) FROM measurements WHERE piece=pieces.id)")
        db.commit()
        warnings=[]
        book=backend.export_excel(db,"Acumulado",on_warning=warnings.append,daily_report=daily,daily_sample=daily)
        db.close()
        assert not warnings,warnings
        verify(book,empty,daily,all_ok)
        print("PASS missing families", sorted(empty), "daily", daily)
    try:
        slicer_cache(1,"Test","Test",{}, {},1)
    except ValueError:
        pass
    else:
        raise AssertionError("Empty slicer cache accepted")

if __name__=="__main__":
    run()
