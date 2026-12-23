"""Verify native journal chart caches and independent statistical controls."""

from math import isclose
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E

from excel_dashboards import (
    rows, APOYOS_SLICER_LAYOUT, APOYOS_SLICER_STYLE, APOYOS_SLICER_ROW_HEIGHT,
    APOYOS_SLICER_ACTIVE, X, S,
)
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
    from io import BytesIO
    from collections import Counter
    from openpyxl.utils import get_column_letter
    from bench_industrial import backend, seed
    from engicom_core import APOYO_IDS
    from supports import histogram_data
    db=backend.initialize(":memory:")
    seed(db,1,15)
    # Exercise filtered official rejections, including one within specification.
    for family,point in (("Apoyos","Aux:G"),("Levas",5)):
        col="apoyo" if family=="Apoyos" else "leva"
        # Source order determines the initially selected characteristic.
        first=db.execute("SELECT characteristic FROM measurements WHERE family=? ORDER BY piece,rowid LIMIT 1",(family,)).fetchone()[0]
        db.execute(f"UPDATE measurements SET result='Nok' WHERE family=? AND characteristic=? AND {col}=? AND piece=1",(family,first,point))
    db.commit()
    warnings=[]
    book=backend.export_excel(db,"Acumulado",on_warning=warnings.append)
    db.close()
    assert not warnings,warnings
    with ZipFile(BytesIO(book)) as z:
        def xml(name):
            return E.fromstring(z.read("xl/"+name+".xml"))
        assert z.testzip() is None
        assert len(xml("workbook").find("{*}sheets"))==11
        assert [x for x in z.namelist() if "/media/" in x] == ["xl/media/engicom_header_apoyos.jpg"]
        assert z.read("xl/media/engicom_header_apoyos.jpg").startswith(b"\xff\xd8")
        styles=xml("styles")
        table=styles.find(f'{{*}}tableStyles/{{*}}tableStyle[@name="{APOYOS_SLICER_STYLE}"]')
        assert table is not None and table.get("pivot")==table.get("table")=="0"
        assert {e.get("type") for e in table}=={"wholeTable","headerRow"}
        base_dxfs=styles.find(f"{{{S}}}dxfs")
        custom=styles.find(f'.//{{{X}}}slicerStyle[@name="{APOYOS_SLICER_STYLE}"]')
        extended=styles.find(f".//{{{X}}}dxfs")
        button_styles=custom.find(f"{{{X}}}slicerStyleElements")
        # DXFs must precede style definitions; explicit namespace prefix matches
        # Excel-generated custom-style extension ordering.
        assert extended.getparent().getnext() is custom.getparent().getparent()
        assert extended.prefix==custom.prefix=="x14"
        assert len(button_styles)==8
        assert len(extended)==int(extended.get("count"))==16
        assert len(base_dxfs)==int(base_dxfs.get("count"))
        for element in table:
            assert 0<=int(element.get("dxfId"))<len(base_dxfs)
        for element in button_styles:
            dxf=extended[int(element.get("dxfId"))]
            assert E.QName(dxf).namespace==S
            assert dxf.find("{*}font/{*}name").get("val")=="Arial"
            pattern=dxf.find("{*}fill/{*}patternFill")
            assert pattern.get("patternType") is None
            assert pattern.find("{*}fgColor") is None
            assert pattern.find("{*}bgColor") is not None
        reference=E.parse(str(Path(__file__).with_name("v15_design")/"styles.xml")).getroot()
        def structure(node):
            return (node.tag, dict(node.attrib), node.text, [structure(c) for c in node])
        assert structure(styles.find("{*}extLst"))==structure(reference.find("{*}extLst"))
        native_table=reference.find(f'{{*}}tableStyles/{{*}}tableStyle[@name="{APOYOS_SLICER_STYLE}"]')
        assert table.attrib==native_table.attrib
        for dst,src in zip(table,native_table):
            assert structure(base_dxfs[int(dst.get("dxfId"))]) == structure(reference.find("{*}dxfs")[int(src.get("dxfId"))])
        selected=button_styles.find('{*}slicerStyleElement[@type="selectedItemWithData"]')
        unselected=button_styles.find('{*}slicerStyleElement[@type="unselectedItemWithData"]')
        active=extended[int(selected.get("dxfId"))]
        idle=extended[int(unselected.get("dxfId"))]
        assert active.find('.//{*}bgColor').get("rgb")=="FF"+APOYOS_SLICER_ACTIVE=="FF10C7EF"
        assert idle.find('.//{*}bgColor').get("rgb")=="FF365D78"
        assert active.find('{*}font/{*}color').get("rgb")=="FF071B2A"
        assert idle.find('{*}font/{*}color').get("rgb")=="FFFFFFFF"
        for control in xml("slicers/slicer1"):
            j=int(control.get("name").rsplit("_",1)[1])
            assert control.get("style")==APOYOS_SLICER_STYLE
            assert int(control.get("columnCount"))==APOYOS_SLICER_LAYOUT[j][2]
            assert int(control.get("rowHeight"))==APOYOS_SLICER_ROW_HEIGHT[j]
        for n in (2,3,4):
            assert all(c.get("style")==APOYOS_SLICER_STYLE for c in xml(f"slicers/slicer{n}"))
        # V16 uses a piece/status pivot rather than the old point/status
        # helper. Independently verify official # piece IDs on initial line,
        # with the same selected characteristic and area.
        n=2
        sheet=xml(f"worksheets/sheet{7+n}")
        with z.open(f"xl/worksheets/sheet{n}.xml") as stream:detail=list(rows(stream))[1:]
        first=detail[0]
        filtered=[r for r in detail if all(r[j]==first[j] for j in (2,5,7))]
        expected={r[1] for r in filtered if r[8]=="Nok"}
        def cell(ref):return sheet.find(f'.//{{*}}c[@r="{ref}"]')
        def value(ref):
            c=cell(ref)
            if c is None:return None
            t=c.findtext("{*}is/{*}t")
            return t if t is not None else float(c.findtext("{*}v")) if c.findtext("{*}v") else None
        headers={value(c+"56"):c for c in ("BB","BC")}
        assert "Nok" in headers and expected
        actual={value(f"BA{r}") for r in range(57,57+len({x[1] for x in detail})) if (value(f"{headers['Nok']}{r}") or 0)>0}
        assert actual==expected
        assert "COUNTIF" in cell("L12").findtext("{*}f")
        assert sheet.find("{*}conditionalFormatting") is not None
        helper=xml(f"pivotTables/rejections{n}")
        assert helper.get("cacheId")==str(n)
        assert helper.find("{*}rowFields")[0].get("x")=="1"
        assert helper.find("{*}dataFields")[0].get("subtotal")=="count"
        assert helper.find("{*}dataFields")[0].get("fld")=="8"
        # V15 replaces the old Apoyos charts. The independent V15 checks
        # cover their population, formula ranges, capacity and native objects.
        from test_v15_base import verify_v15
        verify_v15(BytesIO(book),15)
        assert histogram_data([(1,"A",5,10,0),(2,"B",6,9,1)])[3:5]==(None,None)


if __name__ == "__main__":
    test_limits()
    test_sample()
    print("OK Apoyos: statistics, source status, profile, distribution, Ppk")


