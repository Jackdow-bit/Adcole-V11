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
        db.execute(f"UPDATE measurements SET result='Nok' WHERE family=? AND characteristic=? AND {col}=? AND piece=2",(family,first,point))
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
        assert len(button_styles)==len(extended)==int(extended.get("count"))==8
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
            assert all(c.get("style")=="SlicerStyleLight1" for c in xml(f"slicers/slicer{n}"))
        for n,positions in ((1,APOYO_IDS),(2,list(range(1,17)))):
            sheet=xml(f"worksheets/sheet{7+n}")
            start=32 if n==1 else 25
            with z.open(f"xl/worksheets/sheet{n}.xml") as stream:
                detail=list(rows(stream))[1:]
            first=detail[0]
            selected=[5] if n==1 else [5,7]
            filtered=[r for r in detail if all(r[j]==first[j] for j in selected)]
            axis=4 if n==1 else 3
            counts=Counter(r[axis] for r in filtered if r[8]=="Nok")
            def cell(ref):
                return sheet.find(f'.//{{*}}c[@r="{ref}"]')
            def number(ref):
                return float(cell(ref).findtext("{*}v"))
            for i,pos in enumerate(positions,17 if n==1 else 2):
                ref=f"{get_column_letter(i)}{start+2}"
                assert number(ref)==counts[pos]
                assert "GETPIVOTDATA" in cell(ref).findtext("{*}f")
            assert sum(counts.values())>0
            assert sheet.find("{*}conditionalFormatting") is not None
            helper=xml(f"pivotTables/rejections{n}")
            assert helper.get("cacheId")==str(n)
            assert helper.find("{*}dataFields")[0].get("subtotal")=="count"
            assert helper.find("{*}dataFields")[0].get("fld")=="8"
        sheet=xml("worksheets/sheet8")
        assert all(sheet.find(f'.//{{*}}row[@r="{r}"]').get("ht")=="9" for r in range(3,11))
        assert all(sheet.find(f'.//{{*}}row[@r="{r}"]').get("ht")=="34" for r in (1,2))
        with z.open("xl/worksheets/sheet1.xml") as stream:
            detail=list(rows(stream))[1:]
        lot=Lot()
        for record in detail: lot.observe(record)
        ranking=lot.ranking()[:8]
        bars=xml("charts/capability")
        assert bars.findtext(".//{*}barChart/{*}ser/{*}val/{*}numRef/{*}f").endswith("$AD$15:$AD$22")
        for i,row in enumerate(ranking,15):
            val=sheet.find(f'.//{{*}}c[@r="AD{i}"]').findtext("{*}v")
            assert isclose(float(val),row[-1])
        assert [float(pt[0].text) for pt in bars.findall(".//{*}lineChart/{*}ser/{*}val//{*}pt")]==[1.33]*8
        hist=xml("charts/histogram")
        freq=[float(pt[0].text) for pt in hist.findall(".//{*}barChart/{*}ser/{*}val//{*}pt")]
        initial=[(r[1],r[4],r[6],r[10],r[9]) for r in detail if r[5]==detail[0][5]]
        assert sum(freq)==len(initial)
        direction=xml("charts/direction")
        actual=[int(pt[0].text) for pt in direction.findall(".//{*}barChart/{*}ser/{*}val//{*}pt")]
        assert actual==[sum(x is not None and hi is not None and x>hi for _,_,x,hi,lo in initial),
                        sum(x is not None and lo is not None and x<lo for _,_,x,hi,lo in initial)]
        assert hist.findtext(".//{*}barChart/{*}ser/{*}val/{*}numRef/{*}f").endswith("$AM$25:$AM$40")
        assert len({c.get("r") for c in sheet.findall(".//{*}c")})==len(sheet.findall(".//{*}c"))
        # Native drawings must fit the executive canvas and never overlap.
        drawing=xml("drawings/drawing11")
        rects=[]
        native_header=[]
        for anchor in drawing:
            start,end=anchor[0],anchor[1]
            x,y=int(start[0].text),int(start[2].text)
            x2,y2=int(end[0].text),int(end[2].text)
            assert 0<=x<x2<=24 and 0<=y<y2<=50
            if anchor.find("{*}pic") is not None:
                assert (x,y,x2,y2)==(0,0,24,2)
                assert anchor.find(".//{*}blip") is not None
                native_header.append("image")
                continue
            if anchor.find("{*}sp") is not None:
                assert (x,y,x2,y2)==(4,1,7,2)
                assert anchor.find(".//{*}cNvSpPr").get("txBox")=="1"
                timestamp=anchor.findtext(".//{*}txBody/{*}p/{*}r/{*}t")
                assert timestamp in "".join(sheet.find('.//{*}c[@r="A2"]').itertext())
                pr=anchor.find(".//{*}txBody/{*}p/{*}r/{*}rPr")
                assert (pr.get("sz"),pr.get("b"))==("1100","0")
                assert pr.find(".//{*}srgbClr").get("val")=="C6D7E6"
                assert pr.find("{*}latin").get("typeface")=="Arial"
                native_header.append("date")
                continue
            slicer=anchor.find(".//{*}slicer")
            if slicer is not None:
                j=int(slicer.get("name").rsplit("_",1)[1])
                col,w,_=APOYOS_SLICER_LAYOUT[j]
                assert (x,y,x2,y2)==(col,2,col+w-1,9)
                assert (start[1].text,end[1].text)==("38100","523875")
                assert (start[3].text,end[3].text)==("28575","76200")
            for a,b,c,d in rects:
                assert x2<=a or c<=x or y2<=b or d<=y
            rects.append((x,y,x2,y2))
        assert len(rects)==9 # 5 slicers + 4 editable charts
        assert native_header==["image","date"]
        header=sheet.find('.//{*}c[@r="A2"]')
        label="".join(header.itertext())
        assert "ANÁLISIS DIMENSIONAL" in label and "REPORTE ADCOLE · GENERADO" in label
        assert "INTELIGENCIA DIMENSIONAL" not in label
        assert "01 / APOYOS" not in "".join(sheet.find('.//{*}row[@r="1"]').itertext())

        assert len(hist.findall(".//{*}scatterChart/{*}ser"))==2
        assert len(xml("charts/chart11").findall(".//{*}lineChart/{*}ser"))==4
        assert histogram_data([(1,"A",5,10,0),(2,"B",6,9,1)])[3:5]==(None,None)


if __name__ == "__main__":
    test_limits()
    test_sample()
    print("OK Apoyos: statistics, source status, profile, distribution, Ppk")

