"""Structural regression for ENG-V15-BASE-001; does not certify desktop Excel."""
from pathlib import Path
from zipfile import ZipFile
import posixpath
import re
from io import BytesIO
from collections import defaultdict
from statistics import mean, stdev
from excel_dashboards import rows
from lxml import etree as E
from openpyxl import load_workbook

def verify_v15(path, n, *, daily=False, line=None):
    with ZipFile(path) as z:
        assert z.testzip() is None
        names=z.namelist()
        assert len(names)==len(set(names))
        for name in names:
            if name.endswith((".xml",".rels")):
                node=E.fromstring(z.read(name))
                if name.endswith(".rels"):
                    base=posixpath.dirname(posixpath.dirname(name))
                    for rel in node:
                        if rel.get("TargetMode")=="External":continue
                        target=rel.get("Target")
                        resolved=target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base,target))
                        assert resolved in names, (name,target)
        assert sum(x.startswith("xl/slicerCaches/") and x.endswith(".xml") for x in names)==23
        assert sum(x.startswith("xl/pivotTables/") and x.endswith(".xml") for x in names)==11
        assert sum(x.startswith("xl/charts/") and x.endswith(".xml") for x in names)==(22 if daily else 17)
        page=E.fromstring(z.read(f"xl/worksheets/sheet{9 if daily else 8}.xml"))
        def val(addr,tag):
            return page.xpath(f"//*[local-name()='c' and @r='{addr}']/*[local-name()='{tag}']")
        # Fixed cards, complete populations and explicitly counted tails.
        for addr,ref in (("Q15","BW18"),("S15","BW19"),("U15","BW20"),("W15","BW21"),
                         ("P16","BW25"),("P27","BW24")):
            assert val(addr,"f")[0].text==ref
        assert "Fuera de escala" in val("Q30","f")[0].text
        assert "QUARTILE" in val("BF17","f")[0].text
        assert "QUARTILE" in val("BF18","f")[0].text
        # Concentration must never read BF17:BF22 (histogram statistics).
        for addr in ("P36","P37","T36","T37","P46"):
            expr=val(addr,"f")[0].text
            assert not re.search(r"BF(?:17|18|19|20|21|22)\b",expr)
        assert val("FU3","f")[0].text=='IF(COUNT(S35:T35)=0,"",SUM(S35:T35))'
        assert val("FW4","f")[0].text=='COUNTIF(FU3:FU7,">0")'
        assert "(FW6+FW7)/FW2" in val("T36","f")[0].text
        assert "FW6/FW2" in val("T37","f")[0].text and "FW7/FW2" in val("T37","f")[0].text
        assert val("ED2","is")[0].find("{*}t").text=="Nariz"
        assert val("ED9","is")[0].find("{*}t").text=="Apoyo 1"
        for addr in ("EF9","EG9"):
            expr=val(addr,"f")[0].text
            assert '"1:A L"' in expr and '"1:A R"' in expr and expr.count("COUNTIFS(")==2
        for addr in ("BF21","BF22","BV2","BV17","DQ2","DQ17"):
            assert "SUMPRODUCT" in val(addr,"f")[0].text
        assert ">=$BF$15" in val("BV2","f")[0].text
        assert "<=$BF$16" in val("BV17","f")[0].text
        assert "STDEV(" in val("BF11","f")[0].text
        assert set(("Q15:R15","S15:T16","U15:V16","W15:X15","Q30:X30")) <= {
            m.get("ref") for m in page.xpath("//*[local-name()='mergeCell']")}
        assert val("A33","f")[0].text=="FB9"
        assert val("E35","f") and val("A45","f") and val("A47","f")
        assert "INDEX($FG$2:$FG$77,FO2)" in val("EL2","f")[0].text
        assert val("FB2","f")[0].text=='IF(ISNUMBER(S12),S12,"")'
        assert val("FB3","f")[0].text=='IF(ISNUMBER(V12),V12,"")'
        assert "Media " in val("FA2","f")[0].text and "s " in val("FA2","f")[0].text
        assert "COUNT(" in val("ET2","f")[0].text
        capacity=max(30,n)
        assert val("CO"+str(7*capacity+1),"f")
        end=54+7*capacity
        assert f"BL${end}" in val("CO2","f")[0].text
        assert val("BF4","f")[0].text==f"COUNT(C55:C{end})"
        for formula in page.xpath("//*[local-name()='f']"):
            expression=formula.text or ""
            assert "#REF!" not in expression
            for finish in re.findall(r"Apoyos!\$[A-Z]+\$2:\$[A-Z]+\$(\d+)",expression):
                assert int(finish)==38*n+1, (formula.getparent().get("r"),finish)
            for start,finish in re.findall(r"\$?([A-Z]+)\$?55:\$?[A-Z]+\$?(\d+)\b",expression):
                # Running COUNTIF ranges starting at 55 intentionally end
                # at the current row rather than at full capacity.
                if start in ("C","B","BL","BG","D","E","DU","DS","DT","DP","DW","DX","DY","DZ","EA","EB","EC","AK") and int(finish)>55:
                    assert int(finish)<=end
                    if capacity!=30 and int(finish)==264:
                        assert formula.getparent().get("r").endswith("264"), (formula.getparent().get("r"),expression)
        for i in range(7):
            assert f"IF(1>BK{i+2}" in val(f"CO{2+i*capacity}","f")[0].text
            assert f"IF({capacity}>BK{i+2}" in val(f"CO{1+(i+1)*capacity}","f")[0].text
        assert val("C53","is")[0][0].text=="Diametro"
        actual_line=val("BA56","is")[0][0].text
        assert actual_line in ("Línea 1","Línea 2")
        if line is not None: assert actual_line==line
        with z.open("xl/worksheets/sheet1.xml") as source:
            detail=list(rows(source))[1:]
        assert len(detail)==38*n
        selected=[r for r in detail if r[2]==actual_line and r[5]=="Diametro"]
        assert int(val("BB56","v")[0].text)==len(selected)
        assert len([r for r in page.xpath("//*[local-name()='row']") if int(r.get("r"))>=55 and r.find("{*}c[@r='C"+r.get("r")+"']/{*}v") is not None])==len(selected)
        groups=defaultdict(list)
        for r in detail:
            groups[(r[2],r[4],r[5],r[9],r[10])].append(r[6])
        for i in range(2,78):
            l,p,c=(val(f"{col}{i}","is")[0][0].text for col in ("AN","AO","AP"))
            found=[(lo,hi,v) for (ln,pt,ch,lo,hi),v in groups.items() if (ln,pt,ch)==(l,p,c)]
            if len(found)!=1 or len(found[0][2])<2 or stdev(found[0][2])==0:
                assert not val(f"AQ{i}","v")
                continue
            lo,hi,v=found[0]
            if lo==0 and c not in ("Diametro","Taper"):lo=None
            sd=stdev(v);avg=mean(v)
            expect=min([x for x in ((hi-avg)/(3*sd) if hi is not None else None,(avg-lo)/(3*sd) if lo is not None else None) if x is not None])
            assert abs(float(val(f"AQ{i}","v")[0].text)-expect)<1e-8
            if lo is None or hi is None: assert not val(f"AR{i}","v")
            else: assert abs(float(val(f"AR{i}","v")[0].text)-(hi-lo)/(6*sd))<1e-8
        styles=E.fromstring(z.read("xl/styles.xml"))
        xfs=styles.find("{*}cellXfs")
        assert all(int(c.get("s",0))<len(xfs) for c in page.xpath("//*[local-name()='c']"))
        for name in ("chart11","histogram","capability","direction"):
            ch=E.fromstring(z.read("xl/charts/"+name+".xml"))
            assert ch.xpath("//*[local-name()='f']")
        drawing=E.fromstring(z.read("xl/drawings/drawing11.xml"))
        assert len(drawing.xpath("//*[local-name()='chart']"))==4
        assert len(drawing.xpath("//*[local-name()='slicer']"))==5
        hist=E.fromstring(z.read("xl/charts/histogram.xml"))
        assert not hist.xpath("//*[local-name()='dLbls']")
        assert len(hist.xpath("//*[local-name()='scatterChart']/*[local-name()='ser']"))==3
        assert len(hist.xpath("//*[local-name()='barChart']/*[local-name()='ser']"))==2
        for i in range(1,5):
            controls=E.fromstring(z.read(f"xl/slicers/slicer{i}.xml"))
            assert all(c.get("style")=="EngicomGodzillaNavy" for c in controls)
        dxfs=styles.xpath("//*[local-name()='dxfs' and namespace-uri()='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main']")
        assert len(dxfs)==1
        state=styles.xpath("//*[local-name()='slicerStyleElement' and @type='selectedItemWithData']")[0]
        fmt=dxfs[0][int(state.get("dxfId"))].find(".//{*}patternFill")
        assert fmt.get("patternType") is None
        assert fmt.find("{*}bgColor").get("rgb")=="FF10C7EF"
        assert dxfs[0].getparent().get("uri")=="{46F421CA-312F-682f-3DD2-61675219B42D}"

        profile=E.fromstring(z.read("xl/charts/chart11.xml"))
        assert len(profile.xpath("//*[local-name()='scatterChart']/*[local-name()='ser']"))==11
        assert f"'Dashboard Apoyos'!$CU$2:$CU${capacity+1}" in [x.text for x in profile.xpath("//*[local-name()='f']")]
        assert f"'Dashboard Apoyos'!$DD$2:$DD${7*capacity+1}" in [x.text for x in profile.xpath("//*[local-name()='f']")]
        gauge=E.fromstring(z.read("xl/charts/direction.xml"))
        assert len(gauge.xpath("//*[local-name()='doughnutChart']/*[local-name()='ser']"))==1
        assert len(gauge.xpath("//*[local-name()='dPt']"))==8
        assert "'Dashboard Apoyos'!$FF$2:$FF$9" in [x.text for x in gauge.xpath("//*[local-name()='f']")]
        assert val("FF8","f")[0].text=="3-SUM(FF2:FF7)"
        assert val("FF9","v")[0].text=="3"
        from v15_base import CAPACITY_BANDS, CAPACITY_COLUMNS, CAPACITY_LABELS, band_formula
        cf={x.get("sqref"):x for x in page.findall("{*}conditionalFormatting")}
        for addr,src in (("S12","$S$12"),("V12","$V$12"),("E35","$FB$4"),("E37","$FB$2"),("E38","$FB$3")):
            assert len(cf[addr])==6
            for rule,band in zip(cf[addr],CAPACITY_BANDS):
                assert rule.find("{*}formula").text==band_formula(src,band)
                dxf=styles.find("{*}dxfs")[int(rule.get("dxfId"))]
                assert dxf.find(".//{*}color").get("rgb")=="FF"+band[3]
        for addr,src in (("Q15:R15","$BF$8"),("W15:X15","$BF$9"),("P16:P17","$BF$9"),("P27:P28","$BF$8")):
            assert cf[addr][0].find("{*}formula").text==f"ISNUMBER({src})"
            dxf=styles.find("{*}dxfs")[int(cf[addr][0].get("dxfId"))]
            assert dxf.find(".//{*}bgColor").get("rgb")=="FF41232E"
            anchor=addr.split(":")[0]
            cell=page.xpath(f"//*[local-name()='c' and @r='{anchor}']")[0]
            base=xfs[int(cell.get("s"))]
            border=styles.find("{*}borders")[int(base.get("borderId"))]
            assert not any(side.get("style") for side in border)
        for row,band in enumerate(CAPACITY_BANDS,2):
            assert val(f"FF{row}","f")[0].text==f'IF({band_formula("$FB$4",band)},MAX(0,MIN(3,$FB$4)),0)'
        for row in range(2,10):
            for col,band in zip(CAPACITY_COLUMNS,CAPACITY_BANDS):
                assert val(f"{col}{row}","f")[0].text==f'IF({band_formula(f"CG{row}",band)},CG{row},NA())'
        chart=E.fromstring(z.read("xl/charts/capability.xml"))
        bars=chart.xpath("//*[local-name()='barChart']/*[local-name()='ser']")
        assert len(bars)==7
        all_series=chart.xpath("//*[local-name()='barChart' or local-name()='lineChart']/*[local-name()='ser']")
        assert [x.find("{*}idx").get("val") for x in all_series]==list(map(str,range(8)))
        for ser,band,col,label in zip(bars[:6],reversed(CAPACITY_BANDS),reversed(CAPACITY_COLUMNS),reversed(CAPACITY_LABELS)):
            assert [x.get("val") for x in ser.xpath("./*[local-name()='spPr']//*[local-name()='gs']/*[local-name()='srgbClr']")]==[band[3],band[2]]
            assert ser.find("{*}val/{*}numRef/{*}f").text==f"'Dashboard Apoyos'!${col}$2:${col}$9"
            assert ser.find("{*}tx/{*}v").text==label
        for row,cols,labels in ((40,"ABCDEG",CAPACITY_LABELS),(48,"HJKLMN",reversed(CAPACITY_LABELS))):
            for col,label in zip(cols,labels):
                assert val(f"{col}{row}","is")[0].find("{*}t").text.replace("\n","")==label
    book=load_workbook(path,read_only=True)
    try:
        assert len(book.sheetnames)==(12 if daily else 11)
        assert book["Dashboard Apoyos"]["A33"].value=="=FB9"
    finally:book.close()

if __name__=="__main__":
    import sys
    verify_v15(Path(sys.argv[1]),int(sys.argv[2]),daily="--daily" in sys.argv)
    print("V15 structural regression passed")


def test_capacity_reconciliation():
    from v15_base import describe_capacity
    from math import isclose
    pp,ppk,n,avg,sd,out,reason,_,_=describe_capacity([(-.013,.013,[-.004,0,.004])],"Diametro")
    assert n==3 and avg==0 and isclose(sd,.004) and isclose(pp,ppk) and out==0
    pp,ppk,n,avg,sd,out,reason,_,_=describe_capacity([(0,.03,[.002,.004,.006])],"Concentricity")
    assert pp is None and isclose(ppk,(.03-.004)/(.006)) and reason.startswith("Unilateral")
    assert describe_capacity([(-.013,.013,[.002,.002])],"Diametro")[2:7]==(2,.002,0,0,"Desv. est. cero")
    assert describe_capacity([(-.013,.013,[.002])],"Diametro")[6]=="N menor de 2"
    assert describe_capacity([(None,None,[.002,.003])],"Diametro")[6]=="Sin límites"
    assert describe_capacity([(-.013,.013,[.002]),(-.01,.01,[.003])],"Diametro")[6]=="Límites heterogéneos"
    pp,ppk,*_=describe_capacity([(-.013,.013,[.02,.025,.03])],"Diametro")
    assert pp>0 and ppk<0
    assert describe_capacity([],"Diametro")[6]=="Sin mediciones"

def test_palette_boundaries():
    from v15_base import CAPACITY_BANDS,band_formula
    assert [band_formula("X",band) for band in CAPACITY_BANDS]==[
        "AND(ISNUMBER(X),X<0.67)",
        "AND(ISNUMBER(X),X>=0.67,X<1)",
        "AND(ISNUMBER(X),X>=1,X<1.33)",
        "AND(ISNUMBER(X),X>=1.33,X<1.67)",
        "AND(ISNUMBER(X),X>=1.67,X<3)",
        "AND(ISNUMBER(X),X>=3)"]
    for value,expected in [(None,None),(-.20,0),(0,0),(.6699,0),(.67,1),(.9999,1),
                           (1,2),(1.29,2),(1.3299,2),(1.33,3),(1.60,3),(1.62,3),
                           (1.66,3),(1.6699,3),(1.67,4),(2.9999,4),(3,5),(3.33,5)]:
        matches=[i for i,(lo,hi,_,_) in enumerate(CAPACITY_BANDS)
                 if value is not None and (lo is None or value>=lo) and (hi is None or value<hi)]
        assert matches==([] if expected is None else [expected])
        slices=[max(0,min(3,value)) if i in matches else 0 for i in range(6)]
        slices.extend([3-sum(slices),3])
        assert sum(slices)==6 and all(x>=0 for x in slices)
        if value==1.62:assert slices==[0,0,0,1.62,0,0,1.38,3]
