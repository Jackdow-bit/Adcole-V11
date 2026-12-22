"""V15 design-only resources and recovered formula integration. No workbook data."""
from pathlib import Path
from copy import deepcopy
from collections import defaultdict
from importlib.util import spec_from_file_location, module_from_spec
import re
from lxml import etree as E
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.formula.translate import Translator
from supports import capability

DESIGN = Path(__file__).with_name("v15_design")
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
def q(tag): return "{"+S+"}"+tag
def design(name): return E.parse(str(DESIGN/name)).getroot()

def merge_styles(styles):
    original=design("styles.xml")
    offsets={}
    fmt={}
    fmts=styles.find(q("numFmts"))
    for node in original.find(q("numFmts")):
        new=deepcopy(node)
        n=max([163]+[int(x.get("numFmtId")) for x in fmts])+1
        fmt[node.get("numFmtId")]=str(n)
        new.set("numFmtId",str(n));fmts.append(new)
    fmts.set("count",str(len(fmts)))
    for tag,attr in (("fonts","fontId"),("fills","fillId"),("borders","borderId"),("dxfs","dxfId"),("cellXfs","s")):
        group=styles.find(q(tag))
        if group is None:
            group=E.SubElement(styles,q(tag))
        offsets[attr]=len(group)
        for node in original.find(q(tag)):
            new=deepcopy(node)
            if tag=="cellXfs":
                for k in ("fontId","fillId","borderId"):
                    if k in new.attrib:new.set(k,str(int(new.get(k))+offsets[k]))
                new.set("numFmtId",fmt.get(new.get("numFmtId"),new.get("numFmtId","0")))
                new.set("xfId","0")
            group.append(new)
        group.set("count",str(len(group)))
    return offsets

def source_formulas():
    path=Path(__file__).parent/"recovery"/"REC-V15-001-R2"/"formula_sources.py"
    spec=spec_from_file_location("v15_recovered",path)
    mod=module_from_spec(spec);spec.loader.exec_module(mod)
    f=mod.formulas_for(15)
    masters={dict(a).get("si"):(addr,x) for addr,(x,a) in f.items() if x and dict(a).get("si") is not None}
    return {addr:x if x is not None else Translator("="+masters[dict(a)["si"]][1],origin=masters[dict(a)["si"]][0]).translate_formula(addr)[1:] for addr,(x,a) in f.items()}

def resize(f,n,raw):
    # The sheet qualifier occurs only on the START of a range. Match
    # the whole source range, not an isolated final cell. Include relative
    # and mixed references in the dashboard detail ranges.
    f=re.sub(r"(Apoyos!\$[A-Z]+\$2:\$[A-Z]+\$)1141\b",lambda m:m[1]+str(max(2,raw+1)),f)
    f=re.sub(r"(\$?[A-Z]+\$?55:\$?[A-Z]+\$?)264\b",lambda m:m[1]+str(54+7*n),f)
    f=re.sub(r'CO\$(\d+):CO\$(\d+)',lambda m:f"CO${2+(int(m[1])-2)//30*n}:CO${1+(int(m[2])-1)//30*n}",f)
    return f

def build_page(base, styles, records, data, selected, lines, n):
    page=design("sheet.xml")
    offsets=merge_styles(styles)
    cells={}
    rows={}
    sd=page.find(q("sheetData"))
    for row in sd:
        rows[int(row.get("r"))]=row
        for c in row:
            cells[c.get("r")]=c
            if c.get("s"):c.set("s",str(int(c.get("s"))+offsets["s"]))
    for node in page.xpath("//*[local-name()='cfRule' and @dxfId]"):
        node.set("dxfId",str(int(node.get("dxfId"))+offsets["dxfId"]))
    def put(addr,val=None,formula=None):
        col,r=re.match(r"([A-Z]+)(\d+)",addr).groups();r=int(r)
        if r not in rows:rows[r]=E.Element(q("row"),r=str(r))
        c=cells.get(addr)
        if c is None:
            c=E.SubElement(rows[r],q("c"),r=addr);cells[addr]=c
        for ch in list(c):c.remove(ch)
        c.attrib.pop("t",None)
        if formula is not None:E.SubElement(c,q("f")).text=formula
        elif isinstance(val,str):
            c.set("t","inlineStr");E.SubElement(E.SubElement(c,q("is")),q("t")).text=val
        elif val is not None:E.SubElement(c,q("v")).text=str(val)
    # Populate the actual pivot cells, not pilot values.
    put("C53",selected.get(5))
    for r,rec in enumerate(data,55):
        for col,v in zip("ABCDE",rec):put(col+str(r),v)
    put("BA55","Linea");put("BB55","Conteo de mediciones")
    for r,line in enumerate(lines,56):
        put("BA"+str(r),line);put("BB"+str(r),sum(x[2]==line and x[6] is not None and x[5]==selected.get(5) for x in records))
    groups=defaultdict(list)
    for row in records:
        _,piece,line,_,point,char,x,_,status,lo,hi,_=row
        if x is not None:groups[line,point,char,lo,hi].append(x)
    from engicom_core import APOYO_IDS,AS
    order=["1:A L","1:A R","2:C","3:D","4:E","5:B","Aux:G"]
    keys=["1","2","3","4","5","6","Aux:G"]
    chars=["Concentricity","Cylindricity","Diametro","Parallelism","Roundness","Runout","Taper"]
    slots=[(p,c) for p,k in zip(order,keys) for c in chars if c in AS[k]]
    assert len(slots)==38
    for line_i,line in enumerate(("Línea 1","Línea 2")):
        for i,(p,c) in enumerate(slots,2+38*line_i):
            found=[(lo,hi,v) for (l,a,ch,lo,hi),v in groups.items() if (l,a,ch)==(line,p,c)]
            pp=ppk=None
            if len(found)==1:
                lo,hi,v=found[0]
                if lo==0 and c not in ("Diametro","Taper"):lo=None
                pp,ppk=capability(v,lo,hi)
            for col,v in zip(("AN","AO","AP","AQ","AR"),(line,p,c,ppk,pp)):put(col+str(i),v)
    for i,p in enumerate(APOYO_IDS,2):put("BJ"+str(i),p)
    for i,c in enumerate(("Concentricity","Diametro","Roundness","Runout 0.03","Taper","Cylindricity","Parallelism","Runout 0.05"),2):put("CA"+str(i),c);put("CL"+str(i),1.33)
    for i,(s,v) in enumerate(zip(("No correr","Condicionada","Monitoreo","Normal","Oculto"),(1,.33,.34,1.33,3)),2):put("FD"+str(i),s);put("FE"+str(i),v)
    for a,v in {"BZ2":0,"BZ3":1,"DM2":0,"DM3":7,"FF5":3,"FF6":0}.items():put(a,v)
    fs=source_formulas()
    rowcols=set("AA AB AK BG BH BI BL DP DS DT DU DW DX DY DZ EA EB EC".split())
    profilecols={get_column_letter(i) for i in range(column_index_from_string("CU"),column_index_from_string("DA")+1)}|{get_column_letter(i) for i in range(column_index_from_string("DE"),column_index_from_string("DK")+1)}
    for a,f in fs.items():
        col,r=re.match(r"([A-Z]+)(\d+)",a).groups();r=int(r)
        if col in rowcols and r>=55 or col in profilecols or col in {"CO","DD","DL","DN","DO"}:continue
        put(a,formula=resize(f,n,len(records)))
    for col in rowcols:
        origin=col+"55"
        for r in range(55,55+7*n):
            a=col+str(r);f=Translator("="+fs[origin],origin=origin).translate_formula(a)[1:]
            put(a,formula=resize(f,n,len(records)))
    for i in range(7):
        xx=get_column_letter(column_index_from_string("CU")+i); yy=get_column_letter(column_index_from_string("DE")+i)
        for k in range(n):
            r=2+k; j=2+i*n+k; b=2+i
            put(f"CO{j}",formula=f'IF({k+1}>BK{b},"",IFERROR(MATCH(BJ{b}&"|"&{k+1},BL$55:BL${54+7*n},0),""))')
            put(f"{xx}{r}",formula=f'IF(ISNUMBER(CO{j}),{i}+(MIN({k+1},BK{b})-0.5)/BK{b},NA())')
            put(f"{yy}{r}",formula=f'IF(ISNUMBER(CO{j}),INDEX(C$55:C${54+7*n},CO{j}),NA())')
            for c in ("DD","DL","DN","DO"):
                old=fs[f"{c}{2+i*30+k%30}"]
                old=re.sub(r'\b'+c+r'\d+',c+str(j),old)
                old=re.sub(r'\b(DL|DN)\d+',lambda m:m[1]+str(j),old)
                old=re.sub(r'\b('+xx+'|'+yy+r')\d+',lambda m:m[1]+str(r),old)
                put(f"{c}{j}",formula=old)
    for row in list(sd):sd.remove(row)
    for r,row in sorted(rows.items()):
        children=sorted(list(row),key=lambda c:column_index_from_string(re.match("[A-Z]+",c.get("r"))[0]))
        for c in children:row.remove(c);row.append(c)
        sd.append(row)
    for tag in ("drawing","extLst"):
        node=base.find(q(tag))
        if node is not None:page.append(deepcopy(node))
    return page

def chart_part(i,n):
    chart=design(f"chart{i}.xml")
    for f in chart.xpath("//*[local-name()='f']"):
        f.text=re.sub(r'(\$)31\b',lambda m:m[1]+str(n+1),f.text)
        f.text=re.sub(r'(\$)211\b',lambda m:m[1]+str(7*n+1),f.text)
    return chart
