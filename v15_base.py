"""V15 design-only resources and recovered formula integration. No workbook data."""
from pathlib import Path
from copy import deepcopy
from collections import defaultdict
from statistics import mean, stdev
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

# Original six bands recovered from 18 Dec and explicitly reconfirmed.
# Ordered low to high: (lower, upper, dark base, bright tip).
CAPACITY_BANDS = (
    (None, 0.67, "98263B", "F04458"),
    (0.67, 1, "A34D19", "FF963B"),
    (1, 1.33, "9B790C", "F7D24E"),
    (1.33, 1.67, "3D7427", "86D957"),
    (1.67, 3, "086535", "16A34A"),
    (3, None, "384E12", "6B8E23"),
)
CAPACITY_COLUMNS=("FR","FS","CK","CJ","CI","CH")
CAPACITY_LABELS=("<0.67","0.67–<1.00","1.00–<1.33","1.33–<1.67","1.67–<3.00","≥3.00")
PHYSICAL_SUPPORTS=(
    ("Nariz",("Aux:G",),"R35"),
    ("Apoyo 1",("1:A L","1:A R"),"S35:T35"),
    ("2:C",("2:C",),"U35"),
    ("3:D",("3:D",),"V35"),
    ("4:E",("4:E",),"W35"),
    ("5:B",("5:B",),"X35"),
)

def band_formula(ref, band):
    lo,hi,_,_=band
    parts=[f"ISNUMBER({ref})"]
    if lo is not None:parts.append(f"{ref}>={lo}")
    if hi is not None:parts.append(f"{ref}<{hi}")
    return "AND("+",".join(parts)+")"

def add_cf(page, styles, ref, formula, *, fg=None, bg=None, edge=None):
    dxfs=styles.find(q("dxfs"))
    dxf=E.SubElement(dxfs,q("dxf"))
    if fg:E.SubElement(E.SubElement(dxf,q("font")),q("color"),rgb="FF"+fg)
    if bg:
        pat=E.SubElement(E.SubElement(dxf,q("fill")),q("patternFill"))
        E.SubElement(pat,q("bgColor"),rgb="FF"+bg)
    if edge:
        border=E.SubElement(dxf,q("border"))
        for side in ("left","right","top","bottom"):
            E.SubElement(E.SubElement(border,q(side),style="thin"),q("color"),rgb="FF"+edge)
    dxfs.set("count",str(len(dxfs)))
    existing=page.findall(q("conditionalFormatting"))
    group=next((x for x in existing if x.get("sqref")==ref),None)
    if group is None:
        group=E.Element(q("conditionalFormatting"),sqref=ref)
        if existing:page.insert(page.index(existing[-1])+1,group)
        else:page.insert(page.index(page.find(q("mergeCells")))+1,group)
    priority=max([0]+[int(x.get("priority")) for x in page.xpath("//*[local-name()='cfRule']")])+1
    rule=E.SubElement(group,q("cfRule"),type="expression",dxfId=str(len(dxfs)-1),priority=str(priority),stopIfTrue="1")
    E.SubElement(rule,q("formula")).text=formula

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


def histogram_cards(page, styles, put, cells, n):
    """Fixed worksheet cards; no chart data label can cover another card."""
    merges = page.find(q("mergeCells"))
    def merge(ref):
        E.SubElement(merges,q("mergeCell"),ref=ref)
        merges.set("count",str(len(merges)))
    def card_style(bg, fg, edge, size=9):
        fonts,fills,borders,xfs=(styles.find(q(t)) for t in ("fonts","fills","borders","cellXfs"))
        font=E.SubElement(fonts,q("font"))
        E.SubElement(font,q("b"));E.SubElement(font,q("sz"),val=str(size))
        E.SubElement(font,q("color"),rgb="FF"+fg);E.SubElement(font,q("name"),val="Arial")
        fill=E.SubElement(fills,q("fill"))
        pat=E.SubElement(fill,q("patternFill"),patternType="solid")
        E.SubElement(pat,q("fgColor"),rgb="FF"+bg);E.SubElement(pat,q("bgColor"),indexed="64")
        border=E.SubElement(borders,q("border"))
        for side in ("left","right","top","bottom"):
            item=E.SubElement(border,q(side))
            if edge:
                item.set("style","thin")
                E.SubElement(item,q("color"),rgb="FF"+edge)
        E.SubElement(border,q("diagonal"))
        xf=E.SubElement(xfs,q("xf"),numFmtId="0",fontId=str(len(fonts)-1),fillId=str(len(fills)-1),
                        borderId=str(len(borders)-1),xfId="0",applyFont="1",applyFill="1",applyBorder="1",applyAlignment="1")
        E.SubElement(xf,q("alignment"),horizontal="center",vertical="center",wrapText="1")
        for group in (fonts,fills,borders,xfs):group.set("count",str(len(group)))
        return str(len(xfs)-1)
    # The inactive cell has exactly the dashboard's underlying fill and no
    # outline. A real numeric limit activates the small card via native CF.
    xfs=styles.find(q("cellXfs"))
    base_fill=styles.find(q("fills"))[int(xfs[int(cells["Q15"].get("s"))].get("fillId"))]
    background=base_fill.find(".//"+q("fgColor")).get("rgb")[-6:]
    limit=card_style(background,"FFFFFF",None,8)
    stat=card_style("142D43","32B8F2","365D78")
    note=card_style("0B1C2B","B6C9D9","294153",8)
    for left,right,ref,style in (("Q","R","BW18",limit),("S","T","BW19",stat),
                                  ("U","V","BW20",stat),("W","X","BW21",limit)):
        put(left+"15",formula=ref)
        last=15 if style==limit else 16
        for col in (left,right):
            for row in range(15,last+1):
                a=col+str(row)
                if a!=left+"15":put(a)
                cells[a].set("s",style)
        area=f"{left}15:{right}{last}"
        merge(area)
        if style==limit:
            bound="BF8" if ref=="BW18" else "BF9"
            add_cf(page,styles,area,f"ISNUMBER(${bound[:2]}${bound[2:]})",bg="41232E",edge="F15C69")
    # Keep true specification lines and full-population statistics. Focus only
    # the plot when Tukey fences detect extreme tails in a sufficiently large
    # sample. Include the actual mean and every applicable specification.
    end=54+7*n
    data=f"C$55:C${end}"
    nok=f"DP$55:DP${end}"
    for a,f in {
        "BF17":f'IF(AND(BF6=1,BF4>=20),QUARTILE({data},1),"")',
        "BF18":f'IF(AND(BF6=1,BF4>=20),QUARTILE({data},3),"")',
        "BF19":'IF(BF6=1,IF(AND(ISNUMBER(BF17),ISNUMBER(BF18),BF18>BF17),MIN(MAX(BF12,BF17-1.5*(BF18-BF17)),BF8:BF10),BF12),"")',
        "BF20":'IF(BF6=1,IF(AND(ISNUMBER(BF17),ISNUMBER(BF18),BF18>BF17),MAX(MIN(BF13,BF18+1.5*(BF18-BF17)),BF8:BF10),BF13),"")',
        "BF14":'IF(BF6=1,MAX(0.00001,(BF20-BF19)*0.07),"")',
        "BF15":'IF(BF6=1,BF19-BF14,"")',
        "BF16":'IF(BF6=1,BF20+BF14,"")',
        "BF21":f'IF(BF6=1,SUMPRODUCT(--ISNUMBER({data}),--({data}<BF15)),0)',
        "BF22":f'IF(BF6=1,SUMPRODUCT(--ISNUMBER({data}),--({data}>BF16)),0)',
        "BW20":'IF(ISNUMBER(BF10),"DESV. EST."&CHAR(10)&IF(ISNUMBER(BF11),TEXT(BF11,"0.0000"),"N/D"),"")',
        "BW18":'IF(ISNUMBER(BF8),"LIE "&TEXT(BF8,"0.0000"),"")',
        "BW21":'IF(ISNUMBER(BF9),"LSE "&TEXT(BF9,"0.0000"),"")',
    }.items():put(a,formula=f)
    for row in range(2,18):
        lower="$BF$15" if row==2 else f"BU{row-1}"
        op=">=" if row==2 else ">"
        for col,source in (("BV",data),("DQ",nok)):
            upper="$BF$16" if row==17 else f"BU{row}"
            put(f"{col}{row}",formula=f'IF(BF$6=1,SUMPRODUCT(--ISNUMBER({source}),--({source}{op}{lower}),--({source}<={upper})),NA())')
    put("Q30",formula='IF(BF6=1,IF(BF21+BF22>0,"Fuera de escala: "&BF21&" inf. / "&BF22&" sup. | Estadísticos: todas las mediciones","Escala completa | Estadísticos: todas las mediciones"),"")')
    for col in "QRSTUVWX":
        a=col+"30"
        if col!="Q":put(a)
        cells[a].set("s",note)
    merge("Q30:X30")
    # The profile uses a separate fixed sidebar for the two limit values.
    for addr,ref in (("P16","BW25"),("P27","BW24")):
        put(addr,formula=ref);cells[addr].set("s",limit)
        endaddr="P"+str(int(addr[1:])+1)
        cells[endaddr].set("s",limit)
        add_cf(page,styles,addr+":"+endaddr,"ISNUMBER($BF$9)" if ref=="BW25" else "ISNUMBER($BF$8)",bg="41232E",edge="F15C69")

def drawing_part():
    drawing=design("drawing.xml")
    for anchor in drawing:
        name=anchor.find(".//{*}cNvPr")
        if name is None:continue
        if name.get("name")=="Distribución dimensional":
            anchor[0].find("{*}row").text="16"
            anchor[1].find("{*}row").text="29"
        elif name.get("name")=="Gráfico 2":
            anchor[1].find("{*}col").text="15"
    return drawing

def concentration_panel(put,n,fs,styles,cells):
    """Separate physical-support incidence counts from histogram BF17:BF22.

    Per the user's explicit rule, 1:A L + 1:A R is a sum of position
    counts, not a deduplicated count of camshafts. Same denominator for
    Top 2 shares; Top 5 percentage uses evaluated positions per combination.
    """
    end=54+7*n
    for r,(label,points,source) in enumerate(PHYSICAL_SUPPORTS,2):
        put(f"FT{r}",label)
        put(f"FU{r}",formula=f'IF(COUNT({source})=0,"",SUM({source}))')
        put(f"FV{r}",formula=f'IF(AND(ISNUMBER(FU{r}),FU{r}>0),COUNTIF($FU$2:$FU$7,">"&FU{r})+COUNTIF($FU$2:FU{r},FU{r}),"")')
    summary={
        "FW2":"SUM(FU2:FU7)",
        "FW3":"COUNT(FU2:FU7)",
        "FW4":'COUNTIF(FU3:FU7,">0")',
        "FW5":"SUM(FU3:FU7)",
        "FW6":'IFERROR(INDEX($FU$2:$FU$7,MATCH(1,$FV$2:$FV$7,0)),0)',
        "FW7":'IFERROR(INDEX($FU$2:$FU$7,MATCH(2,$FV$2:$FV$7,0)),0)',
        "FW8":'IFERROR(INDEX($FT$2:$FT$7,MATCH(1,$FV$2:$FV$7,0)),"")',
        "FW9":'IFERROR(INDEX($FT$2:$FT$7,MATCH(2,$FV$2:$FV$7,0)),"")',
        "P36":'IF(FW3=0,"SIN DATOS",FW4&IF(FW4=1," APOYO CON RECHAZO"," APOYOS CON RECHAZO"))',
        "P37":'IF(FW3=0,"","Nariz ("&IF(ISNUMBER(FU2),FU2&" pzas. fuera","sin datos")&")"&CHAR(10)&FW4&" apoyos ("&IF(COUNT(FU3:FU7)>0,FW5&" pzas. fuera","sin datos")&")")',
        "T36":'IF(FW3=0,"Sin datos",IF(FW2=0,"Sin rechazos","Concentración Top 2: "&TEXT((FW6+FW7)/FW2,"0.0%")))',
        "T37":'IF(FW2=0,"","1 · "&FW8&": "&FW6&" ("&TEXT(FW6/FW2,"0.0%")&")"&IF(FW7>0,CHAR(10)&"2 · "&FW9&": "&FW7&" ("&TEXT(FW7/FW2,"0.0%")&")",""))',
        "P46":'IF(FW3=0,"Sin mediciones con límites aplicables.","Top 2: % del total de incidencias fuera. Top 5: % fuera / evaluadas por posición. Apoyo 1 suma L+R; no son piezas únicas del lote.")',
    }
    for a,f in summary.items():put(a,formula=f)
    # Existing two-row merged cards need explicit wrap for the two lines.
    fonts,xfs=(styles.find(q(t)) for t in ("fonts","cellXfs"))
    for addr,size in (("P37",10),("T37",10),("P46",8)):
        xf=deepcopy(xfs[int(cells[addr].get("s"))])
        font=deepcopy(fonts[int(xf.get("fontId"))])
        font.find(q("sz")).set("val",str(size))
        fonts.append(font);xf.set("fontId",str(len(fonts)-1))
        align=xf.find(q("alignment"))
        if align is None:align=E.SubElement(xf,q("alignment"))
        align.set("wrapText","1");align.set("shrinkToFit","0")
        xf.set("applyFont","1");xf.set("applyAlignment","1")
        xfs.append(xf);cells[addr].set("s",str(len(xfs)-1))
    for group in (fonts,xfs):group.set("count",str(len(group)))
    # Six physical groups × seven selectable characteristics. Keep the
    # existing Top 5 lookup range, clear obsolete seventh position slots.
    points_range=f"$B$55:$B${end}"
    for i,(name,points,_) in enumerate(PHYSICAL_SUPPORTS):
        for j,col in enumerate(("DW","DX","DY","DZ","EA","EB","EC")):
            r=2+7*i+j
            put(f"ED{r}",name)
            put(f"EE{r}",formula=fs[f"EE{2+j}"])
            for dst,condition in (("EF",'">0"'),("EG","2")):
                counts="+".join(f'COUNTIFS({points_range},"{p}",${col}$55:${col}${end},{condition})' for p in points)
                put(f"{dst}{r}",formula=f'IF(EE{r}="",0,{counts})')
            put(f"EH{r}",formula=f'IF(EF{r}>0,EG{r}/EF{r},"")')
            put(f"EI{r}",formula=f'IF(EG{r}>0,COUNTIF($EG$2:$EG$50,">"&EG{r})+COUNTIFS($EG$2:$EG$50,EG{r},$EH$2:$EH$50,">"&EH{r})+COUNTIFS($EG$2:EG{r},EG{r},$EH$2:EH{r},EH{r}),"")')
    for r in range(44,51):
        for col in ("ED","EE","EF","EG","EH","EI"):put(f"{col}{r}")

def describe_capacity(found, char, zero_is_floor=None):
    """Shared population for upper KPIs and lower diagnostics."""
    values=[x for _,_,v in found for x in v]
    n=len(values)
    avg=mean(values) if n else None
    sd=stdev(values) if n>1 else None
    pp=ppk=lo=hi=out=None
    if not n:reason="Sin mediciones"
    elif len(found)!=1:reason="Límites heterogéneos"
    else:
        lo,hi,_=found[0]
        if lo==0 and (zero_is_floor if zero_is_floor is not None else char not in ("Diametro","Taper")):lo=None
        if lo is None and hi is None:reason="Sin límites"
        elif lo is not None and hi is not None and lo>=hi:reason="Límites inválidos"
        else:
            out=sum((lo is not None and x<lo) or (hi is not None and x>hi) for x in values)
            if n<2:reason="N menor de 2"
            elif sd==0:reason="Desv. est. cero"
            else:
                pp,ppk=capability(values,lo,hi)
                reason="Unilateral: Pp N/A" if pp is None else "Bilateral"
    return pp,ppk,n,avg,sd,out,reason,lo,hi

def capacity_panel(page, styles, put, cells):
    """Reconcile V15 capacity with upper KPIs using the same dynamic group slots."""
    E.SubElement(page.find(q("cols")),q("col"),min="163",max="179",width="15",hidden="1",customWidth="1")
    for r in range(2,9):
        put(f"FO{r}",formula=f'IF(EK{r}=1,IFERROR(MATCH($BF$2&"|"&EJ{r}&"|"&$BF$3,$FN$2:$FN$77,0),0),0)')
        for dst,src in (("EL","FG"),("ES","FH"),("ET","FI"),("EW","FJ"),
                        ("EU","AR"),("EV","AQ"),("EO","FM"),("EQ","FL")):
            ix=f'INDEX(${src}$2:${src}$77,FO{r})'
            put(f"{dst}{r}",formula=f'IF(FO{r}=0,"",IF(COUNT({ix})=1,{ix},""))')
        put(f"ER{r}",formula=f'IF(FO{r}=0,0,--ISNUMBER(EW{r}))')
        for dst in ("EM","EN","EP","EX","FC"):put(f"{dst}{r}")
        put(f"EZ{r}",formula=f'IF(ISNUMBER(EV{r}),EV{r},1E99)')
        put(f"FP{r}",formula=f'IF(ISNUMBER(EW{r}),EW{r},-1)')
        put(f"FQ{r}",formula=f'IF(EK{r}=0,"",IF(FO{r}=0,"Sin grupo",INDEX($FK$2:$FK$77,FO{r})))')
        put(f"EY{r}",formula=f'IF(EK{r}=1,COUNTIFS($EK$2:$EK$8,1,$FP$2:$FP$8,">"&FP{r})+COUNTIFS($EK$2:$EK$8,1,$FP$2:$FP$8,FP{r},$EZ$2:$EZ$8,"<"&EZ{r})+COUNTIFS($EK$2:EK{r},1,$FP$2:FP{r},FP{r},$EZ$2:EZ{r},EZ{r}),"")')
        put(f"FA{r}",formula=f'EJ{r}&" | N "&IF(ISNUMBER(EL{r}),EL{r},"N/D")&" | Ppk "&IF(ISNUMBER(EV{r}),TEXT(EV{r},"0.00"),"N/D")&" | Pp "&IF(ISNUMBER(EU{r}),TEXT(EU{r},"0.00"),IF(FQ{r}="Unilateral: Pp N/A","N/A","N/D"))&" | "&IF(ISNUMBER(EW{r}),EW{r}&" fuera","Fuera N/D")&CHAR(10)&"Media "&IF(ISNUMBER(ES{r}),TEXT(ES{r},"0.0000"),"N/D")&" | s "&IF(ISNUMBER(ET{r}),TEXT(ET{r},"0.0000"),"N/D")&" mm | "&FQ{r}')
    for a,f in {
        "FB2":'IF(ISNUMBER(S12),S12,"")',
        "FB3":'IF(ISNUMBER(V12),V12,"")',
        "FB6":'SUM(EK2:EK8)-COUNT(EV2:EV8)',
        "FB8":'IF(FB11=0,"Seleccione una línea y característica con datos.",IF(FB6>0,"Sin Ppk: "&FB6&"/"&FB11&" | N<2: "&COUNTIF(FQ2:FQ8,"N menor de 2")&" | s=0: "&COUNTIF(FQ2:FQ8,"Desv. est. cero")&" | límites/datos: "&(FB6-COUNTIF(FQ2:FQ8,"N menor de 2")-COUNTIF(FQ2:FQ8,"Desv. est. cero"))&". ","")&IF(FB5>0,FB5&" mediciones fuera. Contener y revisar. ",IF(ISNUMBER(FB4),IF(FB4<1.33,"Revisar centrado y dispersión.","Confirmar estabilidad."),"Ver motivos en Top 2.")))',
        "E37":'IF(ISNUMBER(FB2),"Ppk  "&TEXT(FB2,"0.00"),"Ppk  N/D")',
        "E38":'IF(ISNUMBER(FB3),"Pp  "&TEXT(FB3,"0.00"),IF(OR(BF3="Concentricity",BF3="Cylindricity",BF3="Parallelism",BF3="Roundness",BF3="Runout"),"Pp  N/A (unilateral)","Pp  N/D"))',
        "E39":'IF(FB11=0,"Sin selección",COUNT(EV2:EV8)&"/"&FB11&" apoyos con Ppk")',
        "FB7":'IF(NOT(ISNUMBER(FB4)),0,IF(AND(FB4>=1.33,OR(FB5>0,FB6>0)),7,IF(FB4<0.67,1,IF(FB4<1,2,IF(FB4<1.33,3,IF(FB4<1.67,4,IF(FB4<3,5,6)))))))',
        "FB10":'CHOOSE(FB7+1,"NO EVALUABLE · VERIFICAR DATOS","CRÍTICO · CONTENER Y AJUSTAR","DEFICIENTE · CONTENER Y AJUSTAR","CONDICIONADO · BAJO OBJETIVO","OBJETIVO CUMPLIDO · MONITOREAR","CAPACIDAD FAVORABLE · VERIFICAR ESTABILIDAD","CAPACIDAD SUPERIOR · VERIFICAR ESTABILIDAD","ALERTA DIMENSIONAL / COBERTURA INCOMPLETA")',
    }.items():put(a,formula=f)
    put("A44","TOP 2 · APOYOS PRIORITARIOS (mm)")
    # Reuse native styles and establish distinct cards without changing neighbouring panels.
    specs=[("E35:G36","102638","FFFFFF",25),("E37:G37","142D43","32B8F2",11),
           ("E38:G38","142D43","32B8F2",10),("E39:G39","102638","B6C9D9",9),
           ("A42:G43","142D43","E4F6FC",9),("A45:G46","142D43","E4F6FC",9),
           ("A47:G48","102638","E4F6FC",9)]
    fonts,fills,xfs=(styles.find(q(t)) for t in ("fonts","fills","cellXfs"))
    for ref,bg,fg,size in specs:
        a,b=ref.split(":")
        c1,r1=re.match(r"([A-Z]+)(\d+)",a).groups()
        c2,r2=re.match(r"([A-Z]+)(\d+)",b).groups()
        xf=deepcopy(xfs[int(cells[a].get("s"))])
        font=deepcopy(fonts[int(xf.get("fontId"))])
        font.find(q("sz")).set("val",str(size))
        color=font.find(q("color"))
        if color is None:color=E.SubElement(font,q("color"))
        color.attrib.clear();color.set("rgb","FF"+fg)
        fonts.append(font);xf.set("fontId",str(len(fonts)-1))
        fill=E.SubElement(fills,q("fill"))
        pat=E.SubElement(fill,q("patternFill"),patternType="solid")
        E.SubElement(pat,q("fgColor"),rgb="FF"+bg);E.SubElement(pat,q("bgColor"),indexed="64")
        xf.set("fillId",str(len(fills)-1))
        xf.set("applyFill","1");xf.set("applyFont","1");xf.set("applyAlignment","1")
        align=xf.find(q("alignment"))
        if align is None:align=E.SubElement(xf,q("alignment"))
        align.set("wrapText","1");align.set("vertical","center")
        xfs.append(xf)
        for c in range(column_index_from_string(c1),column_index_from_string(c2)+1):
            for r in range(int(r1),int(r2)+1):
                addr=get_column_letter(c)+str(r)
                if addr not in cells:put(addr)
                cells[addr].set("s",str(len(xfs)-1))
    for group in (fonts,fills,xfs):group.set("count",str(len(group)))

    # Numerical classification is independent of the operational alert.
    for cf in list(page.findall(q("conditionalFormatting"))):
        if cf.get("sqref") in ("S12","V12","E35 A41"):page.remove(cf)
    for addr,source in (("S12","$S$12"),("V12","$V$12"),("E35","$FB$4"),
                        ("E37","$FB$2"),("E38","$FB$3")):
        for band in CAPACITY_BANDS:
            add_cf(page,styles,addr,band_formula(source,band),fg=band[3])
    for status,fg in enumerate(("B6C9D9",*(band[3] for band in CAPACITY_BANDS),"FF963B")):
        add_cf(page,styles,"A41",f"$FB$7={status}",fg=fg)
    # The bar chart uses the same six mutually exclusive bands as the cells.
    for r in range(2,10):
        for col,band in zip(CAPACITY_COLUMNS,CAPACITY_BANDS):
            put(f"{col}{r}",formula=f'IF({band_formula(f"CG{r}",band)},CG{r},NA())')
    # Eight slices: only one colored slice is nonzero, the remainder is dark,
    # and the final transparent slice occupies the lower semicircle.
    for r,band in enumerate(CAPACITY_BANDS,2):
        put(f"FF{r}",formula=f'IF({band_formula("$FB$4",band)},MAX(0,MIN(3,$FB$4)),0)')
    put("FF8",formula="3-SUM(FF2:FF7)")
    put("FF9",3)
    for r,label in enumerate((*CAPACITY_LABELS,"Restante","Oculto"),2):put(f"FD{r}",label)
    put("E34","ÍNDICE CRÍTICO · ESCALA 0–3")
    # Fit six two-line legend labels into the existing one-row footprint.
    merges=page.find(q("mergeCells"))
    old={"A40:B40","C40:D40","E40:F40","H48:I48","J48:K48","L48:M48","N48:O48"}
    for m in list(merges):
        if m.get("ref") in old:merges.remove(m)
    for row,groups,indices in ((40,("A","B","C","D","EF","G"),range(6)),
                               (48,("HI","J","K","L","M","NO"),reversed(range(6)))):
        source=cells[f"{groups[0][0]}{row}"]
        source_xf=deepcopy(xfs[int(source.get("s"))])
        for group,i in zip(groups,indices):
            xf=deepcopy(source_xf);font=deepcopy(fonts[int(xf.get("fontId"))])
            font.find(q("sz")).set("val","7")
            color=font.find(q("color"));color.attrib.clear();color.set("rgb","FF"+CAPACITY_BANDS[i][3])
            fonts.append(font);xf.set("fontId",str(len(fonts)-1))
            align=xf.find(q("alignment"))
            if align is None:align=E.SubElement(xf,q("alignment"))
            align.set("horizontal","center");align.set("vertical","center");align.set("wrapText","1")
            xfs.append(xf)
            for j,col in enumerate(group):
                addr=f"{col}{row}"
                put(addr,CAPACITY_LABELS[i].replace("–","–\n") if j==0 else None)
                cells[addr].set("s",str(len(xfs)-1))
            if len(group)>1:E.SubElement(merges,q("mergeCell"),ref=f"{group[0]}{row}:{group[-1]}{row}")
    merges.set("count",str(len(merges)))
    for group in (fonts,xfs):group.set("count",str(len(group)))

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
            pp,ppk,count,avg,spread,out,reason,lo,hi=describe_capacity(found,c)
            for col,v in zip(("AN","AO","AP","AQ","AR","FG","FH","FI","FJ","FK","FL","FM","FN"),
                             (line,p,c,ppk,pp,count,avg,spread,out,reason,lo,hi,line+"|"+p+"|"+c)):
                put(col+str(i),v)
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
    histogram_cards(page,styles,put,cells,n)
    capacity_panel(page,styles,put,cells)
    concentration_panel(put,n,fs,styles,cells)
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
    if i==5:
        C="http://schemas.openxmlformats.org/drawingml/2006/chart"
        A="http://schemas.openxmlformats.org/drawingml/2006/main"
        def cq(t):return "{"+C+"}"+t
        def aq(t):return "{"+A+"}"+t
        manual=E.SubElement(chart.find(".//{*}layout"),"{"+C+"}manualLayout")
        for k,v in (("layoutTarget","inner"),("xMode","edge"),("yMode","edge"),("x","0.01"),("y","0.01"),("w","0.98"),("h","0.98")):
            E.SubElement(manual,"{"+C+"}"+k,val=v)
        chart.find(".//{*}holeSize").set("val","68")
        donut=chart.find(".//"+cq("doughnutChart"))
        series=donut.findall(cq("ser"))
        donut.remove(series[0]);ser=series[1]
        ser.find(cq("idx")).set("val","0");ser.find(cq("order")).set("val","0")
        for point in ser.findall(cq("dPt")):ser.remove(point)
        for idx in range(len(CAPACITY_BANDS)+2):
            point=E.Element(cq("dPt"))
            E.SubElement(point,cq("idx"),val=str(idx))
            sp=E.SubElement(point,cq("spPr"))
            if idx<len(CAPACITY_BANDS):
                dark,bright=CAPACITY_BANDS[idx][2:]
                grad=E.SubElement(sp,aq("gradFill"),rotWithShape="0")
                gs=E.SubElement(grad,aq("gsLst"))
                for pos,color in (("0",dark),("100000",bright)):
                    E.SubElement(E.SubElement(gs,aq("gs"),pos=pos),aq("srgbClr"),val=color)
                E.SubElement(grad,aq("lin"),ang="0",scaled="0")
            elif idx==len(CAPACITY_BANDS):E.SubElement(E.SubElement(sp,aq("solidFill")),aq("srgbClr"),val="263F53")
            else:E.SubElement(sp,aq("noFill"))
            E.SubElement(E.SubElement(sp,aq("ln")),aq("noFill"))
            ser.insert(ser.index(ser.find(cq("cat"))),point)
        ser.find(".//"+cq("cat")+"/"+cq("strRef")+"/"+cq("f")).text="'Dashboard Apoyos'!$FD$2:$FD$9"
        ser.find(".//"+cq("val")+"/"+cq("numRef")+"/"+cq("f")).text="'Dashboard Apoyos'!$FF$2:$FF$9"
    if i==4:
        bar=chart.find(".//{*}barChart")
        originals=bar.findall("{*}ser")
        labels=originals[-1]
        color_series=originals[:-1]
        for _ in range(2):
            ser=deepcopy(color_series[-1])
            # Cloned series must not repeat original Excel extension IDs.
            ext=ser.find("{*}extLst")
            if ext is not None:ser.remove(ext)
            bar.insert(bar.index(labels),ser);color_series.append(ser)
        for i_ser,(ser,band,col,label) in enumerate(zip(color_series,reversed(CAPACITY_BANDS),reversed(CAPACITY_COLUMNS),reversed(CAPACITY_LABELS))):
            ser.find("{*}idx").set("val",str(i_ser));ser.find("{*}order").set("val",str(i_ser))
            ser.find("{*}tx/{*}v").text=label
            ser.find("{*}val/{*}numRef/{*}f").text=f"'Dashboard Apoyos'!${col}$2:${col}$9"
            colors=ser.xpath("./*[local-name()='spPr']//*[local-name()='gs']/*[local-name()='srgbClr']")
            for node,color in zip(colors,(band[3],band[2])):node.set("val",color)
        labels.find("{*}idx").set("val","6");labels.find("{*}order").set("val","6")
        target=chart.find(".//{*}lineChart/{*}ser")
        target.find("{*}idx").set("val","7");target.find("{*}order").set("val","7")
    if i in (2,3):
        for labels in chart.xpath("//*[local-name()='dLbls']"):
            labels.getparent().remove(labels)
    if i==3:
        for ser in chart.xpath("//*[local-name()='scatterChart']/*[local-name()='ser']"):
            if ser.find("{*}idx").get("val") in ("5","6"):
                ser.getparent().remove(ser)
        layout=chart.find(".//{*}manualLayout")
        layout.find("{*}y").set("val","0.05")
        layout.find("{*}h").set("val","0.82")
    for f in chart.xpath("//*[local-name()='f']"):
        f.text=re.sub(r'(\$)31\b',lambda m:m[1]+str(n+1),f.text)
        f.text=re.sub(r'(\$)211\b',lambda m:m[1]+str(7*n+1),f.text)
    return chart

