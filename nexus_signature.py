"""Native corporate footer shared by Excel outputs."""
from lxml import etree as E
from openpyxl.utils import get_column_letter, column_index_from_string
from copy import deepcopy
from v15_base import q

BG="0B1C2B"; EDGE="365D78"; CYAN="10C7EF"; GOLD="E8BA55"; WHITE="FFFFFF"

def apply_signature(page, styles, start=49, width=24):
    sd=page.find(q("sheetData")); merges=page.find(q("mergeCells"))
    # Replace only the reserved footer rows; never touch pivot data.
    for m in list(merges):
        if m.get("ref") in (f"A{start}:X{start}",f"A{start+1}:X{start+1}"):merges.remove(m)
    cols=page.find(q("cols"))
    if int(cols[0].get("max"))<width:
        cols[0].set("max",str(width))
    fonts,fills,borders,xfs=[styles.find(q(x)) for x in ("fonts","fills","borders","cellXfs")]
    fill=E.SubElement(fills,q("fill")); p=E.SubElement(fill,q("patternFill"),patternType="solid")
    E.SubElement(p,q("fgColor"),rgb="FF"+BG);E.SubElement(p,q("bgColor"),indexed="64")
    border=E.SubElement(borders,q("border"))
    for side in ("left","right","top","bottom","diagonal"):
        e=E.SubElement(border,q(side),**({"style":"thin"} if side=="top" else {}))
        if side=="top":E.SubElement(e,q("color"),rgb="FF"+EDGE)
    def style(fg,size,bold,align,top):
        f=E.SubElement(fonts,q("font"))
        if bold:E.SubElement(f,q("b"))
        E.SubElement(f,q("sz"),val=str(size));E.SubElement(f,q("color"),rgb="FF"+fg);E.SubElement(f,q("name"),val="Calibri")
        xf=E.SubElement(xfs,q("xf"),numFmtId="0",fontId=str(len(fonts)-1),fillId=str(len(fills)-1),borderId=str(len(borders)-1 if top else 0),xfId="0",applyFont="1",applyFill="1",applyBorder="1",applyAlignment="1")
        E.SubElement(xf,q("alignment"),horizontal=align,vertical="center",indent="1")
        return str(len(xfs)-1)
    for r,parts in ((start,[(1,3,"◈",CYAN,18,True,"center"),(4,15,"N E X U S",WHITE,17,True,"left"),(16,width,"ENGINEERED BY", "B6C9D9",9,False,"right")]),
                    (start+1,[(1,15,"INDUSTRIAL INTELLIGENCE",CYAN,9,True,"left"),(16,width,"JACKDOW-BIT",GOLD,13,True,"right")])):
        row=sd.find(q("row")+f"[@r='{r}']")
        if row is None:row=E.SubElement(sd,q("row"),r=str(r))
        for c in list(row):
            if column_index_from_string(''.join(k for k in c.get("r") if k.isalpha()))<=width:row.remove(c)
        row.set("ht","22" if r==start else "18");row.set("customHeight","1")
        for a,b,t,fg,size,bold,align in parts:
            s=style(fg,size,bold,align,r==start)
            for col in range(a,b+1):
                c=E.SubElement(row,q("c"),r=f"{get_column_letter(col)}{r}",s=s)
                if col==a:
                    c.set("t","inlineStr");E.SubElement(E.SubElement(c,q("is")),q("t")).text=t
            E.SubElement(merges,q("mergeCell"),ref=f"{get_column_letter(a)}{r}:{get_column_letter(b)}{r}")
        row[:]=sorted(row,key=lambda c:column_index_from_string(''.join(k for k in c.get("r") if k.isalpha())))
    sd[:]=sorted(sd,key=lambda r:int(r.get("r")))
    for group in (fonts,fills,borders,xfs,merges):group.set("count",str(len(group)))
