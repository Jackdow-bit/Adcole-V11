"""Pilot OOXML patch; preserves all non-style workbook parts.
Usage: python tools/fix_slicer_styles.py input.xlsx output.xlsx [--all]
Requires an existing EngicomGodzillaNavy style. Validate in desktop Excel.
"""
import argparse
import copy
import io
import re
import zipfile
from xml.etree import ElementTree as ET

X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
S = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
STYLE = "EngicomGodzillaNavy"
STATES = (
    ("unselectedItemWithData", "365D78", "FFFFFF", "6388A5", False),
    ("selectedItemWithData", "10C7EF", "071B2A", "5EDFF8", True),
    ("unselectedItemWithNoData", "263F53", "93A8B9", "426077", False),
    ("selectedItemWithNoData", "146E91", "E4F6FC", "53B6D0", True),
    ("hoveredUnselectedItemWithData", "477694", "FFFFFF", "88C9E6", False),
    ("hoveredSelectedItemWithData", "55D9F5", "071B2A", "A0EDFA", True),
    ("hoveredUnselectedItemWithNoData", "34536B", "BACAD6", "6388A5", False),
    ("hoveredSelectedItemWithNoData", "2085A6", "FFFFFF", "69C8DF", True),
)

def parse(data):
    # lxml preserves namespace prefixes used by mc:Ignorable.
    from lxml import etree
    return etree.fromstring(data)

def patch(source, target, all_dashboards=False):
    from lxml import etree as E
    if str(source) == str(target):
        raise ValueError("Use a separate output file")
    q = lambda ns, name: "{"+ns+"}"+name
    with zipfile.ZipFile(source) as zin:
        root = parse(zin.read("xl/styles.xml"))
        blocks = root.findall(".//"+q(S,"dxfs"))
        styles = root.findall(".//"+q(S,"slicerStyle"))
        navy = next((s for s in styles if s.get("name")==STYLE), None)
        if navy is None or not blocks:
            raise ValueError("Expected native style structure missing")
        # Preserve the first block and its existing indices. Duplicate blocks
        # in the known input contain the orphaned eight navy definitions.
        if len(blocks)>2:
            raise ValueError("Unexpected duplicate dxf blocks")
        base = blocks[0]
        if len(blocks)==2:
            if len(blocks[1])!=8 or not any("FF365D78" in E.tostring(d).decode() for d in blocks[1]):
                raise ValueError("Unrecognized duplicate block; manual review required")
            ext=blocks[1].getparent()
            ext.getparent().remove(ext)
        # Keep existing styles and append explicit eight states.
        old=navy.find(q(S,"slicerStyleElements"))
        if old is not None:
            navy.remove(old)
        elems=E.SubElement(navy,q(S,"slicerStyleElements"))
        for state,bg,fg,border,bold in STATES:
            idx=len(base)
            d=E.SubElement(base,q(X,"dxf"))
            font=E.SubElement(d,q(X,"font"))
            E.SubElement(font,q(X,"b"),val="1" if bold else "0")
            E.SubElement(font,q(X,"sz"),val="11")
            E.SubElement(font,q(X,"color"),rgb="FF"+fg)
            E.SubElement(font,q(X,"name"),val="Arial")
            fill=E.SubElement(d,q(X,"fill"))
            pat=E.SubElement(fill,q(X,"patternFill"),patternType="solid")
            E.SubElement(pat,q(X,"fgColor"),rgb="FF"+bg)
            E.SubElement(pat,q(X,"bgColor"),rgb="FF"+bg)
            b=E.SubElement(d,q(X,"border"))
            for side in ("left","right","top","bottom"):
                e=E.SubElement(b,q(X,side),style="thin")
                E.SubElement(e,q(X,"color"),rgb="FF"+border)
            E.SubElement(elems,q(S,"slicerStyleElement"),type=state,dxfId=str(idx))
        base.set("count",str(len(base)))
        changes={"xl/styles.xml":E.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)}
        count=0
        for name in zin.namelist():
            if not re.fullmatch(r"xl/slicers/slicer\d+\.xml",name):
                continue
            if not all_dashboards and name!="xl/slicers/slicer1.xml":
                continue
            r=parse(zin.read(name))
            for s in r.findall(q(S,"slicer")):
                s.set("style",STYLE)
                count+=1
            changes[name]=E.tostring(r,encoding="UTF-8",xml_declaration=True,standalone=True)
        if count != (23 if all_dashboards else 5):
            raise ValueError(f"Unexpected slicer count: {count}")
        with zipfile.ZipFile(target,"w") as zout:
            for info in zin.infolist():
                zout.writestr(info,changes.get(info.filename,zin.read(info.filename)))
    with zipfile.ZipFile(target) as z:
        if z.testzip() is not None:
            raise ValueError("Invalid output ZIP")
    return count

if __name__=="__main__":
    p=argparse.ArgumentParser()
    p.add_argument("source")
    p.add_argument("target")
    p.add_argument("--all",action="store_true")
    a=p.parse_args()
    print("Styled slicers:",patch(a.source,a.target,a.all))
