"""Excel Expert V2 restricted replacement engine. Structural validation only."""
import os
import tempfile
from pathlib import Path
import zipfile
import xml.etree.ElementTree as ET
from excel_expert import compare, manifest

def replace_parts(before, after, replacements, allowed):
    before, after = Path(before), Path(after)
    if before.resolve()==after.resolve() or after.exists():
        raise ValueError("Write only a new workbook")
    original=manifest(before)
    if not replacements or not set(replacements)<=set(allowed) or not set(replacements)<=set(original):
        raise ValueError("Part scope")
    for part, data in replacements.items():
        if not part.startswith(("xl/worksheets/","xl/charts/")) or not part.endswith(".xml") or "/" in part.split("/",2)[2]:
            raise ValueError("Protected package part")
        if not isinstance(data,bytes) or len(data)>20_000_000 or b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
            raise ValueError("Unsafe replacement")
        ET.fromstring(data)
    fd,tmp=tempfile.mkstemp(dir=after.parent,suffix=".xlsx")
    os.close(fd)
    try:
        with zipfile.ZipFile(before) as zin, zipfile.ZipFile(tmp,"w") as zout:
            for item in zin.infolist():
                zout.writestr(item,replacements.get(item.filename,zin.read(item)))
        report=compare(before,tmp,allowed)
        if not report["pass"]: raise ValueError("Package gate")
        # Atomic no-overwrite publication.
        os.link(tmp,after)
        return dict(report,native_excel_certified=False)
    finally:
        os.unlink(tmp)
