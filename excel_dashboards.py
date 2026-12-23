"""Append native Excel parts after the final openpyxl save."""

from copy import deepcopy
from io import BytesIO
from pathlib import Path
from posixpath import dirname, basename, relpath, normpath, join
from zipfile import ZipFile, ZIP_DEFLATED
from shutil import copyfileobj
from lxml import etree as E

O = "http://schemas.openxmlformats.org/"
S = O + "spreadsheetml/2006/main"
R = O + "officeDocument/2006/relationships"
P = O + "package/2006/relationships"
X = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
C = O + "drawingml/2006/chart"
A = O + "drawingml/2006/main"
RID = "{" + R + "}id"
APOYOS_SLICER_STYLE = "EngicomGodzillaNavy"
APOYOS_SLICER_ACTIVE = "10C7EF"  # RGB(16, 199, 239), user-approved turquoise.
APOYOS_SLICER_ROW_HEIGHT = {2: 381000, 5: 215900, 1: 215900, 4: 215900, 8: 381000}
APOYOS_SLICER_LAYOUT = {
    # Field: start column, width in columns, button columns.
    2: (0, 4, 2),     # Línea
    5: (4, 6, 2),     # Característica
    1: (10, 5, 4),    # Pieza
    4: (15, 5, 3),    # Apoyo
    8: (20, 4, 2),    # Resultado
}
MEASURES = [
    (6, "Promedio de Medicion", "average", "0070C0"),
    (10, "Espec. máxima", "max", "D82332"),
    (9, "Espec. mínima", "min", "BF9000"),
]


def root(tag, ns=S):
    return E.Element(
        "{" + ns + "}" + tag, nsmap={None: ns, "r": R, "x14": X, "c": C, "a": A}
    )


def add(parent, tag, ns=None, **kw):
    return E.SubElement(
        parent,
        "{" + (ns or E.QName(parent).namespace) + "}" + tag,
        {k: str(v) for k, v in kw.items()},
    )


def extension(parent, guid, tag, **kw):
    return add(add(add(parent, "extLst"), "ext", uri="{" + guid + "}"), tag, X, **kw)


def rows(stream):
    # Write-only openpyxl uses inline strings. Release each row as it is read.
    for _, node in E.iterparse(stream, events=("end",), tag="{" + S + "}row"):
        values = [None] * 12
        for cell in node:
            col = ord(cell.get("r")[0]) - 65
            t = cell.find("{*}is/{*}t")
            v = cell.findtext("{*}v")
            if cell.find("{*}f") is not None:
                raise ValueError("Fórmula inesperada en detalle")
            values[col] = t.text if t is not None else float(v) if v else None
        yield values
        node.clear()
        while node.getprevious() is not None:
            del node.getparent()[0]


def point_order(value):
    """Physical journal order, including auxiliary and the two sides of A."""
    from engicom_core import APOYO_IDS

    if value in APOYO_IDS:
        return (0, APOYO_IDS.index(value))
    if isinstance(value, (int, float)) or str(value).isdecimal():
        return (1, float(value))
    return (2, str(value))


def record_cache(src, out, path, table, axis, filters, expected, lot=None, concentration=None, line_filter=None, char_filter=None):
    # Only categorical fields need dictionaries. Stream numeric values and filenames.
    books = {i: {} for i in filters}
    if axis == 4:
        with src.open(path) as scan:
            it = rows(scan)
            next(it)
            values = {record[axis] for record in it}
        books[axis] = {v: i for i, v in enumerate(sorted(values, key=point_order))}
    selected = {}
    groups = {}
    blanks = set()
    numeric = set()
    count = 0
    with src.open(path) as stream, out.open(table, "w") as dest:
        it = rows(stream)
        headers = next(it)
        dest.write(f'<pivotCacheRecords xmlns="{S}" count="{expected}">'.encode())
        for record in it:
            if lot is not None:
                lot.observe(record)
            if concentration is not None and record[8] == "Nok":
                point = record[axis]
                counts = concentration["lot"]
                counts[point] = counts.get(point, 0) + 1
            count += 1
            line = ["<r>"]
            for j, v in enumerate(record):
                if v is None:
                    blanks.add(j)
                elif isinstance(v, float):
                    numeric.add(j)
                if j in books:
                    idx = books[j].setdefault(v, len(books[j]))
                    line.append(f'<x v="{idx}"/>')
                elif v is None:
                    line.append("<m/>")
                elif isinstance(v, float):
                    line.append(f'<n v="{v}"/>')
                else:
                    line.append(E.tostring(E.Element("s", v=v), encoding="unicode"))
            dest.write(("".join(line) + "</r>").encode())
            # Open on one characteristic and area so incompatible units are not averaged.
            if count == 1:
                selected = {k: record[k] for k in (5, 7) if k in books}
                if char_filter is not None: selected[5] = char_filter
            if any(record[k] != v for k, v in selected.items()) or (line_filter is not None and record[2] != line_filter):
                continue
            if concentration is not None:
                key = (record[2] if lot is not None else record[1], record[8])
                counts = concentration["selected"]
                counts[key] = counts.get(key, 0) + 1
            key = (record[1], record[axis])
            g = groups.setdefault(key, [0, 0, None, None])
            if record[6] is not None:
                g[0] += record[6]
                g[1] += 1
            for k, j, op in [(2, 10, max), (3, 9, min)]:
                v = record[j]
                if v is not None:
                    g[k] = v if g[k] is None else op(g[k], v)
        if count != expected:
            raise ValueError("Filas de tabla inconsistentes")
        dest.write(b"</pivotCacheRecords>")
    data = [
        (p, a, total / n if n else None, hi, lo)
        for (p, a), (total, n, hi, lo) in sorted(
            groups.items(), key=lambda item: (item[0][0], point_order(item[0][1]))
        )
    ]
    return headers, books, selected, count, data, blanks, numeric


def definition(n, source, headers, books, count, blanks, numeric):
    d = root("pivotCacheDefinition")
    d.attrib.update(
        {
            RID: "rId1",
            "recordCount": str(count),
            "refreshOnLoad": "0",
            "saveData": "1",
            "createdVersion": "6",
            "refreshedVersion": "6",
            "minRefreshableVersion": "3",
            "missingItemsLimit": "0",
        }
    )
    add(add(d, "cacheSource", type="worksheet"), "worksheetSource", name=source)
    fields = add(d, "cacheFields", count=len(headers))
    for j, h in enumerate(headers):
        field = add(fields, "cacheField", name=h)
        shared = add(field, "sharedItems")
        if j in (6, 9, 10):
            field.set("numFmtId", "0")
            shared.attrib.update(dict(containsString="0", containsNumber="1", containsSemiMixedTypes="0"))
        vals = books.get(j, {})
        if j in books:
            shared.set("count", str(len(vals)))
        if j in blanks:
            shared.set("containsBlank", "1")
        if j in numeric:
            shared.attrib.update(
                dict(
                    containsNumber="1",
                    containsString="0",
                    containsSemiMixedTypes="1" if j in blanks else "0",
                )
            )
        if j in (1, 3) and vals and all(isinstance(v, float) and v.is_integer() for v in vals):
            shared.set("containsInteger", "1")
        for v in vals:
            if v is None:
                add(shared, "m")
            else:
                add(shared, "n" if isinstance(v, float) else "s", v=v)
    extension(
        d,
        "725AE2AE-9491-48be-B2B4-4EB974FC3084",
        "pivotCacheDefinition",
        pivotCacheId=1000 + n,
    )
    return d


def first_row(n):
    return 55


def pivot(n, axis, headers, books, selected, data, fmt_id):
    p = root("pivotTableDefinition")
    p.attrib.update(
        dict(
            name=f"Control{n}",
            cacheId=str(n),
            dataCaption="Valores",
            updatedVersion="6",
            createdVersion="6",
            minRefreshableVersion="3",
            rowGrandTotals="0",
            colGrandTotals="0",
            compact="0",
            compactData="0",
            gridDropZones="0",
            useAutoFormatting="1",
            applyWidthHeightFormats="0",
            chartFormat="1",
        )
    )
    add(
        p,
        "location",
        ref=f"A{first_row(n)-2-len(selected)}:E{first_row(n)-1+max(1,len(data))}",
        firstHeaderRow=1,
        firstDataRow=2 + len(selected),
        firstDataCol=2,
    )
    positions = {}
    fields = add(p, "pivotFields", count=len(headers))
    for j in range(len(headers)):
        field = add(
            fields, "pivotField", showAll=0, defaultSubtotal=0, compact=0, outline=0
        )
        if j in selected:
            field.set("axis", "axisCol")
        if j in (1, axis):
            field.set("axis", "axisRow")
        if j in (6, 9, 10):
            field.set("dataField", "1")
        if books.get(j):
            items = add(field, "items", count=len(books[j]))
            order = list(books[j])
            if j in (1, axis):
                order.sort(key=point_order)
                positions[j] = {v: k for k, v in enumerate(order)}
                field.set("sortType", "manual")
            for v in order:
                item = add(items, "item", x=books[j][v])
                if j in selected and v != selected[j]:
                    item.set("h", "1")

    axes = add(p, "rowFields", count=2)
    for j in (1, axis):
        add(axes, "field", x=j)
    if data:
        items = add(p, "rowItems", count=len(data))
    last = None
    for piece, point, *_ in data:
        item = add(items, "i", r=int(piece == last))
        if piece != last:
            add(item, "x", v=positions[1][piece])
        add(item, "x", v=positions[axis][point])
        last = piece
    # Page filters can collapse several characteristics into one average when
    # the slicer is cleared. Column dimensions keep each selection separate.
    dimensions = add(p, "colFields", count=len(selected) + 1)
    for j in (*selected, -2):
        add(dimensions, "field", x=j)
    cols = add(p, "colItems", count=3)
    fields = add(p, "dataFields", count=3)
    formats = add(p, "chartFormats", count=3)
    for i, (j, name, agg, _) in enumerate(MEASURES):
        col = add(cols, "i", i=i, r=len(selected) if i else 0)
        if not i:
            for j, v in selected.items():
                add(col, "x", v=books[j][v])
        add(col, "x", v=i)
        add(fields, "dataField", fld=headers.index("Medicion") if i == 0 else j, name=name, subtotal=agg, numFmtId=fmt_id)
        fmt = add(formats, "chartFormat", chart=0, format=i, series=1)
        refs = add(
            add(fmt, "pivotArea", type="data", outline=0, fieldPosition=0),
            "references",
            count=1,
        )
        add(add(refs, "reference", field=4294967294, count=1, selected=0), "x", v=i)
    add(
        p,
        "pivotTableStyleInfo",
        name="PivotStyleMedium2",
        showRowHeaders=1,
        showColHeaders=1,
        showRowStripes=1,
        showColStripes=0,
        showLastColumn=0,
    )
    return p


def chart(title, n, data, filename):
    space = root("chartSpace", C)
    source = add(space, "pivotSource")
    add(source, "name").text = f"[{filename}]{title}!Control{n}"
    add(source, "fmtId", val=0)
    ch = add(space, "chart")
    add(ch, "autoTitleDeleted", val=1)
    formats = add(ch, "pivotFmts")
    plot = add(ch, "plotArea")
    line = add(plot, "lineChart")
    add(line, "grouping", val="standard")

    def style(node, color, measurement):
        ln = add(add(node, "spPr"), "ln", A, w=22000 if measurement else 15000)
        add(add(ln, "solidFill"), "srgbClr", val=color)
        marker = add(node, "marker")
        add(marker, "symbol", val="circle" if measurement else "none")
        add(marker, "size", val=4)
        props = add(marker, "spPr")
        add(add(props, "solidFill", A), "srgbClr", val=color)
        add(add(props, "ln", A), "noFill")

    def points(cache, idx):
        for k, r in enumerate(data):
            if r[idx] is None or (idx == 0 and k and data[k - 1][0] == r[0]):
                continue
            add(add(cache, "pt", idx=k), "v").text = str(
                int(r[idx])
                if idx == 0 or (idx == 1 and isinstance(r[idx], float))
                else r[idx]
            )

    end = first_row(n) - 1 + max(1, len(data))
    for i, (_, label, _, color) in enumerate(MEASURES):
        fmt = add(formats, "pivotFmt")
        add(fmt, "idx", val=i)
        style(fmt, color, i == 0)
        ser = add(line, "ser")
        add(ser, "idx", val=i)
        add(ser, "order", val=i)
        add(add(ser, "tx"), "v").text = label
        style(ser, color, i == 0)
        cats = add(add(ser, "cat"), "multiLvlStrRef")
        add(cats, "f").text = f"'{title}'!$A${first_row(n)}:$B${end}"
        cache = add(cats, "multiLvlStrCache")
        add(cache, "ptCount", val=len(data))
        for j in (1, 0):
            points(add(cache, "lvl"), j)
        vals = add(add(ser, "val"), "numRef")
        col = "CDE"[i]
        add(vals, "f").text = f"'{title}'!${col}${first_row(n)}:${col}${end}"
        cache = add(vals, "numCache")
        add(cache, "formatCode").text = "General"
        add(cache, "ptCount", val=len(data))
        points(cache, i + 2)
        add(ser, "smooth", val=0)
    add(line, "marker", val=1)
    for i in (1, 2):
        add(line, "axId", val=i)
    for i, kind, pos in [(1, "catAx", "b"), (2, "valAx", "l")]:
        ax = add(plot, kind)
        add(ax, "axId", val=i)
        add(add(ax, "scaling"), "orientation", val="minMax")
        add(ax, "delete", val=0)
        add(ax, "axPos", val=pos)
        if i == 2:
            grid = add(ax, "majorGridlines")
            gridline = add(add(grid, "spPr"), "ln", A, w=6350)
            add(add(gridline, "solidFill"), "srgbClr", val="D9E2EC")
        title_node = add(ax, "title")
        rich = add(add(title_node, "tx"), "rich")
        add(rich, "bodyPr", A)
        add(rich, "lstStyle", A)
        para = add(rich, "p", A)
        run = add(para, "r", A)
        add(run, "rPr", A, sz=1100, b=1)
        add(run, "t", A).text = ("Pieza / " + ("Apoyo" if n in (1, 4) else "Leva")) if i == 1 else "Medicion y limites"
        add(title_node, "overlay", val=0)
        if i == 2:
            add(ax, "numFmt", formatCode="0.000000", sourceLinked=0)
        add(ax, "majorTickMark", val="out")
        add(ax, "minorTickMark", val="none")
        add(ax, "tickLblPos", val="nextTo")
        add(ax, "crossAx", val=3 - i)
        add(ax, "crosses", val="min")
        if i == 1:
            add(ax, "noMultiLvlLbl", val=0)
    add(add(ch, "legend"), "legendPos", val="t")
    add(ch, "dispBlanksAs", val="gap")
    return space


def sheet(title, axis, data, selected, detail_style, n):
    ws = root("worksheet")
    add(add(ws, "sheetPr"), "tabColor", rgb="FF17365D")
    add(
        add(ws, "sheetViews"),
        "sheetView",
        workbookViewId=0,
        showGridLines=0,
        zoomScale=85,
    )
    add(ws, "sheetFormatPr", defaultRowHeight=15)
    add(add(ws, "cols"), "col", min=1, max=17 if n == 2 else 12,
        width=12.7 if n == 2 else 18, customWidth=1)
    cells = add(ws, "sheetData")

    def row(r, values, header=False):
        node = add(cells, "row", r=r)
        if header:
            node.attrib.update({"ht": "26", "customHeight": "1"})
        for col, v in zip("ABCDEFGHIJKL", values):
            if v is None:
                continue
            cell = add(node, "c", r=col + str(r), s=1 if header else detail_style if r >= 35 and col in "CDE" else 0)
            if isinstance(v, str):
                cell.set("t", "inlineStr")
                add(add(cell, "is"), "t").text = v
            else:
                add(cell, "v").text = str(v)

    row(1, [title.upper() + "    |    CONTROL DIMENSIONAL"], True)
    row(
        2,
        [
            (
                "Seleccione una característica y un área por vez para comparar mediciones y límites."
                if data
                else "Sin mediciones en esta familia."
            )
        ],
    )
    for r, (j, value) in enumerate(selected.items(), first_row(n) - 2 - len(selected)):
        row(r, [None, None, "Característica" if j == 5 else "Área", value])
    row(first_row(n)-2, [None, None, "Valores"])
    row(first_row(n)-1, ["Pieza", axis] + [m[1] for m in MEASURES], True)
    for i, record in enumerate(data, first_row(n)):
        row(i, record)
    add(add(ws, "mergeCells", count=1), "mergeCell", ref="A1:Q1" if n == 2 else "A1:L1")
    add(ws, "drawing", **{RID: "rId2"})
    sl = extension(ws, "A8765BA9-456A-4dab-B4F3-ACF838C121DE", "slicerList")
    add(sl, "slicer", **{RID: "rId3"})
    return ws


def empty_dashboard(title, axis, detail_style, n):
    """Keep the expected worksheet without fabricating zero measurements."""
    ws = sheet(title, axis, [], {}, detail_style, n)
    for child in list(ws.find("{*}sheetData")):
        if int(child.get("r")) > 2:
            child.getparent().remove(child)
    for tag in ("drawing", "extLst"):
        node = ws.find("{*}" + tag)
        if node is not None:
            ws.remove(node)
    return ws


def anchor(element, x, y, width, height):
    for corner, col, row in zip(element[:2], (x, x + width), (y, y + height)):
        corner[0].text = str(col)
        corner[2].text = str(row)


def compact_support_slicer(shape, field):
    """Keep the native controls inside rows 3–10, with equal gutters.

    Offsets are EMUs; 9-point filter rows and 8.5-character columns
    remain independent of the approved A1:X2 banner.
    """
    x, width, _ = APOYOS_SLICER_LAYOUT[field]
    anchor(shape, x, 2, width - 1, 7)
    # A 4px leading inset and a 55px trailing offset in the last column
    # leave a gutter between controls on the 8.5-character dashboard grid.
    for corner, coloff, rowoff in (
        (shape[0], 38100, 28575),
        (shape[1], 523875, 76200),
    ):
        corner[1].text = str(coloff)
        corner[3].text = str(rowoff)


def support_slicer_style(styles):
    """Transplant the native V15 slicer-style package, not a synthetic DXF.

    The desktop-tested design includes the exact Excel extension URIs,
    namespaces, style identities, and extended-DXF index mapping. Only
    ordinary DXF references must be remapped into the generated workbook.
    Do not replace cell styles or touch the slicer/pivot caches.
    """
    template = E.parse(str(Path(__file__).with_name("v15_design") / "styles.xml")).getroot()
    nsmap = {**styles.nsmap, **template.nsmap}
    native = E.Element(styles.tag, nsmap=nsmap)
    native.attrib.update(styles.attrib)
    mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    ignorable = "{" + mc + "}Ignorable"
    native.set(ignorable, " ".join(dict.fromkeys(
        (styles.get(ignorable, "") + " " + template.get(ignorable, "")).split()
    )))
    for child in styles:
        native.append(deepcopy(child))

    ordinary = native.find("{" + S + "}dxfs")
    if ordinary is None:
        ordinary = E.Element("{" + S + "}dxfs", count="0")
        native.insert(list(native).index(native.find("{" + S + "}cellStyles")) + 1, ordinary)
    original_dxfs = template.find("{" + S + "}dxfs")
    table_styles = native.find("{" + S + "}tableStyles")
    for source in template.find("{" + S + "}tableStyles"):
        table = deepcopy(source)
        # The native tableStyle count includes the eight x14 state elements.
        previous = next((t for t in table_styles if t.get("name") == table.get("name")), None)
        if previous is not None:
            table_styles.remove(previous)
        for element in table:
            original_id = int(element.get("dxfId"))
            element.set("dxfId", str(len(ordinary)))
            ordinary.append(deepcopy(original_dxfs[original_id]))
        table_styles.append(table)
    ordinary.set("count", str(len(ordinary)))
    table_styles.set("count", str(len(table_styles)))

    # Preserve the complete native extension payload and ordinal indices,
    # including the exact URI spelling used by Excel itself.
    ext_list = native.find("{" + S + "}extLst")
    if ext_list is None:
        ext_list = add(native, "extLst")
    source_ext = template.find("{" + S + "}extLst")
    template_uris = {e.get("uri").lower() for e in source_ext}
    for e in list(ext_list):
        if e.get("uri", "").lower() in template_uris:
            ext_list.remove(e)
    for e in source_ext:
        ext_list.append(deepcopy(e))
    return native


def slicer_cache(n, name, header, values, selected, j, sheet_base=7):
    if not values:
        raise ValueError("No se puede crear un cache de segmentación sin elementos")
    cache = root("slicerCacheDefinition", X)
    cache.attrib.update({"name": name, "sourceName": header})
    targets = add(cache, "pivotTables")
    add(targets, "pivotTable", tabId=sheet_base + n, name=f"Control{n}")
    add(targets,"pivotTable",tabId=sheet_base+n,name=f"Rechazos{n}")
    if n != 1: add(targets,"pivotTable",tabId=sheet_base+n,name=f"Linea{n}")
    items = add(
        add(add(cache, "data"), "tabular", pivotCacheId=1000 + n),
        "items",
        count=len(values),
    )
    for v, i in sorted(
        values.items(),
        key=lambda kv: point_order(kv[0]) if j in (1, 3, 4) else (kv[0] is None, kv[0]),
    ):
        item = add(items, "i", x=i)
        if j not in selected or v == selected[j]:
            item.set("s", "1")
    return cache


def line_pivot(headers,books,active,n=1,selected=None):
    """V15 Rechazos1: line identification, count of measurements, same cache."""
    p=root("pivotTableDefinition")
    p.attrib.update(dict(name="Rechazos1" if n==1 else f"Linea{n}",cacheId=str(n),dataCaption="Valores",
        updatedVersion="6",createdVersion="6",minRefreshableVersion="3",
        rowGrandTotals="0",colGrandTotals="0",compact="0",compactData="0",
        gridDropZones="0",useAutoFormatting="1",applyWidthHeightFormats="0"))
    add(p,"location",ref=f"{'BA55:BB' if n==1 else 'HG55:HH'}{55+max(1,len(active))}",firstHeaderRow=1,firstDataRow=1,firstDataCol=1)
    fields=add(p,"pivotFields",count=len(headers))
    for j in range(len(headers)):
        f=add(fields,"pivotField",showAll=0,defaultSubtotal=0,compact=0,outline=0)
        if j==2:f.set("axis","axisRow")
        if j==6:f.set("dataField","1")
        if j in books and books[j]:
            items=add(f,"items",count=len(books[j]))
            for value,index in books[j].items():
                item=add(items,"item",x=index)
                if (j==2 and value not in active) or (selected and j in selected and value!=selected[j]):item.set("h","1")
    add(add(p,"rowFields",count=1),"field",x=2)
    if active:
        items=add(p,"rowItems",count=len(active))
        for line in active:add(add(items,"i"),"x",v=books[2][line])
    add(add(p,"dataFields",count=1),"dataField",fld=6,name="Conteo de mediciones",subtotal="count",numFmtId=1)
    add(p,"pivotTableStyleInfo",name="PivotStyleMedium2",showRowHeaders=1,showColHeaders=1,showRowStripes=0,showColStripes=0,showLastColumn=0)
    return p


def rejection_pivot(n, axis, headers, books, selected, counts):
    """A second, hidden pivot on the SAME cache provides real filtered NOK counts.
    Slicers target both tables; the main measurement pivot is not modified.
    """
    from openpyxl.utils import get_column_letter
    point_ordering = sorted(books[axis], key=point_order)
    statuses = list(books[8])
    active_points = [v for v in point_ordering if any((v,t) in counts for t in statuses)]
    active_statuses = [t for t in statuses if any((v,t) in counts for v in active_points)]
    pages = [j for j in books if j not in (axis,8)]
    p = root("pivotTableDefinition")
    p.attrib.update(dict(name=f"Rechazos{n}",cacheId=str(n),dataCaption="Valores",
        updatedVersion="6",createdVersion="6",minRefreshableVersion="3",
        rowGrandTotals="0",colGrandTotals="0",compact="0",compactData="0",
        gridDropZones="0",useAutoFormatting="1",applyWidthHeightFormats="0"))
    endcol=get_column_letter(53+max(1,len(active_statuses)))
    add(p,"location",ref=f"BA55:{endcol}{56+max(1,len(active_points))}",
        firstHeaderRow=1,firstDataRow=2,firstDataCol=1)
    fields=add(p,"pivotFields",count=len(headers))
    order={axis:point_ordering,8:statuses}
    for j in range(len(headers)):
        field=add(fields,"pivotField",showAll=0,defaultSubtotal=0,compact=0,outline=0)
        if j==axis: field.set("axis","axisRow")
        elif j==8: field.attrib.update(dict(axis="axisCol",dataField="1"))
        elif j in pages: field.attrib.update(dict(axis="axisPage",multipleItemSelectionAllowed="1"))
        if j in books and books[j]:
            vals=order.get(j,list(books[j]))
            items=add(field,"items",count=len(vals))
            for v in vals:
                item=add(items,"item",x=books[j][v])
                if j in selected and v!=selected[j]:
                    item.set("h","1")
    add(add(p,"rowFields",count=1),"field",x=axis)
    if active_points:
        items=add(p,"rowItems",count=len(active_points))
        for v in active_points:
            add(add(items,"i"),"x",v=point_ordering.index(v))
    add(add(p,"colFields",count=1),"field",x=8)
    if active_statuses:
        items=add(p,"colItems",count=len(active_statuses))
        for t in active_statuses:
            add(add(items,"i"),"x",v=statuses.index(t))
    if pages:
        fields=add(p,"pageFields",count=len(pages))
        for j in pages:
            # Page fields are multi-select; pivotField/items/@h is the
            # authoritative filter, as in the Excel-saved reference.
            add(fields,"pageField",fld=j,hier=-1)
    add(add(p,"dataFields",count=1),"dataField",fld=8,name="Conteo de mediciones",subtotal="count",baseField=0,baseItem=0,numFmtId=1)
    add(p,"pivotTableStyleInfo",name="PivotStyleMedium2",showRowHeaders=1,showColHeaders=1,showRowStripes=0,showColStripes=0,showLastColumn=0)
    return p, active_points, active_statuses, pages


def rejection_panel(ws, styles, concentration, n, headers, axis, selected, active_points, active_statuses, pages):
    """One row per family, using official '#' decisions and the connected helper pivot."""
    from supports import palette
    from engicom_core import APOYO_IDS
    from openpyxl.utils import get_column_letter, column_index_from_string
    ids=palette(styles)
    cells=ws.find("{*}sheetData")
    merges=ws.find("{*}mergeCells")
    add(ws.find("{*}cols"),"col",min=53,max=57,width=18,hidden=1,customWidth=1)
    positions=list(APOYO_IDS) if n==1 else list(range(1,17))
    start=32 if n==1 else 25
    label="APOYO" if n==1 else "LEVA"
    lastcol="X" if n==1 else "Q"
    firstcol="P" if n==1 else "A"
    position_start=17 if n==1 else 2
    counts=concentration["selected"]

    def put(r,col,value,style="text",end=None,formula=None):
        row=cells.find(f"{{{S}}}row[@r='{r}']")
        if row is None:
            row=add(cells,"row",r=r)
        if start<=r<=start+4:
            row.attrib.update(dict(ht="20" if n==1 else "25",customHeight="1"))
        ref=f"{col}{r}"
        existing=row.find(f"{{{S}}}c[@r='{ref}']")
        if existing is not None:
            row.remove(existing)
        cell=add(row,"c",r=ref,s=ids[style])
        if formula: add(cell,"f").text=formula
        if isinstance(value,str) and not formula:
            cell.set("t","inlineStr")
            add(add(cell,"is"),"t").text=value
        elif value is not None:
            if isinstance(value,str): cell.set("t","str")
            add(cell,"v").text=str(value)
        if end: add(merges,"mergeCell",ref=f"{col}{r}:{end}{r}")

    # Persist matching pivot cells and filter captions as well as the XML definition.
    for i,j in enumerate(pages, 49):
        put(i,"BA",headers[j])
        put(i,"BB",str(selected[j]) if j in selected else "(Todas)")
    put(55,"BA","Conteo de mediciones")
    put(55,"BB",headers[8])
    put(56,"BA",headers[axis])
    for i,t in enumerate(active_statuses,54):
        put(56,get_column_letter(i),str(t))
    for r,v in enumerate(active_points,57):
        put(r,"BA",v)
        for i,t in enumerate(active_statuses,54):
            put(r,get_column_letter(i),counts.get((v,t)))

    put(start,firstcol,f"CONCENTRACIÓN DE RECHAZOS POR {label} · NOK #","section" if n==1 else "head",lastcol)
    put(start+1,firstcol,label,"head")
    put(start+2,firstcol,"NOK #","head")
    vals=[]; refs=[]
    for i,v in enumerate(positions,position_start):
        col=get_column_letter(i)
        put(start+1,col,v,"head")
        count=counts.get((v,"Nok"),0)
        vals.append(count)
        ref=f"{col}{start+2}"
        refs.append(ref)
        put(start+2,col,count,"zero",formula=f'IFERROR(GETPIVOTDATA("Conteo de mediciones",$BA$55,"{headers[axis]}",{col}{start+1},"{headers[8]}","Nok"),0)')
    a,b=refs[0],refs[-1]
    affected=sum(v>0 for v in vals)
    lot_total=sum(concentration["lot"].values())
    if n==1:
        put(start+3,"P",f"{affected} / {len(vals)} apoyos con NOK","count","T",
            f'COUNTIF({a}:{b},">0")&" / {len(vals)} apoyos con NOK"')
        put(start+3,"U",f"{sum(vals)} NOK #","bad","X",f'SUM({a}:{b})&" NOK #"')
    summary=f"{affected} de {len(vals)} posiciones con NOK  |  Concentración: {affected/len(vals):.1%}  |  Mediciones NOK: {sum(vals)}  |  NOK total del lote: {lot_total}"
    sr=start+4 if n==1 else start+3
    if n==1:
        put(sr,firstcol,f"Concentración: {affected/len(vals):.1%} · lote: {lot_total} NOK #","hint",lastcol,
            f'"Concentración: "&TEXT(COUNTIF({a}:{b},">0")/{len(vals)},"0.0%")&" · lote: {lot_total} NOK #"')
    else:
        put(sr,firstcol,summary,"hint",lastcol,
            f'COUNTIF({a}:{b},">0")&" de {len(vals)} posiciones con NOK  |  Concentración: "&TEXT(COUNTIF({a}:{b},">0")/{len(vals)},"0.0%")&"  |  Mediciones NOK: "&SUM({a}:{b})&"  |  NOK total del lote: {lot_total}"')
    names=" · ".join(str(v) for v,c in zip(positions,vals) if c)
    nameformula='&'.join(f'IF({ref}>0,{get_column_letter(i)}{start+1}&" · ","")' for i,ref in enumerate(refs,position_start))
    put(sr+1,firstcol,"Posiciones: "+(names+" · " if names else "ninguna"),"hint",lastcol,
        f'IF(SUM({a}:{b})=0,"Posiciones: ninguna","Posiciones: "&{nameformula})')
    # Red only when official NOK count is positive; conditional style follows slicers.
    dxfs=styles.find("{*}dxfs")
    if dxfs is None:
        dxfs=E.Element("{"+S+"}dxfs",count="0")
        styles.insert(list(styles).index(styles.find("{*}cellStyles"))+1,dxfs)
    dxf=add(dxfs,"dxf")
    xf=styles.find("{*}cellXfs")[ids["reject"]]
    dxf.append(deepcopy(styles.find("{*}fonts")[int(xf.get("fontId"))]))
    dxf.append(deepcopy(styles.find("{*}fills")[int(xf.get("fillId"))]))
    dxfs.set("count",str(len(dxfs)))
    cf=E.Element("{"+S+"}conditionalFormatting",sqref=f"{a}:{b}")
    rule=add(cf,"cfRule",type="cellIs",dxfId=len(dxfs)-1,priority=1,operator="greaterThan")
    add(rule,"formula").text="0"
    ws.insert(list(ws).index(merges)+1,cf)
    if n==1:
        dxf=add(dxfs,"dxf")
        xf=styles.find("{*}cellXfs")[ids["pct_bad"]]
        dxf.append(deepcopy(styles.find("{*}fonts")[int(xf.get("fontId"))]))
        dxf.append(deepcopy(styles.find("{*}fills")[int(xf.get("fillId"))]))
        dxfs.set("count",str(len(dxfs)))
        varcf=E.Element("{"+S+"}conditionalFormatting",sqref="W41:W47")
        rule=add(varcf,"cfRule",type="cellIs",dxfId=len(dxfs)-1,priority=2,operator="greaterThan")
        add(rule,"formula").text="0"
        ws.insert(list(ws).index(cf)+1,varcf)
    merges.set("count",str(len(merges)))
    cells[:]=sorted(cells,key=lambda row:int(row.get("r")))
    for row in cells:
        row[:]=sorted(row,key=lambda cell:column_index_from_string(''.join(c for c in cell.get("r") if c.isalpha())))


def integrate(base, filename):
    from supports import Lot, decorate, profile, ranking_chart, histogram_chart, direction_chart, header_image
    from nexus_signature import apply_signature

    result = BytesIO()
    with ZipFile(BytesIO(base)) as src, ZipFile(result, "w", ZIP_DEFLATED) as out:
        parts = {
            p: E.fromstring(src.read(p))
            for p in (
                "[Content_Types].xml",
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
                "xl/styles.xml",
            )
        }
        types, wb, rels, styles = parts.values()
        numfmts = styles.find("{*}numFmts")
        if numfmts is None:
            numfmts = E.Element("{" + S + "}numFmts", count="0")
            styles.insert(0, numfmts)
        fmt_id = max({int(f.get("numFmtId")) for f in numfmts} | {163}) + 1
        add(numfmts, "numFmt", numFmtId=fmt_id, formatCode="0.000000")
        numfmts.set("count", str(len(numfmts)))
        xfs = styles.find("{*}cellXfs")
        detail_style = len(xfs)
        xf = deepcopy(xfs[0])
        xf.set("numFmtId", str(fmt_id))
        xf.set("applyNumberFormat", "1")
        xfs.append(xf)
        xfs.set("count", str(len(xfs)))
        for p in src.namelist():
            if p not in parts:
                with src.open(p) as a, out.open(p, "w") as b:
                    copyfileobj(a, b)

        def write(path, element):
            out.writestr(
                path,
                E.tostring(
                    element, encoding="UTF-8", xml_declaration=True, standalone=True
                ),
            )

        def content(path, kind):
            base_type = "application/vnd."
            if kind.startswith("slicer"):
                base_type += "ms-excel."
            else:
                base_type += "openxmlformats-officedocument."
                if kind not in ("drawing", "drawingml.chart"):
                    base_type += "spreadsheetml."
            add(
                types,
                "Override",
                PartName="/" + path,
                ContentType=base_type + kind + "+xml",
            )

        def link(parent, kind, target):
            path = dirname(parent) + "/_rels/" + basename(parent) + ".rels"
            if path not in parts:
                parts[path] = E.Element("{" + P + "}Relationships", nsmap={None: P})
            relationships = parts[path]
            rid = "rId" + str(len(relationships) + 1)
            url = (
                "http://schemas.microsoft.com/office/2007/relationships"
                if kind.startswith("slicer")
                else R
            )
            add(
                relationships,
                "Relationship",
                Id=rid,
                Type=url + "/" + kind,
                Target=relpath(target, dirname(parent)),
            )
            return rid

        workbook = "xl/workbook.xml"
        caches = add(wb, "pivotCaches")
        slicers = extension(wb, "BBE1A952-AA13-448e-AADC-164F8A28A991", "slicerCaches")
        serial = 0
        # The original source tables retain sheet IDs 1–7. Optional report
        # sheets can precede the four appended pivot dashboards.
        sheet_base = max(int(sheet.get("sheetId")) for sheet in wb.find("{*}sheets"))
        for n, family in enumerate(
            ["Apoyos", "Levas", "Chatter Levas", "Chatter Apoyos"], 1
        ):
            title = "Dashboard " + family
            axis = 4 if n in (1, 4) else 3
            filters = [5] + ([7] if n != 1 else []) + [1, axis, 2, 8]
            ws = f"xl/worksheets/sheet{sheet_base+n}.xml"
            pivot_path = f"xl/pivotTables/pivotTable{n}.xml"
            definition_path = f"xl/pivotCache/pivotCacheDefinition{n}.xml"
            records = f"xl/pivotCache/pivotCacheRecords{n}.xml"
            drawing = f"xl/drawings/drawing{n+10}.xml"
            graph = f"xl/charts/chart{n+10}.xml"
            controls = f"xl/slicers/slicer{n}.xml"
            # Table IDs shift when the export omits an empty detail table.
            # Resolve the actual sheet relationship rather than table{n}.
            relpath_sheet=f"xl/worksheets/_rels/sheet{n}.xml.rels"
            table_targets=[]
            if relpath_sheet in src.namelist():
                rels=E.fromstring(src.read(relpath_sheet))
                table_targets=[rel.get("Target") for rel in rels
                               if rel.get("Type")==R+"/table"]
            if not table_targets:
                # Missing relation is valid only for a genuinely empty sheet.
                with src.open(f"xl/worksheets/sheet{n}.xml") as stream:
                    it=rows(stream);next(it)
                    if next(it,None) is not None:raise ValueError("Hoja con datos sin tabla")
                source=None;expected=0
            else:
                if len(table_targets)!=1:raise ValueError("Relaciones de tabla ambiguas")
                target=table_targets[0]
                path=target.lstrip("/") if target.startswith("/") else normpath(join("xl/worksheets",target))
                table=E.fromstring(src.read(path))
                source=table.get("displayName")
                expected=int(table.get("ref").split(":L")[1])-1
            content(ws, "worksheet")
            add(
                wb.find("{*}sheets"),
                "sheet",
                name=title,
                sheetId=sheet_base + n,
                **{RID: link(workbook, "worksheet", ws)},
            )
            if expected == 0:
                # Empty families have no valid slicer items and no useful
                # pivot view. Keep the worksheet and stable sheet IDs.
                page=empty_dashboard(title, "Apoyo" if axis == 4 else "Leva", detail_style, n)
                apply_signature(page,styles)
                write(ws,page)
                continue
            for path, kind in [
                (pivot_path, "pivotTable"),
                (definition_path, "pivotCacheDefinition"),
                (records, "pivotCacheRecords"),
                (drawing, "drawing"),
                (graph, "drawingml.chart"),
                (controls, "slicer"),
            ]:
                content(path, kind)
            add(
                caches,
                "pivotCache",
                cacheId=n,
                **{RID: link(workbook, "pivotCacheDefinition", definition_path)},
            )
            link(ws, "pivotTable", pivot_path)
            link(ws, "drawing", drawing)
            link(ws, "slicer", controls)
            link(pivot_path, "pivotCacheDefinition", definition_path)
            link(definition_path, "pivotCacheRecords", records)
            link(drawing, "chart", graph)
            lot = Lot() if n == 1 else None
            concentration = {"lot":{},"selected":{}}
            v15_records = []
            line_filter = None
            char_filter = None
            if True:
                with src.open(f"xl/worksheets/sheet{n}.xml") as stream:
                    it = rows(stream); next(it)
                    v15_records = list(it)
                if v15_records:
                    line_filter = v15_records[0][2]
                    if n==1 and any(r[5]=="Diametro" and r[2]==line_filter for r in v15_records): char_filter="Diametro"
            headers, books, selected, count, data, blanks, numeric = record_cache(
                src,
                out,
                f"xl/worksheets/sheet{n}.xml",
                records,
                axis,
                filters,
                expected,
                lot,
                concentration, line_filter, char_filter,
            )
            write(
                definition_path,
                definition(n, source, headers, books, count, blanks, numeric),
            )
            primary = pivot(n, axis, headers, books, selected, data, fmt_id)
            if line_filter is not None:
                for item in primary.find("{*}pivotFields")[2].find("{*}items"):
                    if item.get("x") != str(books[2][line_filter]): item.set("h","1")
            write(pivot_path, primary)
            page = sheet(title, headers[axis], data, selected, detail_style, n)
            if concentration is not None:
                helper=f"xl/pivotTables/rejections{n}.xml"
                content(helper,"pivotTable")
                link(ws,"pivotTable",helper)
                link(helper,"pivotCacheDefinition",definition_path)
                if n==1:
                    active_points=[line_filter] if line_filter is not None else []
                    rejection=line_pivot(headers,books,active_points)
                    active_statuses, pages=[],[]
                else:
                    rejection, active_points, active_statuses, pages = rejection_pivot(n,1,headers,books,{**selected,2:line_filter},concentration["selected"])
                    lp=f"xl/pivotTables/line{n}.xml"
                    content(lp,"pivotTable");link(ws,"pivotTable",lp);link(lp,"pivotCacheDefinition",definition_path)
                    write(lp,line_pivot(headers,books,[line_filter],n,selected))
                write(helper,rejection)
            draw = E.parse(
                str(Path(__file__).with_name("dashboard_drawing.xml"))
            ).getroot()
            template = draw[0]
            draw.remove(template)
            if n == 1:
                from v15_base import build_page, chart_part, design
                capacity = max(30,len(books[1]))
                page = build_page(page, styles, v15_records, data, selected, active_points, capacity)
                apply_signature(page,styles)
                write(ws,page)
                # Preserve V15 native drawing and chart relationships.
                from v15_base import drawing_part
                draw = drawing_part()
                for i,path in ((3,"xl/charts/histogram.xml"),(4,"xl/charts/capability.xml"),(5,"xl/charts/direction.xml")):
                    content(path,"drawingml.chart")
                    link(drawing,"chart",path)
                    write(path,chart_part(i,capacity))
                media = "xl/media/engicom_header_apoyos.jpg"
                add(types, "Override", PartName="/"+media, ContentType="image/jpeg")
                out.writestr(media, Path(__file__).with_name("engicom_header_apoyos.jpg").read_bytes())
                link(drawing,"image",media)
            else:
                from v16_family import family_page, family_chart
                from v15_base import drawing_part, design
                rejection_panel(page,styles,concentration,n,headers,1,{**selected,2:line_filter},active_points,active_statuses,pages)
                page,end,ce,np=family_page(page,styles,v15_records,data,selected,books,n,line_filter,page)
                write(ws,page)
                draw=drawing_part()
                # Keep native charts and header. Replace only the slicer anchors
                # with six controls specific to this family.
                for item in list(draw):
                    prop=item.find(".//{*}cNvPr")
                    if prop is not None and prop.get("name","").startswith("Segmentador_"):draw.remove(item)
                for i,k in ((3,"histogram"),(4,"capability"),(5,"direction")):
                    path=f"xl/charts/{k}{n}.xml"
                    content(path,"drawingml.chart");link(drawing,"chart",path)
                    write(path,family_chart(i,title,end,ce,np))
                media="xl/media/engicom_header_apoyos.jpg"
                if media not in out.namelist():
                    add(types,"Override",PartName="/"+media,ContentType="image/jpeg")
                    out.writestr(media,Path(__file__).with_name("engicom_header_apoyos.jpg").read_bytes())
                link(drawing,"image",media)
            if n == 1:
                write(graph, chart_part(2,capacity))
            else:
                write(graph, family_chart(2,title,end,ce,np))
            panel = root("slicers", X)
            for k, j in enumerate(filters):
                serial += 1
                path = f"xl/slicerCaches/slicerCache{serial}.xml"
                content(path, "slicerCache")
                name = f"Filtro_{n}_{j}"
                control = f"Segmentador_{n}_{j}"
                add(wb.find("{*}definedNames"), "definedName", name=name).text = "#N/A"
                add(
                    slicers, "slicerCache", **{RID: link(workbook, "slicerCache", path)}
                )
                write(path, slicer_cache(n, name, headers[j], books[j], {**selected, **({2:line_filter} if line_filter is not None else {})}, j, sheet_base))
                label = {5: "Característica", 7: "Área"}.get(j, headers[j])
                view = add(
                    panel,
                    "slicer",
                    name=control,
                    cache=name,
                    caption=label,
                    rowHeight=APOYOS_SLICER_ROW_HEIGHT[j] if n == 1 else 215900,
                    style=APOYOS_SLICER_STYLE,
                )
                if n == 1:
                    view.set("columnCount", str(APOYOS_SLICER_LAYOUT[j][2]))
                if n==1: continue
                shape = deepcopy(template)
                x = 2 * k + int(n == 1 and k > 0) * 2
                if n != 1:
                    x=4*k
                if n==1:
                    compact_support_slicer(shape, j)
                else:
                    anchor(shape, x, 3, 4, 7)
                    view.set("columnCount", "2" if j in (5,axis,1,2,8) else "1")
                props = shape.find(".//{*}cNvPr")
                props.set("id", str(10 + k))
                props.set("name", control)
                shape.find(".//{*}slicer").set("name", control)
                draw.append(shape)
            write(controls, design("slicers.xml") if n==1 else panel)
            write(drawing, draw)
        if len(caches) == 0:
            wb.remove(caches)
        if len(slicers) == 0:
            ext = slicers.getparent()
            ext_list = ext.getparent()
            ext_list.remove(ext)
            if len(ext_list) == 0:
                wb.remove(ext_list)
        else:
            parts["xl/styles.xml"] = support_slicer_style(styles)
        for p, element in parts.items():
            write(p, element)
    return result.getvalue()


