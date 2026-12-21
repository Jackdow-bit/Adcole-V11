"""Executive journal panel. Keep source decisions separate from drawing limits."""

from collections import defaultdict
from datetime import datetime
from zoneinfo import ZoneInfo
from statistics import mean, stdev

from lxml import etree as E

from excel_dashboards import A, C, R, add, root

HIST_BINS = 16


def outside(x, lo, hi):
    return x is not None and (
        (lo is not None and x < lo) or (hi is not None and x > hi)
    )


def capability(values, lo, hi):
    if len(values) < 2 or (lo is None and hi is None):
        return None, None
    sd = stdev(values)
    if not sd:
        return None, None
    center = mean(values)
    distances = []
    if lo is not None:
        distances.append(center - lo)
    if hi is not None:
        distances.append(hi - center)
    pp = (hi - lo) / (6 * sd) if len(distances) == 2 else None
    return pp, min(distances) / (3 * sd)


class Lot:
    def __init__(self):
        self.values = defaultdict(list)
        self.pieces = set()
        self.rejected = set()
        self.n = self.nok = self.out = 0

    def observe(self, row):
        _, piece, _, _, _, char, x, area, result, lo, hi, _ = row
        group = self.values[char, area, lo, hi]
        # A source flag is still a decision when the reading cannot be parsed.
        if x is None and result != "Nok":
            return
        if x is not None:
            group.append(x)
        self.pieces.add(piece)
        self.n += 1
        self.out += outside(x, lo, hi)
        if result == "Nok":
            self.rejected.add(piece)
            self.nok += 1

    def ranking(self):
        rows = []
        for (char, area, lo, hi), values in self.values.items():
            pp, ppk = capability(values, lo, hi)
            rows.append((char, lo, hi, len(values), pp, ppk))
        return sorted(rows, key=lambda r: (r[-1] is None, -(r[-1] or 0)))


def palette(styles):
    fonts, fills, xfs = [styles.find("{*}" + k) for k in ("fonts", "fills", "cellXfs")]
    ids = {}
    for key, bg, fg, size, fmt in [
        ("title", "081725", "F5F8FC", 23, 0),
        ("brand", "081725", "DBA65C", 11, 0),
        ("canvas", "071522", "E7F2F8", 10, 0),
        ("section", "122C40", "F2F7FC", 12, 0),
        ("stat", "10283A", "DCEEF5", 10, 0),
        ("pct", "122B40", "DCEEF5", 10, 10),
        ("pct_bad", "442439", "FF8798", 10, 10),
        ("kpi", "10283A", "E8F6FC", 23, 3),
        ("kpi_bad", "302033", "FF788E", 23, 3),
        ("kpi_rate", "10283A", "67E8F9", 23, 10),
        ("head", "163D55", "FFFFFF", 10, 0),
        ("hint", "081725", "A4C9D9", 10, 0),
        ("count", "123D52", "67E8F9", 22, 0),
        ("bad", "442439", "FF8798", 22, 0),
        ("rate", "104438", "6EE7B7", 20, 10),
        ("text", "122B40", "E3EFF8", 10, 0),
        ("zero", "123D52", "E3EFF8", 18, 0),
        ("reject", "B82342", "FFFFFF", 18, 0),
        ("number", "122B40", "E3EFF8", 10, 2),
        ("pass", "08705F", "FFFFFF", 11, 2),
        ("risk", "A64A16", "FFFFFF", 11, 2),
        ("bar", "122B40", "31D2E6", 9, 0),
    ]:
        font = add(fonts, "font")
        add(font, "name", val="Arial")
        if key != "text":
            add(font, "b")
        add(font, "color", rgb="FF" + fg)
        add(font, "sz", val=size)
        fill = add(add(fills, "fill"), "patternFill", patternType="solid")
        add(fill, "fgColor", rgb="FF" + bg)
        ids[key] = len(xfs)
        xf = add(
            xfs,
            "xf",
            fontId=len(fonts) - 1,
            fillId=len(fills) - 1,
            numFmtId=fmt,
            borderId=0,
            xfId=0,
            applyAlignment=1,
            applyFont=1,
            applyFill=1,
            applyNumberFormat=1,
        )
        if key == "brand":
            add(xf, "alignment", horizontal="left", vertical="center", wrapText=1)
        else:
            add(xf, "alignment", horizontal="left" if key in ("title","section") else "center", vertical="center", shrinkToFit=1)
    for group in fonts, fills, xfs:
        group.set("count", str(len(group)))
    return ids


def profile(names, data, capacity, sheet_index):
    """A regular chart can color exceptions after slicer changes without VBA."""
    sheet = "'Dashboard Apoyos'!"
    space = root("chartSpace", C)
    ch = add(space, "chart")
    add(ch, "autoTitleDeleted", val=1)
    plot = add(ch, "plotArea")
    line = add(plot, "lineChart")
    add(line, "grouping", val="standard")
    for col in ("AB", "C", "D", "E", "AA"):
        span = f"{sheet}${col}$55:${col}${54+capacity}"
        add(
            names, "definedName", localSheetId=sheet_index, name="Perfil_" + col
        ).text = f"{sheet}${col}$55:INDEX({span},{sheet}$AA$52)"
    labels = ["Medición", "LSE", "LIE", "Fuera de especificación"]
    for i, (col, color) in enumerate(
        zip(["C", "D", "E", "AA"], ["18D1E8", "FF607A", "FF607A", "FF3659"])
    ):
        ser = add(line, "ser")
        add(ser, "idx", val=i)
        add(ser, "order", val=i)
        add(add(ser, "tx"), "v").text = labels[i]
        ln = add(add(ser, "spPr"), "ln", A, w=28575 if i == 0 else 19050)
        if i == 3:
            add(ln, "noFill")
        elif i == 0:
            fill = add(ln, "gradFill", A, rotWithShape=1)
            stops = add(fill, "gsLst")
            for position, shade in ((0, "0891B2"), (100000, "67E8F9")):
                add(add(stops, "gs", pos=position), "srgbClr", val=shade)
            add(fill, "lin", ang=0, scaled=1)
        else:
            add(add(ln, "solidFill"), "srgbClr", val=color)
            add(ln, "prstDash", val="dash")
        marker = add(ser, "marker")
        add(marker, "symbol", val="none" if i in (1, 2) else "circle")
        add(marker, "size", val=8 if i == 3 else 4)
        props = add(marker, "spPr")
        add(add(props, "solidFill", A), "srgbClr", val=color)
        outline = add(props, "ln", A, w=12700)
        if i == 3:
            add(add(outline, "solidFill"), "srgbClr", val="FFE4E6")
        else:
            add(outline, "noFill")
        for field, kind, column in [("cat", "str", "AB"), ("val", "num", col)]:
            ref = add(add(ser, field), kind + "Ref")
            add(ref, "f").text = sheet + "Perfil_" + column
            cache = add(ref, kind + "Cache")
            if kind == "num":
                add(cache, "formatCode").text = "0.0000"
            add(cache, "ptCount", val=len(data))
            for k, (p, a, x, hi, lo) in enumerate(data):
                value = (
                    f"{int(p)} / {a}"
                    if kind == "str"
                    else (x, hi, lo, x if outside(x, lo, hi) else None)[i]
                )
                if value is not None:
                    add(add(cache, "pt", idx=k), "v").text = str(value)
        add(ser, "smooth", val=0)
    for i in (1, 2):
        add(line, "axId", val=i)
    for i, kind, pos in [(1, "catAx", "b"), (2, "valAx", "l")]:
        ax = add(plot, kind)
        add(ax, "axId", val=i)
        add(add(ax, "scaling"), "orientation", val="minMax")
        add(ax, "delete", val=0)
        add(ax, "axPos", val=pos)
        if i == 2:
            grid = add(add(add(ax, "majorGridlines"), "spPr"), "ln", A, w=6500)
            add(add(grid, "solidFill"), "srgbClr", val="335065")
        axis_title(ax,"Pieza / Apoyo" if i==1 else "Medición (mm)")
        if i==2:
            add(ax, "numFmt", formatCode="0.0000", sourceLinked=0)
        add(ax, "tickLblPos", val="low")
        chart_text(ax,950)
        add(ax, "crossAx", val=3 - i)
        add(ax, "crosses", val="min")
    legend=add(ch,"legend")
    add(legend,"legendPos",val="b")
    chart_text(legend,950)
    add(ch, "plotVisOnly", val=0)
    add(ch, "dispBlanksAs", val="gap")
    dark_chart(space,plot)
    return space


def decorate(ws, styles, lot, data, capacity, ranking):
    from engicom_core import APOYO_IDS

    ids = palette(styles)
    ws.find(".//{*}sheetView").set("zoomScale", "85")
    cols_node = ws.find("{*}cols")
    cols_node[0].attrib.update(dict(min="1", max="24", width="8.5"))
    add(ws.find("{*}cols"), "col", min=27, max=49, hidden=1, width=16, customWidth=1)
    cells = ws.find("{*}sheetData")
    merges = ws.find("{*}mergeCells")
    merges.clear()
    rows = {int(row.get("r")): row for row in cells}
    for r in (1, 2):
        cells.remove(rows.pop(r))

    def put(r, cols, value, key="text", formula=None):
        if r not in rows:
            rows[r] = add(cells, "row", r=r)
        node = rows[r]
        start, _, end = cols.partition(":")
        if end:
            add(merges, "mergeCell", ref=f"{start}{r}:{end}{r}")
        cell = add(node, "c", r=start + str(r), s=ids[key])
        if formula:
            add(cell, "f").text = formula
        if isinstance(value, str) and not formula:
            cell.set("t", "inlineStr")
            add(add(cell, "is"), "t").text = value
        elif value is not None:
            if isinstance(value, str):
                cell.set("t", "e" if value == "#N/A" else "str")
            add(cell, "v").text = str(value)

    def rich_header(row, cols, runs, key):
        """Native cell rich text: title/date remain editable in Excel."""
        put(row, cols, "", key)
        ref=cols.split(":")[0]+str(row)
        cell=rows[row].find(f"{{*}}c[@r='{ref}']")
        inline=cell.find("{*}is")
        inline.clear()
        for value,size,color,bold,italic in runs:
            run=add(inline,"r")
            pr=add(run,"rPr")
            add(pr,"rFont",val="Arial")
            if bold: add(pr,"b")
            if italic: add(pr,"i")
            add(pr,"color",rgb="FF"+color)
            add(pr,"sz",val=size)
            t=add(run,"t")
            t.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
            t.text=value

    # Header only. Use the actual export clock; do not mistake it for a measurement date.
    generated=datetime.now(ZoneInfo("America/Monterrey")).strftime("%d/%m/%Y · %H:%M")
    put(1, "A:H", "ENGICOM | GODZILLA", "title")
    rich_header(2,"A:H",[
        ("ANÁLISIS DIMENSIONAL",12,"DBA65C",True,False),
        ("\nREPORTE ADCOLE · GENERADO "+generated,9,"C9D9E6",False,False)
    ],"brand")
    rich_header(1,"K:Q",[
        ("CONTROL DIMENSIONAL DE ÁRBOL DE LEVAS",12,"B5C8D7",True,True)
    ],"title")
    rich_header(2,"K:Q",[
        ("CONTROL DE CALIDAD  /  LOTE EXPORTADO",10,"8CA9BC",False,False)
    ],"brand")
    rich_header(1,"R:X",[
        ("01 / APOYOS · mm",19,"F5F8FC",True,False)
    ],"title")
    rich_header(2,"R:X",[
        ("INSPECCIÓN ADCOLE",10,"D8B36A",True,False)
    ],"brand")

    size, bad = len(lot.pieces), len(lot.rejected)
    for cols, label, value, style in [
        ("A:D", "PIEZAS", size, "kpi"),
        ("E:H", "PIEZAS NOK #", bad, "kpi_bad"),
        ("I:L", "FTQ DEL LOTE", (size-bad)/size if size else "N/D", "kpi_rate"),
        ("M:P", "MEDICIONES", lot.n, "kpi"),
        ("Q:T", "MEDICIONES NOK #", lot.nok, "kpi_bad"),
        ("U:X", "FUERA DE ESPEC.", lot.out, "kpi_bad"),
    ]:
        put(11, cols, label, "head")
        put(12, cols, value, style)
    put(13, "A:P", "COMPORTAMIENTO POR PIEZA / APOYO (mm)", "section",
        'IF(COUNTA(F54:Z54)>0,"SELECCIÓN MÚLTIPLE: primera característica visible","COMPORTAMIENTO POR PIEZA / APOYO (mm)")')
    put(32, "A:G", "DESVIACIÓN VS. ESPECIFICACIÓN", "section")
    put(32, "H:O", "PPK POR CARACTERÍSTICA · LOTE", "section")
    put(50, "A:X", "ROJO: fuera de límite dimensional.  # = rechazo oficial Adcole.  Ppk y KPI fijos al exportar; seleccione una característica.", "hint")
    # Preserve ranking data outside the executive display.
    for i, (name, lo, hi, n, pp, ppk) in enumerate(ranking):
        r = 55 + i
        bounds = " / ".join("—" if v is None else f"{v:g}" for v in (lo, hi))
        for c, v in zip(("AD", "AE", "AF", "AG", "AH"), (name, bounds, n, pp, ppk)):
            put(r, c, "N/D" if v is None else v)
        if i < 8:
            put(15 + i, "AB", rank_label(ranking[i]))
            put(15 + i, "AC", 1.33)
            put(15 + i, "AD", ppk if ppk is not None else None, "number")
    last = 54 + capacity
    values = f"$C$55:$C${last}"
    points = f"$B$55:$B${last}"
    lower, upper = f"$E$55:$E${last}", f"$D$55:$D${last}"
    nums, low, high, lo, hi, bins, freq = histogram_data(data)
    for col, span, bound in (("AI", lower, lo), ("AJ", upper, hi)):
        put(24, col, bound if bound is not None else "#N/A", "number",
            f"IF(AND(COUNT({values})>0,COUNT({span})=COUNT({values}),MIN({span})=MAX({span})),MIN({span}),NA())")
    put(13, "Q:X", histogram_title(data), "section",
        f'"DISTRIBUCIÓN (mm) | LIE: "&IFERROR(TEXT(AI24,"0.0000"),IF(COUNT({lower})=0,"N/A","VARIABLE"))&" | LSE: "&IFERROR(TEXT(AJ24,"0.0000"),IF(COUNT({upper})=0,"N/A","VARIABLE"))')
    put(25, "AI", low, "number", f'IF(COUNT({values}),MIN(MIN({values}),IFERROR(AI24,MIN({values})),IFERROR(AJ24,MIN({values}))),0)')
    put(25, "AJ", high, "number", f'IF(COUNT({values}),MAX(MAX({values}),IFERROR(AI24,MAX({values})),IFERROR(AJ24,MAX({values})))+IF(MAX(MAX({values}),IFERROR(AI24,MAX({values})),IFERROR(AJ24,MAX({values})))=AI25,MAX(ABS(AI25)*0.000001,0.000001),0),0)')
    for col, limit in (("AI", lo), ("AJ", hi)):
        x = (limit-low)/(high-low)*HIST_BINS if limit is not None and high>low else "#N/A"
        for r in (26, 27):
            put(r, col, x, "number", f'IFERROR(({col}24-$AI$25)/($AJ$25-$AI$25)*{HIST_BINS},NA())')
    for r, y in ((26,0),(27,1)):
        put(r,"AH",y,"number")
    for i, count in enumerate(freq):
        r = 25 + i
        edge = (
            f"$AJ$25"
            if i == HIST_BINS-1
            else f"$AI$25+($AJ$25-$AI$25)*{i+1}/{HIST_BINS}"
        )
        put(r, "AL", bins[i] if nums else "", "text", f'IF(COUNT({values}),{edge},"")')
        prev = f"-SUM(AM25:AM{r-1})" if i else ""
        put(
            r,
            "AM",
            count,
            "text",
            f'IF(ISNUMBER(AL{r}),SUMPRODUCT(--ISNUMBER({values}),--({values}<=AL{r})){prev},0)',
        )
    # The original variation breakdown remains visible under the concentration panel.
    for col, title in zip(
        ["P:Q", "R", "S:U", "V", "W:X"],
        ["Apoyo", "N", "Media (mm)", "Fuera", "% fuera"],
    ):
        put(40, col, title, "head")
    for r, a in enumerate(APOYO_IDS, 41):
        group = [(x,hi,lo) for _,point,x,hi,lo in data if point==a and x is not None]
        n=len(group)
        out=sum(outside(x,lo,hi) for x,hi,lo in group)
        put(r,"P:Q",a)
        put(r,"R",n,"text",f"SUMPRODUCT(--({points}=P{r}),--ISNUMBER({values}))")
        put(r,"S:U",round(mean(x for x,_,_ in group),6) if n else "—","text",
            f'IFERROR(ROUND(AVERAGEIF({points},P{r},{values}),6),"—")')
        put(r,"V",out,"text",f"SUMPRODUCT(--({points}=P{r}),--ISNUMBER(AA55:AA{last}))")
        put(r,"W:X",out/n if n else "—","pct",f'IFERROR(V{r}/R{r},"—")')
    # Selected-profile directional dimensional exceptions are NOT source # decisions.
    for r,label,span,op in ((51,"Sobre LSE",upper,">"),(52,"Bajo LIE",lower,"<")):
        count=sum(x is not None and bound is not None and (x>bound if op==">" else x<bound)
                  for _,_,x,hi,lo in data for bound in [hi if op==">" else lo])
        put(r,"AL",label)
        put(r,"AM",count,"number",
            f"SUMPRODUCT(--ISNUMBER({values}),--ISNUMBER({span}),--({values}{op}{span}))")
    put(31, "Q:R", f"N: {len(nums)}", "stat", f'"N: "&COUNT({values})')
    put(31, "S:U", f"Media: {mean(nums):.4f}" if nums else "Media: N/D", "stat", f'IFERROR("Media: "&TEXT(AVERAGE({values}),"0.0000"),"Media: N/D")')
    put(31, "V:X", f"s: {stdev(nums):.4f}" if len(nums)>1 else "s: N/D", "stat", f'IFERROR("s: "&TEXT(STDEV({values}),"0.0000"),"s: N/D")')
    put(31, "A:P", "LÍMITES DEL DIBUJO  |  Puntos rojos: fuera de especificación, con o sin #.", "hint")
    put(48,"A:G","Desviación dimensional (selección), no NOK oficial.","hint")
    put(48,"H:O","Meta 1.33 · RO = Runout.","hint")
    # Dark canvas under charts, controls, and table panels. No cells below the native pivot are touched.
    from openpyxl.utils import get_column_letter
    heights={**{r:11 for r in range(3,11)},
             **{r:13 for r in range(14,31)},
             **{r:13.5 for r in range(38,48)},
             1:34,2:34,11:19,12:37,13:23,31:20,32:23,40:19,48:20,49:6,50:20}
    for r in range(1,51):
        if r not in rows:
            rows[r]=add(cells,"row",r=r)
        node=rows[r]
        node.attrib.update(dict(ht=str(heights.get(r,15)),customHeight="1"))
        by_col={cell.get("r") for cell in node}
        for col in range(1,25):
            ref=f"{get_column_letter(col)}{r}"
            if ref not in by_col:
                add(node,"c",r=ref,s=ids["canvas"])

    put(52, "AA", max(1, len(data)), "text", f"MAX(1,COUNTA({points}))")
    for i in range(capacity):
        r = 55 + i
        x = None
        label = ""
        piece = None
        if i < len(data):
            p, a, x, hi, lo = data[i]
            label = f"{int(p)} / {a}"
            piece = p
            if not outside(x, lo, hi):
                x = None
        put(
            r,
            "AA",
            x if x is not None else "#N/A",
            "text",
            f"IF(AND(ISNUMBER(C{r}),OR(AND(ISNUMBER(D{r}),C{r}>D{r}),AND(ISNUMBER(E{r}),C{r}<E{r}))),C{r},NA())",
        )
        put(
            r,
            "AB",
            label,
            "text",
            f'IF(B{r}="","",AK{r}&" / "&B{r})',
        )
        put(r, "AK", piece, "text", f'IF(B{r}="","",IF(A{r}="",AK{r-1},A{r}))')
    # Overflow groups (AD:AH) were written before the AA:AB helpers.
    for r in range(55, 55 + max(0, len(ranking) - 8)):
        rows[r][:] = sorted(
            rows[r], key=lambda cell: (len(cell.get("r")), cell.get("r"))
        )
    # The native pivot occupies A54 onward; the approved executive variation
    # table must remain visible above it, even when the original sheet hides rows.
    for r in range(25, 34):
        if r in rows:
            rows[r].attrib.pop("hidden", None)
    # SpreadsheetML cells must be serialized in ascending column order.
    for node in rows.values():
        node[:] = sorted(node, key=lambda cell: (len(cell.get("r")), cell.get("r")))
    cells[:] = [rows[k] for k in sorted(rows)]
    merges.set("count", str(len(merges)))
    return generated


def ranking_chart(ranking):
    """Native clustered columns and a constant engineering reference."""
    space = root("chartSpace", C)
    ch = add(space, "chart")
    add(ch, "autoTitleDeleted", val=1)
    plot = add(ch, "plotArea")
    count = len(ranking)
    sheet = "'Dashboard Apoyos'!"
    for i, (kind, title, col) in enumerate(
        [("barChart", "Ppk", "AD"), ("lineChart", "Meta 1.33", "AC")]
    ):
        chart = add(plot, kind)
        if not i:
            add(chart, "barDir", val="col")
        add(chart, "grouping", val="standard" if i else "clustered")
        ser = add(chart, "ser")
        add(ser, "idx", val=i)
        add(ser, "order", val=i)
        add(add(ser, "tx"), "v").text = title
        props = add(ser, "spPr")
        if i:
            ln = add(props, "ln", A, w=26500)
            add(add(ln, "solidFill"), "srgbClr", val="F7BE54")
            add(ln, "prstDash", val="dash")
            add(add(ser, "marker"), "symbol", val="none")
        else:
            add(add(props, "solidFill", A), "srgbClr", val="008497")
            for k, row in enumerate(ranking):
                if row[-1] is None:
                    continue
                pt = add(ser, "dPt")
                add(pt, "idx", val=k)
                # Native DrawingML gradient; retain the existing 1.33 decision threshold.
                colors = ("064E3B", "16A34A") if row[-1] >= 3 else ("157347", "4ADE80") if row[-1] >= 1.66 else ("B57912", "FACC15") if row[-1] >= 1.33 else ("991B1B", "FB7185")
                fill = add(add(pt, "spPr"), "gradFill", A, rotWithShape=1)
                stops = add(fill, "gsLst")
                for position, color in zip((0, 100000), colors):
                    add(add(stops, "gs", pos=position), "srgbClr", val=color)
                add(fill, "lin", ang=5400000, scaled=1)
        for field, typ, c in [("cat", "str", "AB"), ("val", "num", col)]:
            ref = add(add(ser, field), typ + "Ref")
            add(ref, "f").text = f"{sheet}${c}$15:${c}${14+max(1,count)}"
            cache = add(ref, typ + "Cache")
            if typ == "num":
                add(cache, "formatCode").text = "0.00"
            add(cache, "ptCount", val=count)
            for k, row in enumerate(ranking):
                val = rank_label(row) if typ == "str" else 1.33 if i else row[-1]
                if val is not None:
                    add(add(cache, "pt", idx=k), "v").text = str(val)
        if i == 0:
            labels = add(chart,"dLbls")
            add(labels,"numFmt",formatCode="0.00",sourceLinked=0)
            chart_text(labels,1000)
            add(labels,"dLblPos",val="outEnd")
            add(labels,"showVal",val=1)
            add(chart,"gapWidth",val=55)
        for axis in (1, 2):
            add(chart, "axId", val=axis)
    for i, kind, pos in [(1, "catAx", "b"), (2, "valAx", "l")]:
        ax = add(plot, kind)
        add(ax, "axId", val=i)
        add(add(ax, "scaling"), "orientation", val="minMax")
        add(ax, "delete", val=0)
        add(ax, "axPos", val=pos)
        if i == 2:
            add(ax, "majorGridlines")
        add(ax, "tickLblPos", val="low")
        chart_text(ax,950)
        add(ax, "crossAx", val=3 - i)
        add(ax, "crosses", val="autoZero")
    legend=add(ch,"legend")
    add(legend,"legendPos",val="t")
    chart_text(legend,950)
    add(ch, "plotVisOnly", val=0)
    add(ch, "dispBlanksAs", val="gap")
    dark_chart(space,plot)
    return space


def rank_label(row):
    name, lo, hi = row[:3]
    return f"RO {hi:g}" if name == "Runout" and hi is not None else {"Concentricity":"Concentric.", "Cylindricity":"Cylindric.", "Parallelism":"Parallel."}.get(name,name)


def histogram_data(data):
    measurements = [(x, hi, lo) for _, _, x, hi, lo in data if x is not None]
    nums = [x for x, _, _ in measurements]
    def common_bound(i):
        vals = {row[i] for row in measurements}
        all_bounds = [row[i+2] for row in data if row[i+2] is not None]
        return next(iter(vals)) if len(vals) == 1 and None not in vals and len(all_bounds)==len(nums) and len(set(all_bounds))==1 else None
    lo, hi = common_bound(2), common_bound(1)
    domain = nums + [x for x in (lo, hi) if x is not None]
    low, high = (min(domain), max(domain)) if domain else (0, 0)
    if nums and high == low:
        high += max(abs(low)*0.000001, 0.000001)
    bins = [low + (high-low)*k/HIST_BINS for k in range(1,HIST_BINS)] + [high]
    cumulative = [sum(x <= edge for x in nums) for edge in bins]
    freq = [v-prev for v,prev in zip(cumulative,[0]+cumulative)]
    return nums, low, high, lo, hi, bins, freq


def histogram_title(data):
    nums, _, _, lo, hi, _, _ = histogram_data(data)
    def label(bound, idx):
        if bound is not None:
            return f"{bound:.4f}"
        return "VARIABLE" if any(row[idx] is not None for row in data) else "N/A"
    return f"DISTRIBUCIÓN (mm) | LIE: {label(lo,4)} | LSE: {label(hi,3)}"


def axis_title(axis, label):
    title=add(axis,"title")
    rich=add(add(title,"tx"),"rich")
    add(rich,"bodyPr",A)
    add(rich,"lstStyle",A)
    run=add(add(rich,"p",A),"r",A)
    rp=add(run,"rPr",A,sz=1000)
    add(add(rp,"solidFill"),"srgbClr",val="D9EFF8")
    add(run,"t",A).text=label
    add(title,"overlay",val=0)


def chart_text(parent,size=950):
    tx=add(parent,"txPr")
    add(tx,"bodyPr",A)
    add(tx,"lstStyle",A)
    run=add(add(add(tx,"p",A),"pPr"),"defRPr",sz=size)
    add(add(run,"solidFill"),"srgbClr",val="E0EDF5")
    add(run,"latin",A,typeface="Arial")


def dark_chart(space, plot, size=900):
    # Both chart area and plot area are dark, with light native axis text.
    for grid in plot.findall(".//{*}majorGridlines"):
        if grid.find("{*}spPr") is None:
            line=add(add(grid,"spPr"),"ln",A,w=6350)
            add(add(line,"solidFill"),"srgbClr",val="335065")
    for parent in (plot, space):
        props=add(parent,"spPr")
        add(add(props,"solidFill",A),"srgbClr",val="0B1D2D")
        ln=add(props,"ln",A,w=11430)
        add(add(ln,"solidFill"),"srgbClr",val="35556E")
    tx=add(space,"txPr")
    add(tx,"bodyPr",A)
    add(tx,"lstStyle",A)
    run=add(add(add(tx,"p",A),"pPr"),"defRPr",sz=size)
    add(add(run,"solidFill"),"srgbClr",val="D9EFF8")


def histogram_chart(data):
    """Native frequency columns backed by the existing filtered bin formulas."""
    nums, low, high, lo, hi, bins, freq = histogram_data(data)
    space = root("chartSpace", C)
    ch = add(space, "chart")
    add(ch, "autoTitleDeleted", val=1)
    plot = add(ch, "plotArea")
    chart = add(plot, "barChart")
    add(chart, "barDir", val="col")
    add(chart, "grouping", val="clustered")
    ser = add(chart, "ser")
    add(ser, "idx", val=0)
    add(ser, "order", val=0)
    add(add(ser, "tx"), "v").text = "Frecuencia"
    fill = add(add(ser, "spPr"), "gradFill", A, rotWithShape=1)
    stops = add(fill, "gsLst")
    for position, color in ((0, "075985"), (100000, "22D3EE")):
        add(add(stops, "gs", pos=position), "srgbClr", val=color)
    add(fill, "lin", ang=5400000, scaled=1)
    for field, col, values in (("cat", "AL", bins), ("val", "AM", freq)):
        ref = add(add(ser, field), "numRef")
        add(ref, "f").text = f"'Dashboard Apoyos'!${col}$25:${col}${24+HIST_BINS}"
        cache = add(ref, "numCache")
        add(cache, "formatCode").text = "0.0000" if field == "cat" else "0"
        add(cache, "ptCount", val=HIST_BINS)
        for k, value in enumerate(values):
            if nums or field == "val":
                add(add(cache, "pt", idx=k), "v").text = str(value)
    add(chart, "gapWidth", val=3)
    for i in (1, 2):
        add(chart, "axId", val=i)
    scatter = add(plot,"scatterChart")
    add(scatter,"scatterStyle",val="line")
    for i,(name,col,bound) in enumerate((("LIE","AI",lo),("LSE","AJ",hi)),1):
        ser=add(scatter,"ser")
        add(ser,"idx",val=i)
        add(ser,"order",val=i)
        add(add(ser,"tx"),"v").text=name
        ln=add(add(ser,"spPr"),"ln",A,w=24000)
        add(add(ln,"solidFill"),"srgbClr",val="FF607A")
        add(ln,"prstDash",val="dash")
        add(add(ser,"marker"),"symbol",val="none")
        x=(bound-low)/(high-low)*HIST_BINS if bound is not None and high>low else None
        for tag,c,vals in (("xVal",col,[x,x]),("yVal","AH",[0,1])):
            ref=add(add(ser,tag),"numRef")
            add(ref,"f").text=f"'Dashboard Apoyos'!${c}$26:${c}$27"
            cache=add(ref,"numCache")
            add(cache,"formatCode").text="General"
            add(cache,"ptCount",val=2)
            for k,v in enumerate(vals):
                if v is not None:
                    add(add(cache,"pt",idx=k),"v").text=str(v)
        add(ser,"smooth",val=0)
    for i in (3,4):
        add(scatter,"axId",val=i)
    for i, kind, pos in ((1, "catAx", "b"), (2, "valAx", "l")):
        ax = add(plot, kind)
        add(ax, "axId", val=i)
        add(add(ax, "scaling"), "orientation", val="minMax")
        add(ax, "delete", val=0)
        add(ax, "axPos", val=pos)
        if i == 2:
            add(ax, "majorGridlines")
            axis_title(ax,"Frecuencia")
        else:
            axis_title(ax,"Límite superior del intervalo (mm)")
        add(ax, "numFmt", formatCode="0.0000" if i == 1 else "0", sourceLinked=0)
        add(ax, "tickLblPos", val="low")
        chart_text(ax,950)
        add(ax, "crossAx", val=3-i)
        add(ax, "crosses", val="autoZero")
        if i == 2:
            add(ax,"crossBetween",val="between")
    for i,pos,maximum in ((3,"t",HIST_BINS),(4,"r",1)):
        ax=add(plot,"valAx")
        add(ax,"axId",val=i)
        scale=add(ax,"scaling")
        add(scale,"orientation",val="minMax")
        add(scale,"max",val=maximum)
        add(scale,"min",val=0)
        add(ax,"delete",val=1)
        add(ax,"axPos",val=pos)
        add(ax,"tickLblPos",val="none")
        add(ax,"crossAx",val=7-i)
        add(ax,"crosses",val="max")
    add(ch, "plotVisOnly", val=0)
    add(ch,"dispBlanksAs",val="gap")
    dark_chart(space,plot,850)
    return space


def direction_chart(data):
    """Two real Excel bars linked to dimensional deviation counts, never # counts."""
    space=root("chartSpace",C)
    ch=add(space,"chart")
    add(ch,"autoTitleDeleted",val=1)
    plot=add(ch,"plotArea")
    chart=add(plot,"barChart")
    add(chart,"barDir",val="bar")
    add(chart,"grouping",val="clustered")
    ser=add(chart,"ser")
    add(ser,"idx",val=0)
    add(ser,"order",val=0)
    add(add(ser,"tx"),"v").text="Fuera de especificación"
    fill=add(add(ser,"spPr"),"gradFill",A,rotWithShape=1)
    stops=add(fill,"gsLst")
    for position,color in ((0,"9F1239"),(100000,"FB607D")):
        add(add(stops,"gs",pos=position),"srgbClr",val=color)
    add(fill,"lin",ang=0,scaled=1)
    counts=[sum(x is not None and bound is not None and (x>bound if i==0 else x<bound)
                for _,_,x,hi,lo in data for bound in [hi if i==0 else lo]) for i in range(2)]
    for field,typ,col,vals in (("cat","str","AL",["Sobre LSE","Bajo LIE"]),("val","num","AM",counts)):
        ref=add(add(ser,field),typ+"Ref")
        add(ref,"f").text=f"'Dashboard Apoyos'!${col}$51:${col}$52"
        cache=add(ref,typ+"Cache")
        if typ=="num":
            add(cache,"formatCode").text="0"
        add(cache,"ptCount",val=2)
        for k,v in enumerate(vals):
            add(add(cache,"pt",idx=k),"v").text=str(v)
    dlabels=add(chart,"dLbls")
    add(dlabels,"numFmt",formatCode="0",sourceLinked=0)
    chart_text(dlabels,1100)
    add(dlabels,"dLblPos",val="outEnd")
    add(dlabels,"showVal",val=1)
    add(chart,"gapWidth",val=65)
    for i in (1,2):
        add(chart,"axId",val=i)
    for i,kind,pos in ((1,"catAx","l"),(2,"valAx","b")):
        ax=add(plot,kind)
        add(ax,"axId",val=i)
        scaling=add(ax,"scaling")
        add(scaling,"orientation",val="maxMin" if i==1 else "minMax")
        if i==2:
            add(scaling,"min",val=0)
        add(ax,"delete",val=0)
        add(ax,"axPos",val=pos)
        if i==2:
            add(ax,"majorGridlines")
            axis_title(ax,"Mediciones")
            add(ax,"numFmt",formatCode="0",sourceLinked=0)
        add(ax,"tickLblPos",val="low")
        chart_text(ax,950)
        add(ax,"crossAx",val=3-i)
        add(ax,"crosses",val="min" if i==1 else "autoZero")
    add(ch,"plotVisOnly",val=0)
    add(ch,"dispBlanksAs",val="gap")
    dark_chart(space,plot,1000)
    return space


def header_image(draw, rid, generated):
    """Raster banner plus native, editable generation-date textbox.
    Chart, slicer and sheet anchors below row 2 remain untouched.
    """
    xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

    def anchored(corners):
        node = add(draw, "twoCellAnchor", xdr, editAs="oneCell")
        for tag, (col, coloff, row, rowoff) in zip(("from", "to"), corners):
            corner = add(node, tag)
            for key, value in (("col", col), ("colOff", coloff), ("row", row), ("rowOff", rowoff)):
                add(corner, key).text = str(value)
        return node

    def rect(props, width, height):
        xf = add(props, "xfrm", A)
        add(xf, "off", x=0, y=0)
        add(xf, "ext", cx=width, cy=height)
        add(add(props, "prstGeom", A, prst="rect"), "avLst")

    # The image covers exactly A1:X2, not the slicer area.
    anchor = anchored(((0, 0, 0, 0), (24, 0, 2, 0)))
    pic = add(anchor, "pic")
    nv = add(pic, "nvPicPr")
    add(nv, "cNvPr", id=30, name="Encabezado ejecutivo ENGICOM",
        descr="Análisis dimensional Godzilla. Ilustración de árbol de levas.")
    add(add(nv, "cNvPicPr"), "picLocks", A, noChangeAspect=1)
    fill = add(pic, "blipFill")
    add(fill, "blip", A).set("{" + R + "}embed", rid)
    add(add(fill, "stretch", A), "fillRect")
    props = add(pic, "spPr")
    rect(props, 14630400, 863600)
    add(add(props, "ln", A), "noFill")
    add(anchor, "clientData")

    # Native text shape is later in z-order and only occupies the reserved date slot.
    anchor = anchored(((4, 0, 1, 218000), (7, 250000, 2, 0)))
    shape = add(anchor, "sp")
    nv = add(shape, "nvSpPr")
    add(nv, "cNvPr", id=31, name="Fecha de generación del reporte")
    add(nv, "cNvSpPr", txBox=1)
    props = add(shape, "spPr")
    rect(props, 2078800, 188800)
    add(props, "noFill", A)
    add(add(props, "ln", A), "noFill")
    body = add(shape, "txBody")
    add(body, "bodyPr", A, wrap="none", anchor="ctr", lIns=0, rIns=0, tIns=0, bIns=0)
    add(body, "lstStyle", A)
    para = add(body, "p", A)
    add(para, "pPr", algn="l")
    run = add(para, "r")
    pr = add(run, "rPr", lang="es-MX", sz=1050, b=1)
    add(add(pr, "solidFill"), "srgbClr", val="DDEAF4")
    add(pr, "latin", typeface="Arial")
    add(run, "t").text = generated
    add(para, "endParaRPr", lang="es-MX")
    add(anchor, "clientData")
