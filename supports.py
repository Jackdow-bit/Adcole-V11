"""Executive journal panel. Keep source decisions separate from drawing limits."""

from collections import defaultdict
from statistics import mean, stdev

from lxml import etree as E

from excel_dashboards import A, C, add, root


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
        ("title", "091B2B", "FFFFFF", 18, 0),
        ("head", "104962", "FFFFFF", 10, 0),
        ("hint", "091B2B", "85E6F2", 10, 0),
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
        add(font, "name", val="Calibri")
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
        add(xf, "alignment", horizontal="center", vertical="center", shrinkToFit=1)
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
        zip(["C", "D", "E", "AA"], ["18D1E8", "FFA46D", "FFA46D", "FF3659"])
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
        add(marker, "size", val=8 if i == 3 else 3)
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
        add(ax, "crossAx", val=3 - i)
        add(ax, "crosses", val="min")
    add(add(ch, "legend"), "legendPos", val="b")
    add(ch, "plotVisOnly", val=0)
    add(ch, "dispBlanksAs", val="gap")
    dark_chart(space,plot)
    return space


def decorate(ws, styles, lot, data, capacity, ranking):
    from engicom_core import APOYO_IDS

    ids = palette(styles)
    ws.find(".//{*}sheetView").set("zoomScale", "75")
    add(ws.find("{*}cols"), "col", min=27, max=37, hidden=1, width=16, customWidth=1)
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

    put(1, "A:H", "ENGICOM   |   GODZILLA     /     CONTROL DIMENSIONAL", "title")
    put(1, "I:L", "01    /    APOYOS     •     mm", "title")
    put(
        2,
        "A:L",
        "LOTE EXPORTADO   /   Solo Apoyos     •     NOK oficial según #     •     FTQ sobre piezas con lectura o #     •     Indicadores y Ppk fijos al exportar",
        "hint",
    )
    size, bad = len(lot.pieces), len(lot.rejected)
    for cols, label, value, style in [
        ("A:B", "PIEZAS", size, "count"),
        ("C:D", "PIEZAS NOK  #", bad, "bad"),
        ("E:F", "FTQ", (size - bad) / size if size else "N/D", "rate"),
        ("G:H", "MEDICIONES", lot.n, "count"),
        ("I:J", "MEDICIONES NOK  #", lot.nok, "bad"),
        ("K:L", "FUERA DE ESPEC.", lot.out, "bad"),
    ]:
        put(3, cols, label, "head")
        put(4, cols, value, style)
    put(
        5,
        "A:L",
        "FILTROS    /    Elija una característica por vez. Perfil e histograma se actualizan; Ppk e indicadores corresponden al lote.",
        "hint",
    )
    put(
        13,
        "A:G",
        "PERFIL DIMENSIONAL    /    PIEZA × APOYO     •     mm",
        "head",
        'IF(COUNTA(F54:Z54)>0,"SELECCIÓN MÚLTIPLE: primera característica visible","PERFIL DIMENSIONAL   /   PIEZA × APOYO  •  mm")',
    )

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
    put(13, "H:L", histogram_title(data), "head",
        f'"DISTRIBUCIÓN (mm) | LIE: "&IFERROR(TEXT(AI24,"0.0000"),IF(COUNT({lower})=0,"N/A","VARIABLE"))&" | LSE: "&IFERROR(TEXT(AJ24,"0.0000"),IF(COUNT({upper})=0,"N/A","VARIABLE"))')
    put(25, "AI", low, "number", f'IF(COUNT({values}),MIN(MIN({values}),IFERROR(AI24,MIN({values})),IFERROR(AJ24,MIN({values}))),0)')
    put(25, "AJ", high, "number", f'IF(COUNT({values}),MAX(MAX({values}),IFERROR(AI24,MAX({values})),IFERROR(AJ24,MAX({values})))+IF(MAX(MAX({values}),IFERROR(AI24,MAX({values})),IFERROR(AJ24,MAX({values})))=AI25,MAX(ABS(AI25)*0.000001,0.000001),0),0)')
    for col, limit in (("AI", lo), ("AJ", hi)):
        x = (limit-low)/(high-low)*8 if limit is not None and high>low else "#N/A"
        for r in (26, 27):
            put(r, col, x, "number", f'IFERROR(({col}24-$AI$25)/($AJ$25-$AI$25)*8,NA())')
    for r, y in ((26,0),(27,1)):
        put(r,"AH",y,"number")
    for i, count in enumerate(freq):
        r = 25 + i
        edge = (
            f"$AJ$25"
            if i == 7
            else f"$AI$25+($AJ$25-$AI$25)*{i+1}/8"
        )
        put(r, "H", bins[i] if nums else "", "text", f'IF(COUNT({values}),{edge},"")')
        prev = f"-SUM(I25:I{r-1})" if i else ""
        put(
            r,
            "I",
            count,
            "text",
            f'IF(ISNUMBER(H{r}),SUMPRODUCT(--ISNUMBER({values}),--({values}<=H{r})){prev},0)',
        )
        put(
            r,
            "J:L",
            "▮" * round(count * 30 / max(1, max(freq))),
            "bar",
            f'REPT("▮",ROUND(I{r}*30/MAX(1,I25:I32),0))',
        )
    for col, title in zip(
        ["A", "B", "C:D", "E", "F:G"],
        ["Apoyo", "N", "Media (mm)", "Fuera", "% fuera de espec."],
    ):
        put(25, col, title, "head")
    for r, a in enumerate(APOYO_IDS, 26):
        group = [
            (x, hi, lo) for _, point, x, hi, lo in data if point == a and x is not None
        ]
        n = len(group)
        out = sum(outside(x, lo, hi) for x, hi, lo in group)
        put(r, "A", a)
        put(r, "B", n, "text", f"SUMPRODUCT(--({points}=A{r}),--ISNUMBER({values}))")
        put(
            r,
            "C:D",
            round(mean(x for x, _, _ in group), 6) if n else "—",
            "text",
            f'IFERROR(ROUND(AVERAGEIF({points},A{r},{values}),6),"—")',
        )
        put(
            r,
            "E",
            out,
            "text",
            f"SUMPRODUCT(--({points}=A{r}),--ISNUMBER(AA55:AA{last}))",
        )
        put(r, "F:G", out / n if n else "—", "rate", f'IFERROR(E{r}/B{r},"—")')
    # Visible statistics below the histogram; formulas follow the displayed profile.
    put(33, "H:I", f"N: {len(nums)}", "hint", f'"N: "&COUNT({values})')
    put(33, "J:K", f"Media: {mean(nums):.4f}" if nums else "Media: N/D", "hint", f'IFERROR("Media: "&TEXT(AVERAGE({values}),"0.0000"),"Media: N/D")')
    put(33, "L", f"s: {stdev(nums):.4f}" if len(nums) > 1 else "s: N/D", "hint", f'IFERROR("s: "&TEXT(STDEV({values}),"0.0000"),"s: N/D")')
    put(
        33,
        "A:G",
        "ROJO: fuera del límite local, con o sin #.",
        "hint",
    )

    put(34, "H:L", "PPK DEL LOTE    /    REFERENCIA 1.33", "head")
    for r, h in [(1, 38), (4, 42), (13, 25), (33, 21), (34, 22)] + [
        (i, 23) for i in range(26, 33)
    ]:
        rows[r].attrib.update({"ht": str(h), "customHeight": "1"})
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
            add(add(ln, "solidFill"), "srgbClr", val="B33150")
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
                colors = ("07552F", "4ADE80") if row[-1] >= 1.66 else ("157347", "86EFAC") if row[-1] >= 1.33 else ("991B1B", "FB7185")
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
        add(ax, "crossAx", val=3 - i)
        add(ax, "crosses", val="autoZero")
    add(add(ch, "legend"), "legendPos", val="t")
    add(ch, "plotVisOnly", val=0)
    add(ch, "dispBlanksAs", val="gap")
    dark_chart(space,plot)
    return space


def rank_label(row):
    name, lo, hi = row[:3]
    return f"{name} {hi:g}" if name == "Runout" and hi is not None else name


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
    bins = [low + (high-low)*k/8 for k in range(1,8)] + [high]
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
    add(run,"rPr",A,sz=900)
    add(run,"t",A).text=label
    add(title,"overlay",val=0)


def dark_chart(space, plot, size=900):
    # Both chart area and plot area are dark, with light native axis text.
    for grid in plot.findall(".//{*}majorGridlines"):
        if grid.find("{*}spPr") is None:
            line=add(add(grid,"spPr"),"ln",A,w=6350)
            add(add(line,"solidFill"),"srgbClr",val="335065")
    for parent in (plot, space):
        props=add(parent,"spPr")
        add(add(props,"solidFill",A),"srgbClr",val="0D2235")
        add(add(props,"ln",A),"noFill")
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
    for field, col, values in (("cat", "H", bins), ("val", "I", freq)):
        ref = add(add(ser, field), "numRef")
        add(ref, "f").text = f"'Dashboard Apoyos'!${col}$25:${col}$32"
        cache = add(ref, "numCache")
        add(cache, "formatCode").text = "0.0000" if field == "cat" else "0"
        add(cache, "ptCount", val=8)
        for k, value in enumerate(values):
            if nums or field == "val":
                add(add(cache, "pt", idx=k), "v").text = str(value)
    add(chart, "gapWidth", val=10)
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
        x=(bound-low)/(high-low)*8 if bound is not None and high>low else None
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
        add(ax, "numFmt", formatCode="0.0000" if i == 1 else "0", sourceLinked=0)
        add(ax, "tickLblPos", val="low")
        add(ax, "crossAx", val=3-i)
        add(ax, "crosses", val="autoZero")
        if i == 2:
            add(ax,"crossBetween",val="between")
    for i,pos,maximum in ((3,"t",8),(4,"r",1)):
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
