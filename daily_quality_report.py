"""Godzilla daily management sheet, native Excel cells and editable charts.

The caller supplies the existing SQLite session. No PDFs are re-parsed, no
images are produced, and an unconfirmed session is never called a 24 h cut.
"""
from datetime import timedelta
from math import ceil, floor, isfinite

from openpyxl.cell import WriteOnlyCell
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.data_source import AxDataSource, NumData, NumVal, StrData, StrRef, StrVal
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.series import DataPoint
from openpyxl.chart.text import RichText
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RichTextProperties
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


NAVY, DARK, INK = '102B43', '0B2034', '183349'
PALE, WHITE, MUTED = 'E8EFF4', 'FFFFFF', '647B8C'
TEAL, BLUE, GREEN, RED = '286C68', '2B5D8E', '218761', 'C7484E'
LIGHT_GREEN, LIGHT_RED = '59D6AC', 'F58F92'
BANDS = [(3, '536A34', '≥ 3.00'), (1.67, '31895B', '1.67 – < 3.00'),
         (1.33, '8CBF55', '1.33 – < 1.67'), (1, 'E4C343', '1.00 – < 1.33'),
         (.67, 'ED8B34', '0.67 – < 1.00'), (-float('inf'), 'C33F4B', '< 0.67')]
PREFIX = {'Apoyos':'A', 'Levas':'L', 'Base Circle':'BC', 'Lift Area':'LA', 'Chatter apoyos':'CA'}
DIRECTIONAL_LABELS = {'Diametro':'Diámetro', 'AngleErr':'Ángulo', "BC-Rad'sErr":'Radio'}


def rank_defects(db, line, limit=5):
    """Unique rejected pieces per family, characteristic and rejection mode.

    Only the original Adcole # marker (result='Nok') establishes a rejection.
    The stored per-measurement drawing limits establish its direction, if
    available. A value at or within specification must not acquire a false
    direction just because Adcole marked it NOK.
    """
    rows=db.execute('''WITH classified AS (
        SELECT CASE WHEN family IN ('Apoyos','Chatter apoyos') THEN 'APOYO'
                    WHEN family IN ('Levas','chatter Levas') THEN 'LEVA' END AS component,
               characteristic, piece,
               CASE WHEN characteristic IN ('Diametro','AngleErr','BC-Rad''sErr') THEN
                    CASE WHEN typeof(measurement) NOT IN ('real','integer')
                               OR typeof(lsl) NOT IN ('real','integer')
                               OR typeof(usl) NOT IN ('real','integer')
                               OR lsl>=usl
                               OR abs(measurement)>1.7976931348623157e308
                               OR abs(lsl)>1.7976931348623157e308
                               OR abs(usl)>1.7976931348623157e308 THEN 'NOK sin dirección'
                         WHEN measurement>usl THEN 'Sobre medida'
                         WHEN measurement<lsl THEN 'Bajo medida'
                         ELSE 'NOK sin dirección' END
                    ELSE '' END AS direction
        FROM measurements WHERE line=? AND result='Nok'
        AND family IN ('Apoyos','Chatter apoyos','Levas','chatter Levas')
        )
        SELECT component,characteristic,direction,COUNT(DISTINCT piece) AS rejected
        FROM classified GROUP BY component,characteristic,direction
        ORDER BY rejected DESC,component,characteristic,direction LIMIT ?''',(line,limit)).fetchall()
    return [(component,f'{DIRECTIONAL_LABELS[char]} · {direction}' if char in DIRECTIONAL_LABELS else char,count)
            for component,char,direction,count in rows]


def color(value):
    return next((c for limit, c, _ in BANDS if value is not None and value >= limit), 'AAB8C2')


def chart_text(size=9, fg=INK, rotation=0, bold=False):
    """Explicit font and orientation; don't depend on Excel's auto chart style."""
    props=CharacterProperties(sz=int(size*100),solidFill=fg,b=bold)
    return RichText(bodyPr=RichTextProperties(rot=rotation,vert='horz'),
                    p=[Paragraph(pPr=ParagraphProperties(defRPr=props),endParaRPr=props)])


def configure_ppk_chart(bars, line, values, low, high):
    """Shared and explicitly visible axes for Excel's native column/line combination."""
    x,y=bars.x_axis,bars.y_axis
    x.axPos='b';x.delete=False;x.tickLblPos='low';x.tickLblSkip=1;x.tickMarkSkip=1
    x.auto=False;x.lblAlgn='ctr';x.noMultiLvlLbl=True;x.crosses='autoZero'
    x.txPr=chart_text(size=9,rotation=-3600000)
    x.spPr=GraphicalProperties(ln=LineProperties(solidFill='B1C1CC',w=9525))
    y.axPos='l';y.delete=False;y.tickLblPos='nextTo';y.crosses='autoZero';y.crossBetween='between'
    y.scaling.min=low;y.scaling.max=high;y.numFmt='0.00';y.txPr=chart_text(size=9)
    span=high-low
    y.majorUnit=next((s for s in (.25,.5,1,2,5,10,20,50,100,200,500,1000) if span/s<=8),span/6)
    y.spPr=GraphicalProperties(ln=LineProperties(solidFill='B1C1CC',w=9525))
    y.majorGridlines=ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill='E5EDF2',w=6350)))
    # Excel may enable legend keys and other fields when their XML flags are
    # omitted. Request only the number, not a colored square or series text.
    labels_only=dict(showLegendKey=False,showCatName=False,showSerName=False,
                     showPercent=False,showBubbleSize=False)
    bars.dLbls=DataLabelList(delete=False,numFmt='0.00',dLblPos='outEnd',showVal=True,
                             **labels_only,txPr=chart_text(size=8,bold=True),
                             dLbl=[DataLabel(idx=j,showVal=False,**labels_only) for j,v in enumerate(values) if v is None])
    # Exactly the same two native axes are used by the reference series.
    line.x_axis=x;line.y_axis=y
    line.dLbls=DataLabelList(delete=False,showVal=False,**labels_only,
                             dLbl=[DataLabel(idx=len(values)-1,showVal=True,numFmt='0.00',dLblPos='t',
                                             **labels_only,txPr=chart_text(size=10,fg='B13B49',bold=True),
                                             spPr=GraphicalProperties(solidFill=WHITE,ln=LineProperties(noFill=True)))])
    bars.graphical_properties=GraphicalProperties(solidFill=WHITE,ln=LineProperties(noFill=True))
    # Give the 36 inclined labels a dedicated lower margin even with the
    # reduced chart height. Both series still use the same native plot area.
    bars.layout=Layout(manualLayout=ManualLayout(layoutTarget='inner',xMode='edge',yMode='edge',
                                                 x=.042,y=.045,w=.943,h=.71))
    bars.display_blanks='gap'
    bars+=line


def finite(value):
    return float(value) if value is not None and isfinite(float(value)) else None


def expected_groups():
    """Engineering catalog, by area/characteristic/specification, not pooled lines."""
    from engicom_core import AS, LS, CL, CA
    items = {('Apoyos', char, *bounds) for support in AS.values() for char, bounds in support.items()}
    items.update(('Levas', char, *bounds) for char, bounds in LS.items())
    items.update((region, char, 0., limit) for region in ('Base Circle', 'Lift Area') for char, limit in CL.items())
    items.update(('Chatter apoyos', char, 0., limit) for char, limit in CA.items())
    return items


def key(area, characteristic, lo, hi):
    return str(area), str(characteristic), finite(lo), finite(hi)


def label(group, repeated):
    area, char, lo, hi = group
    short = {'Concentricity':'Concentric.', 'BC-Rad\'sErr':'BC-RadErr', 'BC-Vel./10°':'BC-Vel',
             'Nose-MaxLift':'NoseLift', 'Nose-Vel./1°':'NoseVel', 'Ramp+9°Vel/1°':'RampVel',
             'Ramp-MaxLift':'RampLift', 'Center-Dev':'CenterDev'}.get(char, char)
    if 'UPR' in short:
        short = short.split(')', 1)[-1].replace('UPR', '').replace(' ', '')
    if repeated:
        short += f' [{lo:g},{hi:g}]' if lo is not None and hi is not None else ' [sin esp.]'
    return f'{PREFIX.get(area, area)}: {short}'


def summarize_line(db, line):
    # Reuse the validated source-PDF NOK rule and the current Pp/Ppk method.
    from engicom_backend import piece_status, capability
    ps = piece_status(db, line)
    n = len(ps); bad = int(ps.Resultado.eq('Nok').sum())
    top = rank_defects(db,line)
    groups = {g: (0, None, None) for g in expected_groups()}
    for r in capability(db, line).to_dict('records'):
        g = key(r['Area'], r['Caracteristica'], r['Min'], r['Max'])
        groups[g] = int(r['N']), finite(r['Pp']), finite(r['Ppk'])
    counts = {}
    for a, c, _, _ in groups: counts[a,c] = counts.get((a,c), 0) + 1
    ordered = sorted(groups.items(), key=lambda x: (x[1][2] is None, -(x[1][2] or 0), str(x[0])))
    data = [(label(g, counts[g[:2]] > 1), *g, *values) for g, values in ordered]
    return {'line':line, 'n':n, 'good':n-bad, 'bad':bad, 'ftq':(n-bad)/n if n else None,
            'top':top, 'groups':data}


def add_daily_report(wb, db, cutoff=None, sample=False):
    """Append the compact executive sheet; cutoff is a user-attested local end time."""
    lines = [summarize_line(db, 'Línea 1'), summarize_line(db, 'Línea 2')]
    n = sum(d['n'] for d in lines); good = sum(d['good'] for d in lines); bad = n-good
    unknown = db.execute("SELECT COUNT(*) FROM pieces WHERE nrows>0 AND (line IS NULL OR line NOT IN ('Línea 1','Línea 2'))").fetchone()[0]
    errors = db.execute('SELECT COUNT(*) FROM pieces WHERE error IS NOT NULL').fetchone()[0]
    ws = wb.create_sheet('Daily Quality Report')
    ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 75
    ws.sheet_properties.tabColor = TEAL
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'portrait'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.page_margins.left = ws.page_margins.right = .2
    ws.page_margins.top = ws.page_margins.bottom = .2
    ws.print_area = 'B2:Z68'
    for c in range(1, 27): ws.column_dimensions[get_column_letter(c)].width = 2.2 if c in (1,14) else 8.6
    for c, width in zip(range(28,38), (27,23,28,15,15,12,12,12,13,14)):
        ws.column_dimensions[get_column_letter(c)].width = width
    grid = {}
    def cell(row, col, value=None, bg=WHITE, fg=INK, size=11, bold=False, align='left', fmt=None):
        x=WriteOnlyCell(ws, value=value)
        # Always store source characteristics as strings, never formulas.
        if isinstance(value,str): x.data_type='s'
        x.font=Font(name='Calibri', size=size, bold=bold, color=fg)
        x.fill=PatternFill('solid', fgColor=bg)
        x.alignment=Alignment(horizontal=align, vertical='center', indent=1 if align=='left' else 0, wrap_text=False)
        if fmt: x.number_format=fmt
        grid[row,col]=x
    def box(r1,c1,r2,c2,value=None,outline=None,**kw):
        for r in range(r1,r2+1):
            for c in range(c1,c2+1):
                cell(r,c,value if (r,c)==(r1,c1) else None,**kw)
                if outline:
                    edge=Side(style='thin',color=outline)
                    grid[r,c].border=Border(left=edge if c==c1 else None,right=edge if c==c2 else None,
                                            top=edge if r==r1 else None,bottom=edge if r==r2 else None)
        if (r1,c1)!=(r2,c2): ws.merged_cells.add(f'{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}')
    def head(r,c1,c2,text,bg=NAVY): box(r,c1,r,c2,text,bg=bg,fg=WHITE,bold=True,size=13)
    def rowheight(r,h): ws.row_dimensions[r].height=h
    def anchor(chart, r1,c1,r2,c2):
        chart.anchor=TwoCellAnchor(_from=AnchorMarker(col=c1-1,row=r1-1),to=AnchorMarker(col=c2,row=r2))
        ws.add_chart(chart)
    def categories(series, col, start, labels):
        ref = str(Reference(ws,min_col=col,min_row=start,max_row=start+len(labels)-1))
        series.cat=AxDataSource(strRef=StrRef(f=ref,strCache=StrData(ptCount=len(labels),pt=[StrVal(idx=i,v=t) for i,t in enumerate(labels)])))
    def cache(series,values,fmt='0.00'):
        series.val.numRef.numCache=NumData(formatCode=fmt,ptCount=len(values),pt=[NumVal(idx=i,v=v) for i,v in enumerate(values) if v is not None])
    # V5: approved Option 3. A single matrix replaces the four global cards,
    # ring and both separate line panels. Native cells and native charts only.
    for r in range(2,67):
        rowheight(r,18)
        for c in range(2,27): cell(r,c,bg=WHITE)
    box(2,2,4,13,'ENGICOM | GODZILLA',bg=DARK,fg=WHITE,bold=True,size=34,align='center')
    box(2,14,4,14,bg=DARK)
    for r in range(2,5):grid[r,14].border=Border(right=Side(style='thin',color='9AB3C2'))
    box(2,15,3,26,'REPORTE DIARIO DE CALIDAD',bg=DARK,fg=WHITE,bold=True,size=26,align='left')
    if sample:
        period = 'ADCOLE 1 + 2 · DATOS SINTÉTICOS DE PRUEBA · NO USAR PARA PRODUCCIÓN'
    elif cutoff:
        period = f'ADCOLE 1 + 2  |  {(cutoff-timedelta(hours=24)):%d/%m/%Y %H:%M} – {cutoff:%d/%m/%Y %H:%M}  |  Corte declarado'
    else: period = 'ADCOLE 1 + 2  |  Base cargada · periodo de 24 h no confirmado'
    box(4,15,4,26,period,bg=DARK,fg='B7D2E3',size=11)
    rowheight(2,16);rowheight(3,19);rowheight(4,16);rowheight(5,5)
    columns=((2,6,''),(7,9,'FTQ'),(10,12,'INSPECCIONADAS'),(13,15,'OK'),(16,17,'NOK'),(18,23,'DISTRIBUCIÓN OK / NOK'),(24,26,'RECHAZO'))
    for c1,c2,title in columns:
        box(6,c1,6,c2,title,bg='3E5D70',fg=WHITE,bold=True,size=13,align='center',outline='EDF3F7')
    rowheight(6,22)
    # Exact source fractions for the editable stacked charts; the data below
    # remains in the sheet and is never replaced with a screenshot.
    for col,title in ((28,'Resultado'),(29,'OK / inspeccionadas'),(30,'NOK / inspeccionadas')):
        cell(1,col,title,bg=NAVY,fg=WHITE,bold=True)
    records=[('GLOBAL',n,good,bad),*[(f'LÍNEA {i+1} / ADCOLE {i+1}',d['n'],d['good'],d['bad']) for i,d in enumerate(lines)]]
    semantic_green='10845F';semantic_red='C4444D';gridline='CBDAE4'
    for i,(name,inspected,ok,nok) in enumerate(records):
        r=7+i; global_row=i==0; bg=NAVY if global_row else 'E8F0F5' if i==1 else 'F2F6F8'; fg=WHITE if global_row else INK
        ratio=ok/inspected if inspected else None; rejection=nok/inspected if inspected else None
        rowheight(r,33 if global_row else 27)
        values=[name,ratio if ratio is not None else 'N/D',inspected,ok,nok,None,rejection if rejection is not None else 'N/D']
        for j,((c1,c2,_),value) in enumerate(zip(columns,values)):
            fill=semantic_green if j==3 else semantic_red if j==4 else WHITE if j==5 else bg
            textcolor=WHITE if j in (3,4) else fg
            if j==5 and not inspected:value='N/D';textcolor=MUTED
            box(r,c1,r,c2,value,bg=fill,fg=textcolor,size=(18 if global_row else 15) if j==0 else (23 if global_row else 19),
                bold=True,align='left' if j==0 else 'center',fmt='0.00%' if j in (1,6) else '#,##0' if j in (2,3,4) else None,
                outline='E3EAF0' if global_row else gridline)
        source=2+i
        cell(source,28,name);cell(source,29,ratio,fmt='0.00%');cell(source,30,rejection,fmt='0.00%')
        if not inspected:continue  # No synthetic 0% bar if there is no data.
        distribution=BarChart();distribution.type='bar';distribution.grouping='stacked';distribution.overlap=100;distribution.gapWidth=0;distribution.legend=None
        distribution.add_data(Reference(ws,min_col=29,max_col=30,min_row=source,max_row=source))
        distribution.x_axis.axPos='l';distribution.x_axis.delete=True;distribution.x_axis.tickLblPos='none'
        distribution.y_axis.axPos='b';distribution.y_axis.delete=True;distribution.y_axis.tickLblPos='none';distribution.y_axis.majorGridlines=None
        distribution.y_axis.scaling.min=0;distribution.y_axis.scaling.max=1
        distribution.layout=Layout(manualLayout=ManualLayout(layoutTarget='inner',xMode='edge',yMode='edge',x=.025,y=.17,w=.95,h=.66))
        distribution.graphical_properties=GraphicalProperties(solidFill=WHITE,ln=LineProperties(noFill=True))
        for ser,value,fill in zip(distribution.series,(ratio,rejection),(semantic_green,semantic_red)):
            categories(ser,28,source,[name]);cache(ser,[value],'0.00%')
            ser.graphicalProperties.solidFill=fill;ser.graphicalProperties.line.noFill=True
            # Omit in-bar labels only for narrow shares to prevent overlap.
            # Both exact percentages always remain in the visible matrix cells.
            ser.dLbls=DataLabelList(delete=False,numFmt='0.00%',dLblPos='ctr',showVal=value>=.16,
                                    showLegendKey=False,showCatName=False,showSerName=False,showPercent=False,showBubbleSize=False,
                                    txPr=chart_text(size=11,fg=WHITE,bold=True))
        anchor(distribution,r,18,r,23)
    rowheight(10,7)
    # Top 5 tables use the same aligned row grid as the reference design.
    highest=max((count for d in lines for _,_,count in d['top']),default=1)
    for idx,d in enumerate(lines):
        left=2 if idx==0 else 15; right=left+11
        box(11,left,11,right,f'TOP 5 DEFECTOS | ADCOLE {idx+1}',bg=NAVY,fg=WHITE,size=16,bold=True)
        for a,b,t in [(left,left+1,'FAMILIA'),(left+2,left+6,'CARACTERÍSTICA'),(left+7,left+9,'PIEZAS NOK'),(left+10,right,'% INSP.')]:
            box(12,a,12,b,t,bg='3E5D70',fg=WHITE,bold=True,size=11,align='center',outline='D9E5EC')
        for j in range(5):
            r=13+j; bg='E8F0F5' if j%2==0 else WHITE
            component,char,count=d['top'][j] if j<len(d['top']) else ('—','—',None)
            box(r,left,r,left+1,component,bg=bg,fg=INK,bold=True,align='center',size=12,outline=gridline)
            box(r,left+2,r,left+6,char,bg=bg,bold=False,size=12,outline=gridline)
            box(r,left+7,r,left+9,count if count is not None else '—',bg=bg,align='center',bold=True,fmt='#,##0',outline=gridline)
            box(r,left+10,r,right,count/d['n'] if count is not None and d['n'] else '—',bg=bg,fg=INK,align='center',bold=True,fmt='0.0%',outline=gridline)
        # One common numeric scale for both defect tables. Counts are actual
        # unique pieces and remain visible over the native Excel data bars.
        first=get_column_letter(left+7)
        ws.conditional_formatting.add(f'{first}13:{first}17',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=highest,color='418BC1',showValue=True))
    rowheight(11,24);rowheight(12,20)
    for r in range(13,18):rowheight(r,18)
    rowheight(18,5)
    gap=abs(lines[0]['ftq']-lines[1]['ftq'])*100 if all(d['n'] for d in lines) else None
    box(19,2,19,7,'BRECHA DE FTQ',bg='E3EDF4',fg=INK,bold=True,size=14,align='center')
    box(19,8,19,13,gap if gap is not None else 'N/D',bg='E3EDF4',fg=TEAL,bold=True,size=16,fmt='0.00" pp"',align='center')
    verdict=('FTQ superior: Línea 1' if lines[0]['ftq']>lines[1]['ftq'] else 'FTQ superior: Línea 2' if lines[1]['ftq']>lines[0]['ftq'] else 'FTQ equivalente') if gap is not None else 'Comparación no disponible'
    box(19,14,19,26,verdict,bg='E3EDF4',fg=INK,align='center',bold=True,size=14)
    rowheight(19,24);rowheight(20,6)
    box(21,2,21,18,'DESEMPEÑO ESTADÍSTICO  |  Ppk',bg=DARK,fg=WHITE,bold=True,size=17)
    box(21,19,21,26,'OBJETIVO  ≥ 1.33',bg=DARK,fg=WHITE,bold=True,size=13,align='center')
    rowheight(21,25)
    box(22,2,22,26,'Mayor a menor · Ppk por característica, área y límites · N/D: sin datos, sin dispersión o sin especificación.',bg='EDF3F7',fg=MUTED,size=11)
    rowheight(22,17)
    all_valid=[g[-1] for d in lines for g in d['groups'] if g[-1] is not None]
    # Reserve headroom above/below the extreme bars for the numerical labels.
    vmin=min(all_valid,default=0);vmax=max(all_valid,default=0)
    padding=max(.12,(max(vmax,2)-min(vmin,0))*.07)
    low=min(0,floor(vmin-padding)) if vmin<0 else 0
    high=max(2,ceil(max(vmax+padding,1.33+padding)))
    helper=7
    for i,d in enumerate(lines):
        r=23 if i==0 else 43
        groups=d['groups']; valid=sum(g[-1] is not None for g in groups); passed=sum(g[-1] is not None and g[-1]>=1.33 for g in groups)
        head(r,2,10,f'ADCOLE {i+1}  /  LÍNEA {i+1}',bg=NAVY if i==0 else '245371')
        box(r,11,r,17,f'{valid}/{len(groups)} calculables',bg='DDE9F0',fg=INK,bold=True,size=12,align='center')
        box(r,18,r,26,f'{passed} características ≥ 1.33',bg='D9EFE4',fg='125B42',bold=True,size=12,align='center')
        rowheight(r,22)
        for rr in range(r+1,r+19):
            rowheight(rr,18.5)
            for c in range(2,27):cell(rr,c,bg=WHITE)
        # Detailed data remains in native cells to the right of the print area.
        for j,label_ in enumerate(('Etiqueta','Área','Característica','LSL','USL','N','Pp','Ppk','Objetivo','Grupo válido'),28):cell(helper,j,label_,bg=NAVY,fg=WHITE,bold=True)
        start=helper+1
        for j,g in enumerate(groups):
            lab,a,ch,lo,hi,num,pp,ppk=g
            for k,v in enumerate((lab,a,ch,lo,hi,num,pp,ppk,1.33,'Sí' if ppk is not None else 'N/D'),28):
                cell(start+j,k,v,fmt='0.000000' if k in (31,32) else '0.00' if k in (34,35,36) else None,bg=color(ppk) if k==35 and ppk is not None else WHITE,fg=WHITE if k==35 and (ppk is not None and (ppk>=1.67 or ppk<.67)) else INK)
        end=start+len(groups)-1;helper=end+3
        bars=BarChart();bars.type='col';bars.grouping='clustered';bars.gapWidth=38;bars.legend=None
        bars.add_data(Reference(ws,min_col=35,min_row=start,max_row=end));series=bars.series[0]
        vals=[g[-1] for g in groups];labs=[g[0] for g in groups]
        categories(series,28,start,labs);cache(series,vals)
        for k,v in enumerate(vals):
            p=DataPoint(idx=k);p.graphicalProperties.solidFill=color(v);p.graphicalProperties.line.noFill=True;series.data_points.append(p)
        line=LineChart();line.add_data(Reference(ws,min_col=36,min_row=start,max_row=end));s=line.series[0]
        categories(s,28,start,labs);cache(s,[1.33]*len(labs));s.graphicalProperties.line.solidFill='B13B49';s.graphicalProperties.line.prstDash='dash';s.graphicalProperties.line.width=28575;s.marker.symbol='none'
        configure_ppk_chart(bars,line,vals,low,high);anchor(bars,r+1,2,r+18,26)
        box(r+19,2,r+19,26,'A · APOYOS     L · LEVAS     BC · BASE CIRCLE     LA · LIFT AREA     CA · CHATTER APOYOS',bg=WHITE,fg=BLUE,bold=True,size=11,align='center')
        rowheight(r+19,16)
    for j,(_,c,t) in enumerate(BANDS):
        start_col=2+j*4 if j<3 else 15+(j-3)*4
        box(63,start_col,63,start_col+3,t,bg=c,fg=WHITE if j in (0,1,5) else INK,bold=True,align='center',size=11)
    box(64,2,64,26,'Referencia roja discontinua: 1.33  |  N/D sin barra. Consulte los valores y N a la derecha de esta hoja.',bg=PALE,fg=MUTED,size=11)
    box(65,2,65,26,f'Piezas sin línea excluidas del global: {unknown:,}  |  Reportes con incidencias en la base: {errors:,}  |  Una pieza puede aparecer en varios defectos o direcciones.',bg=PALE,fg='755820' if unknown or errors else MUTED,size=10,bold=bool(unknown or errors))
    box(66,2,66,26,'NOK original Adcole (#). Sobre/bajo según límites de dibujo; NOK sin dirección si no se confirma. Ppk descriptivo: no certifica estabilidad.',bg=PALE,fg=MUTED,size=10)
    from nexus_signature import BG, EDGE, CYAN, GOLD
    rowheight(67,24);rowheight(68,18)
    box(67,2,67,4,'◈',bg=BG,fg=CYAN,size=18,bold=True,align='center')
    box(67,5,67,15,'N E X U S',bg=BG,fg=WHITE,size=18,bold=True)
    box(67,16,67,26,'ENGINEERED BY',bg=BG,fg='B6C9D9',size=10,align='right')
    box(68,2,68,15,'INDUSTRIAL INTELLIGENCE',bg=BG,fg=CYAN,size=10,bold=True)
    box(68,16,68,26,'JACKDOW-BIT',bg=BG,fg=GOLD,size=14,bold=True,align='right')
    for c in range(2,27):grid[67,c].border=Border(top=Side(style='thin',color=EDGE))
    for row in range(1,max(68,helper)+1):
        ws.append([grid.get((row,c)) for c in range(1,38)])
    # Source sheets retain their existing order, while the user opens on the report.
    wb.active=wb.index(ws)
    return ws
