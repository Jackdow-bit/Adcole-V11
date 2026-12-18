"""Godzilla daily management sheet, native Excel cells and editable charts.

The caller supplies the existing SQLite session. No PDFs are re-parsed, no
images are produced, and an unconfirmed session is never called a 24 h cut.
"""
from datetime import timedelta
from math import ceil, floor, isfinite

from openpyxl.cell import WriteOnlyCell
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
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
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


NAVY, DARK, INK = '102B43', '0B2034', '183349'
PALE, WHITE, MUTED = 'E8EFF4', 'FFFFFF', '647B8C'
TEAL, BLUE, GREEN, RED = '286C68', '2B5D8E', '218761', 'C7484E'
LIGHT_GREEN, LIGHT_RED = '59D6AC', 'F58F92'
BANDS = [(3, '536A34', '≥ 3.00'), (1.67, '31895B', '1.67 – < 3.00'),
         (1.33, '8CBF55', '1.33 – < 1.67'), (1, 'E4C343', '1.00 – < 1.33'),
         (.67, 'ED8B34', '0.67 – < 1.00'), (-float('inf'), 'C33F4B', '< 0.67')]
PREFIX = {'Apoyos':'A', 'Levas':'L', 'Base Circle':'BC', 'Lift Area':'LA', 'Chatter apoyos':'CA'}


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
    # A piece can fail multiple characteristics. Count once per family +
    # characteristic (Base Circle and Lift Area share the chatter-leva family).
    top = db.execute('''SELECT CASE WHEN family IN ('Apoyos','Chatter apoyos') THEN 'APOYO'
                               WHEN family IN ('Levas','chatter Levas') THEN 'LEVA' END AS component,
                              characteristic, COUNT(DISTINCT piece) AS rejected
                       FROM measurements WHERE line=? AND result='Nok'
                         AND family IN ('Apoyos','Chatter apoyos','Levas','chatter Levas')
                       GROUP BY component, characteristic
                       ORDER BY rejected DESC, component, characteristic LIMIT 5''', (line,)).fetchall()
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
    ws.print_area = 'B2:Z76'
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
    def box(r1,c1,r2,c2,value=None,**kw):
        for r in range(r1,r2+1):
            for c in range(c1,c2+1): cell(r,c,value if (r,c)==(r1,c1) else None,**kw)
        if (r1,c1)!=(r2,c2): ws.merged_cells.add(f'{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}')
    def head(r,c1,c2,text,bg=NAVY): box(r,c1,r,c2,text,bg=bg,fg=WHITE,bold=True,size=13)
    def rowheight(r,h): ws.row_dimensions[r].height=h
    # Background and strong heading; keep the report a single printable rectangle.
    for r in range(2,77):
        rowheight(r,18)
        for c in range(2,27): cell(r,c,bg=PALE)
    box(2,2,2,7,'ENGICOM',bg='173C50',fg='83D7C7',bold=True,size=12)
    box(3,2,4,7,'GODZILLA',bg='173C50',fg=WHITE,bold=True,size=23)
    box(2,8,3,26,'REPORTE DIARIO DE CALIDAD',bg=DARK,fg=WHITE,bold=True,size=21)
    if sample:
        period = 'ADCOLE 1 + 2  |  DATOS SINTÉTICOS DE PRUEBA · NO USAR PARA PRODUCCIÓN'
    elif cutoff:
        period = f'ADCOLE 1 + 2  |  {(cutoff-timedelta(hours=24)):%d/%m/%Y %H:%M} – {cutoff:%d/%m/%Y %H:%M}  |  Corte declarado'
    else: period = 'ADCOLE 1 + 2  |  Base cargada · periodo de 24 h no confirmado'
    box(4,8,4,26,period,bg=DARK,fg='C2DCE5',size=11)
    rowheight(2,18); rowheight(3,19); rowheight(4,16)
    box(5,2,5,26,bg='339D90');rowheight(5,3)
    box(6,2,6,26,'RESULTADO GLOBAL  ·  AMBAS LÍNEAS IDENTIFICADAS',bg=NAVY,fg='AAE3D9',bold=True,size=12)
    rowheight(6,18);rowheight(7,15)
    for r in range(7,11):
        for c in range(2,27): cell(r,c,bg=NAVY)
    # Four distinct compact KPI cards. The dark FTQ/ring card is followed
    # by total volume, an OK card and a NOK card with matching semantic colors.
    for c1,c2,l,v,bg,fg,sub,fmt in [
        (5,7,'FTQ GLOBAL',good/n if n else 'N/D',NAVY,WHITE,'AAE3D9','0.00%'),
        (8,13,'INSPECCIONADAS',n,'244963',WHITE,'D3E6F1','#,##0'),
        (15,20,'BUENAS (OK)',good,'D9EFE4','125B42','235C49','#,##0'),
        (21,26,'MALAS (NOK)',bad,'F8E1E3','A93340','8B3943','#,##0')]:
        box(7,c1,7,c2,l,bg=bg,fg=sub,bold=True,align='center',size=11)
        box(8,c1,10,c2,v,bg=bg,fg=fg,bold=True,size=27 if c1!=5 else 23,align='center',fmt=fmt)
    rowheight(8,12);rowheight(9,12);rowheight(10,12);rowheight(11,6)
    # Editable doughnut chart. Its source is in the supporting table, not an image.
    cell(1,28,'Resultado');cell(1,29,'Piezas');cell(2,28,'OK');cell(2,29,good);cell(3,28,'NOK');cell(3,29,bad)
    def anchor(chart, r1,c1,r2,c2):
        chart.anchor=TwoCellAnchor(_from=AnchorMarker(col=c1-1,row=r1-1),to=AnchorMarker(col=c2,row=r2))
        ws.add_chart(chart)
    def categories(series, col, start, labels):
        ref = str(Reference(ws,min_col=col,min_row=start,max_row=start+len(labels)-1))
        series.cat=AxDataSource(strRef=StrRef(f=ref,strCache=StrData(ptCount=len(labels),pt=[StrVal(idx=i,v=t) for i,t in enumerate(labels)])))
    def cache(series,values):
        series.val.numRef.numCache=NumData(formatCode='0.00',ptCount=len(values),pt=[NumVal(idx=i,v=v) for i,v in enumerate(values) if v is not None])
    if n:
        ring=DoughnutChart();ring.holeSize=66;ring.firstSliceAng=270;ring.legend=None
        # The compact card is wider than it is tall. Avoid automatic plot
        # padding that can reduce the actual ring to a tiny dot.
        ring.layout=Layout(manualLayout=ManualLayout(layoutTarget='inner',xMode='edge',yMode='edge',
                                                     x=.33,y=.02,w=.34,h=.96))
        ring.add_data(Reference(ws,min_col=29,min_row=2,max_row=3));categories(ring.series[0],28,2,['OK','NOK']);cache(ring.series[0],[good,bad])
        for i,c in enumerate(('43C79A','D75C65')):
            p=DataPoint(idx=i);p.graphicalProperties.solidFill=c;p.graphicalProperties.line.noFill=True;ring.series[0].data_points.append(p)
        ring.graphical_properties=GraphicalProperties(solidFill=NAVY,ln=LineProperties(noFill=True))
        anchor(ring,7,2,10,4)
    highest=max((count for d in lines for _,_,count in d['top']),default=1)
    for idx,d in enumerate(lines):
        left=2 if idx==0 else 15; right=left+11
        line_bg=NAVY if idx==0 else '245371'
        head(12,left,right,f'LÍNEA {idx+1}   /   ADCOLE {idx+1}',bg=line_bg)
        box(13,left,13,left+6,'FTQ',bg='E1F0E7',fg='235C49',bold=True,size=11)
        box(13,left+7,13,right,'RECHAZO',bg='FAE5E7',fg='8B3943',bold=True,size=11,align='center')
        box(14,left,15,left+6,d['ftq'] if d['n'] else 'N/D',bg='E1F0E7',fg='125B42',bold=True,size=25,fmt='0.00%')
        box(14,left+7,15,right,d['bad']/d['n'] if d['n'] else 'N/D',bg='FAE5E7',fg='A93340',bold=True,size=23,align='center',fmt='0.00%')
        # Colored incremental FTQ strip: 12 bins, proportion visually comparable.
        for c in range(left,right+1): cell(16,c,bg=('218761' if d['n'] and (c-left+.5)/12<=d['ftq'] else 'F1CDD0' if d['n'] else 'DCE5EC'))
        for j,(lab,val,bg,fg) in enumerate([('INSPECCIONADAS',d['n'],'EDF3F7',INK),('BUENAS · OK',d['good'],'F0F8F3','125B42'),('MALAS · NOK',d['bad'],'FCF0F1','A93340')]):
            c=left+j*4;box(17,c,17,c+3,lab,bg=bg,fg=fg,bold=True,align='center',size=10)
            box(18,c,19,c+3,val,bg=bg,fg=fg,size=22,bold=True,align='center',fmt='#,##0')
        box(20,left,20,right,'TOP 5  |  DEFECTOS POR PIEZA',bg=line_bg,fg=WHITE,size=12,bold=True)
        for a,b,t in [(left,left+1,'FAMILIA'),(left+2,left+6,'CARACTERÍSTICA'),(left+7,left+9,'PIEZAS NOK'),(left+10,right,'% INSP.')]:
            box(21,a,21,b,t,bg='D6E5EF',fg='174563',bold=True,size=10,align='center')
        for j in range(5):
            r=22+j; bg='F2F6F8' if j%2==0 else WHITE
            component,char,count=d['top'][j] if j<len(d['top']) else ('','—',None)
            box(r,left,r,left+1,component,bg='E3F2F0' if component=='LEVA' else 'E4EDF8' if component else bg,fg=TEAL if component=='LEVA' else BLUE,bold=True,align='center',size=10)
            box(r,left+2,r,left+6,char,bg=bg,bold=True,size=11)
            box(r,left+7,r,left+9,count,bg=bg,align='center',bold=True,fmt='#,##0')
            box(r,left+10,r,right,count/d['n'] if count is not None and d['n'] else None,bg=bg,fg=INK,align='center',fmt='0.0%')
        # Data bars on exact counts (common scale on both lines).
        first=get_column_letter(left+7)
        ws.conditional_formatting.add(f'{first}22:{first}26',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=highest,color='80ACCA',showValue=True))
        box(27,left,27,right,'% de piezas inspeccionadas en esta línea.',fg=MUTED,size=10)
    for r,h in {12:21,13:15,14:14,15:15,16:5,17:15,18:13,19:13,20:19,21:16,27:14,28:5,30:6}.items():rowheight(r,h)
    for r in range(22,27):rowheight(r,17)
    gap=abs(lines[0]['ftq']-lines[1]['ftq'])*100 if all(d['n'] for d in lines) else None
    box(29,2,29,7,'BRECHA DE FTQ',bg='D5E4ED',fg=BLUE,bold=True,size=12)
    box(29,8,29,13,gap if gap is not None else 'N/D',bg='D5E4ED',bold=True,size=14,fmt='0.00" pp"')
    verdict=('FTQ superior: Línea 1' if lines[0]['ftq']>lines[1]['ftq'] else 'FTQ superior: Línea 2' if lines[1]['ftq']>lines[0]['ftq'] else 'FTQ equivalente') if gap is not None else 'Comparación no disponible'
    box(29,15,29,26,verdict,bg='D5E4ED',fg=INK,align='center',bold=True)
    rowheight(29,21)
    box(31,2,31,18,'DESEMPEÑO ESTADÍSTICO  |  Ppk',bg=DARK,fg=WHITE,bold=True,size=17)
    box(31,19,31,26,'OBJETIVO  ≥ 1.33',bg='D9EFE4',fg='125B42',bold=True,size=13,align='center')
    rowheight(31,25)
    box(32,2,32,26,'Mayor a menor · Ppk por característica, área y límites · N/D: sin datos, sin dispersión o sin especificación.',bg='EDF3F7',fg=MUTED,size=11)
    rowheight(32,17)
    all_valid=[g[-1] for d in lines for g in d['groups'] if g[-1] is not None]
    # Reserve headroom above/below the extreme bars for the numerical labels.
    vmin=min(all_valid,default=0);vmax=max(all_valid,default=0)
    padding=max(.12,(max(vmax,2)-min(vmin,0))*.07)
    low=min(0,floor(vmin-padding)) if vmin<0 else 0
    high=max(2,ceil(max(vmax+padding,1.33+padding)))
    helper=7
    for i,d in enumerate(lines):
        r=33 if i==0 else 53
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
        box(73,start_col,73,start_col+3,t,bg=c,fg=WHITE if j in (0,1,5) else INK,bold=True,align='center',size=11)
    box(74,2,74,26,'Referencia roja discontinua: 1.33  |  N/D sin barra. Consulte los valores y N a la derecha de esta hoja.',bg=PALE,fg=MUTED,size=11)
    box(75,2,75,26,f'Piezas sin línea excluidas del global: {unknown:,}  |  Reportes con incidencias en la base: {errors:,}  |  Una pieza puede aparecer en varios defectos.',bg=PALE,fg='755820' if unknown or errors else MUTED,size=10,bold=bool(unknown or errors))
    box(76,2,76,26,'El FTQ utiliza el marcador NOK original de Adcole. El Ppk usa los límites de dibujo y la metodología actual; no certifica estabilidad del proceso.',bg=PALE,fg=MUTED,size=10)
    for row in range(1,max(76,helper)+1):
        ws.append([grid.get((row,c)) for c in range(1,38)])
    # Source sheets retain their existing order, while the user opens on the report.
    wb.active=wb.index(ws)
    return ws
