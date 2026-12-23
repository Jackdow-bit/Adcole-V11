"""Native V15 visual shell for the other dimensional families.
Draft: requires interactive Excel certification before publication.
"""
from collections import defaultdict
from copy import deepcopy
from lxml import etree as E
from openpyxl.utils import get_column_letter as letter, column_index_from_string as ci
from v15_base import (q, design, merge_styles, describe_capacity, chart_part, drawing_part,
                      add_cf, band_formula, CAPACITY_BANDS, CAPACITY_COLUMNS, CAPACITY_LABELS)
from nexus_signature import apply_signature
from excel_dashboards import point_order, anchor, add
import re

def point_token(value):
    """Excel concatenates integral numeric cell values as integers, not 1.0."""
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)

def family_page(base,styles,records,data,selected,books,n,line,old_helper=None):
    title=['','Apoyos','Levas','Chatter Levas','Chatter Apoyos'][n]
    pointname='LEVA' if n in (2,3) else 'APOYO'
    axis=3 if n in (2,3) else 4
    points=sorted(books[axis],key=point_order); chars=sorted(books[5]); areas=sorted(books[7])
    # Preserve the 16 calls/positions even if one has no measurements.
    if pointname=='LEVA': points=list(range(1,17))
    precision='0.000000' if n in (3,4) else '0.0000'
    page=design('sheet.xml'); offsets=merge_styles(styles)
    sd=page.find(q('sheetData')); rs={}; cells={}
    for row in list(sd):
        r=int(row.get('r'))
        if r>50:sd.remove(row);continue
        rs[r]=row
        for c in list(row):
            a=c.get('r')
            if ci(re.match('[A-Z]+',a)[0])>24:row.remove(c);continue
            cells[a]=c
            if c.get('s'):c.set('s',str(int(c.get('s'))+offsets['s']))
            if c.find(q('f')) is not None:
                for child in list(c):c.remove(child)
                c.attrib.pop('t',None)
    for cf in page.findall(q('conditionalFormatting')):page.remove(cf)
    cols=page.find(q('cols'))
    for c in list(cols)[1:]:cols.remove(c)
    E.SubElement(cols,q('col'),min='25',max='300',width='15',hidden='1',customWidth='1')
    def put(a,v=None,f=None):
        c=cells.get(a)
        if c is None:
            r=int(re.search(r'\d+',a)[0])
            if r not in rs:rs[r]=E.Element(q('row'),r=str(r))
            c=E.SubElement(rs[r],q('c'),r=a);cells[a]=c
        for child in list(c):c.remove(child)
        c.attrib.pop('t',None)
        if f is not None:E.SubElement(c,q('f')).text=f
        elif isinstance(v,str):
            c.set('t','inlineStr');E.SubElement(E.SubElement(c,q('is')),q('t')).text=v
        elif v is not None:E.SubElement(c,q('v')).text=str(v)
    def clear(a):put(a)
    for a in list(cells):
        r=int(re.search(r'\d+',a)[0])
        if r in (12,14,15,29,33,34,35,36,37,38,39,41,42,43,44,45,46,47,48) and cells[a].find(q('is')) is None:put(a)
    # Initial pivot cache cells, matching its two column dimensions.
    put('C52',selected[5]);put('C53',selected[7])
    for c,v in zip('ABCDE',('Pieza',pointname.title(),'Promedio de Medicion','Espec. máxima','Espec. mínima')):put(c+'54',v)
    for i,rec in enumerate(data,55):
        for c,v in zip('ABCDE',rec):put(c+str(i),v)
    if old_helper is not None:
        for c in old_helper.xpath('//*[local-name()="c" and (starts-with(@r,"BA") or starts-with(@r,"BB") or starts-with(@r,"BC"))]'):
            a=c.get('r');put(a);dest=cells[a];dest.getparent().replace(dest,deepcopy(c));cells[a]=rs[int(re.search(r'\d+',a)[0])].find(q('c')+f"[@r='{a}']")
    put('HG55','Linea');put('HH55','Conteo de mediciones');put('HG56',line)
    put('HH56',sum(r[2]==line and all(r[j]==v for j,v in selected.items()) and r[6] is not None for r in records))
    end=54+max(1,len(books[1])*len(points))
    # Reserve the hidden BA helper and HG line pivot outside the primary pivot.
    # Two selected column dimensions are never combined in statistics.
    put('BF2',f= 'IF(COUNTIF(HG56:HG57,"Línea 1")+COUNTIF(HG56:HG57,"Línea 2")=1,HG56,"")')
    put('BF3',f='IF(OR(BF2="",C52="",C53="",COUNTA(F54:AZ54)>0),"",C52)')
    put('BF4',f='IF(BF3="","",C53)')
    put('A11',title.upper());put('A12',f='IF(BF3="","Seleccione una línea, área y característica",BF3&" · "&BF4)')
    for a in ('A14','Q14','A33','H33','P33'):put(a,f='IF(BF3="","Selección no evaluable",BF2&" · "&BF3&" · "&BF4)')
    put('A13',f'COMPORTAMIENTO POR PIEZA / {pointname}');put('A15','Pos.')
    for i,col in enumerate('BDFHJLN'):
        put(col+'15',points[i] if pointname=='APOYO' and i<len(points) else None)
        put(col+'29')
    put('B15','') if pointname=='LEVA' else None;put('P15','Unidad')
    if pointname=='LEVA':put('B15','Levas 1–16')
    put('M30','Unidad según característica');put('A31','ANÁLISIS DIMENSIONAL | Rojo: fuera de los límites del dibujo.')
    put('V31','■ Fuera');put('I11','N · PIEZAS');put('L11','NOK # · PIEZAS');put('O11','% OK')
    put('P32',f'CONCENTRACIÓN POR {pointname}');put('P34',pointname);put('P35','Med. fuera')
    put('P40',pointname);put('U40','Med. fuera');put('P39','TOP 5 · MEDICIONES FUERA DE ESPECIFICACIÓN')
    put('A44',f'TOP 2 · {pointname}S PRIORITARIAS')
    # Match capacity source by line, point, characteristic and area. Use the
    # same population for upper KPI, lower index and per-position diagnostics.
    groups=defaultdict(list)
    for row in records:
        if row[6] is not None:groups[row[2],row[7],row[5],row[axis],row[9],row[10]].append(row[6])
    combined=defaultdict(list)
    for (l,a,ch,p,lo,hi),vals in groups.items():combined[l,a,ch,p].append((lo,hi,vals))
    rankgroups=defaultdict(list)
    for i,((l,a,ch,p),found) in enumerate(combined.items(),2):
        pp,ppk,count,avg,sd_,out,reason,lo,hi=describe_capacity(found,ch,zero_is_floor=(n in (3,4) or ch=='BC-Runout'))
        for col,v in zip(('HK','HL','HM','HN','HO','HP','HQ','HR','HS','HT','HU','HV'),(f'{l}|{a}|{ch}|{point_token(p)}',pp,ppk,count,avg,sd_,out,reason,lo,hi,l,a)):put(col+str(i),v)
        if ppk is not None:rankgroups[l,a,ch].append(ppk)
    maxg=max(2,len(combined)+1)
    sp=len(points)+1
    for i,p in enumerate(points,2):
        put('EJ'+str(i),p)
        put('FO'+str(i),f=f'IF(AND(BF3<>"",COUNTIF(B$55:B${end},EJ{i})>0),IFERROR(MATCH(BF2&"|"&BF4&"|"&BF3&"|"&IF(ISNUMBER(EJ{i}),TEXT(EJ{i},"0"),EJ{i}),HK$2:HK${maxg},0),0),0)')
        for dst,src in (('EU','HL'),('EV','HM'),('EL','HN'),('ES','HO'),('ET','HP'),('EW','HQ'),('FQ','HR'),('EQ','HS'),('EO','HT')):
            ix=f'INDEX({src}$2:{src}${maxg},FO{i})'
            put(dst+str(i),f=f'IF(FO{i}=0,"",IF(ISBLANK({ix}),"",{ix}))')
        put('EX'+str(i),f=f'IF(ISNUMBER(EW{i}),EW{i},-1)')
        put('EZ'+str(i),f=f'IF(ISNUMBER(EV{i}),EV{i},1E99)')
        put('EY'+str(i),f=f'IF(EX{i}<0,"",COUNTIF(EX$2:EX${sp},">"&EX{i})+COUNTIFS(EX$2:EX${sp},EX{i},EZ$2:EZ${sp},"<"&EZ{i})+COUNTIFS(EX$2:EX{i},EX{i},EZ$2:EZ{i},EZ{i}))')
        put('FA'+str(i),f=f'EJ{i}&" | N "&EL{i}&" | Ppk "&IF(ISNUMBER(EV{i}),TEXT(EV{i},"0.00"),"N/D")&" | Pp "&IF(ISNUMBER(EU{i}),TEXT(EU{i},"0.00"),"N/A / N/D")&CHAR(10)&"Media "&IF(ISNUMBER(ES{i}),TEXT(ES{i},"{precision}"),"N/D")&" | s "&IF(ISNUMBER(ET{i}),TEXT(ET{i},"{precision}"),"N/D")&" | "&FQ{i}')
    put('S12',f=f'IF(COUNT(EV2:EV{sp}),MIN(EV2:EV{sp}),"N/D")');put('V12',f=f'IF(COUNT(EU2:EU{sp}),MIN(EU2:EU{sp}),IF(COUNTIF(FQ2:FQ{sp},"Unilateral: Pp N/A")>0,"N/A","N/D"))')
    put('FB4',f='IF(ISNUMBER(S12),IF(ISNUMBER(V12),MIN(S12,V12),S12),"")')
    put('E34','ÍNDICE CRÍTICO · 0–3');put('E35',f='IF(ISNUMBER(FB4),FB4,"—")')
    put('E37',f='IF(ISNUMBER(S12),"Ppk "&TEXT(S12,"0.00"),"Ppk N/D")')
    put('E38',f='IF(ISNUMBER(V12),"Pp "&TEXT(V12,"0.00"),"Pp "&V12)')
    put('E39',f=f'COUNT(EV2:EV{sp})&"/"&COUNTIF(FO2:FO{sp},">0")&" con Ppk"')
    put('A41',f='IF(ISNUMBER(FB4),IF(AND(FB4>=1.33,COUNT(EV2:EV17)=COUNTIF(FO2:FO17,">0"),SUM(EW2:EW17)=0),"OBJETIVO CUMPLIDO · MONITOREAR",IF(FB4>=1.33,"OBJETIVO · CON ALERTA","BAJO OBJETIVO · REVISAR")),"NO EVALUABLE")')
    put('A42',f=f'IF(BF3="","Seleccione una sola línea, área y característica.",IF(COUNT(EV2:EV{sp})<COUNTIF(FO2:FO{sp},">0"),"Cobertura incompleta. Ver N, límites y dispersión.","Confirmar estabilidad. Capacidad descriptiva."))')
    for k,a in enumerate(('A45','A47'),1):put(a,f=f'IFERROR(INDEX(FA$2:FA${sp},MATCH({k},EY$2:EY${sp},0)),"Sin datos")')
    for a,ref in [('S12','S12'),('V12','V12'),('E35','FB4'),('E37','S12'),('E38','V12')]:
        for band in CAPACITY_BANDS:add_cf(page,styles,a,band_formula(ref,band),fg=band[3])
    for i,band in enumerate(CAPACITY_BANDS,2):
        put('FD'+str(i),CAPACITY_LABELS[i-2]);put('FF'+str(i),f=f'IF({band_formula("$FB$4",band)},MAX(0,MIN(3,$FB$4)),0)')
    put('FD8','Restante');put('FD9','Oculto');put('FF8',f='3-SUM(FF2:FF7)');put('FF9',3)
    # Reuse histogram chart ranges and gradient fills. Avoid silently excluding
    # outliers from mean/SD; display their counts outside the focused scale.
    for r in range(55,end+1):
        put('AA'+str(r),f=f'IF(AND(BF$3<>"",ISNUMBER(C{r})),C{r},"")')
        put('AB'+str(r),f=f'IF(AND(ISNUMBER(AA{r}),B{r}<>""),IFERROR(MATCH(B{r},EJ$2:EJ${sp},0),""),"")')
        put('AC'+str(r),f=f'IF(ISNUMBER(AB{r}),IF(ISNUMBER(INDEX(EQ$2:EQ${sp},AB{r})),INDEX(EQ$2:EQ${sp},AB{r}),""),"")')
        put('AD'+str(r),f=f'IF(ISNUMBER(AB{r}),IF(ISNUMBER(INDEX(EO$2:EO${sp},AB{r})),INDEX(EO$2:EO${sp},AB{r}),""),"")')
        put('AE'+str(r),f=f'IF(AND(ISNUMBER(AA{r}),OR(ISNUMBER(AC{r}),ISNUMBER(AD{r}))),--OR(AND(ISNUMBER(AC{r}),AA{r}<AC{r}),AND(ISNUMBER(AD{r}),AA{r}>AD{r})),"")')
        put('AF'+str(r),f=f'IF(ISNUMBER(AB{r}),AB{r}-0.4+0.8*(COUNTIF(B$55:B{r},B{r})-0.5)/MAX(1,COUNTIF(B$55:B${end},B{r})),NA())')
        put('AG'+str(r),f=f'IF(ISNUMBER(AA{r}),AA{r},NA())')
        put('AH'+str(r),f=f'IF(AE{r}=1,AA{r},NA())')
        put('AI'+str(r),f=f'--ISNUMBER(AE{r})')
    rng=f'AA55:AA{end}'; out=f'AE55:AE{end}'
    put('BF8',f=f'IF(AND(COUNT(EQ2:EQ{sp})=COUNTIF(FO2:FO{sp},">0"),COUNT(EQ2:EQ{sp})>0,MIN(EQ2:EQ{sp})=MAX(EQ2:EQ{sp})),MIN(EQ2:EQ{sp}),"")')
    put('BF9',f=f'IF(AND(COUNT(EO2:EO{sp})=COUNTIF(FO2:FO{sp},">0"),COUNT(EO2:EO{sp})>0,MIN(EO2:EO{sp})=MAX(EO2:EO{sp})),MIN(EO2:EO{sp}),"")')
    put('BF10',f=f'IF(COUNT({rng}),AVERAGE({rng}),"")');put('BF11',f=f'IF(COUNT({rng})>1,STDEV({rng}),"")')
    put('BF15',f=f'IF(COUNT({rng}),MIN(PERCENTILE({rng},0.025),IF(ISNUMBER(BF8),BF8,1E99),IF(ISNUMBER(BF9),BF9,1E99)),"")')
    put('BF16',f=f'IF(COUNT({rng}),MAX(PERCENTILE({rng},0.975),IF(ISNUMBER(BF8),BF8,-1E99),IF(ISNUMBER(BF9),BF9,-1E99),BF15+0.000001),"")')
    put('DM2',0.5);put('DM3',len(points)+0.5);put('DB2',f='IF(ISNUMBER(BF8),BF8,NA())');put('DB3',f='DB2');put('DC2',f='IF(ISNUMBER(BF9),BF9,NA())');put('DC3',f='DC2')
    for i in range(2,18):
        put('BU'+str(i),f=f'IF(ISNUMBER(BF15),BF15+(BF16-BF15)*{i-1}/16,"")')
        low='BF15' if i==2 else f'BU{i-1}'
        op='>=' if i==2 else '>'
        put('BV'+str(i),f=f'IF(ISNUMBER(BU{i}),COUNTIFS({rng},"{op}"&{low},{rng},"<="&BU{i}),NA())')
        put('DQ'+str(i),f=f'IF(ISNUMBER(BU{i}),COUNTIFS({rng},"{op}"&{low},{rng},"<="&BU{i},{out},1),NA())')
        put('DR'+str(i),f=f'BV{i}-DQ{i}')
    for rr,src in [('BW','BF8'),('BX','BF10'),('BY','BF9')]:
        for r in (2,3):put(rr+str(r),f=f'IF(ISNUMBER({src}),0.5+16*({src}-BF15)/(BF16-BF15),NA())')
    put('BZ2',0);put('BZ3',1)
    put('BW18','LIE');put('BW21','LSE')
    for a,src,lab in [('Q15','BF8','LIE'),('S15','BF10','MEDIA'),('U15','BF11','DESV. EST.'),('W15','BF9','LSE')]:
        put(a,f=f'IF(ISNUMBER({src}),"{lab} "&TEXT({src},"{precision}"),"")')
    put('Q30',f=f'"Fuera de escala: "&IF(COUNT({rng}),COUNTIF({rng},"<"&BF15)+COUNTIF({rng},">"&BF16),0)&" · Estadísticos: todas las mediciones"')
    # Concentration counts piece/position dimensional exceedances, not #.
    # No data/unknown limits are not treated as zero.
    phys=[('Nariz' if p=='Aux:G' else point_token(p),[p]) for p in points]
    if pointname=='APOYO':
        sides=[p for p in points if p in ('1:A L','1:A R')]
        phys=([('Apoyo 1',sides)] if sides else [])+[(a,b) for a,b in phys if a not in ('1:A L','1:A R')]
    pe=len(phys)+1
    for i,(label,ps) in enumerate(phys,2):
        put('ED'+str(i),label)
        put('EF'+str(i),f='+'.join(f'COUNTIFS(B$55:B${end},"{p}",AI$55:AI${end},1)' for p in ps))
        put('EG'+str(i),f='+'.join(f'COUNTIFS(B$55:B${end},"{p}",AE$55:AE${end},1)' for p in ps))
        put('EI'+str(i),f=f'IF(EG{i}>0,COUNTIF(EG$2:EG${pe},">"&EG{i})+COUNTIF(EG$2:EG{i},EG{i}),"")')
    # Rebuild only the right panel; remove all old merges to prevent phantom
    # labels (1–7, 8–16 plus duplicated positions) and merged-cell overlap.
    merges=page.find(q('mergeCells'))
    def merge(a,b):E.SubElement(merges,q('mergeCell'),ref=f'{a}:{b}')
    def clone_style(a,src):
        if a not in cells:put(a)
        if src in cells:cells[a].set('s',cells[src].get('s','0'))
    # Snapshot original panel styles before changing it.
    panel_styles={a:cells[a].get('s','0') for a in ('P34','R34','P35','R35','P36','T36','P37','T37','P39','P40','R40','U40','W40','P41','R41','U41','W41')}
    for m in list(merges):
        ref=m.get('ref'); start=ref.split(':')[0]
        if ci(re.match('[A-Z]+',start)[0])>=16 and 34<=int(re.search(r'\d+',start)[0])<=47:merges.remove(m)
    for rr in range(34,48):
        for col in 'PQRSTUVWX':put(col+str(rr))
    def panel(a,v=None,f=None,sty=None,endcol=None):
        put(a,v,f)
        if sty:cells[a].set('s',panel_styles[sty])
        if endcol:merge(a,endcol+re.search(r'\d+',a)[0])
    if pointname=='LEVA':
        blocks=[(34,35,0),(36,37,8)]
        for hr,vr,offset in blocks:
            panel('P'+str(hr),'Leva',sty='P34');panel('P'+str(vr),'Fuera',sty='P35')
            for j,col in enumerate('QRSTUVWX'):
                i=offset+j+2
                panel(col+str(hr),offset+j+1,sty='R34')
                panel(col+str(vr),f=f'IF(EF{i}=0,"—",EG{i})',sty='R35')
                add_cf(page,styles,col+str(vr),f'AND(ISNUMBER({col}{vr}),{col}{vr}>0)',bg='98263B',fg='FFFFFF')
    else:
        panel('P34','Apoyo',sty='P34',endcol='Q');panel('P35','Fuera',sty='P35',endcol='Q')
        for i,col in enumerate('RSTUVWX',2):
            if i<=pe:
                panel(col+'34',phys[i-2][0],sty='R34')
                panel(col+'35',f=f'IF(EF{i}=0,"—",EG{i})',sty='R35')
                add_cf(page,styles,col+'35',f'AND(ISNUMBER({col}35),{col}35>0)',bg='98263B',fg='FFFFFF')
        panel('P36',f=f'IF(SUM(EF2:EF{pe})=0,"Sin datos",SUM(EG2:EG{pe})&" incidencias dimensionales")',sty='P36',endcol='X')
        panel('P37','Nariz separada del apoyo físico cuando aplique',sty='P37',endcol='X')
    count_formula=f'IF(SUM(EF2:EF{pe})=0,"SIN DATOS",COUNTIF(EG2:EG{pe},">0")&" {pointname}S CON RECHAZO")'
    if pointname=='APOYO':
        # Nariz is independent; exclude it from the count of physical supports.
        nose=next((i for i,(label,_) in enumerate(phys,2) if label=='Nariz'),None)
        if nose is not None:count_formula=f'IF(SUM(EF2:EF{pe})=0,"SIN DATOS",(COUNTIF(EG2:EG{pe},">0")-IF(EG{nose}>0,1,0))&" APOYOS CON RECHAZO")'
    panel('P38',f=count_formula,sty='P36',endcol='S')
    panel('T38',f=f'IF(SUM(EF2:EF{pe})=0,"Concentración: N/D",IF(SUM(EG2:EG{pe})=0,"Sin rechazos","Conc. Top 2: "&TEXT((LARGE(EG2:EG{pe},1)+IFERROR(LARGE(EG2:EG{pe},2),0))/SUM(EG2:EG{pe}),"0.0%")))',sty='T36',endcol='X')
    for a,k,sty,ec in [('P39',1,'P37','S'),('T39',2,'T37','X')]:
        panel(a,f=f'IFERROR(INDEX(ED2:ED{pe},MATCH({k},EI2:EI{pe},0))&" ("&LARGE(EG2:EG{pe},{k})&")","—")',sty=sty,endcol=ec)
    panel('P40','TOP 5 · PIEZAS/POSICIÓN FUERA',sty='P39',endcol='X')
    for a,v,sty,ec in [('P41',pointname,'P40','Q'),('R41','Característica','R40','T'),('U41','Pzas. fuera','U40','V'),('W41','% fuera','W40','X')]:panel(a,v,sty=sty,endcol=ec)
    for i in range(5):
        r=42+i;k=i+1
        panel('P'+str(r),f=f'IFERROR(INDEX(ED2:ED{pe},MATCH({k},EI2:EI{pe},0)),"")',sty='P41',endcol='Q')
        panel('R'+str(r),f=f'IF(P{r}="","",BF3)',sty='R41',endcol='T')
        panel('U'+str(r),f=f'IF(P{r}="","",LARGE(EG2:EG{pe},{k}))',sty='U41',endcol='V')
        panel('W'+str(r),f=f'IFERROR(IF(P{r}="","",TEXT(U{r}/INDEX(EF2:EF{pe},MATCH({k},EI2:EI{pe},0)),"0.0%")),"")',sty='W41',endcol='X')
    panel('P47','% fuera por posición · no sustituye NOK #',sty='P37',endcol='X')
    # Hidden rejection pivot has one row per piece and columns by official
    # source status. A piece with several # marks counts exactly once.
    last_piece=56+len(books[1])
    pr=f'BA57:BA{last_piece}'
    nok=f'IF(BB56="Nok",COUNTIF(BB57:BB{last_piece},">0"),IF(BC56="Nok",COUNTIF(BC57:BC{last_piece},">0"),0))'
    put('I12',f=f'IF(BF3="","N/D",IF(OR(BB56="Ok",BB56="Nok",BC56="Ok",BC56="Nok"),COUNT({pr}),"N/D"))')
    put('L12',f=f'IF(ISNUMBER(I12),{nok},"N/D")')
    put('O12',f='IFERROR((I12-L12)/I12,"N/D")')
    # Per-characteristic bar ranking across all positions in selected line/area.
    for i,((l,a,ch),vs) in enumerate(rankgroups.items(),2):
        put('HW'+str(i),f'{l}|{a}|{ch}');put('HX'+str(i),min(vs))
    capend=max(2,len(rankgroups)+1)
    for i,ch in enumerate(chars,2):
        put('CA'+str(i),ch)
        put('CD'+str(i),f=f'IFERROR(INDEX(HX$2:HX${capend},MATCH(BF2&"|"&BF4&"|"&CA{i},HW$2:HW${capend},0)),"")')
    ce=len(chars)+1
    for i,ch in enumerate(chars,2):
        put('CE'+str(i),f=f'IF(ISNUMBER(CD{i}),COUNTIF(CD$2:CD${ce},">"&CD{i})+COUNTIF(CD$2:CD{i},CD{i}),"")')
        put('CF'+str(i),f=f'IFERROR(INDEX(CB$2:CB${ce},MATCH({i-1},CE$2:CE${ce},0)),"")')
        short=re.sub(r'^\(\d+\)\s*','',ch).replace(' UPR','').replace(' ','') if n in (3,4) else {'AngleErr':'Ángulo',"BC-Rad'sErr":'Radio BC','BC-Runout':'Runout BC','BC-Vel./10°':'Vel. BC','Ramp-MaxLift':'Lift rampa','Nose-MaxLift':'Lift nariz','Ramp+9°Vel/1°':'Vel. rampa','Nose-Vel./1°':'Vel. nariz','Center-Dev':'Centro','Taper':'Conicidad'}.get(ch,ch)
        put('CB'+str(i),short)
        put('CG'+str(i),f=f'IFERROR(INDEX(CD$2:CD${ce},MATCH({i-1},CE$2:CE${ce},0)),"")')
        put('CL'+str(i),1.33)
        for col,band in zip(CAPACITY_COLUMNS,CAPACITY_BANDS):put(col+str(i),f=f'IF({band_formula(f"CG{i}",band)},CG{i},NA())')
    put('H32','PPK POR CARACTERÍSTICA')
    # Same six bands as the approved Apoyos. Numeric color is independent of
    # a dimensional warning. Compact labels occupy the existing legend row.
    merges=page.find(q('mergeCells'))
    for m in list(merges):
        if m.get('ref') in ('A40:B40','C40:D40','E40:F40','H48:I48','J48:K48','L48:M48','N48:O48'):merges.remove(m)
    for rr,labels,indices in ((40,('A','B','C','D','EF','G'),range(6)),(48,('HI','J','K','L','M','NO'),reversed(range(6)))):
        for cols_,ix in zip(labels,indices):
            a=f'{cols_[0]}{rr}';put(a,CAPACITY_LABELS[ix].replace('–','–\n'))
            # Apply small, wrapped font using the existing native style.
            xf=deepcopy(styles.find(q('cellXfs'))[int(cells[a].get('s','0'))])
            fs=styles.find(q('fonts'));ft=deepcopy(fs[int(xf.get('fontId'))])
            ft.find(q('sz')).set('val','7')
            clr=ft.find(q('color'))
            if clr is None:clr=E.SubElement(ft,q('color'))
            clr.attrib.clear();clr.set('rgb','FF'+CAPACITY_BANDS[ix][3]);fs.append(ft);fs.set('count',str(len(fs)))
            xf.set('fontId',str(len(fs)-1));al=xf.find(q('alignment'))
            if al is None:al=E.SubElement(xf,q('alignment'))
            al.set('wrapText','1');al.set('horizontal','center');al.set('vertical','center')
            xfs=styles.find(q('cellXfs'));xfs.append(xf);xfs.set('count',str(len(xfs)))
            cells[a].set('s',str(len(xfs)-1))
            if len(cols_)>1:
                put(f'{cols_[1]}{rr}');E.SubElement(merges,q('mergeCell'),ref=f'{a}:{cols_[1]}{rr}')
    merge('Q30','X30')
    for start in ('Q','S','U','W'):
        e=letter(ci(start)+1)
        E.SubElement(merges,q('mergeCell'),ref=f'{start}15:{e}15')
    merges.set('count',str(len(merges)))
    put('H33',f='IF(BF2="","Sin selección",BF2&" · "&BF4&" · Todas las posiciones")')
    put('A42',f=f'IF(BF3="","Seleccione una sola línea, área y característica.",IF(COUNT(EV2:EV{sp})<COUNTIF(FO2:FO{sp},">0"),"Cobertura incompleta. Ver N, límites y dispersión. Ppk del lote.","Ppk del lote por posición. Confirmar estabilidad."))')
    put('P48','V16 · VALIDACIÓN EXCEL PENDIENTE')
    # Move per-record helpers away from any pivot expansion.
    mapping={f'A{c}':f'I{c}' for c in 'ABCDEFGHI'}
    def relocate(ref):
        return re.sub(r'(?<![A-Z])\$?(A[A-I])(?=\$?\d+)',lambda m:('$' if m[0].startswith('$') else '')+mapping[m[1]],ref)
    for row in rs.values():
        for c in row:
            a=c.get('r');new=relocate(a)
            if new!=a:c.set('r',new)
            f=c.find(q('f'))
            if f is not None:f.text=relocate(f.text)
    for r,row in sorted(rs.items()):
        row[:]=sorted(row,key=lambda c:ci(re.match('[A-Z]+',c.get('r'))[0]))
    sd[:]=[row for r,row in sorted(rs.items())]
    for tag in ('drawing','extLst'):page.append(deepcopy(base.find(q(tag))))
    apply_signature(page,styles)
    return page,end,ce,len(points)

def family_chart(i,title,end,ce,np):
    c=chart_part(i,30)
    def refs(s,values):
        fs=s.xpath('.//*[local-name()="f"]')
        for f,v in zip(fs,values):f.text=f"'{title}'!"+v
    if i==2:
        ss=c.xpath('//*[local-name()="scatterChart"]/*[local-name()="ser"]')
        for s in ss[1:7]+[ss[9]]:s.getparent().remove(s)
        refs(ss[0],[f'$IF$55:$IF${end}',f'$IG$55:$IG${end}'])
        ss[0].find('{*}tx/{*}v').text='Medición'
        # The pivot is piece-major; do not connect distinct positions with a
        # false trajectory. Native markers retain the dimensional pattern.
        ln=ss[0].find('{*}spPr/{*}ln')
        if ln is not None:
            for child in list(ln):ln.remove(child)
            E.SubElement(ln,'{http://schemas.openxmlformats.org/drawingml/2006/main}noFill')
        marker=ss[0].find('{*}marker')
        if marker is not None:marker.find('{*}symbol').set('val','circle')
        refs(ss[7],['$BW$18','$DM$2:$DM$3','$DB$2:$DB$3'])
        refs(ss[8],['$BW$21','$DM$2:$DM$3','$DC$2:$DC$3'])
        refs(ss[10],[f'$IF$55:$IF${end}',f'$IH$55:$IH${end}'])
        for ax in c.xpath('//*[local-name()="valAx"]'):
            for node in ax.xpath('./*[local-name()="scaling"]/*[local-name()="max" or local-name()="min"]'):node.getparent().remove(node)
        # Label position bands on the native axis; Chatter needs six decimals.
        C="{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        A="{http://schemas.openxmlformats.org/drawingml/2006/main}"
        marker=ss[0].find('{*}marker')
        if marker is not None:
            old=marker.find('{*}spPr')
            if old is not None:marker.remove(old)
            sp=E.SubElement(marker,C+'spPr')
            E.SubElement(E.SubElement(sp,A+'solidFill'),A+'srgbClr',val='28C5E8')
            E.SubElement(E.SubElement(sp,A+'ln'),A+'noFill')
        for ax in c.xpath('//*[local-name()="valAx"]'):
            if ax.find('{*}axPos').get('val')=='b':
                sc=ax.find('{*}scaling')
                E.SubElement(sc,C+'max',val=str(np+0.5));E.SubElement(sc,C+'min',val='0')
                ax.find('{*}tickLblPos').set('val','low' if 'Levas' in title else 'none')
                ax.find('{*}numFmt').set('formatCode','0;-0;;')
                maj=ax.find('{*}majorUnit')
                if maj is None:
                    maj=E.Element(C+'majorUnit',val='1'); after=next((ch for ch in ax if E.QName(ch).localname in ('minorUnit','dispUnits','extLst')),None); ax.insert(ax.index(after),maj) if after is not None else ax.append(maj)
                else:maj.set('val','1')
            elif 'Chatter' in title:ax.find('{*}numFmt').set('formatCode','0.000000')
    if i==3 and 'Chatter' in title:
        ax=c.find('.//{*}catAx');ax.find('{*}numFmt').set('formatCode','0.000000')
    if i==4:
        bar=c.find('.//{*}barChart');ser=bar.findall('{*}ser')[-1];bar.remove(ser)
        for body in c.xpath('//*[local-name()="catAx"]//*[local-name()="bodyPr"]'):body.set('rot','-2700000')
        for node in c.xpath('//*[local-name()="catAx"]//*[local-name()="defRPr" or local-name()="rPr"]'):node.set('sz','700')
        C="{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        for ser in bar.findall('{*}ser'):
            old=ser.find('{*}dLbls')
            if old is not None:ser.remove(old)
            dl=E.Element(C+'dLbls');E.SubElement(dl,C+'numFmt',formatCode='0.00',sourceLinked='0');E.SubElement(dl,C+'dLblPos',val='outEnd');E.SubElement(dl,C+'showVal',val='1')
            ser.insert(ser.index(ser.find('{*}cat')),dl)
        for f in c.xpath('//*[local-name()="f"]'):f.text=re.sub(r'\$9\b',f'${ce}',f.text)
    for f in c.xpath('//*[local-name()="f"]'):
        f.text=f.text.replace("'Dashboard Apoyos'",f"'{title}'")
    for cache in c.xpath('//*[local-name()="numCache" or local-name()="strCache"]'):
        # Never reuse pilot caches in a different family.
        cache.getparent().remove(cache)
    for ext in c.xpath('//*[local-name()="extLst"]'):
        ext.getparent().remove(ext)
    return c
