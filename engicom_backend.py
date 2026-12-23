"""Persistencia SQLite y cálculos por línea. No almacena PDFs ni DataFrames completos en RAM."""
import io, os, re, sqlite3, zipfile, hashlib, tempfile, math, gc
from pathlib import Path
from collections import Counter
import pandas as pd
import numpy as np
from engicom_core import parse_pdf, COLS

FAMILIES=['Apoyos','Levas','chatter Levas','Chatter apoyos','Chatter Journal Ford']
SCOPES=['Acumulado','Línea 1','Línea 2','Sin identificar']


def connect(path):
    db=sqlite3.connect(path)
    db.execute('PRAGMA journal_mode=WAL')
    db.execute('PRAGMA synchronous=NORMAL')
    db.execute('PRAGMA temp_store=FILE')
    db.execute('PRAGMA cache_size=-8000')
    return db

def initialize(path):
    db=connect(path)
    db.executescript('''CREATE TABLE IF NOT EXISTS pieces(id INTEGER PRIMARY KEY, filename TEXT, line TEXT, gage TEXT, digest TEXT UNIQUE, nrows INTEGER DEFAULT 0, error TEXT);
    CREATE TABLE IF NOT EXISTS measurements(piece INTEGER, filename TEXT, line TEXT, family TEXT, leva TEXT, apoyo TEXT, characteristic TEXT, measurement REAL, area TEXT, result TEXT, lsl REAL, usl REAL);
    CREATE INDEX IF NOT EXISTS ix_line_piece ON measurements(line,piece);
    CREATE INDEX IF NOT EXISTS ix_area_char ON measurements(line,area,characteristic);
    CREATE INDEX IF NOT EXISTS ix_piece ON measurements(piece);
    CREATE INDEX IF NOT EXISTS ix_result ON measurements(line,result);
    ''')
    db.commit();return db

def classify(text, gage_line1='8377', gage_line2='8375'):
    m=re.search(r'Gage\s*ID\s*:\s*(\d+)(?:\s*[-–—]\s*(?:Line|Línea|Linea)\s*[:#-]?\s*(\d+))?',text,re.I)
    if not m:return 'Sin identificar',''
    gage=m.group(1); explicit=m.group(2)
    if explicit:return 'Línea '+explicit if explicit in ('1','2') else 'Sin identificar',gage
    if gage==str(gage_line1):return 'Línea 1',gage
    if gage==str(gage_line2):return 'Línea 2',gage
    return 'Sin identificar',gage

def iter_pdfs(paths):
    """Lee un PDF cada vez desde archivos locales, sin cargar todo un ZIP en RAM."""
    for path in paths:
        path=Path(path)
        if path.suffix.lower()=='.pdf':
            with path.open('rb') as f:yield path.name,f.read(),None
        elif path.suffix.lower()=='.zip':
            with zipfile.ZipFile(path) as z:
                for member in z.infolist():
                    if not member.is_dir() and member.filename.lower().endswith('.pdf'):
                        try:
                            if member.file_size>40*1024*1024:raise ValueError('PDF individual supera 40 MB')
                            yield Path(member.filename).name,z.read(member),None
                        except Exception as exc:yield member.filename,None,str(exc)

def pdf_count(paths):
    total=0
    for path in paths:
        try:
            if str(path).lower().endswith('.pdf'):total+=1
            elif str(path).lower().endswith('.zip'):
                with zipfile.ZipFile(path) as z:total+=sum(1 for x in z.infolist() if x.filename.lower().endswith('.pdf') and not x.is_dir())
        except Exception:pass
    return total

def process(paths,db,gage_line1='8377',gage_line2='8375',progress=None):
    import pdfplumber
    total=pdf_count(paths); done=0; duplicates=0; failures=0; accepted=0
    for filename,blob,read_error in iter_pdfs(paths):
        done+=1
        if read_error or blob is None:
            db.execute('INSERT INTO pieces(filename,line,gage,error) VALUES(?,?,?,?)',(filename,'Sin identificar','',read_error));db.commit();failures+=1
        else:
            digest=hashlib.sha256(blob).hexdigest()
            existing=db.execute('SELECT id,nrows,error FROM pieces WHERE digest=?',(digest,)).fetchone()
            if existing and existing[1]>0 and existing[2] is None:
                duplicates+=1
            else:
                for attempt in range(2):
                    try:
                        db.execute('SAVEPOINT pdf_unit')
                        if existing:
                            db.execute('DELETE FROM measurements WHERE piece=?',(existing[0],))
                            db.execute('DELETE FROM pieces WHERE id=?',(existing[0],))
                        with pdfplumber.open(io.BytesIO(blob)) as pdf:
                            header=(pdf.pages[0].extract_text() or '') + '\n' + ((pdf.pages[1].extract_text() or '')[:600] if len(pdf.pages)>1 else '')
                        line,gage=classify(header,gage_line1,gage_line2)
                        cursor=db.execute('INSERT INTO pieces(filename,line,gage,digest) VALUES(?,?,?,?)',(filename,line,gage,digest))
                        piece=cursor.lastrowid
                        parsed,err=parse_pdf(filename,blob,piece)
                        # Fuente única de límites: tablas de especificación del dibujo en engicom_core.
                        # Nunca reemplazar criterios del dibujo por tolerancias del PDF Adcole.
                        if err:raise ValueError(err)
                        batch=[]
                        for family,rows in parsed.items():
                            for r in rows:
                                batch.append((piece,filename,line,family,str(r['Leva']) if r['Leva'] is not None else None,r['Apoyo'],r['Caracteristica'],None if pd.isna(r['Medicion']) else float(r['Medicion']),r['Area'],r['Resultado'],None if pd.isna(r['Min']) else float(r['Min']),None if pd.isna(r['Max']) else float(r['Max'])))
                        if not batch:raise ValueError('No se extrajeron mediciones')
                        if batch:db.executemany('INSERT INTO measurements VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',batch)
                        db.execute('UPDATE pieces SET nrows=? WHERE id=?',(len(batch),piece))
                        db.execute('RELEASE pdf_unit')
                        db.commit();accepted+=1
                        break
                    except Exception as exc:
                        db.execute('ROLLBACK TO pdf_unit')
                        db.execute('RELEASE pdf_unit')
                        db.rollback()
                        if attempt==1:
                            if existing:
                                db.execute('UPDATE pieces SET error=? WHERE id=?',(str(exc),existing[0]))
                            else:
                                db.execute('INSERT INTO pieces(filename,line,gage,digest,error) VALUES(?,?,?,?,?)',(filename,'Sin identificar','',digest,str(exc)))
                            db.commit();failures+=1
        if done%25==0:gc.collect()
        if progress and (done%10==0 or done==total):progress(done,total,filename)
    return {'total':total,'processed':done,'accepted':accepted,'duplicates':duplicates,'failures':failures}

def where(scope,alias=''):
    prefix=(alias+'.') if alias else ''
    return ('','()') if scope=='Acumulado' else (f' WHERE {prefix}line=?',(scope,))

def scoped(db,sql,scope,params=()):
    # Use placeholder {filter} to append to WHERE or AND without SQL injection.
    clause='1=1' if scope=='Acumulado' else 'line=?'
    p=() if scope=='Acumulado' else (scope,)
    return pd.read_sql_query(sql.replace('{filter}',clause),db,params=p+tuple(params))

def piece_status(db,scope):
    return scoped(db,'''SELECT p.id AS Pieza,p.filename AS "Nombre del archivo",p.line AS "Línea",p.gage AS "Gage ID",
      CASE WHEN EXISTS(SELECT 1 FROM measurements m WHERE m.piece=p.id AND m.family!='Chatter Journal Ford' AND m.result='Nok') THEN 'Nok' ELSE 'Ok' END AS Resultado,
      (SELECT COUNT(*) FROM measurements m WHERE m.piece=p.id AND m.family!='Chatter Journal Ford' AND m.result='Nok') AS "Mediciones NOK"
      FROM pieces p WHERE {filter} AND p.nrows>0 ORDER BY p.id''',scope)

def metrics(db,scope):
    ps=piece_status(db,scope)
    n=len(ps);bad=int(ps.Resultado.eq('Nok').sum()) if n else 0;good=n-bad
    rows=scoped(db,"SELECT COUNT(*) AS total, SUM(CASE WHEN result='Nok' THEN 1 ELSE 0 END) AS nok FROM measurements WHERE {filter} AND family!='Chatter Journal Ford'",scope).iloc[0]
    total=int(rows['total']) if pd.notna(rows['total']) else 0; nok=int(rows['nok']) if pd.notna(rows['nok']) else 0
    m=[('Total de piezas analizadas',n),('Piezas con resultado OK (todas las caracterist. OK)',good),('Piezas con resultado NOK (al menos una caracterist. NOK)',bad),('Porcentaje de Rechazo',round(100*bad/n,2) if n else 0),('FTQ (First Time Quality)',round(100*good/n,2) if n else 0),('Total de características/mediciones analizadas',total),('Características con resultado OK',total-nok),('Características con resultado NOK',nok),('% Características OK',round(100*(total-nok)/total,2) if total else 0),('% Características NOK',round(100*nok/total,2) if total else 0),('--- DESGLOSE DE RECHAZOS POR COMPONENTE ---',None)]
    comps=[('Piezas con fallas en APOYOS (Total)',('Apoyos','Chatter apoyos')),('  -> Rechazo Dimensional (Pestaña Apoyos)',('Apoyos',)),('  -> Rechazo por Chatter (Pestaña Chatter apoyos)',('Chatter apoyos',)),('Piezas con fallas en LEVAS (Total)',('Levas','chatter Levas')),('  -> Rechazo Dimensional (Pestaña Levas)',('Levas',)),('  -> Rechazo por Chatter (Pestaña chatter Levas)',('chatter Levas',))]
    for label,families in comps:
        placeholders=','.join('?'*len(families))
        df=scoped(db,f"SELECT COUNT(DISTINCT piece) n FROM measurements WHERE {{filter}} AND result='Nok' AND family IN ({placeholders})",scope,families)
        m.append((label,int(df.iloc[0,0])))
    reg=scoped(db,"SELECT DISTINCT piece,area FROM measurements WHERE {filter} AND result='Nok' AND characteristic='(5) 301-400 UPR' AND family='chatter Levas'",scope)
    reg_ids=set(reg.piece)
    other=scoped(db,"SELECT DISTINCT piece,characteristic FROM measurements WHERE {filter} AND result='Nok' AND family!='Chatter Journal Ford'",scope)
    chars=other.groupby('piece').characteristic.agg(set).to_dict() if not other.empty else {}
    only={p for p in reg_ids if chars.get(p)=={'(5) 301-400 UPR'}}
    together=reg_ids-only
    m.extend([('--- DETALLE ESPECÍFICO REG 5 ---',None),('Cantidad piezas rechazadas SOLO por "(5) 301-400 UPR"',len(only)),('Cantidad piezas rechazadas por "(5) 301-400 UPR" Y otra característica',len(together)),('Cantidad piezas rechazadas SOLO por "(5) 301-400 UPR" en Lift Area',len(only & set(reg.loc[reg.area.eq('Lift Area'),'piece']))),('Cantidad piezas rechazadas SOLO por "(5) 301-400 UPR" en Base Circle',len(only & set(reg.loc[reg.area.eq('Base Circle'),'piece']))),('Total de mediciones NOK',nok),('Porcentaje de mediciones NOK',round(100*nok/total,2) if total else 0)])
    reg_summary=pd.DataFrame({'Indicador':['Piezas con REG 5 NOK','Solo REG 5','REG 5 + otras características','REG 5 NOK en Base Circle','REG 5 NOK en Lift Area'],'Valor':[len(reg_ids),len(only),len(together),reg.loc[reg.area.eq('Base Circle'),'piece'].nunique(),reg.loc[reg.area.eq('Lift Area'),'piece'].nunique()]})
    return pd.DataFrame(m,columns=['Metrica','Valor']),reg_summary,ps

def capability(db,scope):
    q='''SELECT area AS Area,characteristic AS Caracteristica,lsl AS Min,usl AS Max,
       COUNT(measurement) AS N, AVG(measurement) AS Media,
       SUM(measurement*measurement) AS squares,MIN(measurement) AS Mínimo,MAX(measurement) AS Máximo,
       SUM(CASE WHEN result='Nok' THEN 1 ELSE 0 END) AS NOK,
       COUNT(DISTINCT CASE WHEN result='Nok' THEN piece END) AS "Piezas NOK"
       FROM measurements WHERE {filter} AND family!='Chatter Journal Ford' AND measurement IS NOT NULL
       GROUP BY area,characteristic,lsl,usl'''
    d=scoped(db,q,scope)
    if d.empty:return pd.DataFrame(columns=['Area','Caracteristica','N','Media','Desv. estándar','Mínimo','Máximo','Min','Max','NOK','Piezas NOK','% NOK','Pp','Ppk'])
    d['Desv. estándar']=np.sqrt(np.maximum(0,(d.squares-d.N*d.Media**2)/(d.N-1).replace(0,np.nan)))
    d['% NOK']=100*d.NOK/d.N
    def indexes(r):
        sd=r['Desv. estándar']; mean=r['Media'];lo=r['Min'];hi=r['Max']
        if not np.isfinite(sd) or sd<=0:return pd.Series([np.nan,np.nan])
        if pd.notna(lo) and pd.notna(hi):return pd.Series([(hi-lo)/(6*sd),min((hi-mean)/(3*sd),(mean-lo)/(3*sd))])
        if pd.notna(hi):return pd.Series([np.nan,(hi-mean)/(3*sd)])
        if pd.notna(lo):return pd.Series([np.nan,(mean-lo)/(3*sd)])
        return pd.Series([np.nan,np.nan])
    d[['Pp','Ppk']]=d.apply(indexes,axis=1)
    return d.drop(columns=['squares']).sort_values('% NOK',ascending=False)

def pareto_data(db,scope,column,top=15,area=None):
    allowed={'Caracteristica':'characteristic','Pieza':'piece','Area':'area'}
    field=allowed[column]
    clause='' if area is None else ' AND area=?'
    return scoped(db,f'''SELECT {field} AS Etiqueta,COUNT(DISTINCT piece) AS "Piezas NOK" FROM measurements
        WHERE {{filter}} AND result='Nok' AND family!='Chatter Journal Ford'{clause} GROUP BY {field} ORDER BY "Piezas NOK" DESC LIMIT ?''',scope,(() if area is None else (area,))+(top,))

def data_view(db,scope,char=None,area=None,result=None,search=None,limit=5000,offset=0,family=None):
    filters=['{filter}'];params=[]
    if char:filters.append('characteristic=?');params.append(char)
    if area:filters.append('area=?');params.append(area)
    if result:filters.append('result=?');params.append(result)
    if family:filters.append('family=?');params.append(family)
    else:filters.append("family!='Chatter Journal Ford'")
    if search:filters.append('(CAST(piece AS TEXT) LIKE ? OR filename LIKE ?)');params.extend([f'%{search}%',f'%{search}%'])
    return scoped(db,'''SELECT filename AS "Nombre del archivo",piece AS Pieza,line AS "Línea",leva AS Leva,apoyo AS Apoyo,
      characteristic AS Caracteristica,measurement AS Medicion,area AS Area,result AS Resultado,lsl AS Min,usl AS Max
      FROM measurements WHERE '''+' AND '.join(filters)+' ORDER BY piece LIMIT ? OFFSET ?',scope,params+[limit,offset])

def errors(db):return pd.read_sql_query('SELECT filename AS Archivo,line AS Línea,gage AS Gage,error AS Error FROM pieces WHERE error IS NOT NULL',db)

def dashboard_budget():
    """Available bytes after the base export. Optional cap for shared servers."""
    limits=[]
    cap=os.getenv("ENGICOM_DASHBOARD_MIB")
    if cap is not None:
        limits.append(int(cap)*1024**2)
    root=Path("/sys/fs/cgroup")
    try:
        maximum=int((root/"memory.max").read_text())
        current=int((root/"memory.current").read_text())
        # Container file cache can be reclaimed under pressure.
        stat=dict(line.split() for line in (root/"memory.stat").read_text().splitlines())
        limits.append(maximum-current+int(stat.get("inactive_file",0)))
    except (ValueError,OSError):
        pass
    return min(limits) if limits else math.inf


def export_excel(db,scope,*,dashboards=True,on_warning=None,daily_report=False,daily_cutoff=None,daily_sample=False):
    """Excel compacto: solo hojas solicitadas; mediciones escritas en streaming."""
    from openpyxl import Workbook
    out=io.BytesIO();wb=Workbook(write_only=True)
    summary,reg,ps=metrics(db,scope);caps=capability(db,scope)
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
    from functools import lru_cache
    @lru_cache(maxsize=32)
    def palette(kind):
        colors={'header':('17365D','FFFFFF'), 'section':('D6E4F5','17365D'),
                'ok':('E2F0D9','166534'), 'nok':('FCE8E6','9C0006'),
                'even':('EAF0F7','24364B'), 'odd':('FFFFFF','24364B')}
        bg,fg=colors[kind]
        return Font(name='Calibri',size=11,color=fg,bold=kind in ('header','section','ok','nok')),PatternFill('solid',fgColor=bg)
    def styled(ws,value,kind,fmt=None,left=False):
        cell=WriteOnlyCell(ws,value=None if pd.isna(value) else value)
        cell.font,cell.fill=palette(kind)
        cell.alignment=Alignment(horizontal='left' if left else 'center',vertical='center',wrap_text=kind=='header')
        if fmt:cell.number_format=fmt
        return cell
    def setup(name,headers,widths,freeze='C2'):
        ws=wb.create_sheet(name[:31]);ws.freeze_panes=freeze
        ws.sheet_view.showGridLines=False
        ws.sheet_properties.tabColor='17365D' if name!='Nok' else 'C00000'
        ws.row_dimensions[1].height=30
        for i,width in enumerate(widths,1):ws.column_dimensions[get_column_letter(i)].width=width
        ws.append([styled(ws,h,'header') for h in headers])
        return ws
    def structured_table(ws,headers,last_row):
        from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
        from openpyxl.worksheet.filters import AutoFilter
        # Excel desktop repairs header-only structured tables (A1:...1).
        # Preserve the formatted header and sheet, but create no table/filter
        # until there is at least one actual data row.
        if last_row<=1:return
        # Explicit columns are required for write-only worksheets.
        ref=f'A1:{get_column_letter(len(headers))}{last_row}'
        name='Tbl_'+re.sub(r'[^A-Za-z0-9_]','_',ws.title)
        table=Table(displayName=name,ref=ref)
        table.tableColumns=[TableColumn(id=i,name=str(h)) for i,h in enumerate(headers,1)]
        table.autoFilter=AutoFilter(ref=ref)
        # Keep the existing explicit OK/NOK fills and corporate header.
        table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showFirstColumn=False,showLastColumn=False,showRowStripes=False,showColumnStripes=False)
        ws.add_table(table)
    def frame_sheet(name,df):
        ws=setup(name,list(df.columns),[88,20],freeze='A2')
        for n,(label,value) in enumerate(df.itertuples(index=False,name=None),2):
            low=str(label).lower()
            kind='section' if str(label).startswith('---') else ('even' if n%2==0 else 'odd')
            status=kind
            if kind!='section':
                if 'nok' in low or 'rechazo' in low or 'fallas' in low:
                    status='nok' if pd.notna(value) and value>0 else 'ok'
                elif 'resultado ok' in low or '% características ok' in low:status='ok'
            percent='%' in low or 'porcentaje' in low or 'ftq' in low
            if percent and pd.notna(value):value=float(value)/100
            ws.append([styled(ws,label,kind,left=True),styled(ws,value,status,'0.00%' if percent else '#,##0')])
        structured_table(ws,list(df.columns),len(df)+1)
    piece_results=dict(zip(ps['Pieza'],ps['Resultado']))
    detail_headers=['Nombre del archivo','Pieza','Línea','Leva','Apoyo','Caracteristica','Medicion','Area','Resultado','Min','Max','Resultado pieza']
    def detail_sheet(name,rows):
        ws=setup(name,detail_headers,[42,13,16,12,12,34,18,24,16,18,18,20])
        # write_only serializes each row synchronously. Reuse its formatted
        # cells per column and style, scoped to this sheet and export.
        templates={}
        count=1
        for r in rows:
            count+=1
            base='even' if count%2==0 else 'odd'
            piece_result=piece_results.get(r[1],'Sin identificar')
            def status_kind(value):
                return {'ok':'ok','nok':'nok'}.get(str(value).strip().lower(),base)
            cells=[]
            for i,value in enumerate(tuple(r)+(piece_result,),1):
                kind=status_kind(piece_result) if i in (2,12) else status_kind(r[8]) if i in (6,7,9) else base
                if i==4 and isinstance(value,str) and value.isdecimal():
                    value=int(value)
                key=(i,kind)
                if key not in templates:
                    templates[key]=styled(ws,None,kind,'0.000000' if i in (7,10,11) else None,left=i in (1,6,8))
                cell=templates[key]
                cell.value=value
                cells.append(cell)
            ws.append(cells)
        structured_table(ws,detail_headers,count)
    for fam in ['Apoyos','Levas','chatter Levas','Chatter apoyos']:
        detail_sheet(fam,db.execute("""SELECT filename,piece,line,leva,apoyo,characteristic,measurement,area,result,lsl,usl
            FROM measurements WHERE (line=? OR ?='Acumulado') AND family=? ORDER BY piece,rowid""",(scope,scope,fam)))
    detail_sheet('Nok',db.execute("""SELECT filename,piece,line,leva,apoyo,characteristic,measurement,area,result,lsl,usl
            FROM measurements WHERE (line=? OR ?='Acumulado') AND family!='Chatter Journal Ford' AND result='Nok' ORDER BY piece,rowid""",(scope,scope)))
    # Exclude the REG 5 detail block only from the Excel executive summary.
    reg5_detail = summary['Metrica'].str.contains('DETALLE ESPECÍFICO REG 5', regex=False, na=False) | summary['Metrica'].str.contains('(5) 301-400 UPR', regex=False, na=False)
    frame_sheet('Resumen ejecutivo',summary.loc[~reg5_detail])
    # Management export: distinct rejected pieces versus rejected measurements.
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
    columns=['Area','Caracteristica','Piezas NOK','NOK','Min','Max','Mínimo','Máximo','Media','Desv. estándar','% NOK','Pp','Ppk']
    headers=['Área','Característica','Piezas NOK','Característica NOK','Espec min','Espec max','Min','Max','Promedio','Desv est m','%nok','Pp','Ppk']
    report=caps.sort_values(['Piezas NOK','NOK','Area','Caracteristica'],ascending=[False,False,True,True],kind='stable')[columns]
    ws=wb.create_sheet('Pp_Ppk')
    ws.freeze_panes='C2'
    ws.sheet_view.showGridLines=False
    for i,width in enumerate([22,36,16,22,16,16,16,16,16,16,14,12,12],1):
        ws.column_dimensions[get_column_letter(i)].width=width
    ws.row_dimensions[1].height=30
    head=[]
    for label in headers:
        cell=WriteOnlyCell(ws,value=label)
        cell.font=Font(name='Calibri',bold=True,color='FFFFFF',size=11)
        cell.fill=PatternFill('solid',fgColor='17365D')
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        head.append(cell)
    ws.append(head)
    for rownum,values in enumerate(report.itertuples(index=False,name=None),2):
        cells=[]
        for i,value in enumerate(values,1):
            value=None if pd.isna(value) else value
            if i==11 and value is not None:value=float(value)/100
            cell=WriteOnlyCell(ws,value=value)
            cell.font=Font(name='Calibri',size=11,color='24364B',bold=i==3)
            cell.fill=PatternFill('solid',fgColor='EAF0F7' if rownum%2==0 else 'FFFFFF')
            cell.alignment=Alignment(horizontal='left' if i<=2 else 'right',vertical='center')
            if i in (3,4):cell.number_format='#,##0'
            elif 5<=i<=10:cell.number_format='0.000000'
            elif i==11:cell.number_format='0.00%'
            elif i>=12:cell.number_format='0.00'
            if i in (3,4,11) and value is not None:
                cell.font,cell.fill=palette('nok' if value>0 else 'ok')
            cells.append(cell)
        ws.append(cells)
    structured_table(ws,headers,len(report)+1)
    if len(report):
        ws.conditional_formatting.add(f'L2:M{len(report)+1}',CellIsRule(operator='lessThan',formula=['1.33'],fill=PatternFill('solid',fgColor='FFF2CC')))
    # Native editable capability chart, one bar per existing specification group.
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.series import DataPoint
    if len(report):
        ws.column_dimensions['O'].width=62
        ws.column_dimensions['P'].width=14
        # Write-only sheet: chart source is the original table, with multi-level
        # area/characteristic labels; do not aggregate capability indices.
        chart=BarChart()
        chart.type='bar'
        chart.title='Ppk por area y caracteristica'
        chart.style=10
        chart.y_axis.title='Area / Caracteristica'
        chart.x_axis.title='Ppk'
        chart.add_data(Reference(ws,min_col=13,min_row=1,max_row=len(report)+1),titles_from_data=True)
        chart.set_categories(Reference(ws,min_col=1,max_col=2,min_row=2,max_row=len(report)+1))
        chart.legend=None
        chart.width=30
        chart.height=max(12,min(65,0.65*len(report)+5))
        chart.y_axis.scaling.orientation='maxMin'
        chart.series[0].graphicalProperties.solidFill='0070C0'
        for idx,value in enumerate(report['Ppk']):
            if pd.notna(value):
                point=DataPoint(idx=idx)
                point.graphicalProperties.solidFill='C0504D' if value<1.33 else '548235'
                chart.series[0].data_points.append(point)
        ws.add_chart(chart,'O2')
    if daily_report:
        if scope!='Acumulado':
            raise ValueError('Daily Quality Report requiere la vista Acumulado (las dos líneas).')
        from daily_quality_report import add_daily_report
        add_daily_report(wb,db,cutoff=daily_cutoff,sample=daily_sample)
    wb.save(out)
    base = out.getvalue()
    if not dashboards:
        return base
    try:
        # Reserve for the output ZIP, cache dictionaries and chart XML trees.
        # A hard container OOM cannot be caught by Python.
        estimate=64*1024**2 + 4*len(base) + 160*1024*len(piece_results)
        if dashboard_budget() < estimate:
            if on_warning:
                on_warning("Memoria disponible insuficiente para los dashboards dinámicos. Se conservaron las hojas originales y el Daily Quality Report si fue solicitado.")
            return base
        from excel_dashboards import integrate
        return integrate(base, f'Engicom_{scope.replace(" ", "_")}.xlsx')
    except Exception:
        import logging
        logging.exception("Error al crear los dashboards de Excel")
        if on_warning:
            on_warning("Falló la creación de los dashboards dinámicos. Se conservaron las hojas originales y el Daily Quality Report si fue solicitado.")
        return base

def drawing_limits():
    from engicom_core import AS,LS,CL,CA,CF
    rows=[]
    for support, chars in AS.items():
        for ch,(lo,hi) in chars.items():rows.append(('Apoyos',support,ch,lo,hi,'Código original / dibujo'))
    for ch,(lo,hi) in LS.items():rows.append(('Levas','',ch,lo,hi,'Código original / dibujo'))
    for fam,lims in [('Chatter levas',CL),('Chatter apoyos',CA),('Chatter Journal Ford',CF)]:
        for ch,hi in lims.items():rows.append((fam,'',ch,0,hi,'Código original / dibujo'))
    return pd.DataFrame(rows,columns=['Familia','Apoyo','Característica','LSL','USL','Fuente'])

def export_pdf(db,scope,topn=15):
    """Reporte completo de indicadores; distribuciones se construyen por característica con consulta limitada."""
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import landscape,A4
    from reportlab.lib.styles import getSampleStyleSheet,ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer,Table,TableStyle,Image,PageBreak
    from reportlab.lib.units import mm
    from reportlab.lib.enums import TA_CENTER
    from datetime import datetime
    out=io.BytesIO();doc=SimpleDocTemplate(out,pagesize=landscape(A4),rightMargin=12*mm,leftMargin=12*mm,topMargin=10*mm,bottomMargin=10*mm)
    styles=getSampleStyleSheet();story=[Paragraph(f'ENGICOM | REPORTE DE CALIDAD NoK | {scope}',styles['Title']),Paragraph(datetime.now().strftime('%Y-%m-%d %H:%M'),styles['Normal']),Spacer(1,4*mm)]
    summary,reg,ps=metrics(db,scope);caps=capability(db,scope)
    def table(df,limit=None):
        if df.empty:return
        df=df if limit is None else df.head(limit)
        data=[list(map(str,df.columns))]+[[str(v)[:52] if pd.notna(v) else '' for v in row] for row in df.itertuples(index=False,name=None)]
        t=Table(data,repeatRows=1,hAlign='LEFT');t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#15324B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('FONTSIZE',(0,0),(-1,-1),7),('GRID',(0,0),(-1,-1),.25,colors.lightgrey)]));story.extend([t,Spacer(1,4*mm)])
    def figadd(fig):
        b=io.BytesIO();fig.savefig(b,format='png',dpi=100,bbox_inches='tight');plt.close(fig);b.seek(0);story.append(Image(b,width=230*mm,height=95*mm));story.append(Spacer(1,3*mm))
    story.append(Paragraph('1. Resumen ejecutivo',styles['Heading2']));table(summary)
    story.append(Paragraph('2. REG 5',styles['Heading2']));table(reg)
    for col in ['Caracteristica','Pieza','Area']:
        d=pareto_data(db,scope,col,topn)
        fig,ax=plt.subplots(figsize=(10,4));ax.barh(d.Etiqueta.astype(str),d['Piezas NOK'],color='#137C8B');ax.invert_yaxis();ax.set_title(f'Pareto NOK por {col}');fig.tight_layout();figadd(fig)
    areas=scoped(db,"SELECT DISTINCT area FROM measurements WHERE {filter} AND family!='Chatter Journal Ford' ORDER BY area",scope)
    for area in areas.area:
        d=pareto_data(db,scope,'Caracteristica',topn,area)
        if d.empty:continue
        fig,ax=plt.subplots(figsize=(10,4));ax.barh(d.Etiqueta.astype(str),d['Piezas NOK'],color='#137C8B');ax.invert_yaxis();ax.set_title(f'Pareto por característica · {area}');fig.tight_layout();figadd(fig)
    story.append(Paragraph('3. Pp / Ppk',styles['Heading2']));table(caps,50)
    valid=caps.dropna(subset=['Ppk']).copy()
    if not valid.empty:
        valid=valid.sort_values('Ppk').head(40)
        fig,ax=plt.subplots(figsize=(10,max(4,min(9,.24*len(valid)+1))))
        labels=(valid.Area.astype(str)+' · '+valid.Caracteristica.astype(str)).tolist()
        ax.barh(labels,valid.Ppk,color='#137C8B');ax.axvline(1.33,color='#E09F3E',linestyle='--');ax.invert_yaxis();ax.set_title('Ppk por área y característica');fig.tight_layout();figadd(fig)
    # One chart per characteristic, values sampled only for visualization, never for summary/FTQ/capability.
    chars=scoped(db,"SELECT DISTINCT characteristic FROM measurements WHERE {filter} AND family!='Chatter Journal Ford' ORDER BY characteristic",scope)
    story.append(Paragraph('4. Distribuciones por característica',styles['Heading2']))
    story.append(Paragraph('Gráficas: hasta 3,000 mediciones por característica para limitar memoria. Resúmenes y Pp/Ppk utilizan todas las mediciones.',styles['Italic']))
    for ch in chars.characteristic:
        d=data_view(db,scope,char=ch,limit=3000).dropna(subset=['Medicion'])
        if d.empty:continue
        fig,axes=plt.subplots(1,2,figsize=(10,4));groups=[g.Medicion.values for _,g in d.groupby('Area')]
        labels=list(d.groupby('Area').groups)
        if groups:axes[0].boxplot(groups,tick_labels=labels);axes[0].tick_params(axis='x',rotation=20)
        axes[0].set_title('Distribución por área');axes[1].hist(d.Medicion,bins=30,color='#137C8B');axes[1].set_title('Histograma')
        fig.suptitle(str(ch));fig.tight_layout();figadd(fig)
    story.append(Paragraph('Pp/Ppk son descriptivos y requieren validar estabilidad y límites de ingeniería vigentes.',styles['Italic']))
    doc.build(story);out.seek(0);return out.getvalue()


def point_filter_options(db, scope, family=None, characteristic=None):
    """Opciones calculadas en SQLite sin leer el conjunto completo."""
    clauses=[]; args=[]
    if scope!='Acumulado':clauses.append('line=?');args.append(scope)
    if family:clauses.append('family=?');args.append(family)
    if characteristic:clauses.append('characteristic=?');args.append(characteristic)
    sql=' WHERE '+' AND '.join(clauses) if clauses else ''
    if not family:
        return [r[0] for r in db.execute('SELECT DISTINCT family FROM measurements'+sql+' ORDER BY family',args) if r[0]]
    if not characteristic:
        return [r[0] for r in db.execute('SELECT DISTINCT characteristic FROM measurements'+sql+' ORDER BY characteristic',args) if r[0]]
    dimension='leva' if family in ('Levas','chatter Levas') else 'apoyo'
    return [r[0] for r in db.execute(f'SELECT DISTINCT {dimension} FROM measurements'+sql+f' AND {dimension} IS NOT NULL ORDER BY {dimension}' if clauses else f'SELECT DISTINCT {dimension} FROM measurements WHERE {dimension} IS NOT NULL ORDER BY {dimension}',args)]


def point_series(db,scope,family,characteristic,element=None,limit=2500,offset=0):
    dimension='leva' if family in ('Levas','chatter Levas') else 'apoyo'
    conditions=['family=?','characteristic=?','measurement IS NOT NULL'];args=[family,characteristic]
    if scope!='Acumulado':conditions.append('line=?');args.append(scope)
    if element is not None:conditions.append(f'{dimension}=?');args.append(str(element))
    where=' AND '.join(conditions)
    count=db.execute('SELECT COUNT(*) FROM measurements WHERE '+where,args).fetchone()[0]
    sql='''SELECT piece AS Pieza,filename AS Archivo,line AS Linea,leva AS Leva,apoyo AS Apoyo,
      measurement AS Valor,result AS Resultado,lsl AS LSL,usl AS USL,area AS Area
      FROM measurements WHERE '''+where+' ORDER BY piece,rowid LIMIT ? OFFSET ?'
    return pd.read_sql_query(sql,db,params=args+[int(limit),int(offset)]),count

