from io import BytesIO
from zipfile import ZipFile
import posixpath
from lxml import etree as E
from openpyxl import load_workbook
from bench_industrial import backend,seed
from collections import defaultdict
from statistics import mean,stdev
from math import isclose
from v16_family import point_token

def run(path=None):
    d=backend.initialize(':memory:');seed(d,1,15);warnings=[]
    # Force two # marks on the same piece and dimensional overruns on a
    # second piece (without #). Both directions of disagreement are tested.
    cases=(('Levas','Levas','AngleErr','leva'),('chatter Levas','Base Circle','(1) 40- 80 UPR','leva'),('Chatter apoyos','Chatter apoyos','(1) 5 - 8 UPR','apoyo'))
    for family,area,ch,col in cases:
        d.execute("UPDATE measurements SET result='Nok' WHERE family=? AND area=? AND characteristic=? AND piece=1",(family,area,ch))
        d.execute("UPDATE measurements SET measurement=usl*1.1 WHERE family=? AND area=? AND characteristic=? AND piece=3",(family,area,ch))
    d.commit()
    expected={}
    for family,area,ch,col in cases:
        q=f'SELECT piece,{col},measurement,result,lsl,usl FROM measurements WHERE family=? AND area=? AND characteristic=? AND piece%2=1'
        rr=d.execute(q,(family,area,ch)).fetchall()
        expected[family]=rr
    book=backend.export_excel(d,'Acumulado',on_warning=warnings.append,daily_report=True,daily_sample=True)
    d.close();assert not warnings,warnings
    with ZipFile(BytesIO(book)) as z:
        assert z.testzip() is None
        names=set(z.namelist())
        for name in names:
            if not name.endswith(('.xml','.rels')):continue
            x=E.fromstring(z.read(name))
            if name.endswith('.rels'):
                for r in x:
                    if r.get('TargetMode')=='External':continue
                    t=r.get('Target')
                    dest=t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(name)),t))
                    assert dest in names,(name,dest)
        for n in range(1,5):
            ws=E.fromstring(z.read(f'xl/worksheets/sheet{8+n}.xml'))
            refs=ws.xpath('//*[local-name()="c"]/@r')
            assert len(refs)==len(set(refs))
            from openpyxl.utils.cell import range_boundaries
            occupied=set()
            for m in ws.xpath('//*[local-name()="mergeCell"]/@ref'):
                x1,y1,x2,y2=range_boundaries(m)
                for x in range(x1,x2+1):
                    for y in range(y1,y2+1):
                        assert (x,y) not in occupied,(n,m,x,y)
                        occupied.add((x,y))
            for a,v in [('D49','N E X U S'),('P50','JACKDOW-BIT')]:
                assert ws.xpath(f'//*[local-name()="c" and @r="{a}"]//*[local-name()="t"]/text()')==[v]
            if n>1:
                for a in ['BF3','BF4','S12','V12','A45','Q15','IA55','IF55']:
                    assert ws.xpath(f'//*[local-name()="c" and @r="{a}"]/*[local-name()="f"]/text()')
                for name in [f'chart{10+n}',f'histogram{n}',f'capability{n}',f'direction{n}']:
                    c=E.fromstring(z.read(f'xl/charts/{name}.xml'))
                    assert not any('Dashboard Apoyos' in s for s in c.xpath('//*[local-name()="f"]/text()'))
        daily=E.fromstring(z.read('xl/worksheets/sheet8.xml'))
        assert 'N E X U S' in daily.xpath('//*[local-name()="t"]/text()')
        assert 'JACKDOW-BIT' in daily.xpath('//*[local-name()="t"]/text()')
        assert len([n for n in names if n.startswith('xl/slicerCaches/') and n.endswith('.xml')])==23
    w=load_workbook(BytesIO(book),read_only=True)
    assert len(w.sheetnames)==12
    for family,area,ch,col in cases:
        title='Dashboard '+({'chatter Levas':'Chatter Levas','Chatter apoyos':'Chatter Apoyos'}.get(family,family))
        sheet=w[title]
        assert sheet['C52'].value==ch and sheet['C53'].value==area
        vals=defaultdict(list);raw=expected[family]
        for piece,p,value,result,lo,hi in raw:vals[point_token(p)].append((value,lo,hi))
        source={}
        for row in sheet.iter_rows(min_row=2,max_row=400,min_col=219,max_col=228,values_only=True):
            # HK..HT; stop when group key no longer exists.
            if isinstance(row[0],str):source[row[0]]=row
        for p,rr in vals.items():
            key=f'Línea 1|{area}|{ch}|{p}'
            assert key in source,(family,key)
            row=source[key]
            xx=[x[0] for x in rr];mu=mean(xx);sd=stdev(xx);lo,hi=rr[0][1:]
            if family!='Levas':lo=None
            pp=(hi-lo)/(6*sd) if lo is not None else None
            ppk=min((hi-mu)/(3*sd),(mu-lo)/(3*sd)) if lo is not None else (hi-mu)/(3*sd)
            assert (row[1] is None if pp is None else isclose(row[1],pp,rel_tol=1e-9)),(family,p,row)
            assert isclose(row[2],ppk,rel_tol=1e-9),(family,p,row,ppk)
            assert row[8]==lo and row[9]==hi,(family,p,row)
            assert row[6]==sum((lo is not None and x<lo) or x>hi for x in xx)
        # Check the direct initial hidden pivot against independent unique ID
        # count; test both statuses and repeated marks on the same piece.
        header=[sheet['BB56'].value,sheet['BC56'].value]
        assert 'Nok' in header and 'Ok' in header,(family,header)
        rows=list(sheet.iter_rows(min_row=57,max_row=71,min_col=53,max_col=55,values_only=True))
        actual={r[0] for r in rows if r[0] is not None and (r[header.index('Nok')+1] or 0)>0}
        assert len(actual)==len({r[0] for r in raw if r[3]=='Nok'})==1
        assert 'COUNTIF' in sheet['L12'].value and 'GETPIVOTDATA' not in sheet['L12'].value
        if col=='leva':
            assert [sheet[f'{c}34'].value for c in 'QRSTUVWX']==list(range(1,9))
            assert [sheet[f'{c}36'].value for c in 'QRSTUVWX']==list(range(9,17))
        print('PASS independent capacity, bounds and official unique #',title)
    w.close()
    if path:open(path,'wb').write(book)
    print('PASS: 12 sheets, 5 signatures, 23 slicer caches, 16 dashboard charts, XML and relationships; not Excel interactive certification.')
if __name__=='__main__':
    import sys
    run(sys.argv[1] if len(sys.argv)>1 else None)
