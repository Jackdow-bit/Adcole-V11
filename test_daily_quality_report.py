"""Regression tests for the native executive workbook; fixtures are entirely synthetic."""
from datetime import datetime
from io import BytesIO
from math import isclose
from statistics import mean, stdev
from collections import defaultdict
from pathlib import Path
from zipfile import ZipFile
from unittest.mock import patch
import os

from lxml import etree as E
from openpyxl import load_workbook
from daily_quality_report import color, summarize_line, expected_groups, rank_defects
from bench_industrial import backend, seed


def verify_daily_package(source):
    if hasattr(source,'read'): source.seek(0)
    with ZipFile(source) as z:
        assert z.testzip() is None and len(z.namelist())==len(set(z.namelist()))
        assert not any('/media/' in p for p in z.namelist()), 'Unexpected image'
        workbook=E.fromstring(z.read('xl/workbook.xml'))
        assert workbook.find('{*}sheets')[7].get('name')=='Daily Quality Report'
        assert workbook.find('.//{*}workbookView').get('activeTab')=='7'
        assert any('Daily Quality Report' in (x.text or '') and '$B$2:$Z$66' in x.text for x in workbook.findall('.//{*}definedName'))
        charts=[];distribution={}
        for p in z.namelist():
            if p.startswith('xl/charts/chart') and p.endswith('.xml'):
                chart=E.fromstring(z.read(p)); bar=chart.find('.//{*}barChart');line=chart.find('.//{*}lineChart')
                if bar is not None and line is not None:charts.append((chart,bar,line))
                if bar is not None and bar.find('{*}grouping').get('val')=='stacked' and bar.find('{*}barDir').get('val')=='bar':
                    series=bar.findall('{*}ser');assert len(series)==2
                    values=[float(s.find('.//{*}val//{*}numCache/{*}pt/{*}v').text) for s in series]
                    assert all(0<=v<=1 for v in values) and isclose(sum(values),1)
                    assert [s.find('{*}spPr/{*}solidFill/{*}srgbClr').get('val') for s in series]==['10845F','C4444D']
                    label=series[0].find('.//{*}cat//{*}strCache/{*}pt/{*}v').text
                    assert label not in distribution
                    distribution[label]=values
                    assert bar.find('{*}overlap').get('val')=='100'
                    scale=chart.find('.//{*}valAx/{*}scaling')
                    assert float(scale.find('{*}min').get('val'))==0 and float(scale.find('{*}max').get('val'))==1
                    for s,v in zip(series,values):
                        assert s.find('{*}dLbls/{*}showVal').get('val')==str(int(v>=.16))
                        assert s.find('{*}dLbls/{*}numFmt').get('formatCode')=='0.00%'
        assert len(charts)==2
        scales=[]
        for chart,bar,line in charts:
            values=[float(x.text) for x in bar.findall('.//{*}val//{*}numCache/{*}pt/{*}v')]
            assert len(values)<=int(bar.find('.//{*}numCache/{*}ptCount').get('val'))
            assert values==sorted(values,reverse=True)
            colors=[x.get('val') for x in bar.findall('.//{*}dPt/{*}spPr/{*}solidFill/{*}srgbClr')]
            assert colors[:len(values)]==[color(x) for x in values]
            target=[float(x.text) for x in line.findall('.//{*}val//{*}numCache/{*}pt/{*}v')]
            assert len(target)==int(bar.find('.//{*}numCache/{*}ptCount').get('val')) and set(target)=={1.33}
            # Excel desktop exposed omitted visibility flags / two lateral axes.
            x=chart.find('.//{*}catAx');y=chart.find('.//{*}valAx')
            assert x.find('{*}axPos').get('val')=='b' and y.find('{*}axPos').get('val')=='l'
            assert x.find('{*}delete').get('val')=='0' and y.find('{*}delete').get('val')=='0'
            assert x.find('{*}tickLblPos').get('val')=='low' and x.find('{*}tickLblSkip').get('val')=='1'
            assert y.find('{*}tickLblPos').get('val')=='nextTo' and y.find('{*}majorUnit') is not None
            scale=y.find('{*}scaling');limits=tuple(float(scale.find('{*}'+tag).get('val')) for tag in ('min','max'))
            scales.append(limits);assert limits[0]<=min(values,default=0) and limits[1]>max([1.33]+values)
            labels=bar.findall('.//{*}cat//{*}strCache/{*}pt/{*}v')
            assert len(labels)==len(target) and all(x.text for x in labels)
            assert bar.find('{*}dLbls/{*}showVal').get('val')=='1'
            assert line.find('{*}dLbls/{*}dLbl/{*}showVal').get('val')=='1'
            assert int(line.find('{*}dLbls/{*}dLbl/{*}idx').get('val'))==len(target)-1
            for labels in (bar.find('{*}dLbls'),line.find('{*}dLbls'),line.find('{*}dLbls/{*}dLbl')):
                for flag in ('showLegendKey','showCatName','showSerName','showPercent','showBubbleSize'):
                    assert labels.find('{*}'+flag).get('val')=='0'
            assert [x.get('val') for x in bar.findall('{*}axId')]==[x.get('val') for x in line.findall('{*}axId')]
        assert scales[0]==scales[1]
        for p in z.namelist():
            if p.startswith('xl/slicerCaches/') and p.endswith('.xml'):
                assert int(E.fromstring(z.read(p)).find('.//{*}pivotTable').get('tabId')) in (9,10,11,12)
    if hasattr(source,'read'):source.seek(0)
    wb=load_workbook(source)
    ws=wb['Daily Quality Report']
    assert ws['J7'].value==ws['J8'].value+ws['J9'].value
    assert ws['M7'].value==ws['M8'].value+ws['M9'].value
    assert ws['P7'].value==ws['P8'].value+ws['P9'].value
    for r in (7,8,9):
        total,ok,nok=(ws[f'{col}{r}'].value for col in ('J','M','P'))
        assert total==ok+nok
        name=ws[f'B{r}'].value
        if total:
            assert isclose(ws[f'G{r}'].value,ok/total)
            assert isclose(ws[f'X{r}'].value,nok/total)
            assert all(isclose(a,b) for a,b in zip(distribution.pop(name),[ok/total,nok/total]))
        else:
            assert ws[f'G{r}'].value==ws[f'X{r}'].value==ws[f'R{r}'].value=='N/D'
            assert name not in distribution
    assert not distribution
    # Option 3 removes the separate cards and reduces the V4 geometry (408 pt).
    assert sum(ws.row_dimensions[r].height for r in range(2,21))<=350
    for top in (24,44):
        chart_height=sum(ws.row_dimensions[r].height for r in range(top,top+18))
        assert 320<=chart_height<=345  # preserve room for all inclined labels
    assert ws['M7'].fill.fgColor.rgb!=ws['P7'].fill.fgColor.rgb
    assert ws['B23'].value.startswith('ADCOLE 1') and ws['B43'].value.startswith('ADCOLE 2')
    assert [ws[f'B{r}'].value for r in (7,8,9)]==['GLOBAL','LÍNEA 1 / ADCOLE 1','LÍNEA 2 / ADCOLE 2']
    assert 'ADCOLE 1' in ws['B11'].value and 'ADCOLE 2' in ws['O11'].value
    return wb


def test_directional_defects():
    db=backend.initialize(':memory:')
    try:
        seed(db,1,4)
        db.execute("UPDATE measurements SET result='Ok'")
        def flag(piece,char,position,value,marked='Nok'):
            rowid=db.execute("SELECT rowid FROM measurements WHERE piece=? AND characteristic=? ORDER BY rowid LIMIT 1 OFFSET ?",(piece,char,position)).fetchone()[0]
            db.execute("UPDATE measurements SET measurement=?,result=? WHERE rowid=?",(value,marked,rowid))
        # Explicitly test both signed and unsigned comparisons; use actual
        # limits of each source measurement. Duplicate points on one part
        # do not multiply its count; a part can exhibit both directions.
        for char,lo,hi,display in [('Diametro',-.013,.013,'Diámetro'),('AngleErr',-.25,.25,'Ángulo'),("BC-Rad'sErr",-.038,.038,'Radio')]:
            flag(1,char,0,hi+.001);flag(1,char,1,hi+.001)
            flag(1,char,2,lo-.001);flag(3,char,0,lo-.001)
            flag(3,char,1,hi)  # source NOK at upper boundary, no direction
            flag(3,char,2,None)  # same piece, still one unresolved mode
            flag(3,char,3,hi+.002,'Ok')  # outside drawing with no source # is not NOK
            flag(2,char,0,hi+.001)  # other line, must not leak into L1
        defects={name:count for _,name,count in rank_defects(db,'Línea 1',limit=100)}
        for label in ('Diámetro','Ángulo','Radio'):
            assert defects[f'{label} · Sobre medida']==1
            assert defects[f'{label} · Bajo medida']==2
            assert defects[f'{label} · NOK sin dirección']==1
        assert len(rank_defects(db,'Línea 1'))==5
        assert summarize_line(db,'Línea 1')['bad']==2
        assert summarize_line(db,'Línea 2')['bad']==1
    finally:db.close()


def test_daily():
    test_directional_defects()
    assert len(expected_groups())==36
    assert [color(v) for v in (3,1.67,1.33,1,.67,.669,-.2,None)]==['536A34','31895B','8CBF55','E4C343','ED8B34','C33F4B','C33F4B','AAB8C2']
    db=backend.initialize(':memory:');seed(db,1,15)
    # Make one line statistically different without altering source NOK markers.
    before=summarize_line(db,'Línea 1')
    db.execute("UPDATE measurements SET measurement=measurement*0.9 WHERE line='Línea 2' AND characteristic='Diametro'")
    after=summarize_line(db,'Línea 1');assert before==after
    # Extra duplicate failed measurement must not double-count the piece.
    a=summarize_line(db,'Línea 1')['top']
    db.execute("INSERT INTO measurements SELECT * FROM measurements WHERE line='Línea 1' AND result='Nok' LIMIT 1")
    assert summarize_line(db,'Línea 1')['top']==a
    # An unidentified piece is explicitly excluded from the global KPI.
    db.execute("INSERT INTO pieces(filename,line,gage,digest,nrows) VALUES('unknown.pdf','Sin identificar','0000','unknown',1)")
    b=backend.export_excel(db,'Acumulado',dashboards=False,daily_report=True,daily_cutoff=datetime(2026,12,17,7))
    wb=verify_daily_package(BytesIO(b));ws=wb['Daily Quality Report']
    assert ws['J7'].value==15 and ws['J8'].value==8 and ws['J9'].value==7
    assert ws['G7'].value==10/15
    assert '16/12/2026 07:00' in ws['O4'].value and '17/12/2026 07:00' in ws['O4'].value
    assert 'excluidas del global: 1' in ws['B65'].value
    # Forced low memory must retain daily report while skipping slicers.
    warnings=[]
    with patch.dict(os.environ,ENGICOM_DASHBOARD_MIB='1'):
        b=backend.export_excel(db,'Acumulado',daily_report=True,on_warning=warnings.append)
    wb=verify_daily_package(BytesIO(b));assert len(wb.worksheets)==8 and warnings
    assert 'no confirmado' in wb['Daily Quality Report']['O4'].value
    db.close()
    # Missing Adcole 2: FTQ unavailable, not 0%, full catalog with no fake bars.
    db=backend.initialize(':memory:');seed(db,1,1)
    b=backend.export_excel(db,'Acumulado',dashboards=False,daily_report=True)
    wb=verify_daily_package(BytesIO(b));ws=wb['Daily Quality Report']
    assert ws['G9'].value=='N/D' and ws['J9'].value==0 and ws['H19'].value=='N/D'
    assert '0/36 calculables' in ws['K43'].value
    assert '0 características ≥ 1.33' == ws['R43'].value
    db.close()
    print('OK Daily Quality Report: ranks, thresholds, source NOK, counts, missing line, cutoff, no images, memory fallback')


def visual_sample(path):
    """Synthetic measurements with known coverage of all six capability bands."""
    db=backend.initialize(':memory:');seed(db,1,15)
    try:
        groups=defaultdict(list)
        for rowid,line,area,char,lo,hi,value in db.execute('''SELECT rowid,line,area,characteristic,lsl,usl,measurement FROM measurements WHERE family!='Chatter Journal Ford' AND measurement IS NOT NULL AND lsl IS NOT NULL AND usl IS NOT NULL ORDER BY line,area,characteristic,lsl,usl,rowid'''):
            groups[line,area,char,lo,hi].append((rowid,value))
        # Re-scale the underlying synthetic readings instead of hard-coding Ppk.
        # Preserve synthetic piece status counts when creating the directional
        # demonstration below; only the sample's rejection modes are changed.
        targets=(3.60,3.20,2.55,2.10,1.82,1.55,1.40,1.22,1.06,.88,.75,.54,.43)
        offsets=defaultdict(int)
        for (line,area,char,lo,hi),items in groups.items():
            if len(items)<2 or hi<=lo:continue
            vals=[v for _,v in items];sd=stdev(vals)
            if sd<=0:continue
            target=targets[(offsets[line]+(0 if line=='Línea 1' else 5))%len(targets)]
            offsets[line]+=1
            center=(hi+lo)/2;desired_sd=(hi-lo)/(6*target);m=mean(vals)
            db.executemany('UPDATE measurements SET measurement=? WHERE rowid=?',[(center+(v-m)/sd*desired_sd,rowid) for rowid,v in items])
        # Illustrate all three dimensional characteristics and both directions
        # in the two Top 5 tables, without changing the 15/10/5 piece results.
        rejected=db.execute("SELECT DISTINCT piece,line FROM measurements WHERE result='Nok' ORDER BY line,piece").fetchall()
        db.execute("UPDATE measurements SET result='Ok' WHERE result='Nok'")
        for piece,line in rejected:
            for char,sign in [('Diametro',1 if line=='Línea 1' else -1),
                              ('AngleErr',-1 if line=='Línea 1' else 1),
                              ("BC-Rad'sErr",1 if line=='Línea 1' else -1)]:
                rowid,lo,hi=db.execute('SELECT rowid,lsl,usl FROM measurements WHERE characteristic=? AND piece=? ORDER BY rowid LIMIT 1',(char,piece)).fetchone()
                outside=hi+(hi-lo)*.10 if sign>0 else lo-(hi-lo)*.10
                db.execute("UPDATE measurements SET measurement=?,result='Nok' WHERE rowid=?",(outside,rowid))
            # Keep a non-directional defect visible as well.
            db.execute("UPDATE measurements SET result='Nok' WHERE rowid=(SELECT rowid FROM measurements WHERE piece=? AND characteristic='Roundness' ORDER BY rowid LIMIT 1)",(piece,))
        db.commit()
        for line in ('Línea 1','Línea 2'):
            assert len({color(x[-1]) for x in summarize_line(db,line)['groups'] if x[-1] is not None})==6
        path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
        warnings=[]
        path.write_bytes(backend.export_excel(db,'Acumulado',daily_report=True,daily_sample=True,on_warning=warnings.append))
        assert not warnings,warnings
        wb=verify_daily_package(path)
        assert 'DATOS SINTÉTICOS' in wb['Daily Quality Report']['O4'].value and len(wb.worksheets)==12
        ws=wb['Daily Quality Report']
        assert [ws[k].value for k in ('J7','M7','P7')]==[15,10,5]
        assert {'Diámetro · Sobre medida','Ángulo · Bajo medida','Radio · Sobre medida'}.issubset({ws[f'D{r}'].value for r in range(13,18)})
        assert {'Diámetro · Bajo medida','Ángulo · Sobre medida','Radio · Bajo medida'}.issubset({ws[f'Q{r}'].value for r in range(13,18)})
        print('OK sample with six Ppk bands in each line',path)
    finally:db.close()


if __name__=='__main__':
    import sys
    if len(sys.argv)==3 and sys.argv[1]=='--visual':visual_sample(sys.argv[2])
    else:test_daily()
