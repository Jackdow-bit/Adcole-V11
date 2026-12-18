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
from daily_quality_report import color, summarize_line, expected_groups
from bench_industrial import backend, seed


def verify_daily_package(source):
    if hasattr(source,'read'): source.seek(0)
    with ZipFile(source) as z:
        assert z.testzip() is None and len(z.namelist())==len(set(z.namelist()))
        assert not any('/media/' in p for p in z.namelist()), 'Unexpected image'
        workbook=E.fromstring(z.read('xl/workbook.xml'))
        assert workbook.find('{*}sheets')[7].get('name')=='Daily Quality Report'
        assert workbook.find('.//{*}workbookView').get('activeTab')=='7'
        assert any('Daily Quality Report' in (x.text or '') and '$B$2:$Z$76' in x.text for x in workbook.findall('.//{*}definedName'))
        charts=[]
        for p in z.namelist():
            if p.startswith('xl/charts/chart') and p.endswith('.xml'):
                chart=E.fromstring(z.read(p)); bar=chart.find('.//{*}barChart');line=chart.find('.//{*}lineChart')
                if bar is not None and line is not None:charts.append((chart,bar,line))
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
    assert ws['H8'].value==ws['B18'].value+ws['O18'].value
    assert ws['O8'].value==ws['F18'].value+ws['S18'].value
    assert ws['U8'].value==ws['J18'].value+ws['W18'].value
    assert ws['H8'].value==ws['O8'].value+ws['U8'].value
    if ws['H8'].value:assert isclose(ws['E8'].value,ws['O8'].value/ws['H8'].value)
    # Compact geometry is a design requirement: the previous header and FTQ
    # section was 617 pt high and each capability chart was 378 pt high.
    assert sum(ws.row_dimensions[r].height for r in range(2,31))<=450
    for top in (34,54):
        chart_height=sum(ws.row_dimensions[r].height for r in range(top,top+18))
        assert 320<=chart_height<=345  # preserve room for all inclined labels
    assert ws['O8'].fill.fgColor.rgb!=ws['U8'].fill.fgColor.rgb
    assert ws['B33'].value.startswith('ADCOLE 1') and ws['B53'].value.startswith('ADCOLE 2')
    return wb


def test_daily():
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
    assert ws['H8'].value==15 and ws['B18'].value==8 and ws['O18'].value==7
    assert ws['E8'].value==10/15
    assert '16/12/2026 07:00' in ws['H4'].value and '17/12/2026 07:00' in ws['H4'].value
    assert 'excluidas del global: 1' in ws['B75'].value
    # Forced low memory must retain daily report while skipping slicers.
    warnings=[]
    with patch.dict(os.environ,ENGICOM_DASHBOARD_MIB='1'):
        b=backend.export_excel(db,'Acumulado',daily_report=True,on_warning=warnings.append)
    wb=verify_daily_package(BytesIO(b));assert len(wb.worksheets)==8 and warnings
    assert 'no confirmado' in wb['Daily Quality Report']['H4'].value
    db.close()
    # Missing Adcole 2: FTQ unavailable, not 0%, full catalog with no fake bars.
    db=backend.initialize(':memory:');seed(db,1,1)
    b=backend.export_excel(db,'Acumulado',dashboards=False,daily_report=True)
    wb=verify_daily_package(BytesIO(b));ws=wb['Daily Quality Report']
    assert ws['O14'].value=='N/D' and ws['O18'].value==0 and ws['H29'].value=='N/D'
    assert '0/36 calculables' in ws['K53'].value
    assert '0 características ≥ 1.33' == ws['R53'].value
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
        # Preserve the original synthetic NOK markers and piece counts.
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
        db.commit()
        for line in ('Línea 1','Línea 2'):
            assert len({color(x[-1]) for x in summarize_line(db,line)['groups'] if x[-1] is not None})==6
        path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
        warnings=[]
        path.write_bytes(backend.export_excel(db,'Acumulado',daily_report=True,daily_sample=True,on_warning=warnings.append))
        assert not warnings,warnings
        wb=verify_daily_package(path)
        assert 'DATOS SINTÉTICOS' in wb['Daily Quality Report']['H4'].value and len(wb.worksheets)==12
        print('OK sample with six Ppk bands in each line',path)
    finally:db.close()


if __name__=='__main__':
    import sys
    if len(sys.argv)==3 and sys.argv[1]=='--visual':visual_sample(sys.argv[2])
    else:test_daily()
