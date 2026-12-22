import zipfile,copy,hashlib,json
from lxml import etree as E
from pathlib import Path
src=Path('/mnt/data/files/Engicom_Apoyos_Histograma_V4.xlsx'); dst=Path('/mnt/data/Engicom_Apoyos_Histograma_V5_MultiIA.xlsx')
cp='xl/charts/chart3.xml'; sp='xl/worksheets/sheet8.xml'
with zipfile.ZipFile(src) as z:
 r=E.fromstring(z.read(cp)); s=E.fromstring(z.read(sp)); ns=r.nsmap; C='{'+ns['c']+'}'; A='{'+ns['a']+'}'; S='{'+s.nsmap[None]+'}'
 chart=r.find(C+'chart'); chart.remove(chart.find(C+'title')); chart.find(C+'autoTitleDeleted').set('val','1')
 scatter=r.find('.//'+C+'scatterChart'); series=scatter.findall(C+'ser'); template=copy.deepcopy(series[0].find(C+'dLbls'))
 row=s.find('.//'+S+'row[@r="16"]'); vals={}
 for addr,base,label in [('XFA16','R16','LIE'),('XFB16','T16','MEDIA'),('XFC16','U16','DESV. EST.'),('XFD16','W16','LSE')]:
  old=row.find(S+'c[@r="'+addr+'"]');
  if old is not None: row.remove(old)
  value=row.find(S+'c[@r="'+base+'"]/'+S+'v').text
  cell=E.SubElement(row,S+'c',r=addr,t='str'); E.SubElement(cell,S+'f').text=f'"{label}"&CHAR(10)&{base}'; E.SubElement(cell,S+'v').text=label+'\n'+value; vals[addr]=label+'\n'+value
 def label(d,addr,idx,limit):
  x=d.find(C+'dLbl'); x.find(C+'idx').set('val',str(idx)); ref=x.find(C+'tx/'+C+'strRef'); ref.find(C+'f').text="'Dashboard Apoyos'!$"+addr[:-2]+'$16'; ref.find('.//'+C+'v').text=vals[addr]
  x.find(C+'spPr/'+A+'solidFill/'+A+'srgbClr').set('val','41232E' if limit else '142C40'); x.find(C+'spPr/'+A+'ln/'+A+'solidFill/'+A+'srgbClr').set('val','F15C69' if limit else '365D78'); x.find('.//'+A+'defRPr').set('sz','800'); x.find('.//'+A+'defRPr/'+A+'solidFill/'+A+'srgbClr').set('val','FFFFFF' if limit else '32B8F2')
 for ser,addr in [(series[0],'XFA16'),(series[2],'XFD16')]: label(ser.find(C+'dLbls'),addr,1,True)
 for i,(addr,xval) in enumerate([('XFB16',6.4),('XFC16',10.6)],5):
  ser=E.Element(C+'ser'); E.SubElement(ser,C+'idx',val=str(i)); E.SubElement(ser,C+'order',val=str(i)); tx=E.SubElement(ser,C+'tx'); E.SubElement(tx,C+'v').text=vals[addr].split('\n')[0]; sppr=E.SubElement(ser,C+'spPr'); E.SubElement(E.SubElement(sppr,A+'ln'),A+'noFill'); E.SubElement(E.SubElement(ser,C+'marker'),C+'symbol',val='none'); d=copy.deepcopy(template); label(d,addr,0,False); ser.append(d)
  for tag,v in [('xVal',xval),('yVal',1)]:
   lit=E.SubElement(E.SubElement(ser,C+tag),C+'numLit'); E.SubElement(lit,C+'formatCode').text='General'; E.SubElement(lit,C+'ptCount',val='1'); E.SubElement(E.SubElement(lit,C+'pt',idx='0'),C+'v').text=str(v)
  E.SubElement(ser,C+'smooth',val='0'); scatter.insert(scatter.index(scatter.find(C+'dLbls')),ser)
 changes={cp:E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True),sp:E.tostring(s,encoding='UTF-8',xml_declaration=True,standalone=True)}
 with zipfile.ZipFile(dst,'w') as out:
  for info in z.infolist(): out.writestr(copy.copy(info),changes.get(info.filename,z.read(info.filename)))
 with zipfile.ZipFile(dst) as out:
  assert out.testzip() is None; changed=[n for n in z.namelist() if z.read(n)!=out.read(n)]; assert set(changed)==set(changes); assert len(r.findall('.//'+C+'dLbl'))==4; assert len(r.findall('.//'+C+'barChart'))==1
  report={'parts':len(z.namelist()),'changed':changed,'unchanged':len(z.namelist())-len(changed),'labels':4,'visual_excel':'pending','hashes':{n:{'before':hashlib.sha256(z.read(n)).hexdigest(),'after':hashlib.sha256(out.read(n)).hexdigest()} for n in z.namelist()}}
  Path('/mnt/data/Histograma_V5_Integridad.json').write_text(json.dumps(report,indent=2));print({k:v for k,v in report.items() if k!='hashes'})
