# Add cached Excel expressions and native protection to the exported template.
from lxml import etree as E
import json,zipfile,re,copy
d=json.load(open('work.json'));z=zipfile.ZipFile('base.xlsx');parts={n:z.read(n) for n in z.namelist()}
ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def add(p,t,**kw):return E.SubElement(p,ns+t,**kw)
def save(f,r):parts[f]=E.tostring(r,encoding='UTF-8',xml_declaration=True)
st=E.fromstring(parts['xl/styles.xml']);xf=st.find(ns+'cellXfs');dx=add(st,'dxfs',count='4')
for co in d['colors']:add(add(add(add(dx,'dxf'),'fill'),'patternFill'),'bgColor',rgb='FF'+co[1:])
unlock={}
for i in range(12):
 f=f'xl/worksheets/sheet{i+1}.xml';r=E.fromstring(parts[f]);sd=r.find(ns+'sheetData');cells={c.get('r'):c for c in sd.iter(ns+'c')}
 for a,(expr,v) in d['F'].get(str(i),{}).items():
  c=cells[a]
  for child in list(c):c.remove(child)
  c.set('t','str' if isinstance(v,str) else 'n');add(c,'f').text=expr;add(c,'v').text=str(v)
 if i in [0,8]:
  for a in (['C3','I3'] if not i else ['B'+str(k) for k in range(4,9)]):
   c=cells[a];k=int(c.get('s',0))
   if k not in unlock:
    u=copy.deepcopy(xf[k]);u.set('applyProtection','1');add(u,'protection',locked='0');unlock[k]=len(xf);xf.append(u)
   c.set('s',str(unlock[k]))
 if i in [0,2,3,4,5,6,8,9,10,11]:
  sd.addnext(E.Element(ns+'sheetProtection',sheet='1',objects='0',scenarios='1',autoFilter='0'))
 if i in [1,2,4,5,6,10]:
  r.insert(r.index(sd)+1+int(i!=1),E.Element(ns+'autoFilter',ref='A3:'+{1:'M',2:'L',4:'H',5:'G',6:'F',10:'H'}[i]+('6303' if i==10 else '603')))
 more=[]
 def block(t,**kw):
  b=E.Element(ns+t,**kw);more.append(b);return b
 priority=0
 def cf(a,tests):
  global priority
  b=block('conditionalFormatting',sqref=a)
  for k,x in tests:
   priority+=1;add(add(b,'cfRule',type='expression',priority=str(priority),dxfId=str(k)),'formula').text=x
 if i in [0,3]:
  n=13 if not i else 6;x=f'$A{n}*B${n-1}'
  cf('B%d:F%d'%(n,n+4),[(k,x+'<=LimitBand_'+str(k+4) if k<3 else x+'>LimitBand_6') for k in range(4)])
 if i==1:cf('A4:A603',[(3,'AND(A4<>"",COUNTIF($A$4:$A$603,A4)>1)')])
 if i==2:cf('F4:G603',[(k,'$G4="'+g+'"') for k,g in enumerate(d['bands'])])
 if i==5:cf('A4:G603',[(3,'$F4="Overdue"'),(0,'$F4="Closed"')])
 if i==6:cf('E4:E603',[(3,'E4="Gap"'),(0,'E4="Pass"')])
 if i in (0,1,8):
  b=block('dataValidations')
  def dv(a,t,x,y=None):
   j=add(b,'dataValidation',type=t,sqref=a,showErrorMessage='1',error='Check the allowed range or list.',errorTitle='Invalid input')
   add(j,'formula1').text=str(x)
   if y!=None:add(j,'formula2').text=str(y)
  def choices(a,l):dv(a,'list','"'+','.join(l)+'"')
  if i==0:choices('C3',['All']+d['deps']);choices('I3',['All']+d['types'])
  if i==1:
   choices('B4:B603',d['types']);choices('C4:C603',d['deps']);choices('M4:M603',['Pass','Gap']);dv('A4:A603','custom','AND(LEN(A4)>0,COUNTIF($A$4:$A$603,A4)=1)');dv('F4:G603','whole',1,5);dv('H4:I603 L4:L603','decimal',0,1);dv('J4:J603','decimal',0,100);dv('E4:E603','decimal',1,1000000000);dv('K4:K603','whole',36526,73050)
  if i==8:dv('B4:B6','custom','AND(B4=INT(B4),B4>=1,B4<25,$B$4<$B$5,$B$5<$B$6)');dv('B7','whole',1,25);dv('B8','whole',36526,73050)
  b.set('count',str(len(b)))
 if i==0:r.find('.//'+ns+'sheetView').set('zoomScale','80')
 for el in more:
  draw=r.find(ns+'drawing')
  if draw is None:r.append(el)
  else:draw.addprevious(el)
 save(f,r)
xf.set('count',str(len(xf)));save('xl/styles.xml',st)
r=E.fromstring(parts['xl/workbook.xml']);names=add(r,'definedNames')
for j in range(4,7):add(names,'definedName',name='LimitBand_'+str(j)).text='Settings!$B$'+str(j)
add(r,'calcPr',calcMode='auto',fullCalcOnLoad='1',iterate='0');save('xl/workbook.xml',r)
for k,(cats,vs) in enumerate([(d['bands'],[d['F']['11']['B'+str(i)][1] for i in range(4,8)]),(d['deps'],[d['F']['11']['D'+str(i)][1] for i in range(4,10)]),('Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(),d['trend'])],1):
 f=f'xl/drawings/charts/chart{k}.xml';r=E.fromstring(parts[f]);c='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
 a='{http://schemas.openxmlformats.org/drawingml/2006/main}'
 ser=r.find('.//'+c+'ser')
 if k==1:
  for idx,color in enumerate(d['colors']):
   pt=E.Element(c+'dPt');E.SubElement(pt,c+'idx',val=str(idx))
   E.SubElement(E.SubElement(E.SubElement(pt,c+'spPr'),a+'solidFill'),a+'srgbClr',val=color[1:])
   ser.find(c+'cat').addprevious(pt)
 else:
  sp=E.Element(c+'spPr');ser.find(c+'tx').addnext(sp)
  target=sp if k==2 else E.SubElement(sp,a+'ln',w='32000')
  E.SubElement(E.SubElement(target,a+'solidFill'),a+'srgbClr',val='087F86' if k==2 else '102D4C')
 for name,arr in [('strCache',cats),('numCache',vs)]:
  b=r.find('.//'+c+name);b.find(c+'ptCount').set('val',str(len(arr)))
  for j,v in enumerate(arr):E.SubElement(E.SubElement(b,c+'pt',idx=str(j)),c+'v').text=str(v)
 save(f,r)
with zipfile.ZipFile('Risk.xlsx','w',8) as out:
 for f,v in parts.items():out.writestr(f,v)
print(d['metrics'])
