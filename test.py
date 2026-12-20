"""Independent read-only verification using Python's standard library."""
import zipfile,csv,math,xml.etree.ElementTree as ET,collections,statistics
from decimal import Decimal as D, ROUND_CEILING
def csvrows(n):
 with open('data/'+n+'.csv') as f:return list(csv.reader(f))[1:]
a=csvrows('assets');h=csvrows('history')
assert len(a)==len(set(x[0] for x in a))==525
assert len(h)==6300 and set((r[0],r[1]) for r in h)=={(str(m),x[0]) for m in range(1,13) for x in a}
z=zipfile.ZipFile('Risk.xlsx');assert z.testzip()==None
for n in z.namelist():
 if n.endswith('.xml'):ET.fromstring(z.read(n))
def xml(n):return ET.fromstring(z.read('xl/'+n+'.xml'))
ss=[''.join(x.itertext()) for x in xml('sharedStrings')]
def read(i):
 root=xml('worksheets/sheet'+str(i));v={}
 for c in root.iterfind('.//{*}c'):
  x=c.findtext('{*}v');t=c.get('t')
  assert t!='e'
  if x:v[c.get('r')]=ss[int(x)] if t=='s' else x if t=='str' else float(x)
 return v
dash,inv,r,fin,mit,comp,hist,summary=map(read,[1,2,3,5,6,7,11,12])
def score(l,j,e):return max(1,int((D(l)*D(j)*(1-D(e))).to_integral_value(rounding=ROUND_CEILING)))
def eq(x,y):assert math.isclose(float(x),float(y),abs_tol=1e-7),(x,y)
tot=pre=D(0);late=above=critical=passed=0;grid=collections.Counter();priority=[];losses={}
for i,x in enumerate(a,4):
 n=str(i);key,t,d,o,v,l,j,e,f,b,due,p,ev=x
 assert inv['A'+n]==r['A'+n]==key
 assert 1<=int(l)<=5 and 1<=int(j)<=5 and all(0<=D(y)<=1 for y in [e,f,p])
 sc=score(l,j,e);grid[int(l),int(j)]+=1;priority.append((-sc,i,key))
 assert r['E'+n]==int(l)*int(j) and r['F'+n]==sc and r['G'+n]==['Low','Medium','High','Critical'][min(3,(sc-1)//5)]
 eq(r['H'+n],1-sc/(int(l)*int(j)))
 g=D(v)*D(f)*D(b);net=g*(1-D(e));tot+=net;pre+=g;losses[key]=net
 for c,val in zip('DFGH',[D(v)*D(f),g,net,g-net]):eq(fin[c+n],val)
 overdue=int(due)<46022 and D(p)<1
 assert (mit['F'+n]=='Overdue')==overdue and comp['E'+n]==ev
 late+=overdue;above+=sc>10;critical+=sc>=16;passed+=ev=='Pass'
for k,x in zip('AEIM',[525,critical,tot,late]):eq(dash[k+'6'],x)
for k,x in zip('AEIM',[passed/525,statistics.mean(float(x[11]) for x in a),above,pre]):eq(dash[k+'9'],x)
for l in range(1,6):
 for j in range(1,6):eq(dash['ABCDEF'[j]+str(18-l)],grid[l,j])
for k,(_,i,key) in enumerate(sorted(priority)[:10],13):assert dash['H'+str(k)]==key
for i,(m,key,d,t,l,j,e,res) in enumerate(h,4):
 assert int(res)==score(l,j,e)==hist['H'+str(i)]
 if m=='12':assert int(res)==r['F'+str(4+(i-4)//12)]
for m in range(1,13):eq(summary['F'+str(m+3)],statistics.mean(int(x[-1]) for x in h if int(x[0])==m))
print('PASS | 525 IDs, 6300 monthly records, December tie-out, scoring, band, reduction, SLE, gross/net/avoided ALE, overdue status, evidence, 8 KPIs, 25 heatmap cells, top ten and 12 monthly means.')
print('Gross',pre,'Net',tot,'Critical',critical,'Overdue',late,'Above appetite',above,'Pass',passed)
print('Largest net ALE',max(losses,key=losses.get),max(losses.values()))
print('These tests compare initial Excel caches with independent calculations. No Excel engine or VBA was run.')
