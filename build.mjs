import {Workbook,SpreadsheetFile,Presentation,PresentationFile} from '@oai/artifact-tool'
import fs from 'node:fs'
let w=Workbook.create(), names=['Dashboard','Asset Inventory','Risk Register','Risk Matrix','Financial Impact Analysis','Mitigation Tracker','Compliance Tracker','Audit Log','Settings','Reports','History','Summary'],s=names.map(n=>w.worksheets.add(n)),nav='#102D4C',teal='#087F86',pale='#EAF0F6',white='#FFFFFF',blue='#1666A6'
let cols='ABCDEFGHIJKLMNOPQRSTUVWXYZ',F={},V={},C={},seed=42,rand=n=>Math.floor((seed=seed*16807%2147483647)/2147483647*n),types=['ATM','Bank server','Customer database','Firewall','Cloud instance','Payment gateway','Workstation'],deps=['Retail','Treasury','Payments','Technology','Operations','Corporate'],bands=['Low','Medium','High','Critical'],colors=['#B9E8D9','#FFE6A3','#FFBA89','#F59599'],months='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')
function R(i,a){return s[i].getRange(a)}
function style(i,a,b=nav,c=white,z=10){Object.assign(R(i,a).format,{fill:b,font:{name:'Calibri',size:z,bold:true,color:c},verticalAlignment:'center'})}
function put(i,a,v){R(i,a).values=[[v]]}
function label(i,a,v,b,c,z){if(a.includes(':'))R(i,a).merge();put(i,a.split(':')[0],v);style(i,a,b,c,z)}
function fx(i,a,f,v){(F[i]??={})[a]=[f,v];put(i,a,v)}
function row(i,n,data){R(i,'A'+n+':'+cols[data.length-1]+n).values=[data]}
function head(i,h){row(i,3,h.split('|'));style(i,'A3:'+cols[h.split('|').length-1]+'3',teal);R(i,'A3').format.rowHeight=24}
function csv(n,h,d){fs.writeFileSync('data/'+n+'.csv',[h,...d].map(r=>r.join(',')).join('\r\n')+'\r\n')}
let notes=['Select a department and asset class below. The trend uses the original 2025 cohort.','Blue fields are inputs. Keep rows aligned. Use filters instead of sorting.','Residual score after controls   /   Priority breaks ties by inventory row.','Likelihood increases upward. Impact increases to the right. Counts reflect the dashboard selection.','USD   /   Annual loss assumes controls reduce event frequency.','Review date comes from Settings. A closed action can still leave exposure.','Illustrative evidence checks only. No certification or compliance opinion.','Local activity history   /   Direct worksheet edits bypass this log.','Edit blue cells. Keep the three upper limits strictly increasing.','Management brief   /   Fictional portfolio   /   USD','Frozen monthly observations   /   December matches the initial register.','Sources for dashboard charts   /   Current filters apply.']
s.forEach((x,i)=>{x.showGridLines=false;x.freezePanes.freezeRows(3);let end=i===0?'P':i===1?'M':i===2?'L':'H';R(i,'A1:'+end+'3').format.columnWidth=i===0?10:19;label(i,'A1:'+end+'1',i===0?'NORTHLINE    /    Banking technology risk     •     2025 review':names[i],nav,white,16);R(i,'A1').format.rowHeight=34;label(i,'A2:'+end+'2',notes[i],pale,nav);R(i,'A2').format.rowHeight=22})
let h='AssetID|Class|Department|Owner|ValueUSD|Likelihood|Impact|Effectiveness|Exposure|ARO|DueSerial|Progress|Evidence'
head(1,h);head(2,'Asset|Department|Likelihood|Impact|Inherent|Residual|Band|Reduction|Appetite|Selected|Priority|Class');head(4,'Asset|Value USD|Exposure|SLE|ARO|Gross ALE|Net ALE|Avoided ALE');head(5,'Asset|Owner|Due date|Progress|Days late|Status|Action');head(6,'Asset|ISO 27001:2022|NIST CSF 2.0|Bank control|Evidence|Review item');head(7,'Timestamp|User|Action|Asset|Details');head(10,'Month|Asset|Department|Class|Likelihood|Impact|Effectiveness|Residual')
let assets=[],hist=[],records=[],map=[['A.7.4','DE.CM','ATM monitoring','Camera test'],['A.8.8','ID.RA','Patch review','Patch log'],['A.8.24','PR.DS','Data encryption','Key review'],['A.8.20','PR.IR','Segmentation','Rule review'],['A.8.9','PR.PS','Cloud baseline','Config report'],['A.8.15','DE.CM','Payment logs','Log sample'],['A.8.7','PR.PS','Endpoint defense','Agent report']]
for(let i=1;i<=525;i++){
let t=rand(7),id='NL'+String(i).padStart(4,'0'),d=deps[rand(6)],v=[40,350,1000,140,280,800,8][t]*(70+rand(61))*10,l=1+rand(5),j=1+rand(5),e=rand(9)/10,x=(1+rand(8))/10,a=(1+rand(15))/10,due=46022+rand(121)-60,p=rand(5)/4,b=rand(5)?'Pass':'Gap',r=Math.max(1,Math.ceil(l*j*(10-Math.round(e*10))/10)),g=bands[Math.min(3,Math.floor((r-1)/5))]
assets.push([id,types[t],d,'Team '+(1+rand(12)),v,l,j,e,x,a,due,p,b]);records.push([id,d,l,j,l*j,r,g,1-r/(l*j),r>10?'Above':'Within',1,r+(601-i)/1000,types[t]])
for(let m=1;m<=12;m++){let L=m===12?l:Math.min(5,Math.max(1,l+rand(3)-1)),E=Math.max(0,Math.round(e*10)-Math.floor((12-m)/4));hist.push([m,id,d,types[t],L,j,E/10,Math.ceil(L*j*(10-E)/10)])}}
csv('assets',h.split('|'),assets);csv('history',R(10,'A3:H3').values[0],hist);csv('new_asset',h.split('|'),[['DEMO01','ATM','Retail','Team 3',100000,5,5,.2,.4,.5,46020,.5,'Gap']])
R(1,'A4:M528').values=assets;R(10,'A4:H6303').values=hist;R(1,'A4:M603').format.font={color:blue};R(1,'A4:M603').format.fill='#F2F7FC'
head(8,'Parameter|Value');['Low ceiling','Medium ceiling','High ceiling','Appetite','Review date'].forEach((v,i)=>row(8,i+4,[v,[5,10,15,10,46022][i]]));style(8,'B4:B8',pale,blue);R(8,'D3:G10').values=[['Class','ISO','NIST','Control'],...map.map((a,i)=>[types[i],...a.slice(0,3)])];R(8,'H3:H10').values=[['Evidence item'],...map.map(a=>[a[3]])];style(8,'D3:H3');R(8,'G1:H10').format.columnWidth=24
for(let i of [5,6])R(i,'D1:G3').format.columnWidth=24
let usd='"$"#,##0.00',pct='0.0%',date='dd mmm yyyy'
for(let [i,a,f] of [[8,'B8',date],[1,'K4:K603',date],[1,'E4:E603',usd],[1,'H4:I603',pct],[1,'L4:L603',pct],[2,'H4:H603',pct],[4,'B4:H603',usd],[4,'C4:C603',pct],[4,'E4:E603','0.00'],[5,'C4:C603',date],[5,'D4:D603',pct]])R(i,a).setNumberFormat(f)
let D='Dashboard!',q="'Risk Register'!",net="'Financial Impact Analysis'!G4:G603",rr=c=>q+c+'4:'+c+'603',sel=rr('J')
for(let n=4;n<=603;n++){
let A=c=>"'Asset Inventory'!"+c+n,u=assets[n-4]||[],[id,t,d,o,v,l,j,e,x,a,due,p,b]=u,rec=records[n-4]||[],z=map[types.indexOf(t)]||[]
function set(i,arr,vals){arr.forEach((f,k)=>fx(i,cols[k]+n,'IF('+A('A')+'="","",'+f+')',id?vals[k]:''))}
set(2,['A','C','F','G'].map(A).concat(['C@*D@','MAX(1,ROUNDUP(ROUND(E@*(1-'+A('H')+'),8),0))','IF(F@<=Settings!B4,"Low",IF(F@<=Settings!B5,"Medium",IF(F@<=Settings!B6,"High","Critical")))','1-F@/E@','IF(F@>Settings!B7,"Above","Within")','--AND(OR(Dashboard!C3="All",B@=Dashboard!C3),OR(Dashboard!I3="All",L@=Dashboard!I3))','IF(J@=1,F@+(604-ROW())/1000,0)',A('B')]).map(f=>f.replaceAll('@',n)),rec)
set(4,[A('A'),A('E'),A('I'),'B@*C@',A('J'),'D@*E@','F@*(1-'+A('H')+')','F@-G@'].map(f=>f.replaceAll('@',n)),[id,v,x,v*x,a,v*x*a,v*x*a*(1-e),v*x*a*e])
set(5,[A('A'),A('D'),A('K'),A('L'),'IF(D@=1,0,MAX(0,Settings!B8-C@))','IF(D@=1,"Closed",IF(E@>0,"Overdue","Open"))',"'Compliance Tracker'!F@"].map(f=>f.replaceAll('@',n)),[id,o,due,p,p===1?0:Math.max(0,46022-due),p===1?'Closed':due<46022?'Overdue':'Open',z[3]])
let lookup=k=>'VLOOKUP('+A('B')+',Settings!D4:H10,'+k+',FALSE)'
set(6,[A('A'),lookup(2),lookup(3),lookup(4),A('M'),lookup(5)],[id,...z.slice(0,3),b,z[3]])}
label(0,'A3:B3','Department',teal);label(0,'C3:E3','All',pale,blue);label(0,'G3:H3','Asset class',teal);label(0,'I3:K3','All',pale,blue);label(0,'M3:P3','Synthetic data   /   USD',pale,nav);R(0,'A3').format.rowHeight=24
let sum=a=>a.reduce((a,b)=>a+b,0),count=g=>records.filter(r=>r[6]===g).length,loss=sum(assets.map(r=>r[4]*r[8]*r[9]*(1-r[7]))),gross=sum(assets.map(r=>r[4]*r[8]*r[9])),late=assets.filter(r=>r[10]<46022&&r[11]<1).length
let metrics=[['Assets','SUM('+sel+')',525],['Critical risks','COUNTIFS('+sel+',1,'+rr('G')+',"Critical")',count('Critical')],['Residual ALE','SUMIF('+sel+',1,'+net+')',loss,'"$"#,##0'],['Overdue actions','COUNTIFS('+sel+',1,\'Mitigation Tracker\'!F4:F603,"Overdue")',late],['Evidence pass rate','IFERROR(COUNTIFS('+sel+',1,\'Compliance Tracker\'!E4:E603,"Pass")/Dashboard!A6,0)',assets.filter(r=>r[12]=='Pass').length/525,pct],['Mean progress','IFERROR(AVERAGEIF('+sel+',1,\'Mitigation Tracker\'!D4:D603),0)',sum(assets.map(r=>r[11]))/525,pct],['Above appetite','COUNTIFS('+sel+',1,'+rr('I')+',"Above")',records.filter(r=>r[5]>10).length],['Gross ALE','SUMIF('+sel+',1,\'Financial Impact Analysis\'!F4:F603)',gross,'"$"#,##0']]
head(9,'Measure|Result');R(9,'A1:B15').format.columnWidth=28
metrics.forEach(([title,f,v,fmt],i)=>{let c=cols[i%4*4],e=cols[i%4*4+3],n=i<4?5:8;label(0,c+n+':'+e+n,title,i%2?teal:nav);n++;label(0,c+n+':'+e+n,v,pale,nav,16);fx(0,c+n,f,v);R(0,c+n).format.rowHeight=29;row(9,i+4,[title,v]);fx(9,'B'+(i+4),'Dashboard!'+c+n,v);if(fmt){R(0,c+n).setNumberFormat(fmt);R(9,'B'+(i+4)).setNumberFormat(fmt)}})
;['Department','Asset class','Review date'].forEach((x,i)=>{put(9,'A'+(13+i),x);fx(9,'B'+(13+i),['Dashboard!C3','Dashboard!I3','Settings!B8'][i],i===2?46022:'All')});R(9,'B15').setNumberFormat(date)
label(9,'A17:H17','Review priorities',teal);label(9,'A18:H18','Start with overdue actions above appetite. Review the loss estimate before funding a control.',pale,nav);label(9,'A19:H19','A pass records one fictional check per asset. It gives no assurance of regulatory compliance.',pale,nav)
for(let i of [0,3]){let n=i?4:11;label(i,'A'+n+':F'+n,'Inherent risk    /    Likelihood ↓    •    Impact →');row(i,n+1,['L / I',1,2,3,4,5]);style(i,'A'+(n+1)+':F'+(n+1),teal);for(let l=5;l>=1;l--){let r=n+7-l;label(i,'A'+r,l,teal);R(i,'A'+r).format.rowHeight=23;for(let j=1;j<=5;j++){let a=cols[j]+r;style(i,a,colors[Math.floor((l*j-1)/5)],nav,12);fx(i,a,'COUNTIFS('+sel+',1,'+rr('C')+','+l+','+rr('D')+','+j+')',records.filter(x=>x[2]==l&&x[3]==j).length)}}bands.forEach((b,k)=>label(i,cols[k+1]+(n+8),b,colors[k],nav))}
label(0,'H11:P11','Top 10 assets by residual score    /    Ties follow inventory order')
let sorted=records.slice().sort((a,b)=>b[10]-a[10])
for(let [c,e,t,key] of [['H','I','Asset','A'],['J','L','Department','B'],['M','M','Score','F'],['N','P','Residual ALE','USD']]){
for(let k=-1;k<10;k++){let r=k+13,a=c+r,u=sorted[k],m=k+1;label(0,a+(e==c?'':':'+e+r),k<0?t:'',k<0?teal:k%2?pale:'#F8FAFC',k<0?white:nav);if(k>=0){let b=assets[records.indexOf(u)];fx(0,a,'IF(A6<'+m+',"",INDEX('+(key==='USD'?net:rr(key))+',MATCH(LARGE('+rr('K')+','+m+'),'+rr('K')+',0)))',key==='USD'?b[4]*b[8]*b[9]*(1-b[7]):u['ABCDEF'.indexOf(key)]);if(key==='USD')R(0,a).setNumberFormat(usd)}}}
head(11,'Band|Assets|Department|High + critical|Month|Mean residual')
bands.forEach((g,i)=>{put(11,'A'+(4+i),g);fx(11,'B'+(4+i),'COUNTIFS('+sel+',1,'+rr('G')+',"'+g+'")',count(g))})
deps.forEach((d,i)=>{put(11,'C'+(4+i),d);fx(11,'D'+(4+i),'COUNTIFS('+sel+',1,'+rr('B')+',"'+d+'",'+rr('F')+',">"&Settings!B5)',records.filter(r=>r[1]==d&&r[5]>10).length)})
let trend=[]
months.forEach((m,i)=>{put(11,'E'+(4+i),m);let v=sum(hist.filter(r=>r[0]==i+1).map(r=>r[7]))/525;trend.push(v);fx(11,'F'+(4+i),'IFERROR(AVERAGEIFS(History!H4:H6303,History!A4:A6303,'+(i+1)+',History!C4:C6303,IF(Dashboard!C3="All","*",Dashboard!C3),History!D4:D6303,IF(Dashboard!I3="All","*",Dashboard!I3)),0)',v)})
R(11,'F4:F15').setNumberFormat('0.00')
for(let [type,c,d,n,start,end,title] of [['doughnut','A','B',7,'A24','E38','Residual risk mix'],['bar','C','D',9,'F24','K38','High and critical assets'],['line','E','F',15,'L24','P38','Mean residual score • 2025']]){
let ch=s[0].charts.add(type,{}),ser=ch.series.add(title);ser.categoryFormula='Summary!$'+c+'$4:$'+c+'$'+n;ser.formula='Summary!$'+d+'$4:$'+d+'$'+n;ch.title=title;ch.hasLegend=type==='doughnut';ch.setPosition(start,end);if(type==='bar')ch.barOptions.direction='bar'}
fs.writeFileSync('work.json',JSON.stringify({F,types,deps,metrics,trend,colors,bands}))
await (await SpreadsheetFile.exportXlsx(w)).save('base.xlsx')
