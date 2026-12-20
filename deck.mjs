import {Presentation,PresentationFile} from '@oai/artifact-tool'
import fs from 'node:fs'
const p=Presentation.create({slideSize:{width:1280,height:720}}), navy='#102D4C',white='#FFFFFF',light='#E9F1F6',teal='#087F86',mint='#72E1CF'
let s,num=0
function box(x,y,width,height,value,size=26,color=navy,bold=false,fill='none'){
 const b=s.shapes.add({geometry:'rect',position:{left:x,top:y,width,height},fill,line:{fill:'none',width:0,style:'solid'}})
 if(value){b.text=value;b.text.style={fontSize:size+'px',typeface:'Calibri',bold,color,verticalAlignment:'middle',wrap:'square',insets:{left:0,right:0,top:0,bottom:0}}}
}
function page(title,dark=false){
 s=p.slides.add();num++;box(0,0,1280,720,'',0,navy,false,dark?navy:white)
 box(72,35,1100,38,'NORTHLINE      /      BANKING TECHNOLOGY RISK                                      PORTFOLIO DEMO     •     '+String(num).padStart(2,'0'),18,dark?mint:teal,true)
 box(72,90,1140,126,title,46,dark?white:navy,true)
 box(72,660,1110,32,'Fictional data    /    31 December 2025    /    Independent placement project',17,dark?mint:teal)
}
function rows(arr){arr.forEach(([a,b],i)=>{let y=235+i*132;box(72,y,1136,2,'',0,navy,false,light);box(72,y+9,300,100,a,28,teal,true);box(390,y+9,805,100,b,26)})}
page('Cybersecurity Risk Assessment and Financial Impact Dashboard for Banking Enterprises',true)
box(72,272,1080,115,'Which assets need immediate attention, and where could controls reduce the most financial exposure?',34,white)
box(72,480,1100,80,'525 assets      /      7 asset classes      /      6,300 assessments',30,mint,true)
page('How the workbook turns records into decisions')
rows([['Inputs','Asset owners record a scenario, its financial assumptions, control effectiveness and a remediation date.'],['Calculations','Excel calculates severity, residual exposure and overdue status. The dashboard filters by department and asset class.'],['Review','Power Query prepares the current register for two PivotTables. VBA exports the selected management brief.']])
page('One workstation scores 25 out of 25')
rows([['NL0137','A Payments workstation has likelihood 5 and impact 5. With no modelled control benefit, its residual score stays at 25.'],['$2,920 per event','A 50% exposure factor applied to the $5,840 value gives the expected loss from one event.'],['$876 per year','At 0.3 expected events per year, annual loss is $2,920 × 0.3. The overdue action warrants a review.']])
page('Controls reduce modelled annual loss by 39.5%')
for(let [i,label,n] of [[0,'Gross ALE',69.7089154],[1,'Residual ALE',42.1929547]]){
 let y=255+i*125;box(74,y,205,60,label,26,navy,true);box(285,y,n*10,60,'',0,navy,false,i?teal:navy);box(305+n*10,y,200,60,'$'+n.toFixed(2)+'m',28,navy,true)}
box(72,514,1100,104,'The $27.52 million difference assumes controls reduce event frequency. Actual savings would require evidence of incidents and control costs.',26)
page('A low score can hide a large dollar exposure')
rows([['NL0026','An Operations database scores 4. Its $940,000 value and 80% exposure factor imply $752,000 per event.'],['$879,840 per year','At 1.3 events per year and 10% control effectiveness, this database has the highest residual ALE in the portfolio.'],['Review decision','Recheck the impact rating and annual frequency with the owner. Use both score and dollar exposure in escalation decisions.']])
page('Technology has the most risks above appetite')
;['Retail','Treasury','Payments','Technology','Operations','Corporate'].forEach((v,i)=>{let n=[8,6,6,13,10,10][i],y=225+i*57;box(75,y,208,44,v,23);box(290,y+5,n*52,34,'',0,navy,false,i===3?teal:navy);box(312+n*52,y,100,44,String(n),24,navy,true)})
box(72,588,1110,42,'53 assets exceed the default score limit of 10. These counts do not adjust for department size.',22)
page('The mean score fell from 6.62 to 5.28')
let data=JSON.parse(fs.readFileSync('work.json')).trend
data.forEach((v,i)=>{let x=80+93*i;box(x,510-v*35,64,v*35,'',0,navy,false,i===11?teal:navy);box(x,470-v*35,80,38,v.toFixed(2),21,navy,true);box(x,520,80,38,'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')[i],20)})
box(75,570,1130,74,'The generator assumes stronger controls later in the year. This trend illustrates the model and cannot establish that an intervention worked.',23)
page('Evidence checks and overdue actions need separate reviews')
rows([['430 of 525 passed','Each asset has one synthetic evidence result. An 81.9% pass rate cannot establish compliance with any framework.'],['206 overdue','Owners should check overdue actions against current exposure. A completed action does not automatically change a score.'],['Next step','Validate likelihood and losses against incident records before using the model for budgeting. Add independent control testing.']])
page('Live demonstration')
rows([['01   Filter','Choose Payments and Workstation. Locate NL0137 in the ranking and check its financial exposure.'],['02   Recalculate','In a copy, change its effectiveness to 40%. The residual score falls to 15 and annual loss falls to $525.60.'],['03   Reconcile','Refresh the pivot views, verify the edit in the audit log and export a management report. Restore the original copy afterward.']])
await (await PresentationFile.exportPptx(p)).save('Briefing.pptx')
