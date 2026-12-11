'use strict';
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const dir=__dirname;
const out=(p,s)=>{const f=path.join(dir,p);fs.mkdirSync(path.dirname(f),{recursive:true});fs.writeFileSync(f,s)};
const esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
let seed=29403172;const random=()=>((seed=(Math.imul(1664525,seed)+1013904223)>>>0)/4294967296);
const queues=['Billing','Delivery','Accounts','Technical'];
const rules={Urgent:8,High:16,Normal:32};
const months=['Jan','Feb','Mar','Apr','May','Jun'];
const rows=[];
for(let m=0;m<6;m++)for(let i=0;i<100;i++){
 const q=queues[Math.floor(random()*4)], p=random()<.17?'Urgent':random()<.30?'High':'Normal';
 const d=String(1+Math.floor(random()*27)).padStart(2,'0'), date='2025-'+String(m+1).padStart(2,'0')+'-'+d;
 const status=random()<(m===5?.13:.05)?'Open':'Closed';
 const hrs=status==='Open'?null:Math.round((.6+random()*1.05+(q==='Technical'?.24:0)-(m>=3?.16:0))*rules[p]*2)/2;
 const result=hrs===null?'Open':hrs<=rules[p]?'Met':'Missed';
 rows.push({id:'T'+(rows.length+1).toString().padStart(4,'0'),q,p,date,m,status,hrs,result});
}
function calc(rs){const n=rs.length,closed=rs.filter(x=>x.status==='Closed'),met=closed.filter(x=>x.result==='Met').length;return {n,closed:closed.length,met,missed:closed.length-met,rate:closed.length?met/closed.length:0,avg:closed.length?closed.reduce((a,b)=>a+b.hrs,0)/closed.length:0}}
const t=calc(rows),q=queues.map(q=>calc(rows.filter(x=>x.q===q))),mo=months.map((_,m)=>calc(rows.filter(x=>x.m===m)));
assert.equal(t.n,600);assert.equal(t.closed,t.met+t.missed);assert.equal(q.reduce((s,x)=>s+x.closed,0),t.closed);assert.equal(mo.reduce((s,x)=>s+x.met,0),t.met);assert.equal(new Set(rows.map(x=>x.id)).size,600);
const pct=n=>(n*100).toFixed(1)+'%', low=q.indexOf(q.reduce((a,b)=>a.rate<b.rate?a:b)), high=q.indexOf(q.reduce((a,b)=>a.rate>b.rate?a:b));
const raw=['Ticket_ID,Opened_Date,Queue,Status,Priority,Resolution_Hours',...rows.map(x=>[x.id,x.date,x.q,x.status,x.p,x.hrs??''].join(','))].join('\r\n')+'\r\n';
out('data/synthetic-support-tickets.csv',raw);
const r='Tickets!$2:$601', rg=c=>'Tickets!$'+c+'$2:$'+c+'$601';
const serial=x=>Math.round((Date.parse(x)-Date.UTC(1899,11,30))/86400000);
const fx=(f,v)=>({f,v});
function col(i){return String.fromCharCode(65+i)}
function cell(x,j,i,style){if(x===undefined||x===null)return '';const ref=col(j)+i,p='<c r="'+ref+'"'+(style?' s="'+style+'"':'');if(typeof x==='string')return p+' t="inlineStr"><is><t>'+esc(x)+'</t></is></c>';if(typeof x==='object')return p+(typeof x.v==='string'?' t="str"':'')+'><f>'+esc(x.f)+'</f><v>'+esc(x.v)+'</v></c>';return p+'><v>'+x+'</v></c>'}
const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main', rn='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
function sheet(data,widths,sty,{freeze=false,filter='',chart=false,merge=[]}={}){
 return xml+'<worksheet xmlns="'+ns+'" xmlns:r="'+rn+'"><sheetViews><sheetView workbookViewId="0" showGridLines="0">'+(freeze?'<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>':'')+'</sheetView></sheetViews><cols>'+widths.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join('')+'</cols><sheetData>'+data.map((arr,i)=>'<row r="'+(i+1)+'"'+(i===0?' ht="25" customHeight="1"':'')+'>'+arr.map((x,j)=>cell(x,j,i+1,sty(i,j))).join('')+'</row>').join('')+'</sheetData>'+(filter?'<autoFilter ref="'+filter+'"/>':'')+(merge.length?'<mergeCells count="'+merge.length+'">'+merge.map(z=>'<mergeCell ref="'+z+'"/>').join('')+'</mergeCells>':'')+(chart?'<drawing r:id="rId1"/>':'')+'</worksheet>';
}
const dash=[
 ['CUSTOMER SUPPORT | SLA DASHBOARD'],['Simulated help-desk tickets · January–June 2025 · closed-ticket SLA'],
 [],['Tickets received','Tickets closed','Still open','Closed in SLA','SLA met %','Avg. close hours'],
 [fx('COUNTA('+rg('A')+')',t.n),fx('COUNTIF('+rg('D')+',"Closed")',t.closed),fx('A5-B5',t.n-t.closed),fx('COUNTIF('+rg('H')+',"Met")',t.met),fx('IFERROR(D5/B5,0)',t.rate),fx('AVERAGEIF('+rg('D')+',"Closed",'+rg('F')+')',t.avg)],
 [],['Decision summary'],[queues[low]+' had the lowest SLA attainment at '+pct(q[low].rate)+'; compare its workload and escalation process first.'],[queues[high]+' led at '+pct(q[high].rate)+'. Monthly rates and queue volumes are on the next two sheets.'],['Open tickets are counted separately, not scored as met or missed. A ticket at its target counts as met.'],[],
 ['Priority'],['Urgent',8],['High',16],['Normal',32]
];
const tickets=[['Ticket ID','Opened date','Queue','Status','Priority','Resolution hours','SLA target hours','SLA outcome']];
for(const [i,x] of rows.entries()){const rr=i+2;tickets.push([x.id,serial(x.date),x.q,x.status,x.p,x.hrs,fx('VLOOKUP(E'+rr+',Dashboard!$A$13:$B$15,2,FALSE)',rules[x.p]),fx('IF(D'+rr+'<>"Closed","Open",IF(F'+rr+'="","Missing",IF(F'+rr+'<=G'+rr+',"Met","Missed")))',x.result)])}
const QA=[['Queue','Tickets','Closed','Met','Missed','SLA met %','Avg. close hours']];
q.forEach((x,i)=>{const a=i+2,cond=rg('C')+',A'+a;QA.push([queues[i],fx('COUNTIF('+cond+')',x.n),fx('COUNTIFS('+cond+','+rg('D')+',"Closed")',x.closed),fx('COUNTIFS('+cond+','+rg('H')+',"Met")',x.met),fx('COUNTIFS('+cond+','+rg('H')+',"Missed")',x.missed),fx('IFERROR(D'+a+'/C'+a+',0)',x.rate),fx('IFERROR(AVERAGEIFS('+rg('F')+','+cond+','+rg('D')+',"Closed"),0)',x.avg)])});
const MA=[['Month starting','Tickets','Closed','Met','Missed','SLA met %','Avg. close hours']];
mo.forEach((x,i)=>{const a=i+2,y=rg('B'),cond=y+',">="&A'+a+','+y+',"<"&DATE(YEAR(A'+a+'),MONTH(A'+a+')+1,1)';MA.push([serial('2025-0'+(i+1)+'-01'),fx('COUNTIFS('+cond+')',x.n),fx('COUNTIFS('+cond+','+rg('D')+',"Closed")',x.closed),fx('COUNTIFS('+cond+','+rg('H')+',"Met")',x.met),fx('COUNTIFS('+cond+','+rg('H')+',"Missed")',x.missed),fx('IFERROR(D'+a+'/C'+a+',0)',x.rate),fx('IFERROR(AVERAGEIFS('+rg('F')+','+cond+','+rg('D')+',"Closed"),0)',x.avg)])});
const rel='http://schemas.openxmlformats.org/package/2006/relationships';
const relationships=a=>xml+'<Relationships xmlns="'+rel+'">'+a.map(([id,type,target])=>'<Relationship Id="'+id+'" Type="'+rn+'/'+type+'" Target="'+target+'"/>').join('')+'</Relationships>';
const pr='http://schemas.openxmlformats.org/package/2006/content-types';
const ct='application/vnd.openxmlformats-officedocument.';
const names=['Dashboard','Tickets','Queue Analysis','Monthly Trend'];
const chartNs='http://schemas.openxmlformats.org/drawingml/2006/chart', aNs='http://schemas.openxmlformats.org/drawingml/2006/main', dNs='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const cache=(tag,vals)=>'<c:'+tag+'><c:ptCount val="'+vals.length+'"/>'+vals.map((v,i)=>'<c:pt idx="'+i+'"><c:v>'+esc(v)+'</c:v></c:pt>').join('')+'</c:'+tag+'>';
const chart=xml+'<c:chartSpace xmlns:c="'+chartNs+'" xmlns:a="'+aNs+'"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Closed within SLA by queue</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>SLA met %</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="147D74"/></a:solidFill></c:spPr><c:cat><c:strRef><c:f>\'Queue Analysis\'!$A$2:$A$5</c:f>'+cache('strCache',queues)+'</c:strRef></c:cat><c:val><c:numRef><c:f>\'Queue Analysis\'!$F$2:$F$5</c:f>'+cache('numCache',q.map(v=>v.rate))+'</c:numRef></c:val></c:ser><c:axId val="101"/><c:axId val="102"/></c:barChart><c:catAx><c:axId val="101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="102"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="102"/><c:scaling><c:orientation val="minMax"/><c:max val="1"/><c:min val="0"/></c:scaling><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="0%" sourceLinked="0"/><c:crossAx val="101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/><c:majorUnit val="0.2"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>';
const drawing=xml+'<xdr:wsDr xmlns:xdr="'+dNs+'" xmlns:a="'+aNs+'" xmlns:r="'+rn+'"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>32</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="SLA by queue"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="'+chartNs+'"><c:chart xmlns:c="'+chartNs+'" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';
const fonts=['<font><sz val="11"/><name val="Calibri"/><color rgb="FF243347"/></font>','<font><b/><sz val="12"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>','<font><b/><sz val="18"/><name val="Calibri"/><color rgb="FF0B4F4B"/></font>'];
const styles=xml+'<styleSheet xmlns="'+ns+'"><fonts count="3">'+fonts.join('')+'</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF183041"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDAEFEB"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8">'+[[0,0,0],[0,1,2],[0,2,3],[10,2,3],[2,2,3],[14,0,0],[10,0,0],[2,0,0]].map(([n,f,fi])=>'<xf numFmtId="'+n+'" fontId="'+f+'" fillId="'+fi+'" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1" applyFont="1"/>').join('')+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
const overrides=[['xl/workbook.xml',ct+'spreadsheetml.sheet.main+xml'],['xl/styles.xml',ct+'spreadsheetml.styles+xml'],...names.map((_,i)=>['xl/worksheets/sheet'+(i+1)+'.xml',ct+'spreadsheetml.worksheet+xml']),['xl/drawings/drawing1.xml',ct+'drawing+xml'],['xl/charts/chart1.xml',ct+'drawingml.chart+xml']];
const files={
 '[Content_Types].xml':xml+'<Types xmlns="'+pr+'"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+overrides.map(([p,c])=>'<Override PartName="/'+p+'" ContentType="'+c+'"/>').join('')+'</Types>',
 '_rels/.rels':relationships([['rId1','officeDocument','xl/workbook.xml']]),
 'xl/workbook.xml':xml+'<workbook xmlns="'+ns+'" xmlns:r="'+rn+'"><bookViews><workbookView/></bookViews><sheets>'+names.map((s,i)=>'<sheet name="'+s+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>',
 'xl/_rels/workbook.xml.rels':relationships([...names.map((_,i)=>['rId'+(i+1),'worksheet','worksheets/sheet'+(i+1)+'.xml']),['rId5','styles','styles.xml']]),
 'xl/styles.xml':styles,
 'xl/worksheets/sheet1.xml':sheet(dash,[23,23,17,20,17,23],(i,j)=>i===0||i===3||i===6||i===11?1:i===4?(j===4?3:j===5?4:2):0,{chart:true,merge:['A1:F1','A2:F2','A7:F7','A8:F8','A9:F9','A10:F10']}),
 'xl/worksheets/sheet2.xml':sheet(tickets,[17,18,19,15,16,22,23,17],(i,j)=>i===0?1:j===1?5:j===5?7:0,{freeze:true,filter:'A1:H601'}),
 'xl/worksheets/sheet3.xml':sheet(QA,[20,13,13,13,13,17,22],(i,j)=>i===0?1:j===5?6:j===6?7:0),
 'xl/worksheets/sheet4.xml':sheet(MA,[20,13,13,13,13,17,22],(i,j)=>i===0?1:j===0?5:j===5?6:j===6?7:0),
 'xl/worksheets/_rels/sheet1.xml.rels':relationships([['rId1','drawing','../drawings/drawing1.xml']]),
 'xl/drawings/drawing1.xml':drawing,'xl/drawings/_rels/drawing1.xml.rels':relationships([['rId1','chart','../charts/chart1.xml']]),'xl/charts/chart1.xml':chart
};
const crc=v=>{let c=0xffffffff;for(const b of v){c^=b;for(let k=0;k<8;k++)c=(c>>>1)^((c&1)?0xedb88320:0)}return (~c)>>>0};
const locals=[],central=[];let offset=0,total=0;
for(const [name,val] of Object.entries(files)){
const n=Buffer.from(name),v=Buffer.from(val),checksum=crc(v),l=Buffer.alloc(30),c=Buffer.alloc(46);
l.writeUInt32LE(0x04034b50,0);l.writeUInt16LE(20,4);l.writeUInt16LE(33,12);l.writeUInt32LE(checksum,14);l.writeUInt32LE(v.length,18);l.writeUInt32LE(v.length,22);l.writeUInt16LE(n.length,26);
c.writeUInt32LE(0x02014b50,0);c.writeUInt16LE(20,4);c.writeUInt16LE(20,6);c.writeUInt16LE(33,14);c.writeUInt32LE(checksum,16);c.writeUInt32LE(v.length,20);c.writeUInt32LE(v.length,24);c.writeUInt16LE(n.length,28);c.writeUInt32LE(offset,42);
locals.push(l,n,v);central.push(c,n);offset+=l.length+n.length+v.length;total+=c.length+n.length;
}
const z=Buffer.alloc(22),count=Object.keys(files).length;z.writeUInt32LE(0x06054b50,0);z.writeUInt16LE(count,8);z.writeUInt16LE(count,10);z.writeUInt32LE(total,12);z.writeUInt32LE(offset,16);
out('Support SLA Dashboard.xlsx',Buffer.concat([...locals,...central,z]));
out('results/queue-sla.csv','Queue,Tickets,Closed,Met,Missed,SLA_Met_Pct,Avg_Resolution_Hours\n'+q.map((x,i)=>[queues[i],x.n,x.closed,x.met,x.missed,(x.rate*100).toFixed(1),x.avg.toFixed(2)].join(',')).join('\n')+'\n');
out('results/monthly-sla.csv','Month,Tickets,Closed,Met,Missed,SLA_Met_Pct,Avg_Resolution_Hours\n'+mo.map((x,i)=>['2025-0'+(i+1),x.n,x.closed,x.met,x.missed,(x.rate*100).toFixed(1),x.avg.toFixed(2)].join(',')).join('\n')+'\n');
const svg='<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 900 480" font-family="Arial,sans-serif"><rect width="900" height="480" rx="20" fill="#102933"/><text x="48" y="62" font-size="34" fill="#fff" font-weight="bold">Customer Support SLA</text><text x="48" y="94" font-size="17" fill="#B3E1DF">Synthetic practice data · Jan–Jun 2025</text>'+[['Tickets received',t.n],['Still open',t.n-t.closed],['Closed within SLA',pct(t.rate)]].map(([l,v],i)=>'<rect x="'+(48+i*273)+'" y="119" width="250" height="92" rx="12" fill="#1B4551"/><text x="'+(63+i*273)+'" y="154" font-size="17" fill="#C9E5E7">'+l+'</text><text x="'+(63+i*273)+'" y="190" font-size="28" font-weight="bold" fill="#fff">'+v+'</text>').join('')+'<text x="48" y="254" font-size="21" font-weight="bold" fill="#fff">Share of closed tickets in SLA</text>'+q.map((x,i)=>{const y=293+i*42;return '<text x="48" y="'+(y+15)+'" font-size="17" fill="#E8F5F2">'+queues[i]+'</text><rect x="165" y="'+y+'" width="590" height="20" rx="8" fill="#294955"/><rect x="165" y="'+y+'" width="'+(590*x.rate).toFixed(1)+'" height="20" rx="8" fill="'+(i===low?'#F4A36E':'#55C2B2')+'"/><text x="769" y="'+(y+15)+'" font-size="17" fill="#FFF">'+pct(x.rate)+'</text>'}).join('')+'</svg>';
out('preview.svg',svg);
const table=['Queue | Tickets | Closed | Met | SLA met','--- | ---: | ---: | ---: | ---:',...q.map((x,i)=>[queues[i],x.n,x.closed,x.met,pct(x.rate)].join(' | '))].join('\n');
out('README.md',[
'# Customer Support SLA Dashboard | Excel','',
'A customer support manager wants to know which queue to review first for missed resolution targets. This standalone Excel case study compares queues and monthly performance by ticket opening month. The dataset is entirely synthetic; there are no real customers or company records.','',
'![Dashboard overview: closed-ticket SLA by queue](preview.svg)','',
'## Findings','',
'- '+t.closed+' of '+t.n+' tickets closed. '+t.met+' of those closed within target ('+pct(t.rate)+'); '+(t.n-t.closed)+' were still open.','- '+queues[low]+' ranked last ('+pct(q[low].rate)+', '+q[low].missed+' misses). Review triage and escalation there first. The data does not establish a cause.','- Overall monthly attainment went from '+pct(mo[0].rate)+' in January to '+pct(mo[5].rate)+' in June; compare monthly ticket mix before interpreting this as a process change.','',table,'',
'## Open and explore','',
'1. Open **Support SLA Dashboard.xlsx** in Excel. The Dashboard sheet has KPI formulas and a queue chart.','2. On **Tickets**, filter by queue, status, and priority. SLA target is assigned by priority with VLOOKUP; IF then labels the outcome.','3. **Queue Analysis** and **Monthly Trend** use COUNTIF(S), AVERAGEIFS, and IFERROR. Change a resolution time in a closed row and verify that its outcome and the summary update.','4. Use the CSV outputs to independently check the workbook. Run node build.js from this folder if you want to regenerate the original synthetic data, workbook and outputs. No npm dependencies.','',
'## Definitions and caveats','',
'- One row per ticket. Resolution hours are elapsed hours, not working hours. Urgent: 8h; High: 16h; Normal: 32h. Exactly on target counts as met.','- SLA attainment = closed in target / all closed tickets. Open tickets were intentionally excluded; a real operational dashboard should separately track open age and overdue risk.','- The monthly cohort uses the month the ticket opened, not the month it closed. The simulator deliberately varies the queue timing and the latest-month open share.','- Workbook example ranges cover the supplied 600 rows; extend ranges or convert to structured table references to append new records.','',
'## Practice before listing it','',
'Rerun the totals, explain why open tickets are excluded, then add a new cut (for example, a queue-by-priority breakdown or an open-ticket aging view). Describe only the work you personally completed.',''].join('\n'));
out('DATA-DICTIONARY.md','# Data dictionary\n\n| Column | Meaning |\n|---|---|\n| Ticket_ID | Synthetic unique identifier |\n| Opened_Date | Date opened, ISO YYYY-MM-DD |\n| Queue | Billing, Delivery, Accounts, or Technical |\n| Status | Closed or Open |\n| Priority | Urgent, High, or Normal |\n| Resolution_Hours | Elapsed resolution hours; blank for open tickets |\n\nSource: deterministic generated data in build.js (fixed seed), no external or personal data.\n');
console.log(JSON.stringify({t,q,mo,parts:count,formulaCount:1205+70}));
