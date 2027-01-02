// Recalculate the exact C# formula strings in memory with a separate spreadsheet
// engine, then compare all relevant outputs to raw-record integer-cent totals.
// Only the distributed fixture may be opened. Never accepts a user workbook.
import {readFileSync} from 'node:fs'
import {spawnSync} from 'node:child_process'
import {createHash} from 'node:crypto'
import {fileURLToPath} from 'node:url'
import {createRequire} from 'node:module'
import assert from 'node:assert/strict'
const require=createRequire(import.meta.url)
const {HyperFormula}=require('hyperformula'), XLSX=require('xlsx')
const fixture=readFileSync(new URL('../../examples/CBT_Live_Raw.xlsx',import.meta.url))
assert.equal(createHash('sha256').update(fixture).digest('hex'),'7ab8d22cfa9c8117005cd7da9e43ea27ed5944212d1ddf4a8ba80bd8fea7df24')
const raw=XLSX.utils.sheet_to_json(XLSX.read(fixture,{type:'buffer'}).Sheets.Raw,{header:1,raw:true})
assert.equal(raw.length,145)
const cmd=spawnSync('dotnet',['run','--project',fileURLToPath(new URL('FormulaDump.csproj',import.meta.url)),'-c','Release'],{encoding:'utf8'})
if(cmd.status!==0)throw Error(cmd.stdout+cmd.stderr)
const plan=JSON.parse(cmd.stdout.trim().split(/\r?\n/).at(-1))
const count=cells=>Object.values(cells).filter(c=>c.startsWith('=')).length
assert.equal(count(plan.Board),72);assert.equal(count(plan.Calc),131)
function dense(cells){
  const data=[]
  for(const [k,v] of Object.entries(cells)){
    const {c,r}=XLSX.utils.decode_cell(k)
    while(data.length<=r)data.push([])
    data[r][c]=v
  }
  return data
}
const sheet={...plan.Board,...Object.fromEntries(plan.Controls.map(c=>[c.Cell,c.Initial]))}
const start=performance.now()
const engine=HyperFormula.buildFromSheets({'Raw':structuredClone(raw),'直播看板':dense(sheet),'联动计算':dense(plan.Calc)},
  {licenseKey:'gpl-v3',useWildcards:true,matchWholeCell:true,maxRows:6000})
const pos=(sheet,coord)=>{const {c,r}=XLSX.utils.decode_cell(coord);return {sheet,col:c,row:r}}
const cell=(a,s=1)=>engine.getCellValue(pos(s,a))
const update=(s,a,value)=>engine.setCellContents(pos(s,a),[[value]])
const [sites,cats,weeks,,metrics]=plan.Controls.map(x=>x.Items)
let runs=0,checks=0,empty=0
function eq(actual,expected,note){
  checks++
  const ok=typeof expected==='number'?typeof actual==='number'&&Math.abs(actual-expected)<1e-6:actual===expected
  if(!ok)throw Error('Case '+runs+' / '+note+' / expected '+expected+' got '+JSON.stringify(actual))
}
const sum=(items,col)=>items.reduce((v,row)=>v+Math.round(row[col]*100),0)/100
function aggregate(items){
  let pay=sum(items,10),refund=sum(items,11),net=pay-refund,orders=sum(items,9)
  return {pay,refund,net,orders,n:items.length,rate:pay===0?0:refund/pay}
}
function test(site,cat,w,b,metric,threshold){
  runs++
  engine.batch(()=>[site,cat,w,b,metric,threshold].forEach((v,i)=>update(1,plan.Controls[i].Cell,v)))
  const subset=raw.slice(1).filter(row=>(site==='全站'||row[4]===site)&&(cat==='全部'||row[5]===cat))
  const group=(week)=>subset.filter(row=>row[2]===week)
  for(const [n,week] of weeks.entries()){
    const a=aggregate(group(week))
    if(!a.n)empty++
    const values=[a.pay,a.refund,a.net,a.rate,a.orders,a.n,
      [a.net,a.pay,a.refund,a.rate,a.orders][metrics.indexOf(metric)],!a.n?'无场次':a.rate>threshold?'预警':'正常']
    values.forEach((v,j)=>{let address='BCDEFGHI'[j]+(2+n);eq(cell(address,2),v,'联动计算!'+address)})
  }
  let obs=group(w),base=group(b),now=aggregate(obs),prior=aggregate(base)
  for(const [k,col] of Object.entries({pay:'A',net:'E',rate:'I',orders:'M'})){
    eq(cell(col+6),now[k],col+6);eq(cell(col+7),prior[k],col+7)
    eq(cell(col+8),(now[k]-prior[k])*(k==='rate'?100:1),col+8)
  }
  let sellers=Array.from({length:6},(_,i)=>'S0'+(i+1)).map(id=>{
    const a=aggregate(obs.filter(row=>row[3]===id)),b=aggregate(base.filter(row=>row[3]===id))
    return [id,a.net,b.net,a.net-b.net,a.pay,a.rate,!a.pay?'—':a.rate>threshold?'预警':'正常']
  }).sort((a,b)=>Math.round(b[1]*100)-Math.round(a[1]*100))
  sellers.forEach((row,i)=>row.forEach((v,j)=>eq(cell('ABCDEFG'[j]+(26+i)),v,'seller '+i+' / '+j)))
  eq(cell('M9'),sellers.filter(r=>r[6]==='预警').length,'seller flags')
  eq(cell('I9'),!now.n?'无场次':now.rate>threshold?'预警':'正常','alert')
  sites.slice(1).forEach((x,i)=>cats.slice(1).forEach((y,j)=>{
    eq(cell('IJK'[j]+(26+i)),aggregate(obs.filter(r=>r[4]===x&&r[5]===y)).net,'matrix')
  }))
  for(let r=26;r<=29;r++)eq(cell('N'+r),0,'balance '+r)
  eq(cell('I31'),now.net,'matrix total')
  if(runs===65){
    eq(cell('M6'),26,'UK watch orders');eq(cell('H10',2),26,'selected chart metric')
    eq(cell('E6'),2111.11,'UK watch net');eq(Math.round(cell('I6')*10000),7390,'UK watch refund')
  }
}
for(const site of sites) for(const category of cats)
 for(const [w,b,m,t] of [['W09','W08',0,0.1],['W01','W01',1,0],['W12','W04',2,0.25],['W03','W11',3,1]])
  test(site,category,w,b,metrics[m],t)
test('UK','腕表','W09','W08','支付单量',0.1)
const pristine=structuredClone(raw)
for (const [a,change] of [['K101',11.97],['L103',-120],['J102',5],['L102',-2.25]]){
  const {r,c}=XLSX.utils.decode_cell(a)
  raw[r][c]+=change
  update(0,a,raw[r][c])
  test('全站','全部','W09','W08','净成交额',0.1)
}
raw.splice(0,raw.length,...structuredClone(pristine))
engine.setCellContents(pos(0,'A1'),raw)
test('全站','全部','W09','W08','净成交额',0.1)
assert.equal(runs,70)
eq(cell('E6'),22748.31,'restored');eq(cell('E8'),-5227.55,'delta');eq(cell('H10',2),22748.31,'chart net')
// Additional v0.6.1 acceptance scenarios from desktop observations. These are
// independent checks of formula cells. They do not simulate Excel's chart cache.
for(const [site,category,metric,orders,trend,net] of [
  ['全站','全部','净成交额',161,22748.31,22748.31],
  ['UK','全部','净成交额',54,6594.24,6594.24],
  ['UK','腕表','净成交额',26,2111.11,2111.11],
  ['UK','腕表','支付单量',26,26,2111.11],
  ['全站','全部','支付单量',161,161,22748.31],
  ['全站','全部','净成交额',161,22748.31,22748.31]
]){
  test(site,category,'W09','W08',metric,0.1)
  eq(cell('M6'),orders,'orders');eq(cell('H10',2),trend,'trend');eq(cell('E6'),net,'net')
}
for (const t of [0,1,0.1])test('全站','全部','W09','W08','退款金额率',t)
for(const [address,net] of [['L103',26360.53],['L102',28727.08]]){
  const {r,c}=XLSX.utils.decode_cell(address)
  raw[r][c]=0
  update(0,address,0)
  test('全站','全部','W09','W08','净成交额',0.1)
  eq(cell('E6'),net,'refund removal')
}
eq(cell('I9'),'正常','alert cleared')
raw.splice(0,raw.length,...structuredClone(pristine))
engine.setCellContents(pos(0,'A1'),raw)
test('全站','全部','W09','W08','净成交额',0.1)
eq(cell('E6'),22748.31,'restored after refunds')
eq(cell('I9'),'预警','alert restored')
assert.equal(runs,82)
console.log(JSON.stringify({engine:'HyperFormula 3.1.0',formulaSource:'bridge-win/Core/DashboardPlan.cs',runs,checks,empty,
 dashboard:count(plan.Board),helper:count(plan.Calc),elapsedMs:Math.round(performance.now()-start),
 w09Net:cell('E6'),w09RefundRate:cell('I6'),delta:cell('E8'),ukWatchOrders:26,desktopExcel:false},null,2))
engine.destroy()
