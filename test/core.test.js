import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { Workbook } from '../src/workbook.js'
import { safeReadZip, writeZip } from '../src/archive.js'
import { parseFormula, evaluateFormula, FormulaError, UnsupportedFormula } from '../src/formulas.js'
import { shiftFormula } from '../src/refs.js'
import { child, children, make, putText } from '../src/xml.js'
import { formatValue } from '../src/styles.js'

const fixture = await readFile(new URL('./fixtures/scores.xlsx', import.meta.url))
const evaluate = (formula, cells = {}) => evaluateFormula(parseFormula(formula), { cell: (sheet, ref) => { const v = cells[(sheet ? sheet + '!' : '') + ref] ?? null; if (v instanceof Error) throw v; return v }, name: () => { throw new UnsupportedFormula('unknown') } })

test('formula precedence, literals, percent, absolute refs and cross-sheet names', () => {
  for (const [f, n] of [['1+2*3',7],['2^3^2',64],['-2^2',4],['50%*200',100],['"("&")"','()'],['IF(FALSE,1/0,42)',42],['ROUND(-1.25,1)',-1.3],['ROUNDUP(0.0000000000001,0)',1]]) assert.equal(evaluate(f),n,f)
  assert.equal(evaluate("'一班 成绩'!$A$1+A2", {'一班 成绩!A1':90,A2:8}),98)
  assert.equal(shiftFormula('SUM($A1:B$2)+"A1"+\'班级\'!C3',2,1),'SUM($A3:C$2)+"A1"+\'班级\'!D5')
  assert.equal(shiftFormula('grade.A1+LOG10(A1)',1,1),'grade.A1+LOG10(B2)')
})
test('aggregate and conditions follow cell types and propagate real errors', () => {
  const cells={A1:5,A2:'7',A3:true,A4:null,A5:new FormulaError('#DIV/0!'),B1:'良好',B2:'优秀',B3:'优秀',C1:70,C2:98,C3:95}
  assert.equal(evaluate('SUM(A1:A4,"7",TRUE)',cells),13)
  assert.equal(evaluate('COUNT(A1:A5)',cells),1)
  assert.equal(evaluate('COUNTA(A1:A5)',cells),4)
  assert.equal(evaluate('COUNTA(A5)',cells),1)
  assert.equal(evaluate('COUNTIF(B1:B3,"优*")',cells),2)
  assert.equal(evaluate('COUNTIF(A1:A4,">=1")',cells),1)
  assert.equal(evaluate('SUMIF(B1:B3,"优秀",C1:C3)',cells),193)
  assert.equal(evaluate('RANK(95,C1:C3)',cells),2)
  assert.equal(evaluate('IFERROR(A5,0)',cells),0)
  assert.throws(()=>evaluate('SUM(A1:A5)',cells),e=>e.code==='#DIV/0!')
  assert.throws(()=>evaluate('RANK(5,A1:A5)',cells),e=>e.code==='#DIV/0!')
  assert.throws(()=>evaluate('IFERROR(VLOOKUP(A1,B1:C2,2),0)',cells),e=>e.unsupported)
})
test('workbook recalculates score totals and caches while preserving untouched members', () => {
  const wb = new Workbook(fixture); const sheet = wb.read().name
  assert.equal(wb.read().cells.F3.value,259)
  wb.apply(sheet,[{ref:'D4',value:85},{ref:'G3',value:'=RANK(F3,$F$3:$F$7)'},{ref:'H3',value:'=IF(F3>=250,"优秀","继续努力")'}])
  const out=wb.toBuffer(); const again=new Workbook(out)
  assert.equal(again.read().cells.F4.value,252)
  assert.equal(again.read().cells.G3.value,2)
  assert.equal(again.read().cells.H3.value,'优秀')
  assert.match(again.parts.get(again.sheet().part).data.toString(),/<c r="F4"[^>]*><f>SUM\(C4:E4\)<\/f><v>252<\/v>/)
  const before=new Map(safeReadZip(fixture).map(p=>[p.name,p]))
  for(const p of safeReadZip(out)) if(!wb.dirty.has(p.name)) { assert.deepEqual(p.data,before.get(p.name).data,p.name); assert.deepEqual(p.raw,before.get(p.name).raw,p.name) }
})
test('styles preserve base format; unknown formula cache and chart parts survive edits', () => {
  const wb=new Workbook(fixture); const s=wb.sheet(); const el=s.cells.get('F3'); child(el,'f').textContent='UNSUPPORTED(C3:E3)'; child(el,'v').textContent='259'; wb.dirty.add(s.part)
  const mixed=new Workbook(wb.toBuffer()); mixed.apply(undefined,[{ref:'D4',value:85},{ref:'C3',style:{bold:true,fill:'#FFF4CC',format:'0.00'}}])
  const again=new Workbook(mixed.toBuffer()); const model=again.read()
  assert.equal(model.cells.F3.value,259); assert.equal(model.cells.F3.issue.unsupported,true)
  assert.equal(model.cells.C3.display,'88.00'); assert.equal(model.styles[model.cells.C3.style].bold,true)
  assert.equal(model.styles[model.cells.C3.style].fill,'#fff4cc')
  for(const p of safeReadZip(fixture).filter(p=>p.name.includes('chart'))) assert.deepEqual(again.parts.get(p.name).raw,p.raw)
})
test('shared formula follower editing detaches its group without moving absolute references', () => {
  const wb=new Workbook(fixture); const s=wb.sheet(); const master=child(s.cells.get('F3'),'f'); master.setAttribute('t','shared'); master.setAttribute('si','0'); master.setAttribute('ref','F3:F4')
  const follower=child(s.cells.get('F4'),'f'); follower.textContent=''; follower.setAttribute('t','shared'); follower.setAttribute('si','0'); wb.dirty.add(s.part)
  const shared=new Workbook(wb.toBuffer()); assert.equal(shared.read().cells.F4.formula,'SUM(C4:E4)')
  shared.apply(undefined,[{ref:'F4',value:123}]); const again=new Workbook(shared.toBuffer()); assert.equal(again.read().cells.F3.value,259); assert.equal(again.read().cells.F4.value,123)
  assert.equal(child(again.sheet().cells.get('F3'),'f').hasAttribute('t'),false)
})
test('invalid edits fail; cycle and unsupported dependencies are honest; array/merge protection', () => {
  const wb=new Workbook(fixture)
  assert.throws(()=>wb.apply(undefined,[{ref:'A1',value:'=SUM('}]),e=>e.code==='bad-formula')
  assert.throws(()=>wb.apply(undefined,[{ref:'B1',value:'merged follower'}]),e=>e.code==='merged-cell')
  wb.apply(undefined,[{ref:'H3',value:'=H4+1'},{ref:'H4',value:'=H3+1'},{ref:'I3',value:'=FILTER(C3:C7,C3:C7>90)'},{ref:'I4',value:'=I3+1'}])
  const model=wb.read(); assert.equal(model.cells.H3.issue.code,'#CYCLE!'); assert.equal(model.cells.I4.issue.unsupported,true)
  const arr=new Workbook(fixture); const s=arr.sheet(); child(s.cells.get('F3'),'f').setAttribute('t','array'); child(s.cells.get('F3'),'f').setAttribute('ref','F3:F4'); arr.dirty.add(s.part)
  assert.throws(()=>new Workbook(arr.toBuffer()).apply(undefined,[{ref:'F4',value:1}]),e=>e.code==='array-formula')
})
test('zip input rejects malformed archive, duplicate members and oversized declared expansion', () => {
  assert.throws(()=>new Workbook(Buffer.from('bad')))
  assert.throws(()=>safeReadZip(writeZip([{name:'a',data:Buffer.from('x')},{name:'a',data:Buffer.from('y')}])) )
  const bad=Buffer.from(fixture); const at=bad.indexOf(Buffer.from([0x50,0x4b,0x01,0x02])); bad.writeUInt32LE(128*1024*1024,at+24)
  assert.throws(()=>safeReadZip(bad))
})
test('names, booleans, leading-zero identifiers and cell extension order survive editing',()=>{
 const wb=new Workbook(fixture),doc=wb.doc('xl/workbook.xml'),root=doc.documentElement
 let names=child(root,'definedNames');if(!names){names=make(doc,'definedNames');root.insertBefore(names,child(root,'calcPr')||null)}
 names.appendChild(putText(make(doc,'definedName',{name:'数学成绩'}),"'成绩'!$D$3:$D$7"));wb.dirty.add('xl/workbook.xml')
 const s=wb.sheet(),cell=s.cells.get('D4');const ext=make(cell.ownerDocument,'extLst');ext.appendChild(make(cell.ownerDocument,'ext',{uri:'test-extension'}));cell.appendChild(ext);wb.dirty.add(s.part)
 const named=new Workbook(wb.toBuffer());named.apply(undefined,[{ref:'D4',value:'=80+5'},{ref:'H3',value:'=SUM(数学成绩)'},{ref:'H4',value:'TRUE'},{ref:'H5',value:'00123'},{ref:'H6',value:"'=1+1"}])
 const again=new Workbook(named.toBuffer()),m=again.read();assert.equal(m.cells.H3.value,[3,4,5,6,7].reduce((sum,r)=>sum+m.cells['D'+r].value,0));assert.equal(m.cells.H4.value,true);assert.equal(m.cells.H5.value,'00123');assert.equal(m.cells.H6.value,'=1+1')
 assert.deepEqual(children(again.sheet().cells.get('D4')).map(c=>c.localName),['f','v','extLst'])
})
test('number displays respect epochs, leap-bug compatibility, percent and scientific formats',()=>{
 assert.equal(formatValue(1,'mm-dd-yy'),'1900-01-01');assert.equal(formatValue(60,'mm-dd-yy'),'1900-02-29');assert.equal(formatValue(0,'mm-dd-yy',true),'1904-01-01')
 assert.equal(formatValue(.875,'0.00%'),'87.50%');assert.equal(formatValue(12345,'0.00E+00'),'1.23E+4')
})
