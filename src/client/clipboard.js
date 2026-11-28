import { parseRange, parseRef, rangeRefs, refAt, shiftFormula, MAX_COL, MAX_ROW } from '../refs.js'

// TSV with spreadsheet-style quoted fields, including tabs/newlines inside text.
export function parseTSV(text) {
  const rows=[[]]; let field=''; let quoted=false; let start=true
  for(let i=0;i<text.length;i++) {
    const c=text[i]
    if(quoted) {if(c==='"' && text[i+1]==='"'){field+='"';i++}else if(c==='"')quoted=false;else field+=c;continue}
    if(c==='"' && start){quoted=true;start=false;continue}
    if(c==='\t'){rows.at(-1).push(field);field='';start=true;continue}
    if(c==='\n'||c==='\r'){if(c==='\r'&&text[i+1]==='\n')i++;rows.at(-1).push(field);rows.push([]);field='';start=true;continue}
    field+=c;start=false
  }
  rows.at(-1).push(field)
  if(rows.length>1 && rows.at(-1).length===1 && rows.at(-1)[0]==='') rows.pop()
  return rows
}
export function copyRange(cells,range) {
  const r=parseRange(range); rangeRefs(r)
  const quote=v=>/[\t\n\r"]/u.test(v)?'"'+v.replaceAll('"','""')+'"':v
  const matrix=[]
  for(let row=r.top;row<=r.bottom;row++){const line=[];for(let col=r.left;col<=r.right;col++) line.push(cells[refAt(row,col)]?.input || '');matrix.push(line)}
  return {text:matrix.map(row=>row.map(quote).join('\t')).join('\n'),range,matrix}
}
export function pasteEdits(text,at,copied) {
  const start=parseRef(at); const rows=parseTSV(text); const width=Math.max(...rows.map(r=>r.length)); if(rows.length*width>10000)throw new Error('一次粘贴最多 10000 个单元格')
  if(start.row+rows.length-1>MAX_ROW||start.col+width-1>MAX_COL)throw new Error('粘贴内容超出工作表边界')
  const source=copied?.text===text?parseRange(copied.range):null; const edits=[]
  rows.forEach((row,r)=>{for(let c=0;c<width;c++){let value=row[c]??'';if(source && value.startsWith('='))value=shiftFormula(value,start.row-source.top,start.col-source.left); edits.push({ref:refAt(start.row+r,start.col+c),value})}})
  return edits
}
