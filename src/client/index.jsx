import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { parseRef, parseRange, rangeRefs, refAt, colName, MAX_ROW, MAX_COL } from '../refs.js'
import { copyRange, pasteEdits } from './clipboard.js'
import css from './style.css'

export const inject=['slots','sidebarRightTabs']
const ID='dsh-office/sheet', API='api/office'
async function call(path,body) {
 const response=await fetch(new URL(API+'/'+path,document.baseURI),{credentials:'same-origin',cache:'no-store',...(body?{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}:{})})
 const json=await response.json();if(!json.ok)throw Object.assign(new Error(json.error||'请求失败'),{code:json.code});return json.value
}
function offsets(count,sizes,hidden,normal){const out=[0];const excluded=new Set(hidden);for(let i=1;i<=count;i++)out.push(out.at(-1)+(excluded.has(i)?0:sizes[i]||normal));return out}
function indexAt(list,n){let lo=0,hi=list.length-1;while(lo<hi){const mid=Math.floor((lo+hi)/2);if(list[mid]<n)lo=mid+1;else hi=mid}return Math.max(1,lo)}
const rangeOf=(a,b)=>{const x=parseRef(a),y=parseRef(b);return refAt(Math.min(x.row,y.row),Math.min(x.col,y.col))+':'+refAt(Math.max(x.row,y.row),Math.max(x.col,y.col))}

function SheetTab(props){
 const address=props.useTabInfo().tab.navigation.address;const meta=props.useResource(address)
 const direct=/^dsh-resource:\/\/file\/absolute\/(.*)$/u.exec(address||'')
 const path=meta.value?.absolutePath||(direct?'/'+direct[1].split('/').map(decodeURIComponent).join('/'):undefined)
 const [data,setData]=useState(null),[sheet,setSheet]=useState(undefined),[status,setStatus]=useState('正在打开…'),[error,setError]=useState('')
 const [selection,setSelection]=useState({anchor:'A1',focus:'A1'}),[edit,setEdit]=useState(null),[busy,setBusy]=useState(false),[flash,setFlash]=useState({}),[warningOpen,setWarningOpen]=useState(false)
 const [scroll,setScroll]=useState({top:0,left:0,width:800,height:500}),[jump,setJump]=useState('A1')
 const shown=useRef(null),grid=useRef(null),dragging=useRef(false),editing=useRef(null),pending=useRef(false),copied=useRef(null),polling=useRef(null),currentKey=useRef('')
 const loadKey=JSON.stringify([path,sheet]);currentKey.current=loadKey
 const range=rangeOf(selection.anchor,selection.focus),active=selection.anchor
 const accept=useCallback(next=>{shown.current=next;setData(next)},[])
 const load=useCallback(async(poll=false)=>{
  if(!path||pending.current||polling.current===loadKey)return
  polling.current=loadKey;const versionBefore=shown.current?.version
  try{
   const q=new URLSearchParams({path});if(sheet)q.set('sheet',sheet);if(poll&&shown.current&&(!sheet||shown.current.name===sheet))q.set('version',shown.current.version)
   const next=await call('sheet?'+q);if(next.unchanged||currentKey.current!==loadKey||pending.current||(poll&&shown.current?.version!==versionBefore))return
   if(poll&&shown.current&&shown.current.name===next.name){const changed={};for(const r of new Set([...Object.keys(shown.current.cells),...Object.keys(next.cells)]))if(shown.current.cells[r]?.input!==next.cells[r]?.input||shown.current.cells[r]?.value!==next.cells[r]?.value)changed[r]=true;setFlash(changed);setTimeout(()=>setFlash({}),1800);setStatus('已同步外部修改');if(editing.current)setError('文件已被外部修改。当前输入保留，保存时会检查版本。')}
   else setStatus('已同步 · 编辑后自动保存')
   accept(next);if(!editing.current)setError('')
  }catch(e){if(currentKey.current===loadKey)setError(e.message)}finally{if(polling.current===loadKey)polling.current=null}
 },[path,sheet,accept,loadKey])
 useEffect(()=>{shown.current=null;setData(null);setSelection({anchor:'A1',focus:'A1'});load()},[load])
 useEffect(()=>{const timer=setInterval(()=>{if(!document.hidden&&grid.current?.getClientRects().length)load(true)},1500);return()=>clearInterval(timer)},[load])
 useEffect(()=>{if(meta.value?.version)load(true)},[meta.value?.version,load])
 useEffect(()=>{const stop=()=>{dragging.current=false};window.addEventListener('mouseup',stop);return()=>window.removeEventListener('mouseup',stop)},[])
 useEffect(()=>{const timer=setTimeout(()=>{if(path&&data)call('command',{op:'select',path,sheet:data.name,range}).catch(()=>{})},180);return()=>clearTimeout(timer)},[path,data?.name,range])
 useEffect(()=>{const el=grid.current;if(!el)return;const ro=new ResizeObserver(()=>setScroll(s=>({...s,width:el.clientWidth,height:el.clientHeight})));ro.observe(el);return()=>ro.disconnect()},[Boolean(data)])
 useEffect(()=>{const warn=e=>{if(editing.current||pending.current){e.preventDefault();e.returnValue=''}};window.addEventListener('beforeunload',warn);return()=>window.removeEventListener('beforeunload',warn)},[])
 const save=useCallback(async(edits,op='edit',version)=>{
  if(pending.current||!shown.current)return false
  pending.current=true;setBusy(true);setError('');setStatus('正在保存…')
  try{const next=await call('command',{op,path,sheet:shown.current.name,edits,version:version||shown.current.version});accept(next);setStatus(op==='undo'?'已撤销并保存':op==='redo'?'已重做并保存':'已保存');return true}
  catch(e){setError(e.message);setStatus('保存未完成');return false}
  finally{pending.current=false;setBusy(false)}
 },[path,accept])
 function begin(ref,value,place='cell') {if(busy||data?.protected)return;const next={ref,value:value??shown.current?.cells[ref]?.input??'',original:shown.current?.cells[ref]?.input??'',version:shown.current?.version,place};editing.current=next;setEdit(next)}
 function input(value){const next={...editing.current,value};editing.current=next;setEdit(next)}
 function cancel(){editing.current=null;setEdit(null);grid.current?.focus()}
 async function finish(){const current=editing.current;if(!current)return true;editing.current=null;setEdit(null);if(current.value===current.original)return true;const ok=await save([{ref:current.ref,value:current.value}],'edit',current.version);if(!ok){editing.current=current;setEdit(current)}return ok}
 function select(ref,extend=false){if(pending.current)return;setSelection(s=>({anchor:extend?s.anchor:ref,focus:ref}));setJump(ref);grid.current?.focus()}
 function move(dr,dc,extend=false){const p=parseRef(selection.focus);const ref=refAt(Math.max(1,Math.min(MAX_ROW,p.row+dr)),Math.max(1,Math.min(MAX_COL,p.col+dc)));select(ref,extend);const a=parseRef(ref),el=grid.current;if(el&&layout){const x=layout.x[a.col-1],y=layout.y[a.row-1];if(y<el.scrollTop)el.scrollTop=y;if(y+56>el.scrollTop+el.clientHeight)el.scrollTop=y+56-el.clientHeight;if(x<el.scrollLeft)el.scrollLeft=x;if(x+(layout.x[a.col]-x)+44>el.scrollLeft+el.clientWidth)el.scrollLeft=layout.x[a.col]+44-el.clientWidth}}
 async function format(style){try{await save(rangeRefs(range).map(ref=>({ref,style})))}catch(e){setError(e.message)}}
 function editKey(e){if(e.nativeEvent.isComposing)return;e.stopPropagation();if(e.key==='Escape'){e.preventDefault();cancel()}else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();finish().then(ok=>{if(ok){move(e.key==='Enter'?(e.shiftKey?-1:1):0,e.key==='Tab'?(e.shiftKey?-1:1):0);grid.current?.focus()}})}}
 function key(e){if(editing.current)return;const mod=e.metaKey||e.ctrlKey;if(mod&&e.key.toLowerCase()==='s'){e.preventDefault();finish();return}if(mod&&e.key.toLowerCase()==='z'){e.preventDefault();save(undefined,e.shiftKey?'redo':'undo');return}if(mod&&e.key.toLowerCase()==='y'){e.preventDefault();save(undefined,'redo');return}
  const dirs={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1],Tab:[0,e.shiftKey?-1:1]};if(dirs[e.key]){e.preventDefault();move(...dirs[e.key],e.shiftKey&&e.key!=='Tab')}
  else if(e.key==='Enter'||e.key==='F2'){e.preventDefault();begin(active)}else if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();try{save(rangeRefs(range).map(ref=>({ref,value:''})))}catch(err){setError(err.message)}}else if(e.key.length===1&&!mod&&!e.altKey){e.preventDefault();begin(active,e.key)}
 }
 const layout=useMemo(()=>{if(!data)return null;const sel=parseRef(selection.focus);const rows=Math.min(MAX_ROW,Math.max(100,data.rows+30,sel.row+20)),cols=Math.min(MAX_COL,Math.max(16,data.cols+4,sel.col+2));return {rows,cols,x:offsets(cols,data.columnWidths,data.hiddenColumns,96),y:offsets(rows,data.rowHeights,data.hiddenRows,28)}},[data,selection.focus])
 useEffect(()=>{const el=grid.current;if(!el||!layout)return;const p=parseRef(selection.focus),x=layout.x[p.col-1],y=layout.y[p.row-1];if(y<el.scrollTop)el.scrollTop=y;else if(layout.y[p.row]+28>el.scrollTop+el.clientHeight)el.scrollTop=layout.y[p.row]+28-el.clientHeight;if(x<el.scrollLeft)el.scrollLeft=x;else if(layout.x[p.col]+44>el.scrollLeft+el.clientWidth)el.scrollLeft=layout.x[p.col]+44-el.clientWidth},[selection.focus,layout])
 const visible=useMemo(()=>{if(!layout)return[];const r1=Math.max(1,indexAt(layout.y,scroll.top)-3),r2=Math.min(layout.rows,indexAt(layout.y,scroll.top+scroll.height)+3),c1=Math.max(1,indexAt(layout.x,scroll.left)-2),c2=Math.min(layout.cols,indexAt(layout.x,scroll.left+scroll.width)+2);const merged=(data.merges||[]).map(parseRange);const refs=new Set();for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)if(layout.y[r]>layout.y[r-1]&&layout.x[c]>layout.x[c-1])refs.add(refAt(r,c));for(const m of merged)if(m.top<=r2&&m.bottom>=r1&&m.left<=c2&&m.right>=c1)refs.add(refAt(m.top,m.left));return [...refs].flatMap(ref=>{const p=parseRef(ref);const m=merged.find(m=>p.row>=m.top&&p.row<=m.bottom&&p.col>=m.left&&p.col<=m.right);if(m&&(p.row!==m.top||p.col!==m.left))return[];return[{ref,...p,bottom:m?.bottom||p.row,right:m?.right||p.col}]})},[layout,scroll,data?.merges])
 const bounds=parseRange(range),cell=data?.cells[active],style=data?.styles[cell?.style||0]||{}
 const selectionValues=useMemo(()=>{if(!data)return[];try{return rangeRefs(range).map(r=>data.cells[r]?.value).filter(v=>typeof v==='number')}catch{return[]}},[data,range])
 if(!path)return <div className="of-note">正在定位文件…<p>请从会话中的 .xlsx 文件链接打开表格。</p></div>
 if(!data)return <div data-office=""><div className="of-note">{error||status}{error&&<button onClick={()=>load()}>重新打开</button>}</div></div>
 return <section data-office="" aria-label="Office 表格">
  <div className="of-toolbar" role="toolbar" aria-label="表格工具">
   <button disabled={!data.canUndo||busy||!!edit} onClick={()=>save(undefined,'undo')} title="撤销 Ctrl/⌘ Z" aria-label="撤销">↶</button><button disabled={!data.canRedo||busy||!!edit} onClick={()=>save(undefined,'redo')} title="重做 Ctrl/⌘ Shift Z" aria-label="重做">↷</button><span className="of-sep"/>
   <button disabled={busy||!!edit||data.protected} aria-pressed={!!style.bold} onClick={()=>format({bold:!style.bold})} title="粗体"><b>B</b></button><button disabled={busy||!!edit||data.protected} aria-pressed={!!style.italic} onClick={()=>format({italic:!style.italic})} title="斜体"><i>I</i></button>
   <label className="of-color" title="填充颜色">底色<input type="color" aria-label="填充颜色" value={style.fill||'#ffffff'} disabled={busy||!!edit||data.protected} onChange={e=>format({fill:e.target.value})}/></label>
   <label className="of-color" title="字体颜色">字色<input type="color" aria-label="字体颜色" value={style.color||'#333333'} disabled={busy||!!edit||data.protected} onChange={e=>format({color:e.target.value})}/></label>
   <select aria-label="对齐" value={style.align||'general'} disabled={busy||!!edit||data.protected} onChange={e=>format({align:e.target.value})}><option value="general">自动对齐</option><option value="left">左对齐</option><option value="center">居中</option><option value="right">右对齐</option></select>
   <select aria-label="数字格式" value={['General','0','0.00','0%','0.00%','#,##0.00'].includes(style.format)?style.format:'custom'} disabled={busy||!!edit||data.protected} onChange={e=>format({format:e.target.value})}><option value="General">常规</option><option value="0">整数</option><option value="0.00">两位小数</option><option value="0%">百分比</option><option value="0.00%">百分比 .00</option><option value="#,##0.00">千分位</option><option value="custom" disabled>原格式</option></select>
   <button className="of-save" disabled={busy} onMouseDown={e=>e.preventDefault()} onClick={()=>finish().then(ok=>{if(ok)setStatus('已保存')})}>保存</button>
  </div>
  <div className="of-formula"><input className="of-address" aria-label="跳转单元格或范围" value={jump} onChange={e=>setJump(e.target.value)} onKeyDown={e=>{if(e.key==='Enter'){try{const r=parseRange(jump);setSelection({anchor:refAt(r.top,r.left),focus:refAt(r.bottom,r.right)});grid.current.scrollTop=layout.y[r.top-1]||0;grid.current.scrollLeft=layout.x[r.left-1]||0;grid.current.focus()}catch(err){setError(err.message)}}}}/><span className="of-fx">ƒx</span><input aria-label="公式与单元格内容" value={edit?.ref===active?edit.value:cell?.input||''} disabled={busy||data.protected} onFocus={()=>{if(!editing.current)begin(active,undefined,'bar')}} onChange={e=>input(e.target.value)} onBlur={()=>{if(editing.current?.place==='bar')finish()}} onKeyDown={editKey}/></div>
  {error&&<div className="of-error" role="alert">{error}<button onMouseDown={e=>e.preventDefault()} onClick={()=>{cancel();setError('');load()}}>放弃输入并刷新</button></div>}
  {data.protected&&<div className="of-warning">工作表受保护，当前只读。</div>}
  {data.warningCount>0&&<div className="of-warning"><button onClick={()=>setWarningOpen(!warningOpen)}>{data.warningCount} 处公式暂不能计算 · 保留原缓存 {warningOpen?'▴':'▾'}</button>{warningOpen&&<p>{data.warnings.map(w=>w.ref+'：'+w.message).join('；')}。请在 Excel / WPS 重算确认。</p>}</div>}
  <div className="of-grid" tabIndex={0} ref={grid} role="grid" aria-label={data.name} aria-rowcount={layout.rows} aria-colcount={layout.cols} onKeyDown={key} onScroll={e=>setScroll({top:e.currentTarget.scrollTop,left:e.currentTarget.scrollLeft,width:e.currentTarget.clientWidth,height:e.currentTarget.clientHeight})}
   onCopy={e=>{if(editing.current)return;try{copied.current=copyRange(data.cells,range);e.clipboardData.setData('text/plain',copied.current.text);e.preventDefault();setStatus('已复制 '+range)}catch(err){setError(err.message)}}}
   onPaste={e=>{if(editing.current)return;e.preventDefault();try{save(pasteEdits(e.clipboardData.getData('text/plain'),active,copied.current))}catch(err){setError(err.message)}}}>
   <div className="of-canvas" style={{width:layout.x.at(-1)+44,height:layout.y.at(-1)+28}}>
    {visible.map(p=>{const v=data.cells[p.ref],s=data.styles[v?.style||0]||{};const selected=p.row>=bounds.top&&p.row<=bounds.bottom&&p.col>=bounds.left&&p.col<=bounds.right;const isEditing=edit?.place==='cell'&&edit.ref===p.ref;const border=Object.fromEntries(Object.entries(s.borders||{}).map(([side,color])=>['border'+side[0].toUpperCase()+side.slice(1),`1px solid ${color}`]));return <div key={p.ref} role="gridcell" aria-selected={selected} aria-label={p.ref} aria-rowindex={p.row} aria-colindex={p.col} data-ref={p.ref} data-active={p.ref===active} data-selected={selected} data-flash={!!flash[p.ref]} data-issue={!!v?.issue} title={v?.issue?.message||v?.input} className="of-cell" style={{left:44+layout.x[p.col-1],top:28+layout.y[p.row-1],width:layout.x[Math.min(p.right,layout.cols)]-layout.x[p.col-1],height:layout.y[Math.min(p.bottom,layout.rows)]-layout.y[p.row-1],fontWeight:s.bold?700:400,fontStyle:s.italic?'italic':'normal',fontSize:Math.min(28,s.fontSize||11)*4/3,color:s.colorAuto&&!s.fill?'var(--dsw-alias-label-primary,#222)':s.color,backgroundColor:s.fill,textAlign:s.align==='general'||!s.align?(typeof v?.value==='number'?'right':'left'):s.align,whiteSpace:s.wrap?'normal':'nowrap',...border}}
      onMouseDown={e=>{if(isEditing)return;e.preventDefault();if(editing.current){finish().then(ok=>{if(ok)select(p.ref,e.shiftKey)});return}dragging.current=true;select(p.ref,e.shiftKey)}} onMouseEnter={()=>{if(dragging.current&&!editing.current)setSelection(s=>({...s,focus:p.ref}))}} onDoubleClick={()=>begin(p.ref)}>
      {isEditing?<input autoFocus aria-label={'编辑 '+p.ref} value={edit.value} onChange={e=>input(e.target.value)} onBlur={()=>{if(editing.current?.place==='cell')finish()}} onKeyDown={editKey}/>:v?.display||''}
     </div>})}
    {[...new Set(visible.map(p=>p.row))].map(r=><div key={'r'+r} className="of-rowhead" style={{left:scroll.left,top:28+layout.y[r-1],height:layout.y[r]-layout.y[r-1]}}>{r}</div>)}
    <div className="of-colheads" style={{top:scroll.top,width:layout.x.at(-1)+44}}>{[...new Set(visible.map(p=>p.col))].map(c=><div key={c} style={{left:44+layout.x[c-1],width:layout.x[c]-layout.x[c-1]}}>{colName(c)}</div>)}<span style={{left:scroll.left}}>▦</span></div>
   </div>
  </div>
  <div className="of-sheets" role="tablist" aria-label="工作表">{data.sheets.map(s=><button role="tab" key={s} disabled={busy||!!edit} aria-selected={s===data.name} onClick={()=>setSheet(s)}>{s}</button>)}</div>
  <footer className="of-status" aria-live="polite"><span data-busy={busy}>{error?'保存需要处理':status}</span><span>{selectionValues.length>1?`${selectionValues.length} 个数字 · 合计 ${Number(selectionValues.reduce((a,b)=>a+b,0).toPrecision(12))}`:range.replace(/:([^:]+)$/u,(m,x)=>x===active?'':m)}</span></footer>
 </section>
}

export function apply(ctx){
 ctx.effect(()=>{const style=document.createElement('style');style.textContent=css;document.head.appendChild(style);return()=>style.remove()},'office:styles')
 ctx.effect(()=>ctx.sidebarRightTabs.register({id:ID,kind:'office-sheet',patterns:['*.xlsx'],priority:'extension',canOpen:a=>String(a).startsWith('dsh-resource://file/'),title:a=>decodeURIComponent(String(a).split('/').pop()||'表格'),keepMounted:true}),'office:tab')
 ctx.effect(()=>ctx.slots.inject('sidebar.right.pane.tab',()=>ctx.slots.register({name:'sidebar.right.pane.tab',key:ID},SheetTab)),'office:pane')
}
