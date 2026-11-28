import { homedir } from 'node:os'
import { join } from 'node:path'
import { defineTool } from '@deepseek-ai/dsh-tools'
import { writableRoots } from '@deepseek-ai/dsh-sandbox'
import { Editor } from './editor.js'
import { rangeRefs } from './refs.js'
import { ownerGate } from './owner.js'

export const name = 'dsh-office'
const API = '/api/office'
const headers = { 'Content-Type':'application/json; charset=utf-8', 'Cache-Control':'private, no-store', 'X-Content-Type-Options':'nosniff' }
const json = (status, value) => new Response(JSON.stringify(value),{status,headers})
const messageFor = error => ({ EACCES:'没有读写这个文件或保存目录的权限', EPERM:'没有读写这个文件或保存目录的权限', ENOSPC:'磁盘空间不足，本次保存未完成', ENOENT:'文件或目录已不存在，请重新打开' }[error.code] || error.message || String(error))
const failure = error => json(error.status || ({ FS_NOT_FOUND:404, FS_PERMISSION_DENIED:403, FS_SANDBOX_DENIED:403 }[error.code]) || 400,{ok:false,error:messageFor(error),code:error.code || 'office-error'})

export function createOfficeTool(editor,canAccess=()=>false) {
  return defineTool({
    name:'office_sheet',
    description:'在右侧 Office 表格中读取或修改 .xlsx。先 read 获取 version，或 selection 读取用户当前选区，再 edit 指定单元格；edits 的 value 可以是数字、文本或以 = 开头的公式字符串。常用公式立即重算并保存，未知公式保留缓存且明确提示。所有修改支持 undo/redo，与用户共享历史。不要用其他脚本覆盖或重新生成原 xlsx。style 可改粗体、斜体、字体/底色、对齐和数字格式。操作前向用户说明影响；用户已授权的连续编辑直接继续。',
    parameters:{
      op:{type:'string',required:true,enum:['read','selection','edit','undo','redo'],description:'操作类型。'},
      path:{type:'string',description:'xlsx 绝对路径；selection 可省略，使用当前选区。'},
      sheet:{type:'string',description:'工作表名称，省略用首张可见表。'},
      range:{type:'string',description:'读取区域，例如 A1:H30；read 默认 A1:Z100。'},
      version:{type:'string',description:'read/selection 返回的 version；修改时必须提供，避免覆盖其他编辑。'},
      edits:{type:'array',description:'edit 所需修改，每项 ref 和 value 或 style。',items:{type:'object',additionalProperties:false,properties:{
        ref:{type:'string',description:'单元格地址，例如 D4。'},
        value:{type:'string',description:'数字或文本或公式；空字符串清空；前置单引号强制文本。'},
        style:{type:'object',additionalProperties:false,properties:{bold:{type:'boolean'},italic:{type:'boolean'},color:{type:'string',description:'#RRGGBB'},fill:{type:'string',description:'#RRGGBB'},align:{type:'string',enum:['left','center','right','general']},format:{type:'string',description:'例如 General、0.00、0.00%、#,##0.00'}}},
      }}},
    },
    output:{schema:{type:'string'},render:(_args,value)=>[{type:'text',text:value}]},
    async execute(args,exec) {
      try {
        if(!canAccess(exec))throw Object.assign(new Error('只有本机所有者发起的对话可读取选区或编辑本机工作簿，请由所有者新发一条消息。'),{code:'OWNER_REQUIRED'})
        const signal=exec?.signal; let result
        if(args.op==='selection') result=await editor.selection(args.path,signal)
        else if(args.op==='read') { rangeRefs(args.range || 'A1:Z100',10000); result=await editor.read(args.path,{sheet:args.sheet,range:args.range || 'A1:Z100',signal}) }
        else {
          if(!args.version) throw Object.assign(new Error('请先 read 或 selection 获取 version，再修改或撤销。'),{code:'version-required'})
          result=await editor.command(args.path,{op:args.op,sheet:args.sheet,edits:args.edits,expectedVersion:args.version,signal,session:exec?.agent?.session,origin:'agent'})
          // Keep tool results bounded; the full grid is already synchronized in the UI.
          result={path:result.path,name:result.name,version:result.version,operation:result.operation,changeCount:result.changes.length,changes:result.changes.slice(0,100),changesTruncated:result.changes.length>100,canUndo:result.canUndo,canRedo:result.canRedo,warningCount:result.warningCount,warnings:result.warnings}
        }
        if (result.cells) {
          const cells = {}; let size = 0; const entries = Object.entries(result.cells)
          for (const [ref, cell] of entries) {
            const item = { value:cell.value, input:cell.input, display:cell.display, ...(cell.issue ? { issue:cell.issue } : {}) }
            const cost = JSON.stringify(item).length
            if (size + cost > 180000) break
            cells[ref] = item; size += cost
          }
          result = { path:result.path, name:result.name, sheets:result.sheets, version:result.version, selection:result.selection, cells, cellCount:entries.length, truncated:Object.keys(cells).length<entries.length, canUndo:result.canUndo, canRedo:result.canRedo, warningCount:result.warningCount, warnings:result.warnings }
          if (result.truncated) result.notice = '结果超过大小上限，请缩小 range 读取剩余单元格后再编辑。'
        }
        return JSON.stringify({ok:true,...result})
      } catch(error) { return JSON.stringify({ok:false,error:messageFor(error),code:error.code || 'office-error'}) }
    },
  })
}

export function apply(ctx) {
  const canAccess=ownerGate(ctx)
  ctx.inject(['fs','sandboxPolicy'],scope=>{
    const editor=new Editor({fs:scope.fs,policy:scope.sandboxPolicy,writableRoots,historyDir:join(process.env.DSH_HOME || join(homedir(),'.dsh'),'dsh-office','history')})
    scope.inject(['connection'],connected=>{
      const route=(suffix,method,fetch)=>connected.effect(()=>connected.connection.fetch.register({path:API+'/'+suffix,methods:[method],requestBody:'buffered',fetch}),`office:${suffix}`)
      route('sheet','GET',async request=>{const q=new URL(request.url).searchParams;try{return json(200,{ok:true,value:await editor.read(q.get('path'),{sheet:q.get('sheet'),knownVersion:q.get('version'),signal:request.signal})})}catch(error){return failure(error)}})
      route('command','POST',async request=>{
        try {
          if(!request.headers.get('content-type')?.includes('application/json')) throw new Error('只接受 JSON 请求')
          const bodyText=await request.text(); if(bodyText.length>2*1024*1024) throw new Error('一次修改超过 2 MB，请分批编辑')
          const body=JSON.parse(bodyText); let value
          if(body.op==='select') value=await editor.select(body.path,{sheet:body.sheet,range:body.range,signal:request.signal})
          else {
            if(!body.version) throw new Error('缺少文件版本，请重新打开后编辑')
            value=await editor.command(body.path,{op:body.op,sheet:body.sheet,edits:body.edits,expectedVersion:body.version,signal:request.signal})
          }
          return json(200,{ok:true,value})
        }catch(error){return failure(error)}
      })
    })
    scope.inject(['tools'],tools=>tools.effect(()=>tools.tools.register(createOfficeTool(editor,canAccess)),'office:tool'))
  })
}
