import {useFloatingAgent} from './floating';
import {memo,useEffect,useLayoutEffect,useRef,useState} from 'react';
import {MessageSquare,Plus,X,Settings,ArrowUp,Square,Trash2} from 'lucide-react';
import {agentRequest,subscribe,AgentRequestError,getAgentIdentity,getAgentMode,type AgentStatus,type EventRow} from './client';
import MarkdownIt from 'markdown-it';
import {SEED_TOOL_MARKER,UNAVAILABLE_WORKSPACE_TOOLS} from '@mydoc/agent-contracts';
import './styles.css';
interface Session {id:string;title:string}
interface Entry {run:string;user:string;answer:string;delta:string;status:string;error:string}
const labels:Record<string,string>={queued:'等待执行',preparing:'准备中',streaming:'正在回答',executing_tools:'正在处理',completed:'已完成',cancelled:'已停止',interrupted:'已中断',failed:'失败',budget_exhausted:'已达运行上限',cancelling:'正在停止',finalizing:'正在保存'};
const markdown=MarkdownIt({html:false,linkify:false,breaks:true});
markdown.renderer.rules.image=(tokens,index)=>markdown.utils.escapeHtml(tokens[index].content);
markdown.renderer.rules.link_open=(tokens,index,options,_env,renderer)=>{
 const token=tokens[index];
 const href=String(token.attrGet('href')??'');
 if(!/^https?:\/\//i.test(href))token.attrSet('href','#');
 token.attrSet('target','_blank');
 token.attrSet('rel','noopener noreferrer');
 return renderer.renderToken(tokens,index,options);
};
const AgentAnswer=memo(function AgentAnswer({entry}:{entry:Entry}){
 const raw=entry.answer+entry.delta;
 const marker=raw.indexOf(SEED_TOOL_MARKER);
 const hasToolMarkup=marker!==-1;
 const text=hasToolMarkup?raw.slice(0,marker).trimEnd():raw;
 const status=hasToolMarkup&&entry.status==='completed'?'failed':entry.status;
 const error=entry.error||(hasToolMarkup?UNAVAILABLE_WORKSPACE_TOOLS:'');
 return <div className="agent-answer">
  <small>Agent · {labels[status]??'准备中'}</small>
  {text?<div className="agent-markdown" dangerouslySetInnerHTML={{__html:markdown.render(text)}}/>:
   <p>{['cancelled','interrupted'].includes(status)?'本次回答已停止。':status==='failed'?'未能完成回答。':'等待回答…'}</p>}
  {error&&<p className="agent-error">{error}</p>}
 </div>;
});
export function AgentPanel({onClose,onOpenSettings}:{onClose:()=>void;onOpenSettings:()=>void}){
 const floating=useFloatingAgent();
 const [status,setStatus]=useState<AgentStatus>();const [sessions,setSessions]=useState<Session[]>([]),[selected,setSelected]=useState(''),[entries,setEntries]=useState<Entry[]>([]),[prompt,setPrompt]=useState(''),[error,setError]=useState(''),[busy,setBusy]=useState(false),[connection,setConnection]=useState('连接中'),[retry,setRetry]=useState(0);
 const cursor=useRef(0),seen=useRef(new Set<number>()),epoch=useRef(0),pending=useRef<{session:string;prompt:string;key:string}>(),root=floating.element;
 const transcript=useRef<HTMLDivElement>(null),follow=useRef(true);
 const mounted=useRef(true),loadSequence=useRef(0);
 const account=useRef(getAgentIdentity());
 const load=async()=>{const sequence=++loadSequence.current;const [info,list]=await Promise.all([agentRequest<AgentStatus>('/status'),agentRequest<Session[]>('/sessions')]);if(!mounted.current||sequence!==loadSequence.current)return list;setStatus(info);setSessions(list);return list;};
 useEffect(()=>{const reload=()=>{void load().catch(e=>{if(mounted.current)setError(e.message);});};window.addEventListener('mydoc-agent-model-changed',reload);return()=>window.removeEventListener('mydoc-agent-model-changed',reload);},[]);
 useEffect(()=>{const old=document.activeElement as HTMLElement|null;root.current?.querySelector<HTMLButtonElement>('button')?.focus();return()=>{requestAnimationFrame(()=>{(old?.isConnected?old:document.querySelector<HTMLButtonElement>('.agent-launcher'))?.focus();});};},[]);
 useEffect(()=>{mounted.current=true;let alive=true;void load().catch(e=>{if(alive)setError(e.message);});const timer=setInterval(()=>{if(account.current!==getAgentIdentity()){epoch.current++;setEntries([]);setSessions([]);onClose();}},250);return()=>{alive=false;mounted.current=false;epoch.current++;clearInterval(timer);};},[]);
 useEffect(()=>{
  if(!selected)return;const token=++epoch.current,controller=new AbortController();let reconnect:ReturnType<typeof setTimeout>;
  cursor.current=0;seen.current.clear();follow.current=true;setEntries([]);
  const accept=(row:EventRow)=>{if(token!==epoch.current||controller.signal.aborted||seen.current.has(row.cursor))return;seen.current.add(row.cursor);cursor.current=Math.max(cursor.current,row.cursor);const event=JSON.parse(row.payload);setEntries(previous=>{const copy=[...previous];const index=copy.findIndex(item=>item.run===event.runId);let entry=index<0?undefined:{...copy[index]};if(entry)copy[index]=entry;if(!entry){entry={run:event.runId,user:'',answer:'',delta:'',status:'',error:''};copy.push(entry);}const p=event.payload;if(p.type==='status')entry.status=p.status;if(p.type==='text')entry.delta+=p.text;if(p.type==='error')entry.error=p.message;if(p.type==='message'){if(p.message.role==='user')entry.user=p.message.text;if(p.message.role==='assistant'){entry.answer+=p.message.text;entry.delta='';}}return copy;});};
  const connect=async()=>{if(controller.signal.aborted)return;setConnection('连接中');try{setConnection(window.mydocDesktop?'定时更新':'实时连接');await subscribe(selected,cursor.current,accept,controller.signal);}catch(error){if(!controller.signal.aborted){if(error instanceof AgentRequestError&&[401,409].includes(error.status)){setEntries([]);setConnection('需要重新登录或载入');setError(error.message);return;}setConnection('断线重连中');reconnect=setTimeout(()=>void connect(),2000);}}};void connect();return()=>{controller.abort();clearTimeout(reconnect);};
 },[selected,retry]);
 useLayoutEffect(()=>{if(follow.current&&transcript.current)transcript.current.scrollTop=transcript.current.scrollHeight;},[entries]);
 const active=entries.find(item=>item.status&&!['completed','cancelled','failed','interrupted','budget_exhausted'].includes(item.status));
 async function action(work:()=>Promise<void>){setBusy(true);setError('');try{await work();}catch(e){if(mounted.current)setError(e instanceof Error?e.message:'操作失败');}finally{if(mounted.current)setBusy(false);}}
 const send=()=>{if(busy||!status?.enabled||status.model?.keyAvailable===false)return;void action(async()=>{const text=prompt.trim();if(!text)return;follow.current=true;let session=selected;if(!session){const created=await agentRequest<{id:string}>('/sessions',{title:text.slice(0,40)});if(!mounted.current)return;session=created.id;setSessions(list=>[{id:session,title:text.slice(0,40)},...list]);setSelected(session);}if(!pending.current||pending.current.session!==session||pending.current.prompt!==text)pending.current={session,prompt:text,key:crypto.randomUUID()};const run=await agentRequest<{runId:string;status:string}>('/runs',{session,prompt:text,requestKey:pending.current.key});if(mounted.current)setEntries(list=>list.some(item=>item.run===run.runId)?list:[...list,{run:run.runId,user:text,answer:'',delta:'',status:run.status,error:''}]);pending.current=undefined;if(mounted.current)setPrompt('');});};
 return <aside id="mydoc-agent-window" className="agent-panel" style={floating.style} ref={root} aria-label="MyDoc Agent" onKeyDown={event=>{if(event.key==='Escape')onClose();}}>
  <header className="agent-heading"><div className="agent-drag-handle" tabIndex={0} role="group" aria-label="移动 Agent 窗口，使用方向键" {...floating.handle}><MessageSquare size={17}/><strong>MyDoc Agent</strong></div><div className="agent-window-actions"><button aria-label="打开 Agent 设置" onClick={onOpenSettings}><Settings size={17}/></button><button aria-label="关闭 Agent" onClick={onClose}><X size={18}/></button></div></header>
  <div className="agent-toolbar"><select disabled={busy} aria-label="Agent 会话" value={selected} onChange={e=>setSelected(e.target.value)}><option value="">新对话</option>{sessions.map(s=><option key={s.id} value={s.id}>{s.title}</option>)}</select><button aria-label="新建对话" disabled={busy} onClick={()=>{setSelected('');setEntries([]);setPrompt('');}}><Plus size={17}/></button>{selected&&<button aria-label="删除当前会话" disabled={busy||!!active} onClick={()=>{if(confirm('删除此对话及其记录？'))void action(async()=>{await agentRequest('/sessions/delete',{id:selected});setSelected('');setEntries([]);await load();});}}><Trash2 size={16}/></button>}</div>
  <div className="agent-scope">{getAgentMode()==='local'?(window.mydocDesktop?'本机问答':'本地账号问答'):'服务器账号问答'}<span>{selected?connection:'不自动读取文档'}</span></div>
  {error&&<div className="agent-error" role="alert">{error}<button onClick={()=>{setRetry(n=>n+1);void action(async()=>{await load();});}}>重试连接</button></div>}

  <div ref={transcript} className="agent-transcript" tabIndex={0} aria-label="对话记录" onScroll={e=>{const el=e.currentTarget;follow.current=el.scrollHeight-el.scrollTop-el.clientHeight<80;}}>{!entries.length&&<div className="agent-empty"><MessageSquare size={26}/><h2>从一个问题开始</h2><p>整理思路、解释概念，或粘贴一段文字讨论。</p><p>当前仅发送你输入的内容，不会自动读取当前文档。提问会发送到配置的模型服务。</p>{status&&!status.enabled&&<button onClick={onOpenSettings}>前往 Agent 设置</button>}</div>}{entries.map(entry=><section className="agent-turn" key={entry.run}>{entry.user&&<div className="agent-question"><small>你</small><p>{entry.user}</p></div>}<AgentAnswer entry={entry}/></section>)}</div>
  <form className="agent-composer" onSubmit={e=>{e.preventDefault();send();}}><label htmlFor="agent-prompt">发送给 Agent</label><textarea id="agent-prompt" rows={3} maxLength={20000} value={prompt} onChange={e=>setPrompt(e.target.value)} placeholder="输入你的问题…" onKeyDown={e=>{if(e.key==='Enter'&&(e.ctrlKey||e.metaKey)&&!e.nativeEvent.isComposing){e.preventDefault();send();}}}/><div><span>{status?status.model?.keyAvailable===false?'密钥不可用，请重新配置':status.enabled?'Ctrl / ⌘ + Enter 发送':'模型尚未配置':'正在检查连接…'}</span>{active?<button type="button" disabled={busy} onClick={()=>void action(async()=>{await agentRequest('/cancel',{id:active.run});const run=await agentRequest<{status:string}>('/runs?id='+encodeURIComponent(active.run));if(mounted.current)setEntries(list=>list.map(item=>item.run===active.run?{...item,status:run.status}:item));})}><Square size={14}/>停止</button>:<button className="primary" aria-label="发送问题" disabled={busy||!status?.enabled||status.model?.keyAvailable===false||!prompt.trim()}><ArrowUp size={16}/>{busy?'提交中':'发送'}</button>}</div></form>
 </aside>;
}
