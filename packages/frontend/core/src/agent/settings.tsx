import {MODEL_API_OPERATIONS,resolveModelEndpoint,type ModelApiType} from '@mydoc/agent-contracts';
import {useAgentLauncherVisibility} from './launcher';
import {useEffect,useState} from 'react';
import {agentRequest,getAgentMode,type AgentStatus,type AgentConnection} from './client';
import './styles.css';
export function AgentSettings({onBusyChange}:{onBusyChange:(busy:boolean)=>void}){
 const icon=useAgentLauncherVisibility();
 const [editing,setEditing]=useState<AgentConnection>(),[name,setName]=useState('模型服务'),[extraModels,setExtraModels]=useState(''),[enabled,setEnabled]=useState(true),[defaultValue,setDefaultValue]=useState(''),[deleting,setDeleting]=useState('');
 const [apiType,setApiType]=useState<ModelApiType>('openai-chat-completions');
 const endpointHint='https://…/v1'+MODEL_API_OPERATIONS[apiType];
 const [status,setStatus]=useState<AgentStatus>(),[endpoint,setEndpoint]=useState(''),[model,setModel]=useState(''),[key,setKey]=useState(''),[error,setError]=useState(''),[loadError,setLoadError]=useState(''),[notice,setNotice]=useState(''),[busy,setBusy]=useState(false),[retry,setRetry]=useState(0);
 let requestEndpoint='',endpointError='';
 if(endpoint.trim()){
  try{requestEndpoint=resolveModelEndpoint(endpoint,apiType);}
  catch(e){endpointError=(e as Error).message;}
 }
 const needsKey=!!editing?.hasKey&&!!requestEndpoint&&new URL(editing.endpoint).origin!==new URL(requestEndpoint).origin;
 const clearFeedback=()=>{setError('');setNotice('');};
 const edit=(connection?:AgentConnection)=>{setEditing(connection);setName(connection?.name??'模型服务');setApiType(connection?.apiType??'openai-chat-completions');setEndpoint(connection?.endpoint??'');setModel(connection?.model??'');setExtraModels(connection?.models.filter(m=>m!==connection.model).join('\n')??'');setEnabled(connection?.enabled??true);setKey('');clearFeedback();setDeleting('');};
 const adopt=(value:AgentStatus)=>{setStatus(value);const selected=value.models?.defaultModel;setDefaultValue(selected?JSON.stringify([selected.connectionId,selected.model]):'');};
 const mutate=async(body:unknown,message:string)=>{
  if(busy||!status)return;
  setBusy(true);clearFeedback();
  try{
   const saved=await agentRequest<{model:AgentStatus['model']|null;models:AgentStatus['models']}>('/model',body);
   const value={...status,enabled:!!saved.model,model:saved.model??undefined,models:saved.models};
   adopt(value);setNotice(message);window.dispatchEvent(new Event('mydoc-agent-model-changed'));return value;
  }catch(e){setError((e as Error).message);}
  finally{setBusy(false);}
 };
 useEffect(()=>{
  let alive=true;const controller=new AbortController();setLoadError('');
  void agentRequest<AgentStatus>('/status',undefined,controller.signal).then(value=>{
   if(!alive)return;
   adopt(value);
   edit(value.models?.connections.find(item=>item.id===value.models?.defaultModel?.connectionId));
  }).catch(e=>{if(alive)setLoadError(e.message);});
  return()=>{alive=false;controller.abort();};
 },[retry]);
 useEffect(()=>{onBusyChange(busy||icon.saving);return()=>onBusyChange(false);},[busy,icon.saving,onBusyChange]);
 return <section className="agent-preferences"><h2>Agent 设置</h2><p className="organization-help">{getAgentMode()==='local'?(window.mydocDesktop?'本机应用':'本地账号'):'服务器账号'}的模型连接独立管理，登录身份不会与另一种账号混用。</p>
 <div className="agent-icon-preference"><div><h3>悬浮入口</h3><p>隐藏图标后，仍可通过搜索与命令打开 Agent 助手。</p></div><label><input type="checkbox" checked={icon.visible} disabled={busy||icon.saving} onChange={event=>void icon.save(event.target.checked)}/>显示悬浮图标</label></div>
 {icon.error&&<p className="form-error" role="alert">{icon.error}</p>}
 {loadError&&<p className="form-error" role="alert">{loadError}<button type="button" onClick={()=>setRetry(n=>n+1)}>重新读取</button></p>}
 {error&&<p className="form-error" role="alert">{error}</p>}
 {!status&&!loadError&&<p role="status">正在读取模型连接…</p>}
 {status&&<><div className="agent-config-status"><strong>模型连接</strong><span>{!status.enabled?'尚未配置':status.model?.keyAvailable===false?'密钥不可用':'已配置'}</span></div><p className="organization-help">{status.disclosure??'提问内容将发送到配置的模型地址。'}</p>
 {status.userConfig&&!status.managed?<><section className="agent-connections" aria-label="模型服务管理">
 <label className="agent-default-label">默认模型<select aria-label="默认模型" disabled={busy} value={defaultValue} onChange={event=>setDefaultValue(event.target.value)}><option value="">请选择默认模型</option>{status.models?.connections.filter(item=>item.enabled).flatMap(item=>item.models.map(id=><option key={JSON.stringify([item.id,id])} value={JSON.stringify([item.id,id])}>{item.name} / {id}</option>))}</select></label>
 <button disabled={busy||!defaultValue||defaultValue===JSON.stringify([status.models?.defaultModel?.connectionId,status.models?.defaultModel?.model])} onClick={()=>{const [connectionId,model]=JSON.parse(defaultValue);void mutate({action:'setDefault',connectionId,model},'默认模型已更新');}}>保存默认模型</button>
 <div className="agent-connection-heading"><h3>模型服务</h3><button disabled={busy} onClick={()=>edit()}>添加服务连接</button></div>
 {!status.models?.connections.length&&<p className="organization-help">添加模型服务后，可在这里管理多个连接。</p>}
 {status.models?.connections.map(connection=><div className="agent-connection-row" key={connection.id}><div><strong>{connection.name}</strong><small>{connection.endpoint} · {connection.models.length} 个模型 · {connection.enabled?'已启用':'已停用'}{status.models?.defaultModel?.connectionId===connection.id?' · 默认':''}{!connection.keyAvailable?' · 密钥不可用':''}</small></div><div><button disabled={busy} onClick={()=>edit(connection)}>编辑 {connection.name}</button><button disabled={busy||status.models?.defaultModel?.connectionId===connection.id} onClick={()=>setDeleting(connection.id)}>删除 {connection.name}</button></div>{deleting===connection.id&&<div role="alert">删除此连接及其密钥？<button disabled={busy} onClick={()=>{void mutate({action:'deleteConnection',id:connection.id},'连接已删除').then(value=>{if(value){if(editing?.id===connection.id)edit();setDeleting('');setNotice('连接已删除');}});}}>确认删除</button><button disabled={busy} onClick={()=>setDeleting('')}>取消</button></div>}</div>)}
 </section><form className="agent-model-form" onChange={clearFeedback} onSubmit={event=>{event.preventDefault();if(!requestEndpoint||needsKey&&!key)return;const models=[...new Set([model.trim(),...extraModels.split(/[\n,，]/).map(m=>m.trim()).filter(Boolean)])];if(editing&&status.models?.defaultModel&&editing.id===status.models.defaultModel.connectionId&&(!enabled||!models.includes(status.models.defaultModel.model))){setError('请先选择其他默认模型，再停用连接或移除当前默认模型。');return;}void mutate({action:'saveConnection',connection:{id:editing?.id,name,enabled,models,apiType,endpoint:endpoint.trim(),model:model.trim(),apiKey:key.trim()||undefined,keepKey:!!editing&&!needsKey&&!key.trim(),maxOutputTokens:editing?.maxOutputTokens??2048,contextWindow:editing?.contextWindow??32000,supportsTools:editing?.supportsTools??false,includeUsage:editing?.includeUsage??false}},'模型连接已保存').then(value=>{if(value){const connection=value.models?.connections.find(item=>editing?item.id===editing.id:!status.models?.connections.some(old=>old.id===item.id));if(connection){edit(connection);setNotice('模型连接已保存');}}});}}>
 <h3>{editing?'编辑服务连接':'添加服务连接'}</h3><label>连接名称<input aria-label="连接名称" required maxLength={100} disabled={busy} value={name} onChange={event=>setName(event.target.value)}/></label>
 <label className="agent-connection-enabled"><input type="checkbox" disabled={busy} checked={enabled} onChange={event=>setEnabled(event.target.checked)}/>启用此连接</label>
 <label>API 类型<select aria-label="API 类型" aria-describedby="agent-api-type-help" disabled={busy} value={apiType} onChange={event=>{setApiType(event.target.value as ModelApiType);setNotice('');}}><option value="openai-chat-completions">OpenAI Chat Completions（兼容接口）</option><option value="openai-responses">OpenAI Responses</option><option value="anthropic-messages">Anthropic Messages</option></select><small id="agent-api-type-help">选择服务商支持的协议。</small></label>
 <label>接口地址<input aria-label="接口地址" aria-describedby="agent-endpoint-help" aria-invalid={!!endpointError} type="url" required disabled={busy} value={endpoint} onChange={e=>setEndpoint(e.target.value)} placeholder={endpointHint}/><small id="agent-endpoint-help" className={endpointError?'agent-endpoint-error':undefined}>{endpointError||'支持服务根地址、版本地址或完整接口地址。'}</small></label>
 <label>模型名称<input required disabled={busy} value={model} onChange={e=>setModel(e.target.value)}/></label>
 <label>其他模型<textarea aria-label="其他模型" disabled={busy} value={extraModels} onChange={event=>setExtraModels(event.target.value)} placeholder="每行一个模型 ID，也可用逗号分隔"/><small>同一服务连接内的模型共用地址、协议和密钥。</small></label>
 <label>API 密钥<input type="password" autoComplete="new-password" disabled={busy||!status.secureStorage} required={needsKey} value={key} onChange={e=>setKey(e.target.value)} placeholder={needsKey?'地址来源已变更，请为新地址输入密钥':editing?.hasKey?'留空保留已保存密钥':'无密钥的本地服务可留空'}/><small>{status.secureStorage?(status.secretStorageLabel??'密钥保存在本机系统加密存储中。'):'系统加密不可用，不能保存密钥；无密钥的本地服务仍可配置。'}</small></label>
 <button className="primary" disabled={busy||!!endpointError||needsKey&&!key.trim()}>{busy?'正在保存…':'保存模型连接'}</button></form></>:<div className="agent-managed-note"><h3>由服务器管理员管理</h3><p>当前连接由管理员配置。如需更换模型或密钥，请联系管理员。</p></div>}</>}
 {notice&&<p role="status" className="form-notice">{notice}</p>}
 </section>;
}
