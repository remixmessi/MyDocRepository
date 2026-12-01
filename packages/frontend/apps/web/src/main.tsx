import './crypto-polyfill';
import React from 'react';
import { createRoot } from 'react-dom/client';
import { App,initializeTheme,CloudLogin } from '@mydoc/frontend-core';
import {initializeProjectStorage,projectPreferences} from '@mydoc/nbstore';
import {configureCloudServer} from '../../../../common/nbstore/src/cloud';
function explicitlySavedServer(value:string){try{const selected=new URL(value.trim());const entries=JSON.parse(projectPreferences.getItem('cloud-servers')??'[]');return Array.isArray(entries)&&entries.some((entry:unknown)=>{if(!entry||typeof entry!=='object'||typeof (entry as {url?:unknown}).url!=='string')return false;try{const candidate=new URL((entry as {url:string}).url.trim());return candidate.origin+candidate.pathname.replace(/\/+$/,'')===selected.origin+selected.pathname.replace(/\/+$/,'');}catch{return false;}});}catch{return false;}}
async function start(){let hosted=false;try{const response=await fetch('/api/hosting');if(response.ok)hosted=(await response.json()).hosted===true;}catch{}if(hosted){const response=await fetch('/api/cloud/session');const session=await response.json();if(!session.user){createRoot(document.getElementById('root')!).render(<main className="hosting-login"><h1>MyDoc 工作空间</h1><CloudLogin onLogin={()=>location.reload()}/></main>);return;}}await initializeProjectStorage();initializeTheme();
{const saved=projectPreferences.getItem('cloud-server-url');if(saved&&explicitlySavedServer(saved)){try{configureCloudServer(saved);}catch{/* Invalid saved addresses must not prevent opening local documents. */}}}
createRoot(document.getElementById('root')!).render(<React.StrictMode><App hosted={hosted}/></React.StrictMode>);}
void start().catch(error=>{const root=document.getElementById('root')!;root.setAttribute('role','alert');root.textContent='项目数据库启动失败：'+(error instanceof Error?error.message:String(error))+'。请确认存储服务已启动后重试。';const retry=document.createElement('button');retry.textContent='重新打开';retry.onclick=()=>location.reload();root.appendChild(retry);});
