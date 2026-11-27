import 'fake-indexeddb/auto';
import {it,expect,vi,afterEach} from 'vitest';
import {Y} from '@mydoc/crdt';
import type {DocumentStorage} from '@mydoc/nbstore';
import {WorkspaceRegistry} from '../packages/frontend/core/src/workspaces';
import {configureCloudServer} from '../packages/common/nbstore/src/cloud';

const SERVER='https://team.example',space={id:'team',name:'团队空间',createdAt:1,role:'member'};
afterEach(()=>{vi.unstubAllGlobals();configureCloudServer('');});
async function fixture(){
 configureCloudServer(SERVER);
 const rows=new Map<string,Uint8Array>(),doc=new Y.Doc();
 doc.getMap('workspaces').set('local',{id:'local',name:'本地',createdAt:0});
 doc.getMap('workspaces').set('team',{...space,cloud:true,userId:'original'});
 doc.getMap('preferences').set('active','team');doc.getMap('preferences').set('cloud-registry-server',SERVER);
 rows.set('registry:local',Y.encodeStateAsUpdate(doc));doc.destroy();
 const storage:DocumentStorage={async load(id){return rows.get(id)??null;},async append(id,update){const old=rows.get(id);rows.set(id,old?Y.mergeUpdates([old,update]):update);},async remove(id){rows.delete(id);},close(){}};
 let user:{id:string}|null=null,spaces=[space],offline=false;
 vi.stubGlobal('fetch',vi.fn(async(input:string)=>{
  if(offline)throw new Error('offline');
  return new Response(JSON.stringify(input.endsWith('/session')?{user}:spaces),{headers:{'Content-Type':'application/json'}});
 }));
 let registry=new WorkspaceRegistry(storage);await registry.open();
 return {get registry(){return registry;},login(id='original',allowed=true){user={id};spaces=allowed?[space]:[];},offline(){offline=true;},async reopen(){await registry.destroy();registry=new WorkspaceRegistry(storage);await registry.open();},async close(){await registry.destroy();}};
}

it('过期后重启仍保留待恢复位置，同账号重新登录并校验权限后恢复上次空间',async()=>{
 const f=await fixture();try{
  await f.registry.refreshCloud();expect(f.registry.activeId).toBe('local');expect(f.registry.list().some(entry=>entry.cloud)).toBe(false);
  await f.reopen();await f.registry.refreshCloud(); // Repeated unauthenticated startup must retain the hint.
  f.login();await f.registry.refreshCloud();expect(f.registry.activeId).toBe('team');expect(f.registry.entries.get('team')?.userId).toBe('original');
 }finally{await f.close();}
});

it.each(['other-account','revoked','explicit-logout'])('%s 不自动恢复旧空间',async(reason)=>{
 const f=await fixture();try{
  await f.registry.refreshCloud({signedOut:reason==='explicit-logout'});
  f.login(reason==='other-account'?'different':'original',reason!=='revoked');
  await f.registry.refreshCloud();expect(f.registry.activeId).toBe('local');
 }finally{await f.close();}
});

it('断网失败不清除当前空间或改写为未登录状态',async()=>{
 const f=await fixture();try{
  f.offline();await expect(f.registry.refreshCloud()).rejects.toThrow('offline');
  expect(f.registry.activeId).toBe('team');expect(f.registry.entries.get('team')?.userId).toBe('original');
 }finally{await f.close();}
});
