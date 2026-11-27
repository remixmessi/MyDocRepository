import {it,expect,vi,afterEach} from 'vitest';
import {createServer,request} from 'node:http';
import {mkdtempSync,rmSync} from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {CloudServer} from '../packages/frontend/apps/web/server/cloud';

const DAY=86400000;
afterEach(()=>vi.restoreAllMocks());
async function fixture(){
 const dir=mkdtempSync(join(tmpdir(),'mydoc-session-')),path=join(dir,'cloud.sqlite');
 let cloud=new CloudServer(path);
 const server=createServer((req,res)=>void cloud.handler(req,res));
 await new Promise<void>(resolve=>server.listen(0,'127.0.0.1',resolve));
 const root='http://127.0.0.1:'+(server.address() as {port:number}).port;
 const call=(route:string,method='GET',value?:unknown,cookie?:string)=>fetch(root+route,{method,headers:{...(cookie?{Cookie:cookie}:{}),...(value?{'Content-Type':'application/json'}:{})},body:value?JSON.stringify(value):undefined});
 const register=async(remember?:boolean)=>{
  const response=await call('/register','POST',{email:crypto.randomUUID()+'@example.com',name:'会话测试',password:'session-password-123',...(remember===undefined?{}:{remember})});
  expect(response.status).toBe(200);
  const header=response.headers.get('set-cookie')!,cookie=header.split(';')[0],user=(await response.json()).user;
  const row=cloud.database.db.prepare('SELECT id,created,expires FROM cloud_sessions WHERE user=?').get(user.id) as {id:string;created:number;expires:number};
  return {cookie,header,user,row};
 };
 return {path,call,register,root,get cloud(){return cloud;},restart(){cloud.close();cloud=new CloudServer(path);},async close(){server.closeAllConnections();await new Promise<void>(resolve=>server.close(()=>resolve()));cloud.close();rmSync(dir,{recursive:true,force:true});}};
}

it('默认保持登录 30 天，普通会话 7 天，选项经服务重启保留',async()=>{
 const f=await fixture();try{
  const remembered=await f.register(),ordinary=await f.register(false);
  expect(remembered.header).toContain('Max-Age=2592000');expect(remembered.row.expires-remembered.row.created).toBe(30*DAY);
  expect(ordinary.header).toContain('Max-Age=604800');expect(ordinary.row.expires-ordinary.row.created).toBe(7*DAY);
  expect((await f.call('/login','POST',{email:ordinary.user.email,password:'session-password-123',remember:'yes'})).status).toBe(400);
  f.restart();
  expect(f.cloud.database.db.prepare('SELECT remember FROM cloud_session_options WHERE session=?').get(ordinary.row.id)).toEqual({remember:0});
  for(const session of [remembered,ordinary])expect((await(await f.call('/session','GET',undefined,session.cookie)).json()).user.id).toBe(session.user.id);
 }finally{await f.close();}
});

it('保持登录在半程后续期，Cookie 与数据库同步；普通 API 同样触发且不频繁写入',async()=>{
 const f=await fixture();try{
  const a=await f.register(true),near=Date.now()+DAY;
  expect((await f.call('/session','GET',undefined,a.cookie)).headers.get('set-cookie')).toBeNull();
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(near,a.row.id);
  const before=Date.now(),response=await f.call('/session','GET',undefined,a.cookie),value=await response.json();
  expect(response.headers.get('set-cookie')).toContain('Max-Age=2592000');
  expect(value.user.expiresAt).toBeGreaterThanOrEqual(before+30*DAY);
  expect(f.cloud.database.db.prepare('SELECT expires FROM cloud_sessions WHERE id=?').get(a.row.id)).toEqual({expires:value.user.expiresAt});
  expect((await f.call('/workspaces','GET',undefined,a.cookie)).headers.get('set-cookie')).toBeNull();
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(near,a.row.id);
  expect((await f.call('/workspaces','GET',undefined,a.cookie)).headers.get('set-cookie')).toContain('Max-Age=2592000');
 }finally{await f.close();}
});

it('旧有效会话可升级续期，已过期或注销的会话不会被续活',async()=>{
 const f=await fixture();try{
  const a=await f.register();
  f.cloud.database.db.prepare('DELETE FROM cloud_session_options WHERE session=?').run(a.row.id);
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(Date.now()+DAY,a.row.id);
  expect((await f.call('/session','GET',undefined,a.cookie)).headers.get('set-cookie')).toContain('Max-Age=2592000');
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(Date.now()-1,a.row.id);
  const expired=await f.call('/session','GET',undefined,a.cookie);
  expect((await expired.json()).user).toBeNull();expect(expired.headers.get('set-cookie')).toBeNull();
  expect((await f.call('/workspaces','GET',undefined,a.cookie)).status).toBe(401);
  const b=await f.register();expect((await f.call('/logout','POST',{},b.cookie)).status).toBe(200);
  expect(f.cloud.database.db.prepare('SELECT 1 FROM cloud_session_options WHERE session=?').get(b.row.id)).toBeUndefined();
  expect((await(await f.call('/session','GET',undefined,b.cookie)).json()).user).toBeNull();
 }finally{await f.close();}
});

it('未选择保持登录不续期，改密后的 Cookie 保持原会话到期时间及策略',async()=>{
 const f=await fixture();try{
  const a=await f.register(false),expires=Date.now()+DAY;
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(expires,a.row.id);
  const session=await f.call('/session','GET',undefined,a.cookie);
  expect(session.headers.get('set-cookie')).toBeNull();expect((await session.json()).user.expiresAt).toBe(expires);
  const changed=await f.call('/password','POST',{current:'session-password-123',password:'next-session-password'},a.cookie);
  expect(changed.status).toBe(200);
  const header=changed.headers.get('set-cookie')!,age=Number(/Max-Age=(\d+)/.exec(header)![1]);
  expect(age).toBeLessThanOrEqual(86400);expect(age).toBeGreaterThan(86390);
  const restored=await f.call('/session','GET',undefined,header.split(';')[0]);
  expect((await restored.json()).user.expiresAt).toBe(expires);expect(restored.headers.get('set-cookie')).toBeNull();
  expect(f.cloud.database.db.prepare('SELECT remember FROM cloud_session_options WHERE session=?').get(a.row.id)).toEqual({remember:0});
 }finally{await f.close();}
});

it('会话续期同步延长已有 SSE 连接，超过原到期时间仍能接收心跳',async()=>{
 let heartbeat:(()=>void)|undefined;
 const interval=globalThis.setInterval;
 vi.spyOn(globalThis,'setInterval').mockImplementation(((callback:()=>void,delay?:number)=>{if(delay===15000)heartbeat=callback;return interval(callback,delay);}) as typeof setInterval);
 const f=await fixture(),abort=new AbortController();
 try{
  const a=await f.register(),space=await(await f.call('/workspaces','POST',{name:'实时会话'},a.cookie)).json();
  const response=await fetch(f.root+'/events?workspace='+space.id+'&id=*',{headers:{Cookie:a.cookie},signal:abort.signal}),reader=response.body!.getReader();
  expect(new TextDecoder().decode((await reader.read()).value)).toContain('connected');
  const now=Date.now();vi.spyOn(Date,'now').mockReturnValue(now+16*DAY);
  const renewed=await f.call('/session','GET',undefined,a.cookie);expect(renewed.headers.get('set-cookie')).toContain('Max-Age=2592000');
  vi.spyOn(Date,'now').mockReturnValue(now+31*DAY);
  heartbeat!();
  const next=await reader.read();expect(next.done).toBe(false);expect(new TextDecoder().decode(next.value)).toContain('heartbeat');
  await reader.cancel();
 }finally{abort.abort();vi.restoreAllMocks();await f.close();}
});
it('延迟的续期响应不会覆盖改密后轮换的新 Cookie',async()=>{
 const f=await fixture();try{
  const a=await f.register(true),oldExpires=Date.now()+DAY;
  f.cloud.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(oldExpires,a.row.id);
  const delayed=request(new URL('/profile',f.root),{method:'PATCH',headers:{Cookie:a.cookie,'Content-Type':'application/json','Content-Length':String(Buffer.byteLength('{"name":"delayed"}'))}});
  const result=new Promise<{status:number;cookie:string|null}>(resolve=>delayed.once('response',response=>{
   const header=response.headers['set-cookie'];response.resume();response.once('end',()=>resolve({status:response.statusCode??0,cookie:Array.isArray(header)?header[0]??null:header??null}));
  }));
  delayed.flushHeaders();delayed.write('{"name":');
  await vi.waitFor(()=>expect((f.cloud.database.db.prepare('SELECT expires FROM cloud_sessions WHERE id=?').get(a.row.id) as {expires:number}).expires).toBeGreaterThan(oldExpires));
  const changed=await f.call('/password','POST',{current:'session-password-123',password:'next-session-password'},a.cookie);
  expect(changed.status).toBe(200);const newCookie=changed.headers.get('set-cookie')!.split(';')[0];
  delayed.end('"delayed"}');const late=await result;
  expect(late.status).toBe(200);expect(late.cookie).toBeNull();
  expect((await(await f.call('/session','GET',undefined,newCookie)).json()).user.id).toBe(a.user.id);
 }finally{await f.close();}
});

it('另一服务实例续期后 SSE 依据数据库期限保持连接，实际过期后关闭',async()=>{
 const heartbeats:Array<()=>void>=[],interval=globalThis.setInterval;
 vi.spyOn(globalThis,'setInterval').mockImplementation(((callback:()=>void,delay?:number)=>{if(delay===15000)heartbeats.push(callback);return interval(callback,delay);}) as typeof setInterval);
 const f=await fixture(),peer=new CloudServer(f.path),peerServer=createServer((req,res)=>void peer.handler(req,res));
 await new Promise<void>(resolve=>peerServer.listen(0,'127.0.0.1',resolve));
 const peerRoot='http://127.0.0.1:'+(peerServer.address() as {port:number}).port,abort=new AbortController();
 const peerCall=(route:string,cookie:string)=>fetch(peerRoot+route,{headers:{Cookie:cookie}});
 try{
  const a=await f.register(),space=await(await f.call('/workspaces','POST',{name:'跨实例实时会话'},a.cookie)).json();
  const response=await fetch(f.root+'/events?workspace='+space.id+'&id=*',{headers:{Cookie:a.cookie},signal:abort.signal}),reader=response.body!.getReader();
  expect(new TextDecoder().decode((await reader.read()).value)).toContain('connected');
  const now=Date.now(),clock=vi.spyOn(Date,'now').mockReturnValue(now+16*DAY);
  const renewed=await peerCall('/session',a.cookie);expect(renewed.headers.get('set-cookie')).toContain('Max-Age=2592000');
  clock.mockReturnValue(now+31*DAY);heartbeats[0]();
  const next=await reader.read();expect(next.done).toBe(false);expect(new TextDecoder().decode(next.value)).toContain('heartbeat');
  peer.database.db.prepare('UPDATE cloud_sessions SET expires=? WHERE id=?').run(Date.now()-1,a.row.id);
  heartbeats[0]();expect((await reader.read()).done).toBe(true);
 }finally{
  abort.abort();vi.restoreAllMocks();peerServer.closeAllConnections();await new Promise<void>(resolve=>peerServer.close(()=>resolve()));peer.close();await f.close();
 }
});
