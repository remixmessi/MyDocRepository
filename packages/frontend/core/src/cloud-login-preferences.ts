import {projectPreferences} from '../../../common/nbstore/src/sqlite';

export interface CloudLoginPreference {email:string;remember:boolean}
function preferenceKey(server:string){return 'cloud-login:'+JSON.stringify(server.trim().replace(/\/+$/,'')||globalThis.location?.origin||'current');}

/** Only non-secret login hints are stored; hosted login runs before project storage opens. */
export function readCloudLoginPreference(server:string):CloudLoginPreference{
 try{
  const key=preferenceKey(server),raw=globalThis.window?.mydocDesktop?projectPreferences.getItem(key):globalThis.localStorage?.getItem(key);
  const value=JSON.parse(raw??'null');
  if(value&&typeof value.email==='string'&&typeof value.remember==='boolean')return {email:value.email.slice(0,254),remember:value.remember};
 }catch{/* Unavailable or damaged preferences must not prevent login. */}
 return {email:'',remember:true};
}

export async function saveCloudLoginPreference(server:string,preference:CloudLoginPreference){
 const key=preferenceKey(server),value=JSON.stringify({email:preference.email.trim().toLowerCase().slice(0,254),remember:preference.remember});
 if(globalThis.window?.mydocDesktop)await projectPreferences.setItem(key,value);
 else globalThis.localStorage?.setItem(key,value);
}
