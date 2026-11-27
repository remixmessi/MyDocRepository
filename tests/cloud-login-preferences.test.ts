import {it,expect,vi,afterEach} from 'vitest';
import {projectPreferences} from '../packages/common/nbstore/src/sqlite';
import {readCloudLoginPreference,saveCloudLoginPreference} from '../packages/frontend/core/src/cloud-login-preferences';

afterEach(()=>{vi.restoreAllMocks();vi.unstubAllGlobals();projectPreferences.values={};});

it('网页登录前可按服务器记住邮箱及选项，存储不含密码',async()=>{
 const values=new Map<string,string>();
 vi.stubGlobal('window',{});vi.stubGlobal('localStorage',{getItem:(key:string)=>values.get(key)??null,setItem:(key:string,value:string)=>values.set(key,value)});
 expect(readCloudLoginPreference('https://first.example')).toEqual({email:'',remember:true});
 await saveCloudLoginPreference('https://first.example/',{email:' FIRST@example.com ',remember:false});
 await saveCloudLoginPreference('https://second.example',{email:'second@example.com',remember:true});
 expect(readCloudLoginPreference('https://first.example')).toEqual({email:'first@example.com',remember:false});
 expect(readCloudLoginPreference('https://second.example')).toEqual({email:'second@example.com',remember:true});
 for(const value of values.values())expect(Object.keys(JSON.parse(value)).sort()).toEqual(['email','remember']);
});

it('桌面登录偏好使用项目存储，重载后不依赖随机端口的 localStorage',async()=>{
 vi.stubGlobal('window',{mydocDesktop:{}});
 vi.stubGlobal('localStorage',{getItem:()=>{throw new Error('must not read localStorage');},setItem:()=>{throw new Error('must not write localStorage');}});
 vi.spyOn(projectPreferences,'setItem').mockImplementation(async(key,value)=>{projectPreferences.values[key]=value;});
 await saveCloudLoginPreference('http://192.0.2.1:3000',{email:'desktop@example.com',remember:true});
 expect(readCloudLoginPreference('http://192.0.2.1:3000/')).toEqual({email:'desktop@example.com',remember:true});
 expect(readCloudLoginPreference('http://192.0.2.2:3000')).toEqual({email:'',remember:true});
});

it('偏好损坏或存储不可用时仍可显示默认登录表单',()=>{
 vi.stubGlobal('window',{});vi.stubGlobal('localStorage',{getItem:()=>'{broken'});
 expect(readCloudLoginPreference('')).toEqual({email:'',remember:true});
 vi.stubGlobal('localStorage',{getItem:()=>{throw new Error('blocked');}});
 expect(readCloudLoginPreference('')).toEqual({email:'',remember:true});
});
