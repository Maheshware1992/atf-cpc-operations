const {JSDOM}=require('jsdom'),fs=require('fs'),assert=require('node:assert/strict'),esbuild=require('esbuild'),vm=require('vm');
(async()=>{
 let checks=0;const endpoint='https://script.google.com/macros/s/TEST_MANAGER/exec';
 const master={sites:{site1:{name:'Advik',components:{Body:[{no:'126',type:'FRD'}]}},highway:{name:'Highway Roop',components:{'Connection Block':[{no:'HR01',type:'VMC'}]}}},tools:{Body:[{code:'OLD',name:'Legacy',stdLife:100}], 'Connection Block':[{code:'HR01',name:'HR drill',stdLife:500}]},supervisors:['Supervisor Test'],inactive:[]};
 const daily=fs.readFileSync('index.html','utf8'),d=new JSDOM(daily,{url:'https://maheshware1992.github.io/atf-cpc-operations/',runScripts:'outside-only'}),w=d.window;
 const runDaily=code=>vm.runInContext(code,d.getInternalVMContext());
 w.fetch=async()=>({json:async()=>({ok:true,protocol:1,published:true,revision:1,master})});w.AbortController=AbortController;
 try{
 runDaily(daily.match(/<script>([\s\S]*)<\/script>/)[1]);
 runDaily(`cpcSettings.sheetsUrl=${JSON.stringify(endpoint)}`);
 await runDaily('refreshSharedMasters()');
 assert(w.document.querySelector('#site').textContent.includes('Highway Roop'));checks++;
 assert(w.document.querySelector('#tmComp').textContent.includes('Connection Block'));checks++;
 assert(w.document.querySelector('#tmCode').disabled);checks++;
 const before=w.localStorage.getItem('atf_cpc_shared_master');runDaily('saveSiteData({evil:{}})');assert.equal(w.localStorage.getItem('atf_cpc_shared_master'),before);checks++;
 runDaily("currentShift='A';machineData={'HR01':{production:10}}");w.fetch=async()=>({json:async()=>({ok:true,protocol:1,published:true,revision:2,master})});await runDaily('refreshSharedMasters(true)');assert.equal(JSON.parse(w.localStorage.getItem('atf_cpc_shared_master')).revision,1);checks++;
 runDaily("currentShift='';machineData={}");w.fetch=async()=>{throw Error('Offline')};await runDaily('refreshSharedMasters()');assert(w.document.querySelector('#sharedMasterStatus').textContent.includes('last downloaded'));checks++;
 }finally{w.close();}
 const portal=fs.readFileSync('management.html','utf8'),dom=new JSDOM(portal,{url:'https://maheshware1992.github.io/atf-cpc-operations/management.html',runScripts:'outside-only'}),p=dom.window;
 const built=await esbuild.build({entryPoints:['management/portal.js'],bundle:true,write:false,platform:'browser',format:'iife',plugins:[{name:'mock-msal-for-dom-only',setup(b){b.onResolve({filter:/^@azure\/msal-browser$/},()=>({path:'msal',namespace:'mock'}));b.onLoad({filter:/.*/,namespace:'mock'},()=>({contents:'export class PublicClientApplication { async initialize(){} async clearCache(){} async loginPopup(){return {idToken:"test-token"}} }',loader:'js'}));}}]});
 let role='CPC.Owner',revision=1,failNext=false;const requests=[];
 p.localStorage.setItem('atf_cpc_settings',JSON.stringify({sheetsUrl:endpoint}));p.sessionStorage.setItem('atf_cpc_management_session_v1',JSON.stringify({endpoint,session:'test-session'}));p.AbortController=AbortController;
 p.fetch=async(url,opts={})=>{
  let data;if(opts.method==='POST'){
   const r=JSON.parse(opts.body);requests.push(r);
   if(r.type==='MASTER_READ')data={ok:true,snapshot:{revision,data:master},user:{oid:'owner-test',name:'Test Owner',role}};
   else if(r.type==='MASTER_AUDIT')data={ok:true,rows:[]};
   else if(r.type==='MASTER_MUTATE'){if(failNext){failNext=false;throw Error('Offline while saving');}data={ok:true,revision:++revision};}
   else if(r.type==='OWNER_REVIEW')data={ok:true,report:{shifts:[],changes:[]}};
   else data={ok:true};
  }else data=new URL(url).searchParams.get('type')==='master_info'?{ok:true,protocol:1,tenant:'8651b3e3-4275-415f-a969-88122ef953e6',client:'c65afc10-4526-4458-88e2-5b932b2c6537'}:{ok:true,nonce:'test-nonce'};
  return {ok:true,json:async()=>data};
 };
 const wait=()=>new Promise(r=>setImmediate(r));const $=id=>p.document.getElementById(id);
 try{
 new vm.Script(fs.readFileSync('assets/management.js','utf8'));p.eval(built.outputFiles[0].text);
 $('connect').click();for(let i=0;i<8;i++)await wait();
 assert.equal($('workspace').hidden,false);assert.equal($('owner-review').hidden,false);checks+=2;
 $('action').value='supervisor_add';$('action').dispatchEvent(new p.Event('change'));$('supervisor-name').value='New Supervisor';$('change-form').dispatchEvent(new p.Event('submit',{cancelable:true}));assert($('change-preview').textContent.includes('New Supervisor'));checks++;
 failNext=true;$('save-change').click();for(let i=0;i<8;i++)await wait();assert.equal($('pending-panel').hidden,false);const stored=JSON.parse(p.sessionStorage.getItem('atf_cpc_management_pending_v1'));assert(stored.request.body.requestId);checks+=2;
 $('retry-save').click();for(let i=0;i<8;i++)await wait();const writes=requests.filter(r=>r.type==='MASTER_MUTATE');assert.equal(writes.length,2);assert.equal(writes[0].requestId,writes[1].requestId);assert.equal($('pending-panel').hidden,true);checks+=3;
 role='CPC.Manager';$('refresh').click();for(let i=0;i<8;i++)await wait();assert.equal($('owner-review').hidden,true);checks++;
 assert.equal($('tool-name').closest('form').id,'change-form');checks++;
 console.log('PASS:',checks,'DOM checks: shared options, edit blocking, unfinished draft protection, offline cache warning, Owner/Manager screen separation, reviewed save and identical network retry. MSAL is mocked for these DOM tests.');
 }finally{p.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
