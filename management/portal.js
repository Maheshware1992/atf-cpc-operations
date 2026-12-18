import {PublicClientApplication} from '@azure/msal-browser';
const $=id=>document.getElementById(id),msg=s=>{$('message').textContent=s;};
const TENANT='8651b3e3-4275-415f-a969-88122ef953e6',CLIENT='c65afc10-4526-4458-88e2-5b932b2c6537';
let endpoint='',auth=null,session='',user=null,snapshot=null,nonce='',importMaster=null,reviewedChange=null,pendingWrite=null;
const sessionKey='atf_cpc_management_session_v1',pendingKey='atf_cpc_management_pending_v1';
const text=(tag,value)=>{const e=document.createElement(tag);e.textContent=String(value??'');return e;};
function validEndpoint(value){const u=new URL(value);if(u.origin!=='https://script.google.com'||!/^\/macros\/s\/[a-zA-Z0-9_-]+\/exec$/.test(u.pathname)||u.search||u.hash)throw Error('Use the published Google Apps Script /exec URL.');return u.href;}
async function api(type,payload){
 const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),45000);
 try{
  const url=new URL(endpoint);let options={redirect:'follow',signal:controller.signal};
  if(payload===undefined){url.searchParams.set('type',type);url.searchParams.set('_',Date.now());}
  else options={...options,method:'POST',headers:{'Content-Type':'text/plain;charset=UTF-8'},body:JSON.stringify({type,session,...payload})};
  const response=await fetch(url,options);if(!response.ok)throw Error('Backend HTTP '+response.status);
  const data=await response.json();if(data.ok!==true){const e=Error(data.error||'Backend update not installed. Follow the setup instructions first.');e.confirmed=true;throw e;}return data;
 }finally{clearTimeout(timer);}
}
function busy(button,fn){button.disabled=true;return Promise.resolve().then(fn).catch(e=>msg(e.name==='AbortError'?'Request timed out. If saving, retry the same reviewed change; do not enter it again.':e.message)).finally(()=>button.disabled=false);}
function sessionClear(){session='';user=null;snapshot=null;reviewedChange=null;pendingWrite=null;sessionStorage.removeItem(sessionKey);for(const id of ['identity','workspace','bootstrap','owner-review','pending-panel'])$(id).hidden=true;$('connection').hidden=false;$('login-panel').hidden=false;}
async function prepareLogin(){nonce=(await api('master_challenge')).nonce;$('login').disabled=false;}
$('endpoint').value=JSON.parse(localStorage.getItem('atf_cpc_settings')||'{}').sheetsUrl||'';
$('connect').onclick=()=>busy($('connect'),async()=>{
 endpoint=validEndpoint($('endpoint').value.trim());
 const info=await api('master_info');if(info.protocol!==1||info.tenant!==TENANT||info.client!==CLIENT)throw Error('Wrong backend identity configuration.');
 auth=new PublicClientApplication({auth:{clientId:CLIENT,authority:'https://login.microsoftonline.com/'+TENANT,redirectUri:new URL('auth-callback.html',location.href).href},cache:{cacheLocation:'sessionStorage'}});await auth.initialize();
 $('connection-status').textContent='Management backend ready.';$('login-panel').hidden=false;await prepareLogin();
 const prior=JSON.parse(sessionStorage.getItem(sessionKey)||'null');
 if(prior&&prior.endpoint===endpoint){session=prior.session;try{await refresh();}catch{sessionClear();}}
 msg('Connection checked. Sign in with your company Microsoft account.');
});
$('login').onclick=()=>busy($('login'),async()=>{
 if(!nonce){await prepareLogin();msg('Sign-in challenge refreshed. Click Sign in with Microsoft again.');return;}
 const challenge=nonce;nonce='';
 try{
  const result=await auth.loginPopup({scopes:['openid','profile'],nonce:challenge,prompt:'select_account'});
  const login=await api('MANAGEMENT_LOGIN',{idToken:result.idToken,nonce:challenge});session=login.session;user=login.user;
  sessionStorage.setItem(sessionKey,JSON.stringify({endpoint,session}));await refresh();msg('Signed in. Shared master changes are recorded against your account.');
 }finally{await prepareLogin();}
});
$('logout').onclick=()=>busy($('logout'),async()=>{try{await api('MANAGEMENT_LOGOUT',{});}finally{sessionClear();if(auth)await auth.clearCache();await prepareLogin();msg('Signed out of Management.');}});
$('refresh').onclick=()=>busy($('refresh'),()=>refresh());
async function refresh(){
 const result=await api('MASTER_READ',{});snapshot=result.snapshot;user=result.user;
 $('who').textContent=user.name+' · '+user.role;$('identity').hidden=false;$('connection').hidden=true;$('login-panel').hidden=true;
 $('workspace').hidden=!snapshot.data;$('bootstrap').hidden=!!snapshot.data||user.role!=='CPC.Owner';$('owner-review').hidden=user.role!=='CPC.Owner';
 const priorWrite=JSON.parse(sessionStorage.getItem(pendingKey)||'null');
 if(priorWrite&&priorWrite.endpoint===endpoint&&priorWrite.actor===user.oid)pendingWrite=priorWrite.request;
 renderPending();
 if(snapshot.data){$('revision').textContent='Shared master revision '+snapshot.revision;updateSelectors();renderRegister();}
 else if(user.role!=='CPC.Owner')msg('Mahesh must review and publish the opening masters first.');
 if(user.role==='CPC.Owner')await loadAudit();
}
function options(id,values){const sel=$(id),old=sel.value;sel.replaceChildren();for(const [value,label] of values){const o=text('option',label);o.value=value;sel.append(o);}if(values.some(v=>v[0]===old))sel.value=old;}
function updateSelectors(){if(!snapshot?.data)return;const m=snapshot.data;options('site-select',Object.entries(m.sites).map(([id,s])=>[id,s.name]));updateComponents();showFields();}
function updateComponents(){const m=snapshot.data;let names;if(['tool_add','tool_update'].includes($('action').value))names=[...new Set(Object.values(m.sites).flatMap(s=>Object.keys(s.components)))];else names=Object.keys(m.sites[$('site-select').value]?.components||{});options('component-select',names.sort().map(s=>[s,s]));}
function showFields(){const action=$('action').value,tool=action.startsWith('tool_');for(const [id,show] of Object.entries({'plant-fields':action==='site_add','site-field':['component_add','machine_add'].includes(action),'component-field':tool||action==='machine_add','new-component-field':['site_add','component_add'].includes(action),'machines-field':['site_add','component_add','machine_add'].includes(action),'tool-fields':tool,'supervisor-field':action==='supervisor_add'}))$(id).hidden=!show;}
$('site-select').onchange=()=>{updateComponents();invalidate();};$('action').onchange=()=>{if(snapshot?.data)updateComponents();showFields();invalidate();};
function invalidate(){if(pendingWrite)return;reviewedChange=null;$('change-preview').textContent='';$('save-change').hidden=true;}
$('change-form').oninput=invalidate;
const input=id=>$(id).value.trim();
function getChange(){
 const action=input('action'),c={action};
 if(action==='site_add'){c.id=input('site-id');c.name=input('site-name');c.component=input('component-name');}
 if(['component_add','machine_add'].includes(action)){c.site=input('site-select');c.component=input(action==='component_add'?'component-name':'component-select');}
 if(['site_add','component_add','machine_add'].includes(action))c.machines=input('machines').split('\n').filter(s=>s.trim()).map(s=>{const parts=s.split('|');if(parts.length!==2)throw Error('Use number | type for each machine.');return {no:parts[0].trim(),type:parts[1].trim()};});
 if(action.startsWith('tool_'))Object.assign(c,{component:input('component-select'),code:input('tool-code'),name:input('tool-name'),operation:input('operation'),make:input('make'),stdLife:input('life')?Number(input('life')):0});
 if(action==='supervisor_add')c.name=input('supervisor-name');
 return c;
}
$('change-form').onsubmit=e=>{e.preventDefault();if(pendingWrite){msg('A previous save is unconfirmed. Retry it before reviewing another change.');return;}try{reviewedChange=getChange();$('change-preview').textContent=JSON.stringify(reviewedChange,null,2);$('save-change').hidden=false;}catch(err){msg(err.message);}};
async function write(type,body){
 // Keep the exact body/request ID when the result is uncertain. A fresh request must not duplicate it.
 pendingWrite=pendingWrite||{type,body:{...body,expectedRevision:snapshot.revision,requestId:crypto.randomUUID()}};
 sessionStorage.setItem(pendingKey,JSON.stringify({endpoint,actor:user.oid,request:pendingWrite}));renderPending();
 $('retry-note').textContent='If the connection fails, retry this reviewed request.';
 let result;try{result=await api(pendingWrite.type,pendingWrite.body);}catch(e){if(e.confirmed){pendingWrite=null;sessionStorage.removeItem(pendingKey);renderPending();invalidate();}throw e;}
 pendingWrite=null;sessionStorage.removeItem(pendingKey);renderPending();$('retry-note').textContent='';invalidate();await refresh();msg('Saved. Shared master revision '+result.revision+'. Supervisors load it using Refresh shared masters in Daily operations.');
}
function renderPending(){
 $('pending-panel').hidden=!pendingWrite;
 $('pending-preview').textContent=pendingWrite?JSON.stringify({type:pendingWrite.type,requestId:pendingWrite.body.requestId,change:pendingWrite.body.change||'Opening master import'},null,2):'';
}
$('retry-save').onclick=()=>busy($('retry-save'),()=>write(pendingWrite.type,pendingWrite.body));
$('save-change').onclick=()=>busy($('save-change'),async()=>{if(!reviewedChange&&!pendingWrite)throw Error('Review a change first.');await write('MASTER_MUTATE',{change:reviewedChange});});
$('import-file').onchange=async()=>{importMaster=null;$('import-button').disabled=true;try{const f=$('import-file').files[0];if(!f)return;if(f.size>1000000)throw Error('Import file exceeds 1 MB.');const parsed=JSON.parse(await f.text());importMaster=parsed.master;if(parsed.format!=='ATF-CPC-MASTERS-1'||!importMaster?.sites||!importMaster?.tools||!Array.isArray(importMaster.supervisors))throw Error('Choose an Export this browser’s masters JSON file.');const sites=Object.entries(importMaster.sites);$('import-preview').textContent=sites.map(([id,s])=>`${id}: ${s.name} — ${Object.keys(s.components).join(', ')}`).join('\n')+'\nTool registrations: '+Object.values(importMaster.tools).reduce((n,a)=>n+a.length,0)+'\nSupervisors: '+importMaster.supervisors.join(', ');$('import-button').disabled=!$('import-confirm').checked;}catch(e){msg(e.message);importMaster=null;}};
$('import-confirm').onchange=()=>{$('import-button').disabled=!importMaster||!$('import-confirm').checked;};
$('import-button').onclick=()=>busy($('import-button'),async()=>{if(!importMaster||!$('import-confirm').checked)throw Error('Review and confirm opening masters.');await write('MASTER_BOOTSTRAP',{master:importMaster});});
function table(headers,rows){const wrap=document.createElement('div');wrap.className='table-wrap';const t=document.createElement('table'),head=document.createElement('tr');headers.forEach(h=>head.append(text('th',h)));t.append(head);rows.forEach(row=>{const tr=document.createElement('tr');row.forEach(cell=>tr.append(text('td',cell)));t.append(tr);});wrap.append(t);return wrap;}
function inactive(kind,parts){return snapshot.data.inactive.includes(JSON.stringify([kind,...parts]));}
function toggleButton(kind,parts,properties){const active=!inactive(kind,parts),b=text('button',active?'Deactivate':'Activate');b.onclick=()=>busy(b,async()=>{if(pendingWrite)throw Error('Retry the unconfirmed save first.');if(!confirm((active?'Deactivate ':'Activate ')+kind+' '+parts.join(' / ')+'? Existing history stays unchanged.'))return;reviewedChange={action:'active_set',kind,...properties,active:!active};$('change-preview').textContent=JSON.stringify(reviewedChange,null,2);$('save-change').hidden=false;msg('Review the status change above, then confirm and save.');$('change-preview').scrollIntoView({behavior:'smooth'});});return b;}
function renderRegister(){const box=$('register');box.replaceChildren();const m=snapshot.data,q=input('master-search').toLowerCase();
 for(const [id,s] of Object.entries(m.sites)){if(q&&!JSON.stringify(s).toLowerCase().includes(q)&&!id.toLowerCase().includes(q))continue;const section=document.createElement('div');section.className='entry';section.append(text('h3',s.name+' · '+id+(inactive('site',[id])?' · Inactive':'')),toggleButton('site',[id],{site:id}));
 for(const [comp,machines] of Object.entries(s.components)){section.append(text('h4',comp+(inactive('component',[id,comp])?' · Inactive':'')),toggleButton('component',[id,comp],{site:id,component:comp}));for(const mc of machines){const p=text('p',mc.no+' · '+mc.type+(inactive('machine',[id,comp,mc.no])?' · Inactive':''));p.append(toggleButton('machine',[id,comp,mc.no],{site:id,component:comp,machine:mc.no}));section.append(p);}}box.append(section);}
 for(const [comp,tools] of Object.entries(m.tools)){const matching=tools.filter(t=>!q||(comp+' '+t.code+' '+t.name).toLowerCase().includes(q));if(!matching.length)continue;const section=document.createElement('div');section.className='entry';section.append(text('h3',comp+' — tool master'));for(const t of matching){const p=text('p',t.code+' · '+t.name+' · '+(t.stdLife||'Unknown')+' pcs'+(inactive('tool',[comp,t.code])?' · Inactive':''));p.append(toggleButton('tool',[comp,t.code],{component:comp,code:t.code}));const edit=text('button','Edit details');edit.onclick=()=>{$('action').value='tool_update';updateComponents();$('component-select').value=comp;for(const [field,value] of Object.entries({'tool-code':t.code,'tool-name':t.name,operation:t.operation,make:t.make,life:t.stdLife||''}))$(field).value=value;showFields();invalidate();$('change-form').scrollIntoView({behavior:'smooth'});};p.append(edit);section.append(p);}box.append(section);}
 const people=document.createElement('div');people.className='entry';people.append(text('h3','Supervisors'));m.supervisors.filter(n=>!q||n.toLowerCase().includes(q)).forEach(name=>{const p=text('p',name+(inactive('supervisor',[name])?' · Inactive':''));p.append(toggleButton('supervisor',[name],{name}));people.append(p);});box.append(people);
}
$('master-search').oninput=()=>snapshot?.data&&renderRegister();
async function loadAudit(){const data=await api('MASTER_AUDIT',{});$('audit').replaceChildren(table(['Revision','When','Who','Role','Change'],data.rows.map(r=>[r.revision,r.at,r.name,r.role,r.details])));}
const today=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Kolkata',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());$('from').value=today;$('to').value=today;
$('review-form').onsubmit=e=>{e.preventDefault();busy(e.target.querySelector('button'),async()=>{const {report}=await api('OWNER_REVIEW',{from:input('from'),to:input('to')});const box=$('review-results');box.replaceChildren();box.append(text('p',`${report.shifts.length} submitted shift rows; ${report.changes.length} tool-change rows. Repeat shift rows are shown separately; no automatic correction or deduplication is applied.`));
 const sites=snapshot?.data?.sites||{};box.append(table(['Plant','Shift rows in range','Latest entry'],Object.entries(sites).map(([id,s])=>{const rows=report.shifts.filter(r=>r.site===id);return [s.name,rows.length,rows.map(r=>r.date+' '+r.shift).sort().at(-1)||'No entries in range'];})));
 const machineRows=[];report.shifts.forEach(r=>{let machines=r.machineData;try{if(typeof machines==='string')machines=JSON.parse(machines);}catch{machines={};}for(const [no,m] of Object.entries(machines||{}))machineRows.push([r.date,r.siteName,r.shift,r.supervisor,m.component||'Unspecified',no,m.production||0,m.rejection||0,m.status||'',m.remarks||'']);});
 box.append(text('h3','Reported machine production'),text('p','Each row is a reported machine/component stage. Do not total rows across machining stages as finished output.'),table(['Date','Plant','Shift','Supervisor','Component','Machine','Reported qty','Rejected','Status','Remarks'],machineRows));
 box.append(text('h3','Tool life and changes'),table(['Date','Plant','Component','Machine','SAP/tool code','Life achieved','Standard life','Reason'],report.changes.map(r=>[r.date,r.site,r.component,r.machine,r.code,r.life,r.standard,r.reason])));await loadAudit();});};
showFields();
