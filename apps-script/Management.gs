/* Add alongside the supplied Code.gs. Run setupCpcManagement from the editor once.
 * No client secret. Tokens are verified using Microsoft's fixed JWKS endpoint.
 * Existing daily endpoints remain compatible; they are NOT made authenticated here.
 */
var CPC_TENANT = '8651b3e3-4275-415f-a969-88122ef953e6';
var CPC_CLIENT = 'c65afc10-4526-4458-88e2-5b932b2c6537';
var CPC_ISSUER = 'https://login.microsoftonline.com/' + CPC_TENANT + '/v2.0';
var CPC_MASTER_HEADERS = ['Revision','Chunk','Chunks','JSON'];
var CPC_AUDIT_HEADERS = ['Revision','Request ID','Payload hash','Actor ID','Actor name','Role','Action','Details','At'];

function setupCpcManagement() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('Open this script from the existing CPC spreadsheet.');
  PropertiesService.getScriptProperties().setProperty('CPC_SPREADSHEET_ID', ss.getId());
  cpcSheet_(ss, 'CPC_Master_Versions', CPC_MASTER_HEADERS);
  cpcSheet_(ss, 'CPC_Master_Audit', CPC_AUDIT_HEADERS);
  return 'Management storage ready. Daily sheets unchanged. Owner must import masters before publication.';
}
function cpcSheet_(ss,name,headers) {
  var sh=ss.getSheetByName(name)||ss.insertSheet(name);
  if(sh.getLastRow()===0)sh.appendRow(headers);
  var actual=sh.getRange(1,1,1,headers.length).getValues()[0];
  if(JSON.stringify(actual)!==JSON.stringify(headers))throw Error('Unexpected columns in '+name+'. No data changed.');
  return sh;
}
function cpcDb_() {
  var id=PropertiesService.getScriptProperties().getProperty('CPC_SPREADSHEET_ID');
  if(!id)throw Error('Run setupCpcManagement in Apps Script first.');
  return SpreadsheetApp.openById(id);
}
function cpcOut_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function cpcRows_(sh){return sh.getLastRow()<2?[]:sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();}
function cpcDecode_(part) {return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(part)).getDataAsString());}
function cpcCache_(){return CacheService.getScriptCache();}
function cpcRandom_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function cpcHash_(value){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');}
function cpcJwks_(refresh) {
  var cache=cpcCache_(), raw=refresh?null:cache.get('cpc-ms-jwks');
  if(!raw){
    var res=UrlFetchApp.fetch('https://login.microsoftonline.com/'+CPC_TENANT+'/discovery/v2.0/keys',{muteHttpExceptions:true});
    if(res.getResponseCode()!==200)throw Error('Microsoft verification unavailable. Try again later.');
    raw=res.getContentText();cache.put('cpc-ms-jwks',raw,3600);
  }
  var data=JSON.parse(raw);if(!Array.isArray(data.keys))throw Error('Invalid Microsoft key response.');return data.keys;
}
function cpcVerifyId_(token,nonce) {
  if(typeof token!=='string'||token.length>16000)throw Error('Invalid sign-in token.');
  var parts=token.split('.');if(parts.length!==3)throw Error('Invalid sign-in token.');
  var header=cpcDecode_(parts[0]);
  if(header.alg!=='RS256'||typeof header.kid!=='string')throw Error('Unsupported sign-in signature.');
  var keys=cpcJwks_(false), key=keys.filter(function(k){return k.kid===header.kid;})[0];
  if(!key)key=cpcJwks_(true).filter(function(k){return k.kid===header.kid;})[0];
  if(!key||key.kty!=='RSA'||(key.use&&key.use!=='sig'))throw Error('Microsoft signing key not found.');
  if(key.issuer&&key.issuer.replace('{tenantid}',CPC_TENANT)!==CPC_ISSUER)throw Error('Wrong signing-key issuer.');
  if(typeof CpcJwtCrypto==='undefined')throw Error('Add JwtVerifier.gs before using sign-in.');
  if(!CpcJwtCrypto.verify(token,key))throw Error('Invalid sign-in signature.');
  var p=cpcDecode_(parts[1]),now=Math.floor(Date.now()/1000);
  if(p.ver!=='2.0'||p.tid!==CPC_TENANT||p.iss!==CPC_ISSUER||p.aud!==CPC_CLIENT)throw Error('Sign in using your Accurate Tools company account.');
  if(typeof p.exp!=='number'||p.exp<=now||typeof p.nbf!=='number'||p.nbf>now+60||typeof p.iat!=='number'||p.iat>now+60)throw Error('Sign-in token expired or not yet valid.');
  if(!nonce||p.nonce!==nonce||typeof p.oid!=='string'||!p.oid||typeof p.sub!=='string'||!p.sub)throw Error('Invalid sign-in challenge.');
  var roles=Array.isArray(p.roles)?p.roles:[],role=roles.indexOf('CPC.Owner')>=0?'CPC.Owner':roles.indexOf('CPC.Manager')>=0?'CPC.Manager':'';
  if(!role)throw Error('Your account has no CPC Owner or CPC Manager role.');
  return {oid:p.oid,name:String(p.name||p.preferred_username||p.oid).slice(0,120),role:role,expires:Math.min(p.exp*1000,Date.now()+900000)};
}
function cpcSession_(token,ownerOnly) {
  if(typeof token!=='string'||!/^[a-f0-9]{64}$/.test(token))throw Error('Sign in to Management first.');
  var raw=cpcCache_().get('cpc-session-'+cpcHash_(token)),u=raw?JSON.parse(raw):null;
  if(!u||u.expires<=Date.now()||['CPC.Owner','CPC.Manager'].indexOf(u.role)<0)throw Error('Management session expired. Sign in again.');
  if(ownerOnly&&u.role!=='CPC.Owner')throw Error('CPC Owner access required.');return u;
}
function cpcMasterGet(e) {
  try {
    var type=e.parameter.type;
    if(type==='master_info')return cpcOut_({ok:true,protocol:1,tenant:CPC_TENANT,client:CPC_CLIENT});
    if(type==='master_challenge') {
      var nonce=cpcRandom_();cpcCache_().put('cpc-nonce-'+nonce,'1',600);return cpcOut_({ok:true,nonce:nonce});
    }
    var ss=cpcDb_(),snap=cpcSnapshot_(ss);
    return cpcOut_({ok:true,protocol:1,revision:snap.revision,published:!!snap.data,master:snap.data?cpcPublic_(snap.data):null});
  }catch(err){return cpcOut_({ok:false,error:String(err.message||err)});}
}
function cpcMasterPost(d) {
  var lock=LockService.getScriptLock();
  try {
    if(d.type==='MANAGEMENT_LOGIN') {
      var u=cpcVerifyId_(d.idToken,d.nonce);
      lock.waitLock(20000);
      if(!cpcCache_().get('cpc-nonce-'+d.nonce))throw Error('Sign-in challenge expired or already used. Start sign-in again.');
      cpcCache_().remove('cpc-nonce-'+d.nonce);
      var session=cpcRandom_();cpcCache_().put('cpc-session-'+cpcHash_(session),JSON.stringify(u),Math.max(1,Math.floor((u.expires-Date.now())/1000)));
      return cpcOut_({ok:true,session:session,user:u});
    }
    var user=cpcSession_(d.session,d.type==='MASTER_BOOTSTRAP'||d.type==='OWNER_REVIEW'||d.type==='MASTER_AUDIT');
    if(d.type==='MANAGEMENT_LOGOUT'){cpcCache_().remove('cpc-session-'+cpcHash_(d.session));return cpcOut_({ok:true});}
    var ss=cpcDb_();
    if(d.type==='MASTER_READ')return cpcOut_({ok:true,snapshot:cpcSnapshot_(ss),user:user});
    if(d.type==='MASTER_AUDIT')return cpcOut_({ok:true,rows:cpcAudit_(ss).slice(-100).reverse()});
    if(d.type==='OWNER_REVIEW')return cpcOut_({ok:true,report:cpcReview_(ss,d.from,d.to)});
    if(['MASTER_BOOTSTRAP','MASTER_MUTATE'].indexOf(d.type)<0)throw Error('Unknown management action.');
    if(typeof d.requestId!=='string'||!/^[a-zA-Z0-9-]{16,80}$/.test(d.requestId))throw Error('Invalid request ID.');
    lock.waitLock(20000);
    var digest=cpcHash_(JSON.stringify({type:d.type,expectedRevision:d.expectedRevision,change:d.change||null,master:d.master||null}));
    var previous=cpcAudit_(ss).filter(function(a){return a.requestId===d.requestId;})[0];
    if(previous){if(previous.actorId!==user.oid||previous.hash!==digest)throw Error('Request ID already used with different details.');return cpcOut_({ok:true,duplicate:true,revision:previous.revision});}
    var current=cpcSnapshot_(ss);
    if(d.expectedRevision!==current.revision)throw Error('Another person changed the masters. Refresh, review and try again.');
    var data,description;
    if(d.type==='MASTER_BOOTSTRAP') {
      if(current.revision!==0)throw Error('Opening masters were already imported. Use normal master actions.');
      data=cpcValidate_(d.master);description='Owner imported opening site, machine, tool and supervisor masters';
    } else {
      if(!current.data)throw Error('Owner must import opening masters first.');
      data=JSON.parse(JSON.stringify(current.data));description=cpcApply_(data,d.change);cpcValidate_(data);
    }
    var revision=current.revision+1;
    cpcStore_(ss,revision,data,{requestId:d.requestId,hash:digest,actorId:user.oid,name:user.name,role:user.role,action:d.type==='MASTER_BOOTSTRAP'?'bootstrap':d.change.action,details:description});
    return cpcOut_({ok:true,revision:revision});
  }catch(err){return cpcOut_({ok:false,error:String(err.message||err)});}
  finally {if(lock.hasLock())lock.releaseLock();}
}
function cpcAudit_(ss){
  var sh=ss.getSheetByName('CPC_Master_Audit');if(!sh)return [];
  return cpcRows_(sh).map(function(r){return {revision:Number(r[0]),requestId:r[1],hash:r[2],actorId:r[3],name:r[4],role:r[5],action:r[6],details:r[7],at:r[8]};});
}
function cpcSnapshot_(ss) {
  var audit=cpcAudit_(ss);if(!audit.length)return {revision:0,data:null};
  var rev=audit[audit.length-1].revision,sh=ss.getSheetByName('CPC_Master_Versions');
  if(!sh)throw Error('Master history missing.');
  var rows=cpcRows_(sh).filter(function(r){return Number(r[0])===rev;}).sort(function(a,b){return a[1]-b[1];});
  if(!rows.length||rows.length!==Number(rows[0][2])||rows.some(function(r,i){return Number(r[1])!==i||Number(r[2])!==rows.length;}))throw Error('Incomplete master revision. Contact Owner.');
  return {revision:rev,data:cpcValidate_(JSON.parse(rows.map(function(r){if(typeof r[3]!=='string'||r[3].charAt(0)!=='#')throw Error('Invalid master chunk.');return r[3].slice(1);}).join('')))};
}
function cpcStore_(ss,revision,data,audit) {
  var versions=cpcSheet_(ss,'CPC_Master_Versions',CPC_MASTER_HEADERS),journal=cpcSheet_(ss,'CPC_Master_Audit',CPC_AUDIT_HEADERS);
  // Delete only uncommitted chunks of this future revision after a failed write.
  var orphan=cpcRows_(versions);
  for(var i=orphan.length-1;i>=0;i--)if(Number(orphan[i][0])===revision)versions.deleteRow(i+2);
  var raw=JSON.stringify(data),chunks=raw.match(/[\s\S]{1,12000}/g)||[''];
  var rows=chunks.map(function(c,i){return [revision,i,chunks.length,'#'+c];});
  versions.getRange(versions.getLastRow()+1,1,rows.length,4).setValues(rows);
  SpreadsheetApp.flush();
  journal.appendRow([revision,audit.requestId,audit.hash,audit.actorId,cpcCell_(audit.name),audit.role,audit.action,cpcCell_(audit.details),new Date().toISOString()]);
  SpreadsheetApp.flush();
}
function cpcCell_(s){s=String(s);return /^[=+\-@]/.test(s)?"'"+s:s;}
function cpcText_(v,label,max) {
  if(typeof v!=='string'||!v.trim()||v.length>(max||180)||/[\x00-\x1f]/.test(v)||['__proto__','prototype','constructor'].indexOf(v.trim())>=0)throw Error('Enter valid '+label+'.');return v.trim();
}
function cpcMachines_(list) {
  if(!Array.isArray(list)||!list.length||list.length>200)throw Error('Add 1 to 200 machines.');
  var seen={};return list.map(function(m){var no=cpcText_(m.no,'machine number',80),type=cpcText_(m.type,'machine type',80);if(seen[no])throw Error('Duplicate machine number in this component.');seen[no]=true;return {no:no,type:type};});
}
function cpcValidate_(m) {
  if(!m||typeof m!=='object'||!m.sites||Array.isArray(m.sites)||!m.tools||Array.isArray(m.tools)||!Array.isArray(m.supervisors))throw Error('Invalid master import.');
  if(JSON.stringify(m).length>500000)throw Error('Master size exceeds this pilot limit.');
  var sites=Object.keys(m.sites);if(!sites.length||sites.length>100)throw Error('Use 1 to 100 plants.');
  sites.forEach(function(id){
    cpcText_(id,'site ID',80);if(!/^[a-zA-Z0-9_-]+$/.test(id))throw Error('Site IDs may contain letters, numbers, hyphens and underscores.');
    var site=m.sites[id];cpcText_(site.name,'site name',180);
    if(!site.components||Array.isArray(site.components)||!Object.keys(site.components).length)throw Error('Each site needs a component.');
    Object.keys(site.components).forEach(function(comp){cpcText_(comp,'component',180);site.components[comp]=cpcMachines_(site.components[comp]);});
  });
  Object.keys(m.tools).forEach(function(comp){cpcText_(comp,'component',180);if(!Array.isArray(m.tools[comp]))throw Error('Invalid tool list.');
    var seen={};m.tools[comp]=m.tools[comp].map(function(t){var code=cpcText_(t.code,'SAP/tool code',100);if(seen[code])throw Error('Duplicate tool code for '+comp);seen[code]=true;
      var life=Number(t.stdLife||0);if(!Number.isFinite(life)||life<0||life>1000000000)throw Error('Invalid standard life.');
      return {code:code,name:cpcText_(t.name,'tool name',250),operation:String(t.operation||'').trim().slice(0,180),make:String(t.make||'').trim().slice(0,180),stdLife:life};});
  });
  if(!m.supervisors.length||m.supervisors.length>200)throw Error('Use 1 to 200 supervisor names.');
  m.supervisors=m.supervisors.map(function(s){return cpcText_(s,'supervisor name',100);});
  if(new Set(m.supervisors.map(function(n){return n.toLowerCase();})).size!==m.supervisors.length)throw Error('Duplicate supervisor name.');
  if(!m.inactive)m.inactive=[];
  if(!Array.isArray(m.inactive)||m.inactive.some(function(x){return typeof x!=='string'||x.length>600;}))throw Error('Invalid inactive list.');
  // Whitelist the persisted structure. Costs, secrets and browser logs are never imported.
  return {sites:m.sites,tools:m.tools,supervisors:m.supervisors,inactive:m.inactive};
}
function cpcKey_(kind,parts){return JSON.stringify([kind].concat(parts));}
function cpcApply_(m,c) {
  if(!c||typeof c!=='object')throw Error('Select a master action.');
  var site,comp,code,key;
  if(c.action==='site_add') {
    var id=cpcText_(c.id,'site ID',80),name=cpcText_(c.name,'site name',180);comp=cpcText_(c.component,'component',180);
    if(Object.prototype.hasOwnProperty.call(m.sites,id))throw Error('Site ID already exists.');
    m.sites[id]={name:name,components:{}};m.sites[id].components[comp]=cpcMachines_(c.machines);return 'Added plant '+id+' / '+name+' with '+comp;
  }
  if(c.action==='supervisor_add') {
    var sup=cpcText_(c.name,'supervisor name',100);if(m.supervisors.some(function(n){return n.toLowerCase()===sup.toLowerCase();}))throw Error('Supervisor already exists.');m.supervisors.push(sup);return 'Added supervisor '+sup;
  }
  if(c.action==='tool_add'||c.action==='tool_update') {
    comp=cpcText_(c.component,'component',180);code=cpcText_(c.code,'SAP/tool code',100);
    if(!Object.values(m.sites).some(function(s){return Object.prototype.hasOwnProperty.call(s.components,comp);}))throw Error('Add the component to a plant first.');
    var list=m.tools[comp]||[],idx=list.findIndex(function(t){return t.code===code;});
    if(c.action==='tool_add'&&idx>=0)throw Error('Tool code already exists for this component.');
    if(c.action==='tool_update'&&idx<0)throw Error('Tool code not found.');
    var t={code:code,name:cpcText_(c.name,'tool name',250),operation:String(c.operation||'').trim(),make:String(c.make||'').trim(),stdLife:c.stdLife};
    if(idx<0)list.push(t);else list[idx]=t;m.tools[comp]=list;return (idx<0?'Added':'Updated')+' tool '+comp+' / '+code;
  }
  if(c.action==='component_add'||c.action==='machine_add') {
    site=m.sites[c.site];if(!site)throw Error('Select a valid plant.');comp=cpcText_(c.component,'component',180);
    if(c.action==='component_add'){
      if(Object.keys(site.components).some(function(n){return n.toLowerCase()===comp.toLowerCase();}))throw Error('Component exists. Use Add machines.');
      site.components[comp]=cpcMachines_(c.machines);
    } else {
      if(!site.components[comp])throw Error('Component not found.');site.components[comp]=cpcMachines_(site.components[comp].concat(c.machines||[]));
    }return 'Added '+(c.action==='component_add'?'component ':'machines to ')+c.site+' / '+comp;
  }
  if(c.action==='active_set') {
    if(typeof c.active!=='boolean')throw Error('Select activate or deactivate.');
    var parts;
    if(c.kind==='site'){if(!m.sites[c.site])throw Error('Plant not found.');parts=[c.site];}
    else if(c.kind==='component'){if(!m.sites[c.site]||!m.sites[c.site].components[c.component])throw Error('Component not found.');parts=[c.site,c.component];}
    else if(c.kind==='machine'){if(!m.sites[c.site]||!m.sites[c.site].components[c.component]||!m.sites[c.site].components[c.component].some(function(x){return x.no===c.machine;}))throw Error('Machine not found.');parts=[c.site,c.component,c.machine];}
    else if(c.kind==='tool'){if(!m.tools[c.component]||!m.tools[c.component].some(function(x){return x.code===c.code;}))throw Error('Tool not found.');parts=[c.component,c.code];}
    else if(c.kind==='supervisor'){if(m.supervisors.indexOf(c.name)<0)throw Error('Supervisor not found.');parts=[c.name];}
    else throw Error('Invalid master kind.');
    key=cpcKey_(c.kind,parts);m.inactive=m.inactive.filter(function(k){return k!==key;});if(!c.active)m.inactive.push(key);
    return (c.active?'Activated ':'Deactivated ')+c.kind+' '+parts.join(' / ');
  }
  throw Error('Unsupported master action.');
}
function cpcPublic_(m) {
  var inactive=new Set(m.inactive||[]),sites={},tools={};
  Object.keys(m.sites).forEach(function(id){if(inactive.has(cpcKey_('site',[id])))return;var components={};
    Object.keys(m.sites[id].components).forEach(function(comp){if(inactive.has(cpcKey_('component',[id,comp])))return;
      var machines=m.sites[id].components[comp].filter(function(x){return !inactive.has(cpcKey_('machine',[id,comp,x.no]));});
      if(machines.length)components[comp]=machines;
    });if(Object.keys(components).length)sites[id]={name:m.sites[id].name,components:components};
  });
  Object.keys(m.tools).forEach(function(comp){tools[comp]=m.tools[comp].filter(function(t){return !inactive.has(cpcKey_('tool',[comp,t.code]));});});
  return {sites:sites,tools:tools,supervisors:m.supervisors.filter(function(s){return !inactive.has(cpcKey_('supervisor',[s]));})};
}
function cpcReview_(ss,from,to) {
  if(!/^\d{4}-\d{2}-\d{2}$/.test(from||'')||!/^\d{4}-\d{2}-\d{2}$/.test(to||'')||!Number.isFinite(Date.parse(from))||!Number.isFinite(Date.parse(to))||to<from||(Date.parse(to)-Date.parse(from))/86400000>30)throw Error('Select a date range of up to 31 days.');
  function read(name,dateColumn){var sh=ss.getSheetByName(name);if(!sh||sh.getLastRow()<2)return [];var rows=sh.getDataRange().getValues(),headers=rows.shift();return rows.map(function(r){var o={};headers.forEach(function(h,i){o[h]=r[i] instanceof Date?Utilities.formatDate(r[i],'Asia/Kolkata','yyyy-MM-dd'):r[i];});return o;}).filter(function(o){return String(o[dateColumn])>=from&&String(o[dateColumn])<=to;});}
  var shifts=read('CPC_Raw_Logs','date'),changes=read('CPC_Tool_Changes','Date');
  // Review returns operating data only; prices and vendor report links are excluded.
  return {from:from,to:to,shifts:shifts.map(function(r){return {id:r.id,date:r.date,site:r.site,siteName:r.siteName,shift:r.shift,supervisor:r.supervisor,machineData:r.machineData,notes:r.shiftNotes};}),changes:changes.map(function(r){return {date:r.Date,site:r.Site,shift:r.Shift,component:r.Component,machine:r.Machine,code:r['SAP Code'],life:r['Life Achieved'],standard:r['Std Life'],reason:r['Change Reason']};})};
}
