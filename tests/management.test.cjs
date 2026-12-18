const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict'),crypto=require('node:crypto');
let assertions=0;const check=(fn)=>{fn();assertions++;};
class Sheet{
 constructor(name){this.name=name;this.rows=[];this.failAppend=false;}
 getLastRow(){return this.rows.length;}
 getLastColumn(){return Math.max(0,...this.rows.map(r=>r.length));}
 appendRow(row){if(this.failAppend){this.failAppend=false;throw Error('simulated append failure');}this.rows.push([...row]);}
 deleteRow(row){this.rows.splice(row-1,1);}
 getRange(row,col,n=1,m=1){return {getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>this.rows[row-1+i]?.[col-1+j]??'')),setValues:rows=>{rows.forEach((r,i)=>{this.rows[row-1+i]??=[];r.forEach((v,j)=>this.rows[row-1+i][col-1+j]=v);});}};}
 getDataRange(){return this.getRange(1,1,this.getLastRow(),this.getLastColumn());}
}
const sheets=new Map(),db={getId:()=> 'TEST-DATABASE',getSheetByName:n=>sheets.get(n),insertSheet:n=>{const s=new Sheet(n);sheets.set(n,s);return s;}};
const cache=new Map(),props=new Map();let locked=false;
const context=vm.createContext({console,Date,Set,URL,TextEncoder,Uint8Array,ArrayBuffer,JSON,
 CacheService:{getScriptCache:()=>({get:k=>cache.get(k)??null,put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
 SpreadsheetApp:{getActiveSpreadsheet:()=>db,openById:()=>db,flush:()=>{}},
 LockService:{getScriptLock:()=>({waitLock:()=>{if(locked)throw Error('already locked');locked=true;},hasLock:()=>locked,releaseLock:()=>locked=false})},
 ContentService:{MimeType:{JSON:'application/json'},createTextOutput:s=>({setMimeType:()=>JSON.parse(s)})},
 Utilities:{getUuid:()=>crypto.randomUUID(),newBlob:b=>({getDataAsString:()=>Buffer.from(b).toString()}),base64DecodeWebSafe:s=>Buffer.from(s,'base64url'),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),DigestAlgorithm:{SHA_256:'sha256'},computeDigest:(algo,s)=>crypto.createHash('sha256').update(s).digest(),formatDate:d=>d.toISOString().slice(0,10)}
});
vm.runInContext(fs.readFileSync('apps-script/JwtVerifier.gs','utf8'),context);
vm.runInContext(fs.readFileSync('apps-script/Management.gs','utf8'),context);
const {privateKey,publicKey}=crypto.generateKeyPairSync('rsa',{modulusLength:2048});
const jwk={...publicKey.export({format:'jwk'}),kid:'test-key',use:'sig',issuer:context.CPC_ISSUER};
context.UrlFetchApp={fetch:url=>{assert.equal(url,'https://login.microsoftonline.com/'+context.CPC_TENANT+'/discovery/v2.0/keys');return {getResponseCode:()=>200,getContentText:()=>JSON.stringify({keys:[jwk]})};}};
const now=Math.floor(Date.now()/1000),claims={ver:'2.0',tid:context.CPC_TENANT,iss:context.CPC_ISSUER,aud:context.CPC_CLIENT,exp:now+3600,nbf:now-10,iat:now,oid:'owner-oid',sub:'owner-sub',name:'Mahesh',roles:['CPC.Owner']};
function token(changes={},alg='RS256'){const body={...claims,...changes};const head=Buffer.from(JSON.stringify({alg,kid:'test-key'})).toString('base64url'),payload=Buffer.from(JSON.stringify(body)).toString('base64url'),data=head+'.'+payload;return data+'.'+crypto.sign('RSA-SHA256',Buffer.from(data),privateKey).toString('base64url');}
function login(role='CPC.Owner',oid='owner-oid'){const nonce=context.cpcMasterGet({parameter:{type:'master_challenge'}}).nonce;return context.cpcMasterPost({type:'MANAGEMENT_LOGIN',nonce,idToken:token({nonce,roles:[role],oid})});}
check(()=>assert.throws(()=>context.cpcDb_(),/Run setup/));context.setupCpcManagement();
check(()=>assert.equal(sheets.size,2));
const publicBefore=context.cpcMasterGet({parameter:{type:'master_public'}});check(()=>assert.equal(publicBefore.published,false));
check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_READ',session:'fake'}).ok,false));
const nonce=context.cpcMasterGet({parameter:{type:'master_challenge'}}).nonce;
check(()=>assert.equal(context.cpcVerifyId_(token({nonce}),nonce).role,'CPC.Owner'));
for(const change of [{aud:'other-app'},{tid:'other-tenant'},{iss:'https://evil.test'},{exp:now-1},{nbf:now+300},{iat:now+300},{nonce:'other'},{roles:['CPC.Supervisor']},{roles:[]},{ver:'1.0'},{oid:''},{sub:''}])check(()=>assert.throws(()=>context.cpcVerifyId_(token({nonce,...change}),nonce)));
check(()=>assert.throws(()=>context.cpcVerifyId_(token({nonce},'none'),nonce),/Unsupported/));
const forged=token({nonce}).split('.');forged[1]=Buffer.from(JSON.stringify({...claims,nonce,name:'Forged'})).toString('base64url');check(()=>assert.throws(()=>context.cpcVerifyId_(forged.join('.'),nonce)));
const used=context.cpcMasterPost({type:'MANAGEMENT_LOGIN',nonce,idToken:token({nonce})});check(()=>assert.equal(used.ok,true));check(()=>assert.equal(context.cpcMasterPost({type:'MANAGEMENT_LOGIN',nonce,idToken:token({nonce})}).ok,false));
const owner=login(),manager=login('CPC.Manager','manager-oid');check(()=>assert.equal(manager.user.role,'CPC.Manager'));
const base={sites:{advik:{name:'Advik',components:{Body:[{no:'126',type:'FRD'}]}}},tools:{Body:[{code:'OLD',name:'Legacy drill',operation:'Drilling',make:'Old',stdLife:100}]},supervisors:['Supervisor A'],inactive:[]};
const bootstrap={type:'MASTER_BOOTSTRAP',session:owner.session,expectedRevision:0,requestId:crypto.randomUUID(),master:base};
check(()=>assert.equal(context.cpcMasterPost({...bootstrap,session:manager.session}).ok,false));
check(()=>assert.equal(context.cpcMasterPost(bootstrap).revision,1));
check(()=>assert.equal(context.cpcMasterPost(bootstrap).duplicate,true));
check(()=>assert.equal(context.cpcMasterPost({...bootstrap,master:{...base,supervisors:['Changed']}}).ok,false));
check(()=>assert.equal(context.cpcMasterPost({...bootstrap,requestId:crypto.randomUUID()}).ok,false));
let revision=1;
function mutate(change,session=manager.session,extra={}){const r=context.cpcMasterPost({type:'MASTER_MUTATE',session,requestId:crypto.randomUUID(),expectedRevision:revision,change,...extra});if(r.ok)revision=r.revision;return r;}
check(()=>assert.equal(mutate({action:'site_add',id:'highway',name:'Highway Roop',component:'Connection Block',machines:[{no:'HR01',type:'VMC'}]}).ok,true));
check(()=>assert.equal(mutate({action:'component_add',site:'highway',component:'Second Part',machines:[{no:'HR02',type:'CNC'}]}).ok,true));
check(()=>assert.equal(mutate({action:'component_add',site:'highway',component:' Connection Block ',machines:[{no:'BAD',type:'CNC'}]}).ok,false));
check(()=>assert.equal(mutate({action:'machine_add',site:'highway',component:'Connection Block',machines:[{no:'HR01',type:'VMC'}]}).ok,false));
check(()=>assert.equal(mutate({action:'tool_add',component:'Connection Block',code:'HR-001',name:'New drill',stdLife:500}).ok,true));
check(()=>assert.equal(mutate({action:'tool_update',component:'Connection Block',code:'HR-001',name:'Updated drill',stdLife:650}).ok,true));
check(()=>assert.equal(mutate({action:'tool_add',component:'Unknown',code:'X',name:'X'}).ok,false));
check(()=>assert.equal(mutate({action:'site_add',id:'__proto__',name:'Bad',component:'Bad',machines:[]}).ok,false));
check(()=>assert.equal(mutate({action:'supervisor_add',name:'Supervisor B'},manager.session,{expectedRevision:0}).ok,false));
for(const kind of ['site','component','machine','tool','supervisor']){
 const c={action:'active_set',kind,site:'highway',component:'Connection Block',machine:'HR01',code:'HR-001',name:'Supervisor A',active:false};
 check(()=>assert.equal(mutate(c).ok,true));
}
let pub=context.cpcMasterGet({parameter:{type:'master_public'}});check(()=>assert.equal(pub.master.sites.highway,undefined));check(()=>assert.equal(pub.master.tools['Connection Block'].length,0));check(()=>assert.equal(pub.master.supervisors.length,0));
check(()=>assert.equal(context.cpcSnapshot_(db).data.tools['Connection Block'].length,1));
check(()=>assert.equal(context.cpcSnapshot_(db).data.tools.Body[0].code,'OLD'));
check(()=>assert.equal(mutate({action:'active_set',kind:'site',site:'highway',active:true}).ok,true));
check(()=>assert.equal(mutate({action:'active_set',kind:'component',site:'highway',component:'Connection Block',active:true}).ok,true));
check(()=>assert.equal(mutate({action:'active_set',kind:'machine',site:'highway',component:'Connection Block',machine:'HR01',active:true}).ok,true));
check(()=>assert.equal(context.cpcMasterGet({parameter:{type:'master_public'}}).master.sites.highway.components['Connection Block'][0].no,'HR01'));
check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_AUDIT',session:manager.session}).ok,false));
check(()=>assert.equal(context.cpcMasterPost({type:'OWNER_REVIEW',session:manager.session,from:'2026-12-01',to:'2026-12-18'}).ok,false));
check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_READ',session:manager.session}).user.role,'CPC.Manager'));
check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_AUDIT',session:owner.session}).rows[0].name,'Mahesh'));
check(()=>assert.equal(context.cpcMasterPost({type:'OWNER_REVIEW',session:owner.session,from:'2026-12-01',to:'2026-12-18'}).ok,true));
check(()=>assert.equal(context.cpcMasterPost({type:'OWNER_REVIEW',session:owner.session,from:'2026-01-01',to:'2026-12-18'}).ok,false));
// Write failure before commit marker must leave the published revision unchanged; exact retry recovers.
const before=context.cpcSnapshot_(db).revision;
sheets.get('CPC_Master_Audit').failAppend=true;
const failed={type:'MASTER_MUTATE',session:manager.session,requestId:crypto.randomUUID(),expectedRevision:before,change:{action:'supervisor_add',name:'Recovered'}};
check(()=>assert.equal(context.cpcMasterPost(failed).ok,false));check(()=>assert.equal(context.cpcSnapshot_(db).revision,before));check(()=>assert.equal(context.cpcMasterPost(failed).revision,before+1));check(()=>assert.equal(context.cpcMasterPost(failed).duplicate,true));
check(()=>assert.equal(context.cpcMasterPost({...failed,session:owner.session}).ok,false));
const sessionData=context.cpcSession_(manager.session);sessionData.expires=Date.now()-1;cache.set('cpc-session-'+context.cpcHash_(manager.session),JSON.stringify(sessionData));check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_READ',session:manager.session}).ok,false));
check(()=>assert.equal(context.cpcMasterPost({type:'MANAGEMENT_LOGOUT',session:owner.session}).ok,true));check(()=>assert.equal(context.cpcMasterPost({type:'MASTER_READ',session:owner.session}).ok,false));
// No operational sheets were created, written or deleted by master workflows.
check(()=>assert.deepEqual([...sheets.keys()].sort(),['CPC_Master_Audit','CPC_Master_Versions']));
new vm.Script(fs.readFileSync('apps-script/Code.gs','utf8'));
new vm.Script(fs.readFileSync('apps-script/CPC_Management_Install.txt','utf8'));
check(()=>assert(sheets.get('CPC_Master_Versions').rows.slice(1).every(r=>String(r[3]).startsWith('#'))));
const code=fs.readFileSync('apps-script/Code.gs','utf8'),original=fs.readFileSync('tests/fixtures/legacy-Code.gs','utf8').replace(/\r\n/g,'\n');
check(()=>assert.equal(code.slice(code.indexOf('function logRaw')),original.slice(original.indexOf('function logRaw'))));
console.log('PASS:',assertions,'backend authentication, permissions, master lifecycle, history, conflict, retry, write-failure recovery and legacy regression assertions.');
