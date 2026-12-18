const {chromium}=require('playwright-core'),http=require('http'),fs=require('fs'),path=require('path'),assert=require('assert/strict');
(async()=>{
 const server=http.createServer((req,res)=>{const name=decodeURIComponent(req.url.split('?')[0]);const file=path.join(process.cwd(),name==='/'?'index.html':name);if(!file.startsWith(process.cwd())){res.writeHead(403).end();return;}try{const b=fs.readFileSync(file);res.setHeader('Content-Type',file.endsWith('.js')?'application/javascript':file.endsWith('.css')?'text/css':'text/html');res.end(b);}catch{res.writeHead(404).end();}});await new Promise(r=>server.listen(0,'127.0.0.1',r));
 const root='http://127.0.0.1:'+server.address().port,endpoint='https://script.google.com/macros/s/TEST_MANAGER/exec';
 let browser,checks=0;
 try{
 browser=await chromium.launch({executablePath:process.env.CPC_CHROMIUM_PATH||'/usr/bin/chromium',headless:true,args:['--no-sandbox']});
 const context=await browser.newContext({acceptDownloads:true});let published=false,revision=1,role='CPC.Owner';
 const master={sites:{site1:{name:'Advik',components:{Body:[{no:'126',type:'FRD'}]}},highway:{name:'Highway Roop',components:{'Connection Block':[{no:'HR01',type:'VMC'}]}}},tools:{Body:[{code:'OLD',name:'Legacy',stdLife:100}], 'Connection Block':[{code:'HR01',name:'HR drill',stdLife:500}]},supervisors:['Supervisor Test'],inactive:[]};
 await context.route('https://script.google.com/**',async route=>{
 const request=route.request(),u=new URL(request.url());let out;
 if(request.method()==='GET'){
  const type=u.searchParams.get('type');
  out=type==='master_info'?{ok:true,protocol:1,tenant:'8651b3e3-4275-415f-a969-88122ef953e6',client:'c65afc10-4526-4458-88e2-5b932b2c6537'}:type==='master_challenge'?{ok:true,nonce:'test-nonce'}:type==='master_public'?{ok:true,protocol:1,published,revision,master:published?master:null}:{rows:[]};
 }else{
  const d=JSON.parse(request.postData());
  out=d.type==='MASTER_READ'?{ok:true,snapshot:{revision,data:master},user:{name:'Test Owner',oid:'owner-test',role,expires:Date.now()+900000}}:d.type==='MASTER_AUDIT'?{ok:true,rows:[{revision,at:'Test date',name:'Test Owner',role,details:'Imported masters'}]}:d.type==='OWNER_REVIEW'?{ok:true,report:{shifts:[],changes:[]}}:d.type==='MASTER_MUTATE'?{ok:true,revision:++revision}:{ok:true};
 }
 await route.fulfill({status:200,headers:{'access-control-allow-origin':'*','content-type':'application/json'},body:JSON.stringify(out)});
 });
 const page=await context.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));
 await page.goto(root);await page.evaluate(()=>{
 localStorage.setItem('atf_cpc_sites',JSON.stringify({site1:{name:'Advik',components:{Body:[{no:'126',type:'FRD'}]}},highway:{name:'Highway Roop',components:{'Connection Block':[{no:'HR01',type:'VMC'}]}}}));
 localStorage.setItem('atf_cpc_supervisors',JSON.stringify(['Supervisor Test']));
 localStorage.setItem('atf_cpc_pin','test-sensitive-pin');
 });
 await page.reload();await page.locator('#site').selectOption('highway');assert.equal(await page.locator('#headerSite').innerText(),'Highway Roop');checks++;
 // Direct invocation is a test-only check of the real export function; no live app is touched.
 const waitDownload=page.waitForEvent('download');await page.evaluate(()=>exportLocalMasters());const download=await waitDownload;const raw=fs.readFileSync(await download.path(),'utf8');assert(raw.includes('Connection Block'));assert(!raw.includes('test-sensitive-pin'));assert(!raw.includes('sheetsUrl'));checks+=3;
 await page.evaluate(endpoint=>localStorage.setItem('atf_cpc_settings',JSON.stringify({sheetsUrl:endpoint})),endpoint);
 published=true;await page.reload();await page.waitForFunction(()=>!!localStorage.getItem('atf_cpc_shared_master'));
 assert.equal(await page.locator('#site option').count(),3);assert((await page.locator('#tmComp option').allTextContents()).includes('Connection Block'));checks+=2;
 await page.evaluate(()=>{settingsUnlocked=true;document.getElementById('settingsContent').style.display='block';renderSettings();});assert.equal(await page.locator('#tmCode').isDisabled(),true);checks++;
 const cached=await page.evaluate(()=>localStorage.getItem('atf_cpc_shared_master'));await page.evaluate(()=>saveToolCodes({evil:[]}));assert.equal(await page.evaluate(()=>localStorage.getItem('atf_cpc_shared_master')),cached);checks++;
 await page.evaluate(()=>{currentShift='A';machineData={'126':{production:10}};});revision=2;await page.evaluate(()=>refreshSharedMasters(true));assert.equal(JSON.parse(await page.evaluate(()=>localStorage.getItem('atf_cpc_shared_master'))).revision,1);assert((await page.locator('#sharedMasterStatus').innerText()).includes('Finish'));checks+=2;
 await page.goto(root+'/management.html');await page.evaluate(({endpoint})=>sessionStorage.setItem('atf_cpc_management_session_v1',JSON.stringify({endpoint,session:'test-session'})),{endpoint});await page.reload();await page.locator('#connect').click();await page.locator('#workspace').waitFor({state:'visible'});assert.equal(await page.locator('#owner-review').isVisible(),true);checks++;
 await page.locator('#master-search').fill('HR01');assert((await page.locator('#register').innerText()).includes('HR drill'));checks++;
 await page.locator('#action').selectOption('supervisor_add');await page.locator('#supervisor-name').fill('New Supervisor');await page.locator('#change-form button').click();assert((await page.locator('#change-preview').innerText()).includes('New Supervisor'));checks++;
 await page.locator('#save-change').click();await page.waitForFunction(()=>document.getElementById('message').textContent.startsWith('Saved.'));assert.equal(await page.locator('#pending-panel').isVisible(),false);checks++;
 await page.locator('#review-form button').click();await page.waitForFunction(()=>document.getElementById('review-results').textContent.includes('submitted shift rows'));checks++;
 role='CPC.Manager';await page.locator('#refresh').click();await page.waitForFunction(()=>document.getElementById('owner-review').hidden);assert.equal(await page.locator('#owner-review').isVisible(),false);checks++;
 await page.setViewportSize({width:390,height:844});assert(await page.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth));checks++;
 assert.deepEqual(errors,[]);checks++;
 const mobile=await context.newPage();await mobile.setViewportSize({width:390,height:844});await mobile.goto(root+'/auth-callback.html');await mobile.waitForLoadState('load');assert.equal(await mobile.locator('title').textContent(),'CPC sign-in');checks++;
 console.log('PASS:',checks,'Chromium checks: legacy startup/export, shared-master loading, local-edit blocking, draft preservation, owner/manager visibility, review/save, callback and mobile width. Microsoft sign-in and live Apps Script remain manual acceptance checks.');
 }finally{if(browser)await browser.close();await new Promise(r=>server.close(r));}
})().catch(e=>{console.error(e);process.exitCode=1;});
