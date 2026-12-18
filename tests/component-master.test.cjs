const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const html=fs.readFileSync('index.html','utf8');
const script=html.match(/<script>([\s\S]*)<\/script>/)[1];
new vm.Script(script); // Check the complete application script, not just the test subset.
function source(name){
 const start=script.indexOf('function '+name+'(');assert(start>=0,name);
 const next=script.indexOf('\nfunction ',start+1);
 return script.slice(start,next<0?script.length:next);
}
class Element{
 constructor(){this.value='';this.children=[];this.textContent='';}
 replaceChildren(...items){this.children=items;this.value='';}
 appendChild(item){this.children.push(item);}
}
const fields={};const field=id=>fields[id]??=new Element();
const storage=new Map();let prompts=[];
const context=vm.createContext({
 document:{getElementById:field,createElement:()=>new Element()},
 localStorage:{getItem:k=>storage.get(k)??null,setItem:(k,v)=>storage.set(k,v)},
 SITE_DATA:{site1:{name:'Advik',components:{'A506 Body':[{no:'126',type:'FRD'}]}}},
 showToast:()=>{},renderSiteManagement:()=>{},populateSiteDropdown:()=>{},renderToolMasterList:()=>{},
 prompt:()=>prompts.shift()
});
const names=['getSharedMaster','getSiteData','saveSiteData','getDefaultToolCodes','getToolCodes','getComponentNames','refreshComponentDropdowns','saveToolCodes','addNewSite','openAddComponentModal','addToolCode'];
// Function declarations end before the next function; avoid intervening top-level initialization.
for(const name of names){let code=source(name); if(name==='getSiteData')code=code.slice(0,code.indexOf('\n}')+2);vm.runInContext(code,context);}
const call=(code)=>vm.runInContext(code,context);
const original=JSON.stringify(call('getToolCodes()'));
field('newSiteId').value='highway';field('newSiteName').value='Highway Roop';field('newSiteComp').value='Connection Block';field('newSiteMachines').value='HR01 VMC';
call('addNewSite()');
for(const id of ['toolMasterComp','tmComp','priceCompFilter','inv-comp-filter'])assert(field(id).children.some(o=>o.value==='Connection Block'),id);
assert.equal(call('getSiteData().highway.components["Connection Block"][0].no'),'HR01');
assert.equal(JSON.stringify(call('getToolCodes()')),original,'Site addition must not rewrite tool masters');
field('tmComp').value='Connection Block';call('refreshComponentDropdowns()');assert.equal(field('tmComp').value,'Connection Block');
field('tmCode').value='HR-DRILL-01';field('tmName').value='Test drill';field('tmOperation').value='Drilling';field('tmMake').value='Test';field('tmStdLife').value='100';
call('addToolCode()');
assert.equal(call('getToolCodes()["Connection Block"][0].code'),'HR-DRILL-01');
assert.equal(call('getToolCodes()["Connection Block"][0].stdLife'),100);
assert.equal(call('getToolCodes()["A506 Body"].length'),JSON.parse(original)['A506 Body'].length);
// Simulate reopening settings after reload, with the same persisted settings.
for(const id of ['toolMasterComp','tmComp'])fields[id]=new Element();
call('refreshComponentDropdowns()');assert(field('tmComp').children.some(o=>o.value==='Connection Block'));
prompts=['Additional Part','HR02 CNC'];call('openAddComponentModal("highway")');assert(field('tmComp').children.some(o=>o.value==='Additional Part'));
const before=JSON.stringify(call('getSiteData().highway.components["Connection Block"]'));
prompts=[' Connection Block ','HR99 CNC'];call('openAddComponentModal("highway")');assert.equal(JSON.stringify(call('getSiteData().highway.components["Connection Block"]')),before);
call('saveToolCodes({...getToolCodes(),"Legacy only":[{code:"OLD"}]})');assert(field('tmComp').children.some(o=>o.value==='Legacy only'));
call('saveSiteData({...getSiteData(),special:{name:"Special",components:{"Part <A> & B":[]}}})');assert(field('tmComp').children.some(o=>o.textContent==='Part <A> & B'));
assert.equal(call('getComponentNames().filter(n=>n==="Connection Block").length'),1);
// Operational history and connection settings are not touched by this flow.
assert.deepEqual([...storage.keys()].sort(),['atf_cpc_sites','atf_tool_codes']);
console.log('PASS: full script syntax; new site/component; all four dropdowns; selection retention; first tool save/reload; legacy tools; duplicate component protection; safe labels; storage isolation.');
