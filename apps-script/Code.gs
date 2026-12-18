function doGet(e) {
  if(e && e.parameter && ["master_info","master_challenge","master_public"].indexOf(e.parameter.type)>=0) return cpcMasterGet(e);
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var type=e.parameter.type||'shifts';
  var date=e.parameter.date||'';
  var site=e.parameter.site||'';
  var month=e.parameter.month||'';
  var year=e.parameter.year||'';
  if(type==='shifts')      return getSheet(ss,'CPC_Raw_Logs',date,site,month,year,1,2);
  if(type==='toolchanges') return getSheet(ss,'CPC_Tool_Changes',date,site,month,year,0,1);
  if(type==='outward')     return getSheet(ss,'CPC_Tool_Outward',date,site,month,year,0,1);
  if(type==='dcinward')    return getSheet(ss,'CPC_DC_Inward',date,site,month,year,0,1);
  if(type==='recon')       return getSheet(ss,'CPC_Reconditioning','','',month,year,1,2);
  return out([]);
}
function getSheet(ss,name,date,site,month,year,dc,sc){
  var sh=ss.getSheetByName(name);
  if(!sh||sh.getLastRow()<2) return out([]);
  var rows=sh.getDataRange().getValues();
  var hdrs=rows[0]; var res=[];
  for(var i=1;i<rows.length;i++){
    var row=rows[i]; var obj={};
    hdrs.forEach(function(h,j){
      var v=row[j];
      if(v instanceof Date && !isNaN(v.getTime())){
        var mm=String(v.getMonth()+1).padStart(2,'0');
        var dd=String(v.getDate()).padStart(2,'0');
        obj[h]=v.getFullYear()+'-'+mm+'-'+dd;
      } else {
        obj[h]=v;
      }
    });
    var rd=row[dc]?new Date(row[dc]):null;
    if(date&&rd&&!isNaN(rd)){var d=new Date(date);if(rd.toDateString()!==d.toDateString())continue;}
    if(month&&rd&&!isNaN(rd)&&(rd.getMonth()+1)!==parseInt(month))continue;
    if(year&&rd&&!isNaN(rd)&&rd.getFullYear()!==parseInt(year))continue;
    if(site&&row[sc]&&!String(row[sc]).toLowerCase().includes(site))continue;
    if(name==='CPC_Raw_Logs'){
      try{obj.machineData=JSON.parse(obj.machineData||'{}');}catch(e){}
      try{obj.compSummary=JSON.parse(obj.compSummary||'{}');}catch(e){}
      try{obj.toolChanges=JSON.parse(obj.toolChanges||'[]');}catch(e){}
    }
    res.push(obj);
  }
  return out(res);
}
function out(data){
  return ContentService.createTextOutput(JSON.stringify({rows:data}))
    .setMimeType(ContentService.MimeType.JSON);
}
function doPost(e){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var d=JSON.parse(e.postData.contents);
  if(/^(MANAGEMENT_|MASTER_|OWNER_)/.test(d.type||"")) return cpcMasterPost(d);
  if(d.type==='CONNECTION_TEST') return out({status:'ok'});
  if(d.type==='CPC_SHIFT_LOG'){logRaw(ss,d);logShift(ss,d);logMachine(ss,d);}
  if(d.type==='TOOL_CHANGE')   logToolChange(ss,d);
  if(d.type==='DC_INWARD')     logDCInward(ss,d);
  if(d.type==='TOOL_OUTWARD')  logOutward(ss,d);
  if(d.type==='RECON_SEND')    logReconSend(ss,d);
  if(d.type==='RECON_RECEIVE') logReconReceive(ss,d);
  return ContentService.createTextOutput(JSON.stringify({status:'ok'}))
    .setMimeType(ContentService.MimeType.JSON);
}
function logRaw(ss,d){
  var sh=ss.getSheetByName('CPC_Raw_Logs')||ss.insertSheet('CPC_Raw_Logs');
  if(sh.getLastRow()===0){sh.appendRow(['id','date','site','siteName','shift','supervisor','totalProduction','totalRejection','rejectionPct','machineData','compSummary','toolChanges','shiftNotes','loggedAt']);fmt(sh,14);}
  sh.appendRow([d.id,d.date,d.site,d.siteName,d.shift,d.supervisor,d.totalProduction,d.totalRejection,d.rejectionPct,JSON.stringify(d.machineData||{}),JSON.stringify(d.compSummary||{}),JSON.stringify(d.toolChanges||[]),d.shiftNotes||'',new Date().toLocaleString('en-IN')]);
}
function logShift(ss,d){
  var sh=ss.getSheetByName('CPC_Shift_Log')||ss.insertSheet('CPC_Shift_Log');
  if(sh.getLastRow()===0){sh.appendRow(['Date','Site','Shift','Supervisor','Total Production','Total Rejection','Rejection %','Tool Changes','Shift Notes','Logged At']);fmt(sh,10);}
  sh.appendRow([d.date,d.siteName,d.shift,d.supervisor,d.totalProduction,d.totalRejection,d.rejectionPct,d.toolChanges?d.toolChanges.length:0,d.shiftNotes||'',new Date().toLocaleString('en-IN')]);
}
function logMachine(ss,d){
  var sh=ss.getSheetByName('CPC_Machine_Detail')||ss.insertSheet('CPC_Machine_Detail');
  if(sh.getLastRow()===0){
    sh.appendRow(['Date','Site','Shift','Supervisor','Machine','Component','Production','Rejection','Rejection %','Status','Remarks','Logged At']);
    fmt(sh,12);
  }
  var md=d.machineData||{};
  var existing=sh.getLastRow()>1?sh.getDataRange().getValues():[];
  Object.keys(md).forEach(function(mc){
    var m=md[mc];
    var prod=m.production||0;
    var rej=m.rejection||0;
    var pct=prod>0?(rej/prod*100).toFixed(2):0;
    var status=m.status||(prod>0?'filled':'idle');
    var found=false;
    for(var i=1;i<existing.length;i++){
      if(String(existing[i][0])===String(d.date)&&
         String(existing[i][1])===String(d.siteName)&&
         String(existing[i][2])===String(d.shift)&&
         String(existing[i][4])===String(mc)){
        sh.getRange(i+1,7).setValue(prod);
        sh.getRange(i+1,8).setValue(rej);
        sh.getRange(i+1,9).setValue(pct);
        sh.getRange(i+1,10).setValue(status);
        sh.getRange(i+1,12).setValue(new Date().toLocaleString('en-IN'));
        found=true; break;
      }
    }
    if(!found){
      sh.appendRow([d.date,d.siteName,d.shift,d.supervisor,mc,m.component||'',prod,rej,pct,status,m.remarks||'',new Date().toLocaleString('en-IN')]);
    }
  });
}
function logToolChange(ss,d){
  var sh=ss.getSheetByName('CPC_Tool_Changes')||ss.insertSheet('CPC_Tool_Changes');
  if(sh.getLastRow()===0){
    sh.appendRow(['Date','Site','Shift','Supervisor','Component','Machine',
      'SAP Code','Tool Name','Operation','Make','Std Life','Life Achieved','% of Std',
      'Change Reason','New Tool','Coating Required',
      'Unique ID','Cycle No','Cost Type','Tool Cost (Rs)','Confidence',
      'Remarks','Logged At']);
    fmt(sh,23);
  }
  var pct=d.stdLife>0?Math.round(d.lifeAchieved/d.stdLife*100):'';
  sh.appendRow([
    d.date, d.siteName, d.shift, d.supervisor, d.comp, d.machine,
    d.toolCode, d.toolName, d.operation||'', d.make||'',
    d.stdLife||'', d.lifeAchieved||'', pct,
    d.changeReason, d.newToolFitted||'', d.coatingRequired?'Yes':'No',
    d.uniqueID||'', d.cycleNum||0, d.costType||'', d.toolCost||0,
    d.confidence||'unknown',
    d.remarks||'', new Date().toLocaleString('en-IN')
  ]);
}
function logDCInward(ss,d){
  var sh=ss.getSheetByName('CPC_DC_Inward')||ss.insertSheet('CPC_DC_Inward');
  if(sh.getLastRow()===0){sh.appendRow(['Date','DC Number','Site','Received By','Component','SAP Code','Tool Name','Make','Qty','Unit Price','Line Total','DC Total','Coating Required','Remarks','Logged At']);fmt(sh,15);}
  (d.items||[]).forEach(function(item){sh.appendRow([d.date,d.dcNo,d.siteName,d.supervisor,item.component||'',item.toolCode||'',item.name||'',item.make||'',item.qty||0,item.unitPrice||0,(item.qty||0)*(item.unitPrice||0),d.totalValue||0,item.coatingRequired?'Yes':'No',d.remarks||'',new Date().toLocaleString('en-IN')]);});
}
function logOutward(ss,d){
  var sh=ss.getSheetByName('CPC_Tool_Outward')||ss.insertSheet('CPC_Tool_Outward');
  if(sh.getLastRow()===0){sh.appendRow(['Date','DC Number','Site','Supervisor','Outward Reason','Component','SAP Code','Qty','Condition','Coating Required','Remarks','Logged At']);fmt(sh,12);}
  (d.items||[]).forEach(function(item){sh.appendRow([d.date,d.dcNo||'',d.siteName,d.supervisor,d.reason,item.component||'',item.toolCode||'',item.qty||0,item.condition||'',item.coatingRequired?'Yes':'No',d.remarks||'',new Date().toLocaleString('en-IN')]);});
}
function logReconSend(ss,d){
  var sh=ss.getSheetByName('CPC_Reconditioning')||ss.insertSheet('CPC_Reconditioning');
  if(sh.getLastRow()===0){sh.appendRow(['Entry ID','Date Sent','Vendor','Service Type','Site','Outward DC No','Tally DC No','Component','SAP Code','Tool Name','Qty Sent','Coating Required','New Tool Cost','Expected Return','Status','Date Received','Recon Cost','Savings','Remarks','Logged At']);fmt(sh,20);}
  (d.items||[]).forEach(function(item){sh.appendRow([d.id,d.date,d.vendor,d.serviceType||'',d.siteName,d.outwardDcNo||'',d.tallyDC||'',item.component||'',item.toolCode||'',item.name||'',item.qty||0,item.coatingRequired?'Yes':'No',(item.qty||0)*(item.unitPrice||0),d.expectedReturn||'','Pending','','','',d.remarks||'',new Date().toLocaleString('en-IN')]);});
}
function logReconReceive(ss,d){
  var sh=ss.getSheetByName('CPC_Reconditioning');if(!sh)return;
  var data=sh.getDataRange().getValues();
  for(var i=1;i<data.length;i++){if(String(data[i][0])===String(d.id)){sh.getRange(i+1,15).setValue('Received');sh.getRange(i+1,16).setValue(d.receivedDate||'');sh.getRange(i+1,17).setValue(d.reconCost||0);sh.getRange(i+1,18).setValue(d.savings||0);}}
}
function fmt(sheet,cols){sheet.getRange(1,1,1,cols).setFontWeight('bold').setBackground('#1c2936').setFontColor('#ffffff');sheet.setFrozenRows(1);}