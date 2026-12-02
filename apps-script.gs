// Paste in the sheet: Extensions > Apps Script. Deploy > Web app, run as Me, access Anyone.
var TAB='Stock';
function sh(){var s=SpreadsheetApp.getActive(),t=s.getSheetByName(TAB);
 if(!t){t=s.insertSheet(TAB);t.appendRow(['id','barcode','name','production','expiry','months','qty','added','category','shelf','supplier','returnable']);
  t.getRange('A:B').setNumberFormat('@');t.getRange('D:E').setNumberFormat('@');t.getRange('H:L').setNumberFormat('@');t.setFrozenRows(1);}return t;}
function doPost(e){var lock=LockService.getScriptLock();lock.waitLock(20000);
 try{var d=JSON.parse(e.postData.contents),t=sh(),n=Math.max(t.getLastRow()-1,0);
 var ids=n?t.getRange(2,1,n,1).getValues().map(function(r){return String(r[0])}):[];
 (d.items||[]).forEach(function(i){var row=[String(i.id),String(i.barcode),i.name,i.prod,i.exp,i.months,i.qty,i.ts,i.cat||'',i.loc||'',i.sup||'',i.ret||''],k=ids.indexOf(String(i.id));
  if(k<0){t.appendRow(row);ids.push(String(i.id));}else t.getRange(k+2,1,1,12).setValues([row]);});
 (d.del||[]).forEach(function(id){var k=ids.indexOf(String(id));if(k>=0){t.deleteRow(k+2);ids.splice(k,1);}});
 }finally{lock.releaseLock();}
 return ContentService.createTextOutput('ok');}
function doGet(){var t=sh();if(t.getLastRow()<2)return ContentService.createTextOutput('[]').setMimeType(ContentService.MimeType.JSON);
 var v=t.getRange(2,1,t.getLastRow()-1,12).getValues().filter(function(r){return r[0]!==''}).map(function(r){return{id:String(r[0]),barcode:String(r[1]),name:r[2],prod:fmt(r[3]),exp:fmt(r[4]),months:r[5],qty:r[6],ts:String(r[7]),cat:String(r[8]||''),loc:String(r[9]||''),sup:String(r[10]||''),ret:String(r[11]||'')}});
 return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);}
function fmt(d){return d instanceof Date?Utilities.formatDate(d,SpreadsheetApp.getActive().getSpreadsheetTimeZone(),'yyyy-MM-dd'):d;}
