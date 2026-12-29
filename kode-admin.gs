// 1) Buat Google Sheet baru > Extensions > Apps Script, tempel kode ini.
// 2) Ganti PIN. 3) Deploy > New deployment > Web app
//    (Execute as: Me, Who has access: Anyone). Salin URL ke var API.
var PIN = 'GANTI-PIN-PANJANG';
var COLS = ['id','waktu','nama','hp','jenis','alamat','lokasi','items','total','bayar','status'];
function sheet(n){var s=SpreadsheetApp.getActive();return s.getSheetByName(n)||s.insertSheet(n);}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function safe(v){v=String(v==null?'':v).slice(0,2000);return /^[=+\-@0]/.test(v)?"'"+v:v;}
function doGet(){var v=sheet('data').getRange('A1').getValue();return out(v?JSON.parse(v):{});}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var q=JSON.parse(e.postData.contents),s=sheet('pesanan');
    if(!s.getLastRow())s.appendRow(COLS);
    if(q.a==='order'){q.o.status='Baru';s.appendRow(COLS.map(function(c){return safe(q.o[c]);}));MailApp.sendEmail('hadi.alhadid@gmail.com','Pesanan baru '+String(q.o.id).slice(0,30),COLS.map(function(c){return c+': '+String(q.o[c]||'').slice(0,2000);}).join('\n'));MailApp.sendEmail('hadi.alhadid@gmail.com','Pesanan baru '+String(q.o.id).slice(0,30),COLS.map(function(c){return c+': '+String(q.o[c]||'').slice(0,2000);}).join('\n'));MailApp.sendEmail('hadi.alhadid@gmail.com','Pesanan baru '+String(q.o.id).slice(0,30),COLS.map(function(c){return c+': '+String(q.o[c]||'').slice(0,2000);}).join('\n'));return out({ok:1});}
    if(q.pin!==PIN)return out({error:'PIN salah'});
    var rows=s.getDataRange().getValues().slice(1);
    if(q.a==='list')return out({orders:rows.reverse().map(function(r){var o={};COLS.forEach(function(c,i){o[c]=r[i];});return o;})});
    if(q.a==='status')rows.forEach(function(r,i){if(r[0]===q.id)s.getRange(i+2,11).setValue(safe(q.status));});
    if(q.a==='data')sheet('data').getRange('A1').setValue(JSON.stringify(q.data));
    return out({ok:1});
  }finally{lock.releaseLock();}
}
