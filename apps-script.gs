var NAMA='Temuan',FOLDER='Foto Temuan Security';
var HEAD=['ID','Tanggal','Jam','Shift','Petugas','Regu','Area','Jenis temuan','Risiko','Uraian','Tindakan','Status','Diperbarui','Foto','Dibatalkan oleh','Waktu batal'];
function lembar_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(NAMA);
  if(!s){s=ss.insertSheet(NAMA);s.appendRow(HEAD);s.setFrozenRows(1);s.getRange('A:C').setNumberFormat('@')}
  if(s.getRange(1,16).getValue()!==HEAD[15])s.getRange(1,1,1,16).setValues([HEAD]).setFontWeight('bold');
  return s}
function folder_(){var it=DriveApp.getFoldersByName(FOLDER);return it.hasNext()?it.next():DriveApp.createFolder(FOLDER)}
function json_(o){o.v=2;return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function teks_(v,f){return v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),f):String(v)}
function baris_(s){var n=s.getLastRow();return n>1?s.getRange(2,1,n-1,16).getValues():[]}
function doPost(e){
  var kunci=LockService.getScriptLock();kunci.waitLock(20000);
  try{
    var b=JSON.parse(e.postData.contents),s=lembar_(),data=baris_(s),
        i=data.map(function(r){return String(r[0])}).indexOf(b.id),
        batal=i>=0&&data[i][11]==='Dibatalkan';
    if(b.action==='delete'){
      // Baris tidak dihapus, hanya ditandai sebagai jejak audit
      if(i>=0&&!batal){
        s.getRange(i+2,12,1,2).setValues([['Dibatalkan',new Date()]]);
        s.getRange(i+2,15,1,2).setValues([[b.oleh||'Tanpa nama',new Date()]])}
      return json_({ok:true})}
    var nihil=String(b.id).indexOf('nihil-')===0;
    if(batal&&!nihil)return json_({ok:true});
    var links=[];
    if(b.foto&&b.foto.length){
      var f=folder_();
      b.foto.forEach(function(d,k){
        var blob=Utilities.newBlob(Utilities.base64Decode(d.split(',')[1]),'image/jpeg',b.tanggal+'_'+b.id+'_'+(k+1)+'.jpg');
        links.push(f.createFile(blob).getUrl())})}
    var r=[b.id,b.tanggal,b.jam,b.shift,b.petugas,b.regu,b.area,b.jenis,b.risiko,b.uraian,b.tindakan,b.status,new Date()];
    if(i>=0){
      s.getRange(i+2,1,1,13).setValues([r]);
      if(links.length)s.getRange(i+2,14).setValue(links.join('\n'));
      if(batal)s.getRange(i+2,15,1,2).clearContent()}
    else{r.push(links.join('\n'),'','');s.appendRow(r)}
    return json_({ok:true,foto:links})
  }catch(err){return json_({ok:false,error:String(err)})}
  finally{kunci.releaseLock()}}
function doGet(e){
  var p=e.parameter,data=baris_(lembar_());
  if(p.mode==='foto'){
    var foto=[];
    data.forEach(function(r){
      if(String(r[0])!==p.id)return;
      String(r[13]||'').split('\n').forEach(function(u){
        var m=u.match(/\/d\/([\w-]+)/);if(!m)return;
        try{var blob=DriveApp.getFileById(m[1]).getBlob();
          foto.push('data:image/jpeg;base64,'+Utilities.base64Encode(blob.getBytes()))}catch(err){}})});
    return json_({ok:true,foto:foto})}
  var items=data.map(function(r){return {id:String(r[0]),tanggal:teks_(r[1],'yyyy-MM-dd'),jam:teks_(r[2],'HH:mm'),shift:r[3],petugas:r[4],regu:r[5],area:r[6],jenis:r[7],risiko:r[8],uraian:String(r[9]),tindakan:String(r[10]),status:r[11],foto:String(r[13]||''),batal:r[11]==='Dibatalkan'}})
  .filter(function(x){
    if(p.mode==='terbuka')return x.status==='Perlu tindak lanjut';
    if(p.mode==='bulan')return x.tanggal.indexOf(p.bulan)===0;
    return x.tanggal===p.tanggal});
  return json_({ok:true,items:items})}
