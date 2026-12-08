var NAMA='Temuan',FOLDER='Foto Temuan Security';
var HEAD=['ID','Tanggal','Jam','Shift','Petugas','Regu','Area','Jenis temuan','Risiko','Uraian','Tindakan','Status','Diperbarui','Foto'];
function lembar_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(NAMA);
  if(!s){s=ss.insertSheet(NAMA);s.appendRow(HEAD);s.setFrozenRows(1);s.getRange('A:C').setNumberFormat('@');s.getRange('A1:N1').setFontWeight('bold')}
  if(s.getRange(1,14).getValue()!=='Foto')s.getRange(1,14).setValue('Foto').setFontWeight('bold');
  return s}
function folder_(){var it=DriveApp.getFoldersByName(FOLDER);return it.hasNext()?it.next():DriveApp.createFolder(FOLDER)}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doPost(e){
  var kunci=LockService.getScriptLock();kunci.waitLock(20000);
  try{
    var b=JSON.parse(e.postData.contents),s=lembar_(),n=s.getLastRow(),
        ids=n>1?s.getRange(2,1,n-1,1).getValues().map(function(r){return String(r[0])}):[],
        i=ids.indexOf(b.id);
    if(b.action==='delete'){if(i>=0)s.deleteRow(i+2);return json_({ok:true})}
    var links=[];
    if(b.foto&&b.foto.length){
      var f=folder_();
      b.foto.forEach(function(d,k){
        var blob=Utilities.newBlob(Utilities.base64Decode(d.split(',')[1]),'image/jpeg',b.tanggal+'_'+b.id+'_'+(k+1)+'.jpg');
        links.push(f.createFile(blob).getUrl())})}
    var r=[b.id,b.tanggal,b.jam,b.shift,b.petugas,b.regu,b.area,b.jenis,b.risiko,b.uraian,b.tindakan,b.status,new Date()];
    if(i>=0){s.getRange(i+2,1,1,13).setValues([r]);if(links.length)s.getRange(i+2,14).setValue(links.join('\n'))}
    else{r.push(links.join('\n'));s.appendRow(r)}
    return json_({ok:true,foto:links})
  }catch(err){return json_({ok:false,error:String(err)})}
  finally{kunci.releaseLock()}}
function doGet(e){
  var s=lembar_(),n=s.getLastRow(),tgl=e.parameter.tanggal,
      v=n>1?s.getRange(2,1,n-1,14).getValues():[],items=[];
  v.forEach(function(r){if(String(r[1])===tgl)items.push({id:String(r[0]),tanggal:String(r[1]),jam:String(r[2]),shift:r[3],petugas:r[4],regu:r[5],area:r[6],jenis:r[7],risiko:r[8],uraian:r[9],tindakan:r[10],status:r[11],foto:String(r[13]||'')})});
  return json_({ok:true,items:items})}
