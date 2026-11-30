// Tempel di Google Sheet: Ekstensi > Apps Script. Tab sheet bernama RSVP.
// Baris 1: Waktu | Nama | Kehadiran | Jumlah | Ucapan
const SHEET='RSVP';
const clean=v=>{v=String(v||'').slice(0,500);return /^[=+\-@]/.test(v)?"'"+v:v};
function doPost(e){
  const sh=SpreadsheetApp.getActive().getSheetByName(SHEET),p=e.parameter;
  sh.appendRow([new Date(),clean(p.nama),clean(p.status),clean(p.jumlah),clean(p.ucapan)]);
  return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
}
function doGet(){
  const sh=SpreadsheetApp.getActive().getSheetByName(SHEET);
  const rows=sh.getDataRange().getValues().slice(1).filter(r=>r[4]).reverse().slice(0,50)
    .map(r=>({nama:r[1],status:r[2],ucapan:r[4]}));
  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}
