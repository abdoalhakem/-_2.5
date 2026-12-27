const USER='eng mohamed osman', PASS='01116452967';
const COLS=['date','type','group','name','phone','area','pay','from','op','amount','note','shot'];
function doPost(e){
  try{
    const d=JSON.parse(e.postData.contents), sh=SpreadsheetApp.getActive().getSheets()[0];
    if(d.action==='list'){
      if(d.user.toLowerCase()!==USER||d.pass!==PASS) return out({ok:false,error:'بيانات الدخول غلط'});
      const rows=sh.getDataRange().getDisplayValues().filter(r=>r[1]).map(r=>Object.fromEntries(COLS.map((c,i)=>[c,r[i]])));
      return out({ok:true,rows:rows});
    }
    if(d.shot){
      const blob=Utilities.newBlob(Utilities.base64Decode(d.shot.split(',')[1]),'image/jpeg',Date.now()+'.jpg');
      d.shot=DriveApp.createFile(blob).getUrl();
    }
    d.date=new Date().toISOString();
    sh.appendRow(COLS.map(c=>d[c]?"'"+String(d[c]).slice(0,500):''));
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),'طلب جديد','اذهب إلى الإدارة: '+(d.name||''));
    return out({ok:true});
  }catch(err){return out({ok:false,error:String(err)});}
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
