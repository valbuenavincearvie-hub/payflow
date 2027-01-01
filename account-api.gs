var SALT='3ace82696c59e68e';
var UH=['User ID','Name','Email','Status','Created','Last Seen','Backups','Data Size (KB)','Code Used','Code Was For','Auth Hash','Username','Username Auth Hash'];
var CH=['Code','For','Status','Used By','Used At'];
var DH=['User ID','Part','Updated','Encrypted Data'];
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function sh(n,h){
  var s=SpreadsheetApp.getActive(),x=s.getSheetByName(n);
  if(!x){
    x=s.insertSheet(n);
    x.getRange(1,1,1,h.length).setValues([h]).setFontWeight('bold').setBackground('#0d9488').setFontColor('#ffffff');
    x.setFrozenRows(1);
    if(n==='Users'){x.getRange('D2:D1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Active','Blocked','Delete'],true).build());}
    if(n==='Data'){x.getRange('D:D').setNumberFormat('@');}
  }
  return x;
}
function setup(){
  var us=sh('Users',UH);sh('Codes',CH);sh('Data',DH);
  var headers=us.getRange(1,1,1,Math.max(1,us.getLastColumn())).getValues()[0];
  ['Username','Username Auth Hash'].forEach(function(h){
    if(headers.indexOf(h)<0){var c=us.getLastColumn()+1;us.getRange(1,c).setValue(h);headers[c-1]=h;}
  });
}
function onOpen(){
  SpreadsheetApp.getUi().createMenu('Pay Flow')
    .addItem('Make 5 access codes','makeCodes').addSeparator()
    .addItem('Block selected users','blockSel').addItem('Unblock selected users','unblockSel')
    .addItem('Delete selected users','deleteSel').addToUi();
}
function makeCodes(){
  setup();var cs=sh('Codes',CH),ab='ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for(var i=0;i<5;i++){var c='PAY';for(var g=0;g<2;g++){c+='-';for(var k=0;k<4;k++)c+=ab.charAt(Math.floor(Math.random()*ab.length));}cs.appendRow([c,'','Unused','','']);}
}
function selRows(){
  var s=SpreadsheetApp.getActiveSheet();if(s.getName()!=='Users')return null;
  var r=s.getActiveRange(),a=r.getRow(),b=a+r.getNumRows()-1,o=[];
  for(var i=Math.max(a,2);i<=b;i++)o.push(i);
  return {s:s,rows:o};
}
function setSt(v){
  var x=selRows();
  if(!x||!x.rows.length){SpreadsheetApp.getUi().alert('Open the Users sheet and click the people first.');return;}
  x.rows.forEach(function(r){x.s.getRange(r,4).setValue(v);});
}
function blockSel(){setSt('Blocked');}
function unblockSel(){setSt('Active');}
function deleteSel(){
  var x=selRows(),ui=SpreadsheetApp.getUi();
  if(!x||!x.rows.length){ui.alert('Open the Users sheet and click the people first.');return;}
  if(ui.alert('Delete '+x.rows.length+' account(s) and their saved data? This cannot be undone.',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  for(var i=x.rows.length-1;i>=0;i--){purge(x.s.getRange(x.rows[i],1).getValue());x.s.deleteRow(x.rows[i]);}
}
function purge(uid){
  var ds=sh('Data',DH),dr=ds.getDataRange().getValues();
  for(var k=dr.length-1;k>=1;k--){if(String(dr[k][0])===String(uid))ds.deleteRow(k+1);}
}
function onEdit(e){
  try{
    var r=e.range,s=r.getSheet();
    if(s.getName()!=='Users'||r.getColumn()!==4||r.getRow()<2||r.getNumRows()!==1)return;
    if(String(r.getValue()).toLowerCase()!=='delete')return;
    purge(s.getRange(r.getRow(),1).getValue());s.deleteRow(r.getRow());
  }catch(x){}
}
function hash(a){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,SALT+a));}
function count(k){return +(CacheService.getScriptCache().get(k)||0);}
function bump(k,sec){CacheService.getScriptCache().put(k,String(count(k)+1),sec);}
function resetKey(email){return 'reset_'+hash(email).replace(/[^A-Za-z0-9]/g,'');}
function requestPasswordReset(email){
  email=String(email||'').trim().toLowerCase();
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return {ok:false,error:'Enter a valid email address.'};
  var cache=CacheService.getScriptCache(),key=resetKey(email);
  if(cache.get('reset_wait_'+key))return {ok:true};
  cache.put('reset_wait_'+key,'1',60);
  bump('reset_requests_'+key,3600);
  if(count('reset_requests_'+key)>3)return {ok:true};
  var us=sh('Users',UH),rows=us.getDataRange().getValues(),u=null;
  for(var i=1;i<rows.length;i++){
    if(String(rows[i][2]).trim().toLowerCase()===email){u=rows[i];break;}
  }
  if(!u||String(u[3])!=='Active')return {ok:true};
  var code=Utilities.getUuid().replace(/-/g,'').toUpperCase();
  try{
    MailApp.sendEmail({
      to:email,
      subject:'Pay Flow password reset code',
      body:'Your Pay Flow password reset code is:\n\n'+code+'\n\nIt expires in 15 minutes. If you did not request this, you can ignore this email.'
    });
  }catch(err){
    return {ok:false,error:'Could not send the reset email. Email delivery may need authorization in the Apps Script project.'};
  }
  cache.put('reset_code_'+key,hash(email+':'+code),900);
  cache.put('reset_failures_'+key,'0',900);
  return {ok:true};
}
function resetPassword(q){
  var email=String(q.email||'').trim().toLowerCase(),code=String(q.resetCode||'').trim().toUpperCase();
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)||!code||!q.auth)return {ok:false,error:'Enter the email, reset code, and new password.'};
  var cache=CacheService.getScriptCache(),key=resetKey(email),saved=cache.get('reset_code_'+key),failKey='reset_failures_'+key;
  if(!saved||count(failKey)>=5)return {ok:false,error:'That reset code is invalid or expired. Request a new code.'};
  if(saved!==hash(email+':'+code)){
    bump(failKey,900);
    if(count(failKey)>=5)cache.remove('reset_code_'+key);
    return {ok:false,error:'That reset code is invalid or expired. Request a new code.'};
  }
  var us=sh('Users',UH),rows=us.getDataRange().getValues(),idx=-1,i;
  for(i=1;i<rows.length;i++){if(String(rows[i][2]).trim().toLowerCase()===email){idx=i;break;}}
  if(idx<0||String(rows[idx][3])!=='Active')return {ok:false,error:'That reset code is invalid or expired. Request a new code.'};
  var u=rows[idx],username=String(u[11]||''),newUsername=String(q.username||'').trim();
  if(newUsername&&!/^[a-zA-Z0-9_]{3,20}$/.test(newUsername))return {ok:false,error:'Username must be 3–20 letters, numbers, or underscores.'};
  if(newUsername&&newUsername.toLowerCase()!==username.toLowerCase())return {ok:false,error:'Enter the username already on this account, or leave it blank and sign in by email.'};
  if(newUsername&&!q.usernameAuth)return {ok:false,error:'Missing username password proof.'};
  purge(u[0]);
  us.getRange(idx+1,6,1,3).setValues([[new Date(),0,0]]);
  us.getRange(idx+1,11,1,3).setValues([[hash(q.auth),username,newUsername?hash(q.usernameAuth):'']]);
  cache.remove('reset_code_'+key);
  cache.remove(failKey);
  cache.remove('f_'+email);
  return {ok:true,email:email,name:String(u[1]||''),username:username};
}
function handle(q){
  setup();
  if(q.action==='requestPasswordReset')return requestPasswordReset(q.email);
  if(q.action==='resetPassword')return resetPassword(q);
  var id=String(q.email||'').trim(),em=id.toLowerCase();
  if(!id||!q.auth)return {ok:false,error:'Missing email or password.'};
  var us=sh('Users',UH),rows=us.getDataRange().getValues(),idx=-1,byUsername=false,i;
  for(i=1;i<rows.length;i++){if(String(rows[i][2]).trim().toLowerCase()===em){idx=i;break;}}
  if(idx<0){
    for(i=1;i<rows.length;i++){if(String(rows[i][11]||'').trim().toLowerCase()===em){idx=i;byUsername=true;break;}}
  }
  if(q.action==='signup'){
    var email=String(q.email||'').trim().toLowerCase(),username=String(q.username||'').trim();
    if(count('signupfail')>=20)return {ok:false,error:'Sign up is paused for a while. Try again later.'};
    if(idx>-1)return {ok:false,error:'That email or username already has an account. Use Sign In.'};
    if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return {ok:false,error:'Enter a valid email.'};
    if(!/^[a-zA-Z0-9_]{3,20}$/.test(username))return {ok:false,error:'Username must be 3–20 letters, numbers, or underscores.'};
    for(i=1;i<rows.length;i++){if(String(rows[i][11]||'').trim().toLowerCase()===username.toLowerCase())return {ok:false,error:'That username is already taken.'};}
    if(!q.usernameAuth)return {ok:false,error:'Missing username password proof.'};
    var cs=sh('Codes',CH),cr=cs.getDataRange().getValues(),ci=-1,code=String(q.code||'').trim().toLowerCase();
    for(i=1;i<cr.length;i++){if(String(cr[i][0]).toLowerCase()===code&&String(cr[i][2])==='Unused'){ci=i;break;}}
    if(ci<0){bump('signupfail',3600);return {ok:false,error:'That access code is not valid or was already used.'};}
    var uid=Utilities.getUuid(),now=new Date(),nm=String(q.name||'').trim();
    us.appendRow([uid,nm,email,'Active',now,now,0,0,String(cr[ci][0]),String(cr[ci][1]||''),hash(q.auth),username,hash(q.usernameAuth)]);
    cs.getRange(ci+1,3,1,3).setValues([['Used',email,now]]);
    return {ok:true,uid:uid,name:nm,email:email,username:username};
  }
  if(idx<0)return {ok:false,error:'Wrong email or username or password.'};
  var failKey='f_'+(idx>-1?String(rows[idx][2]).trim().toLowerCase():em);
  if(count(failKey)>=5)return {ok:false,error:'Too many wrong tries. Wait 10 minutes.'};
  var u=rows[idx],expected=byUsername?u[12]:u[10];
  if(String(expected)!==hash(q.auth)){bump(failKey,600);return {ok:false,error:'Wrong email or username or password.'};}
  if(String(u[3]).toLowerCase()==='delete'){purge(u[0]);us.deleteRow(idx+1);return {ok:false,error:'This account was removed.'};}
  if(String(u[3])!=='Active')return {ok:false,error:'This account has been blocked. Contact the owner.'};
  CacheService.getScriptCache().remove(failKey);
  us.getRange(idx+1,6).setValue(new Date());
  var ds=sh('Data',DH),uidv=String(u[0]);
  if(q.action==='login')return {ok:true,uid:uidv,name:String(u[1]),email:String(u[2]),username:String(u[11]||'')};
  if(q.action==='setUsername'){
    var username=String(q.username||'').trim();
    if(!/^[a-zA-Z0-9_]{3,20}$/.test(username))return {ok:false,error:'Username must be 3–20 letters, numbers, or underscores.'};
    for(i=1;i<rows.length;i++){if(i!==idx&&String(rows[i][11]||'').trim().toLowerCase()===username.toLowerCase())return {ok:false,error:'That username is already taken.'};}
    if(!q.usernameAuth)return {ok:false,error:'Missing username password proof.'};
    us.getRange(idx+1,12,1,2).setValues([[username,hash(q.usernameAuth)]]);
    return {ok:true,username:username};
  }
  if(q.action==='delete'){purge(uidv);us.deleteRow(idx+1);return {ok:true};}
  if(q.action==='push'){
    var dr=ds.getDataRange().getValues(),k;
    for(k=dr.length-1;k>=1;k--){if(String(dr[k][0])===uidv)ds.deleteRow(k+1);}
    var b=String(q.blob||''),n=0,t=new Date();
    for(k=0;k<b.length;k+=45000){ds.appendRow([uidv,n,t,b.slice(k,k+45000)]);n++;}
    us.getRange(idx+1,7,1,2).setValues([[(+u[6]||0)+1,Math.round(b.length/1024)]]);
    return {ok:true};
  }
  if(q.action==='pull'){
    var parts=ds.getDataRange().getValues().slice(1).filter(function(r){return String(r[0])===uidv;}).sort(function(a,c){return a[1]-c[1];});
    return {ok:true,blob:parts.map(function(r){return String(r[3]);}).join('')};
  }
  return {ok:false,error:'Unknown request.'};
}
function doPost(e){
  var lock=LockService.getScriptLock();
  try{lock.waitLock(20000);return out(handle(JSON.parse(e.postData.contents)));}
  catch(err){return out({ok:false,error:String(err)});}
  finally{try{lock.releaseLock();}catch(x){}}
}
