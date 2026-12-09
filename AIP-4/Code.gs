const messages_ = {
  "1": "この端末は修理中です。別の端末を選んでください。",
  "2": "現在貸出可能な端末はありません。",
  "3": "貸出対象のPCを選び直してください。",
  "4": "この端末は廃棄済みです。別の端末を選んでください。",
  "5": "社員IDを確認できないため、操作をキャンセルしました。",
  "6": "退職済みのため貸出できません。",
  "7": "休職中のため貸出できません。",
  "8": "この端末はすでに貸し出されています。",
  "9": "処理中です。貸出状況を確認してください。",
  "10": "本日以降の正しい日付を入力してください。",
  "11": "返却予定日を入力してください。",
  "12": "利用目的を入力してください。",
  "13": "利用目的は100文字以内で入力してください。",
  "14": "該当する貸出記録がありません。",
  "15": "この端末はすでに返却されています。",
  "16": "返却期限を過ぎています。速やかに返却してください。",
  "17": "延滞中の端末を返却してから申請してください。",
  "18": "通信が切断されました。再接続後に貸出状況を確認してください。",
  "19": "本人確認ができないため、操作をキャンセルしました。",
  "20": "処理を完了できませんでした。再申請せず管理者にお問い合わせください。"
};
const headers_ = {
 devices: ['id','asset_no','model_name','device_type','status','purchased_at'],
 lendings: ['id','device_id','user_id','lent_at','due_date','returned_at','purpose'],
 employees: ['id','name','department','employment_status']
};

function setupAIP4() {
  const ss = SpreadsheetApp.create('AIP-4 TEST '+new Date().toISOString());
  initialize_(ss);
  PropertiesService.getScriptProperties().setProperty('AIP4_TEST_BOOK',ss.getId());
  console.log(ss.getUrl());
}
function initialize_(ss){
  if (Object.keys(headers_).some(name => ss.getSheetByName(name)))
    throw Error('既存のシートを保護するため停止しました。新しい空のファイルで実行してください。');
  const first = ss.getSheets()[0];
  if (ss.getSheets().length !== 1 || first.getLastRow()) throw Error('新しい空のファイルで実行してください。');
  ss.setSpreadsheetTimeZone('Asia/Tokyo');
  const data = {devices: [], lendings: [], employees: [
    [1011,'相沢','開発部','ACTIVE'],[1024,'井上','開発部','ACTIVE'],
    [1033,'上田','営業部','LEAVE'],[1042,'遠藤','営業部','RETIRED'],[1055,'大川','管理部','ACTIVE']
  ]};
  for(let i=1;i<=20;i++){
    const group = i<=4?0:i<=9?1:i<=14?2:3;
    const status = i===4?'REPAIR':i===10?'DISPOSED':[3,5,7,9,12,14,15,18].includes(i)?'LENT':'AVAILABLE';
    const date = i===10?'2019-09-01':['2021-04-01','2022-03-15','2023-06-20','2024-08-05'][group];
    data.devices.push([i,'PC-'+String(i).padStart(4,'0'),'ノート '+ 'ABCD'[group],'LAPTOP',status,new Date(date+'T00:00:00+09:00')]);
  }
  for(const name of Object.keys(headers_)){
    const sheet = name==='devices'?first.setName(name):ss.insertSheet(name);
    const rows = [headers_[name],...data[name]];
    sheet.getRange(1,1,rows.length,rows[0].length).setValues(rows);
    sheet.getRange(1,1,1,rows[0].length).setBackground('#154764').setFontColor('white').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1,rows[0].length,160);
  }
  const props=PropertiesService.getScriptProperties();
  for(const d of data.devices) if(d[4]==='LENT') props.setProperty(key_(ss,d[0]),'初期台帳に対応行なし');
  console.log('準備完了：端末20台、社員5人、貸出記録0件');
}

function fail_(n){return {ok:false,message:messages_[n]};}
function dateKey_(d){
  return d instanceof Date ? Utilities.formatDate(d,'Asia/Tokyo','yyyy-MM-dd') : String(d||'').trim();
}
function validDate_(s){
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s+'T00:00:00Z');
  return Number.isFinite(d.getTime()) && d.toISOString().slice(0,10)===s;
}

function key_(ss,id){return 'hold:'+ss.getId()+':'+id;}
function rows_(ss,name){
  const rows=ss.getSheetByName(name).getDataRange().getValues();
  if(JSON.stringify(rows.shift())!==JSON.stringify(headers_[name])) throw Error('見出し不一致');
  return rows;
}
function lendDevice(assetNo,userId,dueDate,purpose){
  if(!validId_(userId)) return fail_(5);
  try{
    const props=PropertiesService.getScriptProperties();
    const ss=SpreadsheetApp.openById(props.getProperty('AIP4_TEST_BOOK'));
    return request_(ss,props,()=>{
      const email=Session.getActiveUser().getEmail().trim().toLowerCase();
      return email && props.getProperty('employee:'+email);
    },assetNo,userId,dueDate,purpose);
  }catch(e){console.error(String(e));return fail_(20);}
}
function validId_(id){
  return ['number','string'].includes(typeof id) && /^[1-9]\d*$/.test(String(id).trim()) && Number.isSafeInteger(Number(id));
}
function request_(ss,props,login,assetNo,userId,dueDate,purpose){
  if(!validId_(userId)) return fail_(5);
  const asset=String(assetNo||'').trim(), uid=Number(userId);
  function validate(){
    const users=rows_(ss,'employees').filter(r=>r[0]===uid);
    if(users.length!==1) return fail_(5);
    try{if(String(login())!==String(uid)) return fail_(19);}catch(e){return fail_(19);}
    const all=rows_(ss,'devices'), matches=all.filter(d=>d[1]===asset);
    if(!asset || asset.length>20 || !matches.length) return fail_(3);
    const d=matches[0];
    if(matches.length!==1 || all.filter(x=>x[0]===d[0]).length!==1) return conflict_();
    if(d[3]!=='LAPTOP') return fail_(3);
    const due=dateKey_(dueDate), reason=typeof purpose==='string'?purpose.trim():'';
    if(!due) return fail_(11);
    if(!reason) return fail_(12);
    const now=new Date(), today=dateKey_(now);
    if(!validDate_(due)||due<today) return fail_(10);
    if(Array.from(reason).length>100) return fail_(13);
    if(users[0][3]==='RETIRED') return fail_(6);
    if(users[0][3]==='LEAVE') return fail_(7);
    if(users[0][3]!=='ACTIVE') return fail_(5);
    return {d,index:all.indexOf(d)+2,due,reason,now,today};
  }
  const pre=validate();
  if(pre.ok===false) return pre;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(3000)) return fail_(9);
  try{
    const v=validate();
    if(v.ok===false) return v;
    const {d,index,due,reason,now,today}=v;
    const loans=rows_(ss,'lendings'), open=loans.filter(r=>!r[5]);
    const key=key_(ss,d[0]);
    if(open.filter(r=>Number(r[1])===d[0]).length!==(d[4]==='LENT'?1:0)){
      if(!props.getProperty(key)) props.setProperty(key,'台帳不一致');
      alert_(asset,'台帳不一致',key);
      return conflict_();
    }
    if(props.getProperty(key)) return fail_(20);
    if(d[4]==='REPAIR') return fail_(1);
    if(d[4]==='DISPOSED') return fail_(4);
    if(d[4]==='LENT') return fail_(8);
    if(d[4]!=='AVAILABLE') return fail_(20);
    if(open.some(r=>Number(r[2])===uid&&!validDate_(dateKey_(r[4])))) return conflict_();
    if(overdue_(open,uid,today)) return fail_(17);
    const id=loans.reduce((max,r)=>Math.max(max,Number(r[0])),0)+1;
    if(!Number.isSafeInteger(id)) return fail_(20);
    const row=[id,d[0],uid,new Date(Math.floor(+now/1000)*1000),new Date(due+'T00:00:00+09:00'),'',reason];
    if(!saveLoan_(ss,props,index,row,asset)) return fail_(20);
    return {ok:true,message:asset+' を貸し出しました。返却予定日は '+due+' です。'};
  }finally{lock.releaseLock();}
}
function conflict_(){return {ok:false,message:'記録が一致しません。管理者にお問い合わせください。'};}
function overdue_(rows,uid,today){
  return rows.some(r=>!r[5]&&Number(r[2])===uid&&dateKey_(r[4])<today);
}
function candidates_(ss,props){
  const loans=rows_(ss,'lendings');
  const list=rows_(ss,'devices').filter(d=>d[3]==='LAPTOP'&&d[4]==='AVAILABLE'&&!props.getProperty(key_(ss,d[0]))&&!loans.some(r=>!r[5]&&Number(r[1])===d[0]));
  return list.length?list.map(d=>d[1]):fail_(2);
}
function alert_(asset,error,key){
  console.error(JSON.stringify({asset,time:new Date(),error:String(error),recovery:'保留',key}));
}
function saveLoan_(ss,props,index,row,asset){
  const key=key_(ss,row[1]), ledger=ss.getSheetByName('lendings');
  const target=ledger.getRange(ledger.getLastRow()+1,1,1,7);
  const device=ss.getSheetByName('devices').getRange(index,1,1,5);
  const status=ss.getSheetByName('devices').getRange(index,5);
  function state(){
    const d=device.getValues()[0];
    if(d[0]!==row[1]||d[1]!==asset) throw Error('端末行変更');
    return d[4];
  }
  function mine(){
    const r=target.getValues()[0];
    return r[0]===row[0]&&r[1]===row[1]&&r[2]===row[2]&&Math.abs(+r[3]-row[3])<5&&
      dateKey_(r[4])===dateKey_(row[4])&&r[5]===''&&r[6]===row[6];
  }
  const active=()=>rows_(ss,'lendings').filter(r=>Number(r[1])===row[1]&&!r[5]);
  if(!target.isBlank()||state()!=='AVAILABLE') return false;
  props.setProperty(key,JSON.stringify({asset,loan:row[0],time:row[3]}));
  let attempted=false;
  try{
    const data=row.slice();
    if(/^[=']/.test(data[6])) data[6]="'"+data[6];
    target.setValues([data]);
    SpreadsheetApp.flush();
    if(!mine()||state()!=='AVAILABLE') throw Error('台帳確認失敗');
    attempted=true;
    status.setValue('LENT');
    SpreadsheetApp.flush();
    if(!mine()||state()!=='LENT'||active().length!==1) throw Error('保存確認失敗');
    props.deleteProperty(key);
    return true;
  }catch(e){
    try{
      const current=state();
      if(!target.isBlank()&&!mine()) throw Error('別の記録あり');
      if(active().some(r=>r[0]!==row[0])) throw Error('別の未返却あり');
      if(attempted&&current==='LENT'&&mine()) status.setValue('AVAILABLE');
      if(mine()) target.clearContent();
      SpreadsheetApp.flush();
      if(!target.isBlank()||state()!=='AVAILABLE'||active().length) throw Error('復旧未確認');
      props.deleteProperty(key);
    }catch(err){alert_(asset,String(e)+' / '+err,key);}
    return false;
  }
}


// 毎回、新規ファイルだけで実シートへの書込を確認する。本人照合のみ模擬。
function testLendDeviceSuite(){
  const ss=SpreadsheetApp.create('AIP-4 GAS TEST '+new Date().toISOString());
  console.log(ss.getUrl());
  initialize_(ss);
  const props=PropertiesService.getScriptProperties();
  const run=(id,login)=>request_(ss,props,()=>login,'PC-0001',id,dateKey_(new Date()),'研修');
  for(const [id,login,n] of [['','',5],[1011,'',19],[1011,1024,19],[1011,1011,0],[1024,1024,8]]){
    const r=run(id,login);
    const count=rows_(ss,'lendings').length,status=rows_(ss,'devices')[0][4];
    const expected=n===0||n===8?1:0;
    console.log(JSON.stringify({id,login,n,r,count,status}));
    if(r.ok!==(n===0)||(n&&r.message!==messages_[n])||count!==expected||status!==(expected?'LENT':'AVAILABLE')) throw Error('FAIL '+n);
  }
  console.log('GAS 実シート 5/5 PASS（本人照合は模擬）');
}
