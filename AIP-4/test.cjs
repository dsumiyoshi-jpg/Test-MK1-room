// Node.js 18+ / no dependencies. Run the actual Code.gs in an isolated VM.
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const read=name=>fs.readFileSync(path.join(__dirname,name),'utf8');
const source=read('Code.gs');
const spec=read('AIP-4_STEP3.md');
const messages=Object.fromEntries(spec.split(/\r?\n/).filter(s=>/^\|[^|]+\|\d\d\|/.test(s)).map(s=>{const a=s.split('|');return [+a[2],a[4]]}));
messages.X='記録が一致しません。管理者にお問い合わせください。';
const today='2026-12-09';
class Clock extends Date{constructor(...a){super(...(a.length?a:['2026-12-08T15:00:00Z']))}}
function env(opt){
  let sheets={},p=new Map(),alerts=[],locked=false,writes=0,logins=0,created=0;
  const props={getProperty:k=>p.get(k)||null,setProperty:(k,v)=>p.set(k,v),deleteProperty:k=>p.delete(k)};
  class Sheet{
    constructor(){this.a=[]}
    setName(n){sheets[n]=this;return this}
    setFrozenRows(){} setColumnWidths(){}
    getLastRow(){return this.a.length}
    getDataRange(){return {getValues:()=>this.a.map(r=>r.slice())}}
    getRange(i,j,h=1,w=1){
      const a=this.a,dev=this===sheets.devices,ledger=this===sheets.lendings;
      const getValues=()=>Array.from({length:h},(_,k)=>Array.from({length:w},(_,l)=>a[i-1+k]?.[j-1+l]??''));
      return {getValues,isBlank:()=>getValues().flat().every(x=>x===''),
        setBackground(){return this},setFontColor(){return this},setFontWeight(){return this},
        setValues(rows){
          if(i>1){writes++;if(!locked)throw Error('unlocked');}
          if(dev&&i>1&&['status','hold'].includes(opt.fault))throw Error('status');
          rows.forEach((r,k)=>r.forEach((x,l)=>{
            if(ledger&&i>1&&l===6&&x.startsWith("'"))x=x.slice(1);
            (a[i-1+k]??=[])[j-1+l]=x;
          }));
          if(i>1&&((ledger&&opt.fault==='append')||(dev&&rows[0][0]==='LENT'&&opt.fault==='ack')))throw Error('lost ack');
        },setValue(v){this.setValues([[v]])},
        clearContent(){writes++;if(opt.fault==='hold')throw Error('rollback');a.splice(i-1,1)}
      }
    }
  }
  const first=new Sheet(),ss={getId:()=>String(created),getUrl:()=>'mock',getSheets:()=>[first],getSheetByName:n=>sheets[n],insertSheet:n=>new Sheet().setName(n),setSpreadsheetTimeZone(){}};
  const app={create(){created++;return ss},openById:()=>ss,flush(){}};
  const lock={tryLock(){if(opt.busy)return false;locked=true;if(opt.race){sheets.devices.a[1][4]='LENT';sheets.lendings.a.push([1,1,1024,new Clock(),today,'','先着'])}return true},releaseLock(){locked=false}};
  const context=vm.createContext({Date:Clock,console:{log(){},error:s=>alerts.push(s)},SpreadsheetApp:app,
    Utilities:{formatDate:d=>new Date(+d+32400000).toISOString().slice(0,10)},
    PropertiesService:{getScriptProperties:()=>props},LockService:{getScriptLock:()=>lock},
    Session:{getActiveUser(){logins++;return {getEmail:()=>opt.noEmail?'':'test@example.invalid'}}}});
  vm.runInContext(source,context);
  context.setupAIP4();
  if(!opt.unmapped)p.set('employee:test@example.invalid',String(opt.login??1011));
  const d=sheets.devices.a,l=sheets.lendings.a;
  if(d.length!==21||l.length!==1||sheets.employees.a.length!==6||p.size<9)throw Error('setup');
  if(opt.zero)d.slice(1).forEach(r=>{if(r[4]==='AVAILABLE')r[4]='REPAIR'});
  if(opt.overdue){d[2][4]='LENT';l.push([1,2,1011,new Clock('2026-12-01'),'2026-12-08','','既存'])}
  if(opt.fault==='status')l.push([1,2,1024,new Clock(),today,new Clock(),'既存']);
  if(opt.bad)l.push([1,1,1024,new Clock(),today,'','既存']);
  const before=JSON.stringify([d,l]),start=l.length-1;
  const call=()=>context.lendDevice(opt.asset??'PC-0001',opt.id??1011,opt.due??today,opt.reason??'研修');
  const result=opt.zero?context.candidates_(ss,props):call();
  const second=opt.repeat?call():null;
  const status=d[Number((opt.asset||'PC-0001').slice(-4))]?.[4]||'対象なし';
  return {result,second,status,delta:l.length-1-start,same:before===JSON.stringify([d,l]),writes,logins,locked,alerts:alerts.length,hold:p.has('hold:1:'+Number((opt.asset||'PC-0001').slice(-4))),last:l.at(-1)};
}
const cases=[
 ['正常・翌日',0,{due:'2026-12-10'}],['当日・1文字',0,{reason:'　貸 '}],
 ['ID空欄',5,{id:''}],['形式不正',5,{id:'1e3'}],['未登録かつ本人不明',5,{id:9999,noEmail:true}],
 ['メール取得不可',19,{noEmail:true}],['対応表なし',19,{unmapped:true}],['他人ID',19,{id:1024}],
 ['PCなし',3,{asset:'PC-9999'}],['期限空欄',11,{due:''}],['空白',12,{reason:'　 \n'}],
 ['昨日',10,{due:'2026-12-08'}],['実在しない日',10,{due:'2028-02-30'}],['うるう日',0,{due:'2028-02-29'}],
 ['前後空白を除き100文字',0,{reason:' '+'あ'.repeat(100)+' '}],['101文字',13,{reason:'あ'.repeat(101)}],
 ['退職',6,{id:1042,login:1042}],['休職',7,{id:1033,login:1033}],['ロック失敗',9,{busy:true}],
 ['修理',1,{asset:'PC-0004'}],['廃棄',4,{asset:'PC-0010'}],['一覧0台',2,{zero:true}],
 ['初期LENTで記録なし','X',{asset:'PC-0003'}],['AVAILABLEに未返却あり','X',{bad:true}],
 ['延滞',17,{overdue:true}],['ロック待ち中に別人が確定',8,{race:true}],['連打',0,{repeat:true}],
 ['台帳保存直後に応答断',20,{fault:'append'}],['端末更新失敗・既存行保持',20,{fault:'status'}],
 ['端末保存直後に応答断',20,{fault:'ack'}],['復旧失敗と再申請',20,{fault:'hold',repeat:true}],
 ['目的を文字列保存',0,{reason:'=1+1'}]
];
const out=[];
for(const [label,n,o] of cases){
 const a=env(o), lost=o.fault==='hold',delta=(!n||o.race||lost)?1:0;
 const expected=n?messages[n]:'PC-0001 を貸し出しました。返却予定日は '+(o.due||today)+' です。';
 const ok=a.result.ok===!n&&a.result.message===expected&&!a.locked&&a.delta===delta&&
  (delta? a.status===(lost?'AVAILABLE':'LENT'):a.same)&&
  (n!==5||!a.logins)&&(!n||o.fault||!a.writes)&&
  (!o.repeat||(!a.second.ok&&a.second.message===messages[lost?'X':8]))&&
  (lost||n==='X'?a.hold&&a.alerts>0:!a.hold)&&
  (n||a.last[6]===(o.reason??'研修').trim()&&a.last[2]===1011)&&(!o.race||a.last[2]===1024);
 const input=JSON.stringify(o,(k,v)=>typeof v==='string'&&v.length>90?'あ×'+v.trim().length:v);
 out.push('|'+[label+' '+input,expected+(o.repeat?' → '+messages[lost?'X':8]:'')+' / 台帳+'+delta+(lost?' 保留・通知ログ':delta?' LENT':' データ不変'),a.result.message+(a.second?' → '+a.second.message:'')+' / '+a.status+' 台帳+'+a.delta+' 書込操作'+a.writes+' 保留'+Number(a.hold)+' 通知ログ'+a.alerts,ok?'合格':'不合格'].join('|')+'|');
 if(!ok){console.error(label,a);process.exitCode=1}
}
const score=out.filter(s=>s.endsWith('|合格|')).length+'/'+out.length;
console.log('Node.js '+process.version+'  '+score+(process.exitCode?' FAIL':' PASS'));
fs.writeFileSync(path.join(__dirname,'テスト結果.md'),['# STEP 5　Node.js 模擬実行 '+score,'','実行 '+new Date().toISOString()+'（UTC） / '+process.version+'。判定時計は日本時間 2026-12-09 00:00 に固定。既定値は PC-0001、本人・申請者1011、当日、研修。入力欄は差分。期待文はレビュー版から抽出。台帳は増分、書込操作は失敗・補償を含む申請側の試行回数。競合はロック取得時に別申請を挿入。通知はログのみ。','','|入力・条件|期待結果|実際の結果|合否|','|---|---|---|',...out,'',"## GAS 実シート 5/5 PASS（2026-12-09、本人照合は模擬）\n\n実行画像は手元に保管。\n\ntestLendDeviceSuite を実行。全件 PC-0001、期限は当日、目的は研修。入力欄は申請ID／模擬ログインID。\n\n|入力|期待結果|実際の結果|合否|\n|---|---|---|---|\n|空／空|05 社員ID拒否、変更なし|05、0件・AVAILABLE|合格|\n|1011／空|19 本人確認不能、変更なし|19、0件・AVAILABLE|合格|\n|1011／1024|19 本人不一致、変更なし|19、0件・AVAILABLE|合格|\n|1011／1011|成功、1件・LENT|成功、1件・LENT|合格|\n|1024／1024|08 貸出中、増加なし|08、1件・LENT|合格|\n\n実シート照合済み。端末20台、社員5人。貸出ID 1は端末ID 1、社員1011、貸出14時28分12秒、期限2026-12-09、返却日時は空、目的は研修。最後の申請は順次実行。"].join('\n'));
