// PATCH 쉐도잉 서버 (학생 가입·로그인·학습 기록·원장님 현황판)
const CLASSES_DEFAULT=['Underhobbit 01','Underhobbit 02','Underhobbit 03','Underhobbit 04','호빗 01','Hobbit 01','Hobbit 04','Hobbit 05','Hobbit 06','Dwarf 01','Dwarf 04','Dwarf 05','Dwarf 06','Man 01','Man 03','Man 04','Man 05','기타'];
const P=PropertiesService.getScriptProperties();

function setup(){
  let id=P.getProperty('SHEET_ID'),ss;
  if(id){ss=SpreadsheetApp.openById(id);}else{ss=SpreadsheetApp.create('PATCH 쉐도잉 학습 기록');P.setProperty('SHEET_ID',ss.getId());}
  const need={'학생':['반','이름','상태','가입일','승인일','마지막 접속','메모','비번해시'],
              '진도':['반','이름','회차','레벨','딕테이션 완료','미믹킹 통과','평균 점수','답 보기 횟수','틀린 확인 횟수','미믹킹 시도','마지막 학습','상태JSON'],
              '기록':['시각','반','이름','회차','레벨','단계','문장','종류','값'],
              '반':['반 이름(이 목록이 가입 화면에 나와요)']};
  for(const n in need){let sh=ss.getSheetByName(n);if(!sh){sh=ss.insertSheet(n);}
    if(sh.getLastRow()===0){sh.appendRow(need[n]);sh.setFrozenRows(1);sh.getRange(1,1,1,need[n].length).setFontWeight('bold').setBackground('#FFE200');}}
  const cs=ss.getSheetByName('반');if(cs.getLastRow()<2)cs.getRange(2,1,CLASSES_DEFAULT.length,1).setValues(CLASSES_DEFAULT.map(c=>[c]));
  const s1=ss.getSheetByName('Sheet1')||ss.getSheetByName('시트1');if(s1&&ss.getSheets().length>1)ss.deleteSheet(s1);
  ss.getSheetByName('학생').hideColumns(8);ss.getSheetByName('진도').hideColumns(12);
  if(!P.getProperty('SECRET'))P.setProperty('SECRET',Utilities.getUuid()+Utilities.getUuid());
  if(!P.getProperty('TEACHER_KEY'))P.setProperty('TEACHER_KEY',Utilities.getUuid().replace(/-/g,'').slice(0,8));
  Logger.log('SHEET '+ss.getUrl());Logger.log('TEACHER_KEY '+P.getProperty('TEACHER_KEY'));
}

function ss_(){return SpreadsheetApp.openById(P.getProperty('SHEET_ID'));}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function hex_(b){return b.map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
function sig_(s){return hex_(Utilities.computeHmacSha256Signature(s,P.getProperty('SECRET'))).slice(0,32);}
function ph_(c,n,pin){return sig_('pin|'+c+'|'+n+'|'+pin);}
function tok_(c,n){return sig_('tok|'+c+'|'+n);}
function norm_(s){return String(s||'').trim().replace(/\s+/g,' ');}
function now_(){return Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm');}
function findStu_(sh,c,n){const v=sh.getDataRange().getValues();for(let r=1;r<v.length;r++){if(norm_(v[r][0])===c&&norm_(v[r][1])===n)return {row:r+1,v:v[r]};}return null;}
function auth_(b){const c=norm_(b.c),n=norm_(b.n);if(!c||!n||b.t!==tok_(c,n))return null;
  const st=findStu_(ss_().getSheetByName('학생'),c,n);if(!st||st.v[2]!=='승인')return null;return {c:c,n:n,row:st.row};}

function doGet(e){return out_({ok:true,msg:'PATCH shadowing server'});}
function doPost(e){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{const b=JSON.parse(e.postData.contents||'{}');const f=API[b.a];if(!f)return out_({ok:false,err:'bad'});return out_(f(b));}
  catch(x){return out_({ok:false,err:String(x)});}
  finally{lock.releaseLock();}
}

const API={
  classes:function(b){const v=ss_().getSheetByName('반').getDataRange().getValues().slice(1).map(r=>norm_(r[0])).filter(String);return {ok:true,classes:v};},
  signup:function(b){const c=norm_(b.c),n=norm_(b.n),pin=String(b.p||'');
    if(!c||!n||!/^\d{4}$/.test(pin))return {ok:false,err:'반, 이름, 숫자 4자리를 모두 넣어 주세요'};
    if(n.length>30)return {ok:false,err:'이름이 너무 길어요'};
    if(!b.agree)return {ok:false,err:'개인정보 안내에 동의해 주세요'};
    const sh=ss_().getSheetByName('학생');const ex=findStu_(sh,c,n);
    if(ex)return {ok:false,err:'이미 가입한 이름이에요. 로그인해 주세요'};
    sh.appendRow([c,n,'대기',now_(),'','','',ph_(c,n,pin)]);return {ok:true,state:'대기'};},
  login:function(b){const c=norm_(b.c),n=norm_(b.n),pin=String(b.p||'');const sh=ss_().getSheetByName('학생');const st=findStu_(sh,c,n);
    if(!st||st.v[7]!==ph_(c,n,pin))return {ok:false,err:'반, 이름, 숫자 4자리를 다시 확인해 주세요'};
    if(st.v[2]==='대기')return {ok:false,state:'대기',err:'원장님 승인을 기다리는 중이에요'};
    if(st.v[2]!=='승인')return {ok:false,state:st.v[2],err:'지금은 쓸 수 없는 계정이에요. 원장님께 물어보세요'};
    sh.getRange(st.row,6).setValue(now_());return {ok:true,c:c,n:n,t:tok_(c,n)};},
  check:function(b){const u=auth_(b);return {ok:!!u};},
  load:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const v=ss_().getSheetByName('진도').getDataRange().getValues();const res={};
    for(let r=1;r<v.length;r++){if(norm_(v[r][0])===u.c&&norm_(v[r][1])===u.n){if(!b.ep||v[r][2]===b.ep){try{res[v[r][2]]=JSON.parse(v[r][11]);}catch(x){}}}}
    return {ok:true,states:res};},
  save:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const ss=ss_();
    const s=b.sum||{};const sh=ss.getSheetByName('진도');const v=sh.getDataRange().getValues();let row=0;
    for(let r=1;r<v.length;r++){if(norm_(v[r][0])===u.c&&norm_(v[r][1])===u.n&&v[r][2]===b.ep){row=r+1;break;}}
    const vals=[u.c,u.n,b.ep,s.lv||'',(s.d||0)+'/'+(s.n||0),(s.m||0)+'/'+(s.n||0),s.avg||'',s.rv||0,s.wr||0,s.tries||0,now_(),JSON.stringify(b.st||{}).slice(0,45000)];
    if(row)sh.getRange(row,1,1,vals.length).setValues([vals]);else sh.appendRow(vals);
    const ev=(b.ev||[]).slice(0,200);if(ev.length){const lg=ss.getSheetByName('기록');const t=now_();
      lg.getRange(lg.getLastRow()+1,1,ev.length,9).setValues(ev.map(e=>[e.time||t,u.c,u.n,b.ep,e.lv||'',e.step||'',e.i==null?'':e.i+1,e.k||'',e.v==null?'':e.v]));}
    ss.getSheetByName('학생').getRange(u.row,6).setValue(now_());return {ok:true};},
  dash:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const ss=ss_();
    const stu=ss.getSheetByName('학생').getDataRange().getValues().slice(1).map(r=>({c:r[0],n:r[1],s:r[2],j:String(r[3]),a:String(r[4]),last:String(r[5]),memo:r[6]}));
    const prog=ss.getSheetByName('진도').getDataRange().getValues().slice(1).map(r=>({c:r[0],n:r[1],ep:r[2],lv:r[3],d:r[4],m:r[5],avg:r[6],rv:r[7],wr:r[8],tries:r[9],last:String(r[10])}));
    const lg=ss.getSheetByName('기록');const last=lg.getLastRow();const weak={};
    if(last>1){const v=lg.getRange(Math.max(2,last-5000),1,last-Math.max(2,last-5000)+1,9).getValues();
      v.forEach(r=>{const key=r[3]+'|'+r[6];if(!r[6])return;const w=weak[key]=weak[key]||{ep:r[3],i:r[6],rv:0,wr:0,fail:0,tries:0,stu:{}};
        if(r[7]==='답보기'){w.rv++;w.stu[r[1]+' '+r[2]]=1;}else if(r[7]==='틀림'){w.wr++;}else if(r[7]==='도전'){w.tries++;if(Number(r[8])<80){w.fail++;w.stu[r[1]+' '+r[2]]=1;}}});}
    const wk={},rep=[];if(last>1){const from=Utilities.formatDate(new Date(Date.now()-63*864e5),'Asia/Seoul','yyyy-MM-dd');let r0=last;
      while(r0>1){const n=Math.min(2000,r0-1);const vv=lg.getRange(r0-n+1,1,n,9).getValues();let stop=false;
        for(let q=vv.length-1;q>=0;q--){const r=vv[q];const d=(r[0] instanceof Date)?Utilities.formatDate(r[0],'Asia/Seoul','yyyy-MM-dd'):String(r[0]).slice(0,10);
          if(d<from){stop=true;break;}const s=r[1]+'|'+r[2];const o=(wk[s]=wk[s]||{})[d]=(wk[s]||{})[d]||{d:0,p:0,t:0,r:0};
          if(r[7]==='오류보고'&&rep.length<200)rep.push({time:d+' '+((r[0] instanceof Date)?Utilities.formatDate(r[0],'Asia/Seoul','HH:mm'):String(r[0]).slice(11,16)),c:r[1],n:r[2],ep:r[3],i:r[6],v:String(r[8])});
          if(r[7]==='완료')o.d++;else if(r[7]==='통과')o.p++;else if(r[7]==='도전')o.t++;else if(r[7]==='답보기')o.r++;}
        if(stop)break;r0-=n;}}
    const wl=Object.keys(weak).map(k=>{const w=weak[k];w.stu=Object.keys(w.stu).length;return w;}).sort((a,b)=>(b.rv+b.fail)-(a.rv+a.fail)).slice(0,30);
    return {ok:true,students:stu,prog:prog,weak:wl,wk:wk,rep:rep,sheet:ss.getUrl()};},
  approve:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const sh=ss_().getSheetByName('학생');const st=findStu_(sh,norm_(b.c),norm_(b.n));
    if(!st)return {ok:false,err:'없음'};const s=b.s==='승인'?'승인':(b.s==='거절'?'거절':'대기');sh.getRange(st.row,3).setValue(s);if(s==='승인')sh.getRange(st.row,5).setValue(now_());return {ok:true};},
  resetpin:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const sh=ss_().getSheetByName('학생');const c=norm_(b.c),n=norm_(b.n);const st=findStu_(sh,c,n);
    if(!st||!/^\d{4}$/.test(String(b.p)))return {ok:false,err:'확인'};sh.getRange(st.row,8).setValue(ph_(c,n,String(b.p)));return {ok:true};}
};

// ===== 패치 오픈 짐 (자유 영어 시간) 신청 =====
// 타임·정원·마감 규칙은 여기 GYM 한 곳에서만 바꾸면 돼요.
const GYM={start:'2027-01-04',free:'2027-01-17',cap:5,ahead:14,cut:'22:00',
  off:['2027-01-01'],  // 쉬는 날(공휴일·휴강) 'yyyy-MM-dd'
  slots:[{id:'T1',dow:2,t:'18:00-19:20'},{id:'T2',dow:2,t:'20:00-21:20'},{id:'F1',dow:5,t:'09:00-10:20'},{id:'F2',dow:5,t:'11:00-12:20'}]};
const GYM_H={'짐 신청':['날짜','타임','시간','반','이름','상태','신청 시각','정기','바뀐 시각'],'짐 정기':['반','이름','타임','켜짐','바뀐 시각']};
function gymSh_(n){const ss=ss_();let sh=ss.getSheetByName(n);if(!sh){sh=ss.insertSheet(n);sh.appendRow(GYM_H[n]);sh.setFrozenRows(1);
  sh.getRange(1,1,1,GYM_H[n].length).setFontWeight('bold').setBackground('#FFE200');sh.getRange('A:A').setNumberFormat('@');}return sh;}
function ymd_(x){return (x instanceof Date)?Utilities.formatDate(x,'Asia/Seoul','yyyy-MM-dd'):String(x).slice(0,10);}
function addDay_(d,k){const t=new Date(d+'T12:00:00Z');t.setUTCDate(t.getUTCDate()+k);return t.toISOString().slice(0,10);}
function dow_(d){return new Date(d+'T12:00:00Z').getUTCDay();}
function gymClosed_(d,nowS){return nowS>=addDay_(d,-1)+' '+GYM.cut;}
function gymDays_(){const today=now_().slice(0,10);let d=today<GYM.start?GYM.start:today;const end=addDay_(today,GYM.ahead);const out=[];
  for(;d<=end;d=addDay_(d,1)){if(GYM.off.indexOf(d)>=0)continue;GYM.slots.forEach(s=>{if(s.dow===dow_(d))out.push({d:d,s:s.id,t:s.t});});}return out;}
function gymRows_(){const sh=gymSh_('짐 신청');const v=sh.getDataRange().getValues();const out=[];
  for(let r=1;r<v.length;r++)out.push({row:r+1,d:ymd_(v[r][0]),s:String(v[r][1]),t:String(v[r][2]),c:norm_(v[r][3]),n:norm_(v[r][4]),st:String(v[r][5]),at:String(v[r][6]),reg:String(v[r][7])});return out;}
function gymCount_(rows,d,s){let n=0,w=0;rows.forEach(r=>{if(r.d===d&&r.s===s){if(r.st==='신청')n++;else if(r.st==='대기')w++;}});return {n:n,w:w};}
function gymAdd_(rows,d,s,c,n,reg){const sh=gymSh_('짐 신청');const k=gymCount_(rows,d,s);const st=k.n<GYM.cap?'신청':'대기';const t=now_();
  const slot=GYM.slots.filter(x=>x.id===s)[0];sh.appendRow([d,s,slot?slot.t:'',c,n,st,t,reg?'정기':'',t]);rows.push({row:sh.getLastRow(),d:d,s:s,c:c,n:n,st:st,reg:reg?'정기':''});return st;}
function gymSet_(row,st){gymSh_('짐 신청').getRange(row,6).setValue(st);gymSh_('짐 신청').getRange(row,9).setValue(now_());}
function gymPromote_(rows,d,s){const k=gymCount_(rows,d,s);if(k.n>=GYM.cap)return;const w=rows.filter(r=>r.d===d&&r.s===s&&r.st==='대기')[0];if(w){gymSet_(w.row,'신청');w.st='신청';}}
// 정기 신청: 열려 있는 날짜 중 아직 줄이 없는 날에 자동으로 신청(학생이 취소한 날은 다시 넣지 않음)
function gymMaterialize_(rows,only){const v=gymSh_('짐 정기').getDataRange().getValues().slice(1);const nowS=now_();const days=gymDays_();
  v.forEach(r=>{const c=norm_(r[0]),n=norm_(r[1]),s=String(r[2]);if(String(r[3])!=='Y')return;if(only&&(only.c!==c||only.n!==n))return;
    days.forEach(x=>{if(x.s!==s||gymClosed_(x.d,nowS))return;if(rows.some(q=>q.d===x.d&&q.s===s&&q.c===c&&q.n===n))return;gymAdd_(rows,x.d,s,c,n,true);});});}
function gymValid_(d,s){return gymDays_().some(x=>x.d===d&&x.s===s);}
function gymMine_(u){const rows=gymRows_();gymMaterialize_(rows,u);const nowS=now_();const today=nowS.slice(0,10);
  const slots=gymDays_().map(x=>{const k=gymCount_(rows,x.d,x.s);const m=rows.filter(r=>r.d===x.d&&r.s===x.s&&r.c===u.c&&r.n===u.n&&(r.st==='신청'||r.st==='대기'))[0];
    let pos=0;if(m&&m.st==='대기'){pos=rows.filter(r=>r.d===x.d&&r.s===x.s&&r.st==='대기').map(r=>r.row).indexOf(m.row)+1;}
    return {d:x.d,s:x.s,t:x.t,n:k.n,w:k.w,me:m?m.st:'',pos:pos,reg:m?m.reg:'',closed:gymClosed_(x.d,nowS)};});
  const reg=gymSh_('짐 정기').getDataRange().getValues().slice(1).filter(r=>norm_(r[0])===u.c&&norm_(r[1])===u.n&&String(r[3])==='Y').map(r=>String(r[2]));
  const past=rows.filter(r=>r.c===u.c&&r.n===u.n&&r.st==='신청'&&r.d<today).length;
  return {ok:true,cfg:{cap:GYM.cap,start:GYM.start,free:GYM.free,cut:GYM.cut,ahead:GYM.ahead,slots:GYM.slots},today:today,slots:slots,reg:reg,past:past};}
Object.assign(API,{
  gymList:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};return gymMine_(u);},
  gymBook:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const d=String(b.d||''),s=String(b.s||'');
    if(!gymValid_(d,s))return {ok:false,err:'아직 신청할 수 없는 날짜예요'};if(gymClosed_(d,now_()))return {ok:false,err:'신청이 마감됐어요 (전날 밤 '+GYM.cut+'까지)'};
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===u.c&&r.n===u.n)[0];let st;
    if(m&&(m.st==='신청'||m.st==='대기'))return Object.assign(gymMine_(u),{msg:'이미 신청했어요'});
    if(m){const k=gymCount_(rows,d,s);st=k.n<GYM.cap?'신청':'대기';gymSet_(m.row,st);}else st=gymAdd_(rows,d,s,u.c,u.n,false);
    return Object.assign(gymMine_(u),{msg:st==='신청'?'신청했어요! 그날 만나요':'자리가 차서 대기로 신청했어요. 자리가 나면 자동으로 신청돼요'});},
  gymCancel:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const d=String(b.d||''),s=String(b.s||'');
    if(gymClosed_(d,now_()))return {ok:false,err:'전날 밤 '+GYM.cut+'이 지나서 여기서는 취소할 수 없어요. 원장님께 카톡으로 알려 주세요'};
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===u.c&&r.n===u.n&&(r.st==='신청'||r.st==='대기'))[0];
    if(!m)return Object.assign(gymMine_(u),{msg:'신청 내역이 없어요'});const was=m.st;gymSet_(m.row,'취소');m.st='취소';if(was==='신청')gymPromote_(rows,d,s);
    return Object.assign(gymMine_(u),{msg:'취소했어요'});},
  gymReg:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const s=String(b.s||'');if(!GYM.slots.some(x=>x.id===s))return {ok:false,err:'타임 확인'};
    const sh=gymSh_('짐 정기');const v=sh.getDataRange().getValues();let row=0;for(let r=1;r<v.length;r++){if(norm_(v[r][0])===u.c&&norm_(v[r][1])===u.n&&String(v[r][2])===s){row=r+1;break;}}
    const on=b.on?'Y':'';if(row)sh.getRange(row,4,1,2).setValues([[on,now_()]]);else sh.appendRow([u.c,u.n,s,on,now_()]);
    return Object.assign(gymMine_(u),{msg:on?'매주 정기 신청을 켰어요. 열린 날짜에 자동으로 신청돼요':'정기 신청을 껐어요. 이미 신청된 날은 그대로라 필요하면 하나씩 취소해 주세요'});},
  gymDash:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const rows=gymRows_();gymMaterialize_(rows,null);
    const nowS=now_(),today=nowS.slice(0,10),from=addDay_(today,-21);const days=gymDays_();
    const ds={};days.forEach(x=>ds[x.d+'|'+x.s]=1);rows.forEach(r=>{if(r.d>=from&&r.d<today)ds[r.d+'|'+r.s]=1;});
    const list=Object.keys(ds).sort().map(k=>{const p=k.split('|');const slot=GYM.slots.filter(x=>x.id===p[1])[0]||{};
      return {d:p[0],s:p[1],t:slot.t||'',past:p[0]<today,closed:gymClosed_(p[0],nowS),ppl:rows.filter(r=>r.d===p[0]&&r.s===p[1]&&r.st!=='취소').map(r=>({c:r.c,n:r.n,st:r.st,reg:r.reg}))};});
    const reg=gymSh_('짐 정기').getDataRange().getValues().slice(1).filter(r=>String(r[3])==='Y').map(r=>({c:norm_(r[0]),n:norm_(r[1]),s:String(r[2])}));
    return {ok:true,cfg:{cap:GYM.cap,start:GYM.start,free:GYM.free,cut:GYM.cut,slots:GYM.slots},today:today,list:list,reg:reg};},
  gymAdmin:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const d=String(b.d||''),s=String(b.s||''),c=norm_(b.c),n=norm_(b.n);
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===c&&r.n===n&&r.st!=='취소')[0];
    if(b.act==='cancel'){if(!m)return {ok:false,err:'없음'};const was=m.st;gymSet_(m.row,'취소');m.st='취소';if(was==='신청')gymPromote_(rows,d,s);return {ok:true};}
    if(b.act==='in'){if(m&&m.st==='신청')return {ok:true};if(m){gymSet_(m.row,'신청');}else{const slot=GYM.slots.filter(x=>x.id===s)[0];const t=now_();
      gymSh_('짐 신청').appendRow([d,s,slot?slot.t:'',c,n,'신청',t,'원장님',t]);}return {ok:true};}
    return {ok:false,err:'act'};}
});
