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
