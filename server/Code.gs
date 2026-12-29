// PATCH 쉐도잉 서버 (학생 가입·로그인·학습 기록·원장님 현황판)
const CLASSES_DEFAULT=['Underhobbit 01','Underhobbit 02','Underhobbit 03','Underhobbit 04','호빗 01','Hobbit 01','Hobbit 04','Hobbit 05','Hobbit 06','Dwarf 01','Dwarf 04','Dwarf 05','Dwarf 06','Man 01','Man 03','Man 04','Man 05','기타'];
const P=PropertiesService.getScriptProperties();

function setup(){
  let id=P.getProperty('SHEET_ID'),ss;
  if(id){ss=SpreadsheetApp.openById(id);}else{ss=SpreadsheetApp.create('PATCH 쉐도잉 학습 기록');P.setProperty('SHEET_ID',ss.getId());}
  const need={'학생':['반','이름','상태','가입일','승인일','마지막 접속','메모','비번해시','가입 반','멤버십','이메일','휴대폰'],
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
// 비번 확인: 지금 반 기준, 또는 반을 옮긴 학생은 I열 '가입 반'(비번을 정할 때의 반) 기준
function pinOk_(st,c,n,pin){return st.v[7]===ph_(c,n,pin)||!!(st.v[8]&&st.v[7]===ph_(norm_(st.v[8]),n,pin));}
// 새 비번 저장. '가입 반'이 있으면 지금 반으로 맞춰야 나중에 반을 또 옮겨도 비번이 계속 맞음
function setPin_(sh,st,c,n,pin){sh.getRange(st.row,8).setValue(ph_(c,n,pin));if(st.v[8])sh.getRange(st.row,9).setValue(c);}
function tok_(c,n){return sig_('tok|'+c+'|'+n);}
function norm_(s){return String(s||'').trim().replace(/\s+/g,' ');}
function now_(){return Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm');}
function findStu_(sh,c,n){const v=sh.getDataRange().getValues();for(let r=1;r<v.length;r++){if(norm_(v[r][0])===c&&norm_(v[r][1])===n)return {row:r+1,v:v[r]};}return null;}
function auth_(b){const c=norm_(b.c),n=norm_(b.n);if(!c||!n||b.t!==tok_(c,n))return null;
  const st=findStu_(ss_().getSheetByName('학생'),c,n);if(!st||st.v[2]!=='승인')return null;return {c:c,n:n,row:st.row,plan:plan_(st.v[9]),em:mail_(st.v[10]),ph:phone_(st.v[11])};}

function doGet(e){return out_({ok:true,msg:'PATCH shadowing server'});}
function doPost(e){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{const b=JSON.parse(e.postData.contents||'{}');const f=API[b.a];if(!f)return out_({ok:false,err:'bad'});return out_(f(b));}
  catch(x){return out_({ok:false,err:String(x)});}
  finally{lock.releaseLock();}
}

const MREPORT_MAX=60; // master 오류 보고 하루 최대 건수(메일 폭주 방지)
// '기록' 탭에 이벤트 줄 추가. 시트 줄 수(처음 1000줄)를 넘기면 getRange가 실패해 기록·오류 보고가 통째로 사라지므로 모자라면 먼저 줄을 늘림
function addLog_(ss,u,ep,ev){const lg=ss.getSheetByName('기록');const t=now_();const at=lg.getLastRow()+1;
  const need=at+ev.length-1-lg.getMaxRows();if(need>0)lg.insertRowsAfter(lg.getMaxRows(),Math.max(need,1000));
  lg.getRange(at,1,ev.length,9).setValues(ev.map(e=>[e.time||t,u.c,u.n,ep,e.lv||'',e.step||'',e.i==null?'':e.i+1,e.k||'',e.v==null?'':e.v]));}

const API={
  classes:function(b){const v=ss_().getSheetByName('반').getDataRange().getValues().slice(1).map(r=>norm_(r[0])).filter(String);return {ok:true,classes:v,kk:kkOn_()};},
  signup:function(b){const c=norm_(b.c),n=norm_(b.n),pin=String(b.p||'');
    if(!c||!n||!/^\d{4}$/.test(pin))return {ok:false,err:'반, 이름, 숫자 4자리를 모두 넣어 주세요'};
    if(n.length>30)return {ok:false,err:'이름이 너무 길어요'};
    if(!b.agree)return {ok:false,err:'개인정보 안내에 동의해 주세요'};
    const em=mail_(b.em);if(b.em&&!em)return {ok:false,f:'em',err:'이메일 주소를 다시 확인해 주세요'};
    const ph=kkOn_()?phone_(b.ph):'';if(kkOn_()&&b.ph&&!ph)return {ok:false,f:'ph',err:'휴대폰 번호를 다시 확인해 주세요'};
    const sh=ss_().getSheetByName('학생');const ex=findStu_(sh,c,n);
    // 승인을 기다리는 학생이 다시 신청하면(비번이 맞을 때만) 이메일·휴대폰만 넣어 줌
    if(ex&&ex.v[2]==='대기'&&(em||ph)&&pinOk_(ex,c,n,pin)){if(em)setMail_(sh,ex.row,em);if(ph)setPhone_(sh,ex.row,ph);return {ok:true,state:'대기',again:true};}
    if(ex)return {ok:false,err:'이미 가입한 이름이에요. 로그인해 주세요'};
    mailCol_(sh);if(ph)phoneCol_(sh);sh.appendRow([c,n,'대기',now_(),'','','',ph_(c,n,pin),'','',em].concat(ph?[ph]:[]));try{notifySignup_(c,n);}catch(x){}return {ok:true,state:'대기'};},
  login:function(b){const c=norm_(b.c),n=norm_(b.n),pin=String(b.p||'');const sh=ss_().getSheetByName('학생');const st=findStu_(sh,c,n);
    if(!st||!pinOk_(st,c,n,pin))return {ok:false,err:'반, 이름, 숫자 4자리를 다시 확인해 주세요'};
    if(st.v[2]==='대기')return {ok:false,state:'대기',err:'원장님 승인을 기다리는 중이에요'};
    if(st.v[2]!=='승인')return {ok:false,state:st.v[2],err:'지금은 쓸 수 없는 계정이에요. 원장님께 물어보세요'};
    sh.getRange(st.row,6).setValue(now_());return {ok:true,c:c,n:n,t:tok_(c,n)};},
  // 학생이 '내 정보'에서 직접 비번 바꾸기: 로그인한 상태 + 지금 비번이 맞아야 함
  changepin:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const p=String(b.p||''),np=String(b.np||'');const sh=ss_().getSheetByName('학생');const st=findStu_(sh,u.c,u.n);
    if(!pinOk_(st,u.c,u.n,p))return {ok:false,f:'p',err:'지금 비밀번호가 달라요'};
    if(!/^\d{4}$/.test(np))return {ok:false,f:'np',err:'새 비밀번호는 숫자 4자리예요'};
    if(np===p)return {ok:false,f:'np',err:'지금과 다른 번호로 정해 주세요'};
    setPin_(sh,st,u.c,u.n,np);return {ok:true};},
  // 학생이 '내 정보'에서 이메일·휴대폰 넣기·바꾸기·지우기(빈칸이면 지움). ph를 안 보내는 옛 화면은 휴대폰을 그대로 둠
  setmail:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const em=mail_(b.em);if(String(b.em||'').trim()&&!em)return {ok:false,f:'em',err:'이메일 주소를 다시 확인해 주세요'};
    const hasPh=b.ph!=null,ph=phone_(b.ph);if(hasPh&&String(b.ph).trim()&&!ph)return {ok:false,f:'ph',err:'휴대폰 번호를 다시 확인해 주세요'};
    const sh=ss_().getSheetByName('학생');setMail_(sh,u.row,em);if(hasPh&&ph!==u.ph)setPhone_(sh,u.row,ph);return {ok:true,em:em,ph:hasPh?ph:u.ph};},
  // 해결 알림 창에서 '확인했어요': 그 학생의 보고만 '앱에서 봄'으로
  noticeseen:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const ids=(Array.isArray(b.ids)?b.ids:[]).map(String);const sh=repSh_();
    repRows_(sh).forEach(r=>{if(r.c===u.c&&r.n===u.n&&ids.indexOf(r.id)>=0&&!r.seen)sh.getRange(r.row,7).setValue(now_());});return {ok:true};},
  check:function(b){const u=auth_(b);return {ok:!!u};},
  load:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const v=ss_().getSheetByName('진도').getDataRange().getValues();const res={};
    for(let r=1;r<v.length;r++){if(norm_(v[r][0])===u.c&&norm_(v[r][1])===u.n){if(!b.ep||v[r][2]===b.ep){try{res[v[r][2]]=JSON.parse(v[r][11]);}catch(x){}}}}
    if(b.ep)return {ok:true,states:res};let nt=[];try{nt=notices_(u);}catch(x){}
    return {ok:true,states:res,em:u.em,ph:u.ph,kk:kkOn_(),nt:nt};},
  save:function(b){const u=auth_(b);if(!u)return {ok:false,err:'login'};const ss=ss_();
    const s=b.sum||{};const sh=ss.getSheetByName('진도');const v=sh.getDataRange().getValues();let row=0;
    for(let r=1;r<v.length;r++){if(norm_(v[r][0])===u.c&&norm_(v[r][1])===u.n&&v[r][2]===b.ep){row=r+1;break;}}
    const vals=[u.c,u.n,b.ep,s.lv||'',(s.d||0)+'/'+(s.n||0),(s.m||0)+'/'+(s.n||0),s.avg||'',s.rv||0,s.wr||0,s.tries||0,now_(),JSON.stringify(b.st||{}).slice(0,45000)];
    if(row)sh.getRange(row,1,1,vals.length).setValues([vals]);else sh.appendRow(vals);
    const ev=(b.ev||[]).slice(0,200);if(ev.length){addLog_(ss,u,b.ep,ev);
      const rp=ev.filter(e=>e.k==='오류보고');if(rp.length){try{notifyReport_(u,b.ep,rp);}catch(x){}}}
    ss.getSheetByName('학생').getRange(u.row,6).setValue(now_());return {ok:true};},
  // 수업용 master 계정의 오류 보고: 학생 계정이 아니라 토큰이 없으므로 오류 보고 한 줄만 받고(학습 기록·진도는 안 씀) 하루 수를 제한
  mreport:function(b){const ep=String(b.ep||''),v=String(b.v||'').slice(0,700);if(!/^[a-z0-9_-]{1,20}$/.test(ep)||!v)return {ok:false,err:'bad'};
    const d=now_().slice(0,10),q=String(P.getProperty('MREPORT')||'').split('|');const used=q[0]===d?Number(q[1])||0:0;if(used>=MREPORT_MAX)return {ok:false,err:'limit'};
    P.setProperty('MREPORT',d+'|'+(used+1));const tx=(x,n)=>String(x==null?'':x).replace(/^[=+\-@]+/,'').slice(0,n);const i=Number(b.i);
    const u={c:'수업',n:'master'},e={k:'오류보고',lv:tx(b.lv,10),step:tx(b.step,20),i:ep!=='_app'&&b.i!=null&&i>=0&&i<500?Math.floor(i):null,v:tx(v,700)};
    addLog_(ss_(),u,ep,[e]);try{notifyReport_(u,ep,[e]);}catch(x){}return {ok:true};},
  dash:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const ss=ss_();
    const stu=ss.getSheetByName('학생').getDataRange().getValues().slice(1).map(r=>({c:r[0],n:r[1],s:r[2],j:String(r[3]),a:String(r[4]),last:String(r[5]),memo:r[6],plan:plan_(r[9]),em:maskMail_(r[10]),ph:maskPhone_(r[11])}));
    const prog=ss.getSheetByName('진도').getDataRange().getValues().slice(1).map(r=>Object.assign({c:r[0],n:r[1],ep:r[2],lv:r[3],d:r[4],m:r[5],avg:r[6],rv:r[7],wr:r[8],tries:r[9],last:String(r[10])},epClr_(r[5],r[11])));
    const lg=ss.getSheetByName('기록');const last=lg.getLastRow();const weak={};
    if(last>1){const v=lg.getRange(Math.max(2,last-5000),1,last-Math.max(2,last-5000)+1,9).getValues();
      v.forEach(r=>{const key=r[3]+'|'+r[6];if(!r[6])return;const w=weak[key]=weak[key]||{ep:r[3],i:r[6],rv:0,wr:0,fail:0,tries:0,stu:{}};
        if(r[7]==='답보기'){w.rv++;w.stu[r[1]+' '+r[2]]=1;}else if(r[7]==='틀림'){w.wr++;}else if(r[7]==='도전'){w.tries++;if(Number(r[8])<80){w.fail++;w.stu[r[1]+' '+r[2]]=1;}}});}
    const wk={},rep=[],rs=repStates_();if(last>1){const from=Utilities.formatDate(new Date(Date.now()-63*864e5),'Asia/Seoul','yyyy-MM-dd');let r0=last;
      while(r0>1){const n=Math.min(2000,r0-1);const vv=lg.getRange(r0-n+1,1,n,9).getValues();let stop=false;
        for(let q=vv.length-1;q>=0;q--){const r=vv[q];const d=(r[0] instanceof Date)?Utilities.formatDate(r[0],'Asia/Seoul','yyyy-MM-dd'):String(r[0]).slice(0,10);
          if(d<from){stop=true;break;}const s=r[1]+'|'+r[2];const o=(wk[s]=wk[s]||{})[d]=(wk[s]||{})[d]||{d:0,p:0,t:0,r:0};
          if(r[7]==='오류보고'&&rep.length<200){const tm=d+' '+((r[0] instanceof Date)?Utilities.formatDate(r[0],'Asia/Seoul','HH:mm'):String(r[0]).slice(11,16));const id=repId_(tm,r[1],r[2],r[3],r[6]);const x=rs[id]||{};rep.push({id:id,time:tm,c:r[1],n:r[2],ep:r[3],i:r[6],v:String(r[8]),st:x.st||'접수',note:x.note||'',at:x.at||'',msg:x.msg||'',sent:x.sent||'',seen:x.seen||''});}
          if(r[7]==='완료')o.d++;else if(r[7]==='통과')o.p++;else if(r[7]==='도전')o.t++;else if(r[7]==='답보기')o.r++;}
        if(stop)break;r0-=n;}}
    const wl=Object.keys(weak).map(k=>{const w=weak[k];w.stu=Object.keys(w.stu).length;return w;}).sort((a,b)=>(b.rv+b.fail)-(a.rv+a.fail)).slice(0,30);
    const cls=ss.getSheetByName('반').getDataRange().getValues().slice(1).map(r=>norm_(r[0])).filter(String);
    return {ok:true,students:stu,prog:prog,weak:wl,wk:wk,rep:rep,classes:cls,kk:kkOn_(),sheet:ss.getUrl()};},
  // 오류 보고 처리 상태(접수/처리 중/해결)와 처리 내용: '오류 처리' 탭에 id별로 한 줄
  repset:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const id=String(b.id||'');if(!id)return {ok:false,err:'id'};
    const st=['접수','처리 중','해결'].indexOf(b.st)>=0?b.st:'접수';const sh=repSh_();const old=repRows_(sh).filter(r=>r.id===id)[0];
    const vals=[id,st,String(b.note||'').slice(0,2000),now_()];
    // E 학생에게 보낼 말(옛 화면이 안 보내면 그대로 둠), F 학생 메일·G 앱에서 봄은 다시 열면(해결이 아니면) 비워서 다음 '해결' 때 또 알림
    vals.push(b.msg==null?(old?old.msg:''):String(b.msg).slice(0,500));vals.push(st==='해결'&&old?old.sent:'',st==='해결'&&old?old.seen:'');
    if(old)sh.getRange(old.row,1,1,7).setValues([vals]);else sh.appendRow(vals);
    let sent='';if(st==='해결'){try{notifySolved_(id);}catch(x){}const r=repRows_(sh).filter(r=>r.id===id)[0];sent=r?r.sent:'';}return {ok:true,sent:sent};},
  approve:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const sh=ss_().getSheetByName('학생');const st=findStu_(sh,norm_(b.c),norm_(b.n));
    if(!st)return {ok:false,err:'없음'};const s=b.s==='승인'?'승인':(b.s==='거절'?'거절':'대기');sh.getRange(st.row,3).setValue(s);if(s!=='승인')return {ok:true};sh.getRange(st.row,5).setValue(now_());
    if(st.v[2]==='승인')return {ok:true};const c=norm_(b.c),n=norm_(b.n);return {ok:true,mail:mailApproved_(c,n,mail_(st.v[10])),talk:talkApproved_(c,n,phone_(st.v[11]))};},
  // 원장님이 학생 반 바꾸기: 학생·진도·기록·짐 신청·짐 추가 탭의 반을 모두 바꿈. 비번은 처음 가입한 반 기준으로 계속 맞게 I열(가입 반)에 남김.
  setclass:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const ss=ss_();const sh=ss.getSheetByName('학생');
    const c=norm_(b.c),n=norm_(b.n),nc=norm_(b.nc);if(!nc||nc===c)return {ok:false,err:'새 반을 골라 주세요'};
    const st=findStu_(sh,c,n);if(!st)return {ok:false,err:'없음'};if(findStu_(sh,nc,n))return {ok:false,err:nc+' 반에 같은 이름이 이미 있어요'};
    if(sh.getLastColumn()<9)sh.getRange(1,9).setValue('가입 반');if(!st.v[8])sh.getRange(st.row,9).setValue(c);sh.getRange(st.row,1).setValue(nc);
    const CI={'진도':0,'기록':1,'짐 신청':3,'짐 추가':1};Object.keys(CI).forEach(t=>{const s2=ss.getSheetByName(t);if(!s2)return;const ci=CI[t];const last=s2.getLastRow();if(last<2)return;
      const col=s2.getRange(2,ci+1,last-1,2).getValues();let ch=false;col.forEach(r=>{if(norm_(r[0])===c&&norm_(r[1])===n){r[0]=nc;ch=true;}});
      if(ch)s2.getRange(2,ci+1,last-1,1).setValues(col.map(r=>[r[0]]));});
    // '오류 처리' id 안의 반 이름도 바꿔야 현황판 상태와 해결 알림이 이어짐
    const rs=repSh_();repRows_(rs).forEach(r=>{if(r.c===c&&r.n===n){const p=r.id.split('|');p[1]=nc;rs.getRange(r.row,1).setValue(p.join('|'));}});
    return {ok:true};},
  resetpin:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const sh=ss_().getSheetByName('학생');const c=norm_(b.c),n=norm_(b.n);const st=findStu_(sh,c,n);
    if(!st||!/^\d{4}$/.test(String(b.p)))return {ok:false,err:'확인'};setPin_(sh,st,c,n,String(b.p));return {ok:true};}
};

// 회차 완료(원장님 2026-12-24): 딕테이션 → 미믹킹 → DDD 퀴즈까지. DDD_FROM(서울 시각) 전에 미믹킹까지 끝낸 기록은 그대로 완료.
// 회차 html(epClear)·index.html(curOf)과 같은 규칙이라 고칠 땐 세 곳 같이. q = 'DDD 맞힌 수/문제 수', clr = 회차 완료
const DDD_FROM=202612241030;
function oldClr(g){const s=String((g&&g.clearedAt)||'');if(!s)return true;const m=s.match(/(\d{4})\D+(\d+)\D+(\d+)\D+?(오전|오후|AM|PM)?\s*(\d+):(\d+)/i);if(!m)return true;const h=m[4]?(+m[5]%12)+(/오후|PM/i.test(m[4])?12:0):+m[5];return m[1]*1e8+m[2]*1e6+m[3]*1e4+h*100+ +m[6]<DDD_FROM;}
function epClr_(mt,js){const x=String(mt||'').match(/(\d+)\/(\d+)/),mim=!!x&&+x[2]>0&&+x[1]>=+x[2];let st=null;try{st=JSON.parse(js);}catch(e){}if(!st)return {q:'',clr:mim};
  const q=st.q||{},a=(q.a||[]).length,n=(q.set||[]).length,ps=!!(q.ok||q.fin||(n&&a>=n));
  return {q:n?(ps?n:a)+'/'+n:'',clr:mim&&(ps||oldClr((st.p||{})[String(Math.max(0,st.lv||0))]))};}

// ===== 패치톡 (영어 프리토킹 60분, 원장님 12-22) 신청 =====
// 타임·정원·마감 규칙은 여기 GYM 한 곳에서만 바꾸면 돼요.
const GYM={live:false,  // true = 날짜와 상관없이 바로 열기. false면 open 시각(서울)부터 자동으로 학생 신청이 열림 (index.html GYM_OPEN도 같은 날짜)
  open:'2026-12-25 18:00',  // 학생 신청 여는 때(서울, 'yyyy-MM-dd HH:mm') (원장님 12-21: 12/25(금) 18:00 오픈, 12/28 주부터 트라이얼)
  start:'2026-12-28',cap:6,cut:'22:00',
  n:4,  // ★ 한 달 횟수(체험 기간도, BLACK도 이 숫자). 여기만 바꾸면 앱 화면 문구까지 같이 바뀜(홈페이지 글은 따로)
  openDay:25,openAt:'18:00',  // 매달 이날 이 시각에 다음 달 날짜 전체가 한 번에 열림(원장님 12-23)
  off:['2027-01-01'],  // 쉬는 날(공휴일·휴강) 'yyyy-MM-dd'
  // 한 달 횟수(원장님 12-23). 멤버십은 '학생' 탭 J열(비어 있으면 BASIC), 현황판에서 바꿈. 체험 기간에는 멤버십과 상관없이 모두 같고, 2월 날짜부터 J열을 따름(자동으로 BASIC)
  // BLACK은 매달 n번(5주 달도 같음). BASIC은 0번이고 1회 2만 원: 원장님이 입금 확인 뒤 현황판 +1로 1회권을 주면 신청됨
  // 무료 체험: 첫날부터 end까지(12/29~1월) 합쳐서 모두에게 n번. 이 기간 날짜는 처음부터 모두 예약할 수 있음
  trial:{end:'2027-01-31'},
  slots:[{id:'T1',dow:2,t:'18:30-19:30'},{id:'T2',dow:2,t:'20:00-21:00'},{id:'F1',dow:5,t:'10:00-11:00'},{id:'F2',dow:5,t:'11:30-12:30'}]};
// 타임별 레벨 표시(신청은 막지 않음). 원장님이 현황판에서 적으면 서버 속성 GYM_LEVELS에 저장, 비어 있으면 학생 화면에 '레벨 곧 안내'
function gymSlots_(){let lv={};try{lv=JSON.parse(P.getProperty('GYM_LEVELS')||'{}');}catch(_){}return GYM.slots.map(s=>({id:s.id,dow:s.dow,t:s.t,lv:lv[s.id]||''}));}
const GYM_H={'짐 신청':['날짜','타임','시간','반','이름','상태','신청 시각','비고','바뀐 시각'],
  '짐 추가':['달','반','이름','추가 횟수','바뀐 시각']};
function gymSh_(n){const ss=ss_();let sh=ss.getSheetByName(n);if(!sh){sh=ss.insertSheet(n);sh.appendRow(GYM_H[n]);sh.setFrozenRows(1);
  sh.getRange(1,1,1,GYM_H[n].length).setFontWeight('bold').setBackground('#FFE200');sh.getRange('A:A').setNumberFormat('@');}return sh;}
function ymd_(x){return (x instanceof Date)?Utilities.formatDate(x,'Asia/Seoul','yyyy-MM-dd'):String(x).slice(0,10);}
function addDay_(d,k){const t=new Date(d+'T12:00:00Z');t.setUTCDate(t.getUTCDate()+k);return t.toISOString().slice(0,10);}
function monEnd_(d){return addDay_(addDay_(d.slice(0,8)+'01',31).slice(0,8)+'01',-1);}
function dow_(d){return new Date(d+'T12:00:00Z').getUTCDay();}
function gymLive_(){return GYM.live||now_()>=GYM.open;}
function gymClosed_(d,nowS){return nowS>=addDay_(d,-1)+' '+GYM.cut;}
function gymDays_(test){const today=now_().slice(0,10);let d=(!test&&today<GYM.start)?GYM.start:today;let end=monEnd_(today);if(now_()>=today.slice(0,8)+GYM.openDay+' '+GYM.openAt)end=monEnd_(addDay_(end,1));if(end<GYM.trial.end)end=GYM.trial.end;const out=[];
  for(;d<=end;d=addDay_(d,1)){if(GYM.off.indexOf(d)>=0)continue;GYM.slots.forEach(s=>{if(s.dow===dow_(d))out.push({d:d,s:s.id,t:s.t});});}return out;}
function gymRows_(){const sh=gymSh_('짐 신청');const v=sh.getDataRange().getValues();const out=[];
  for(let r=1;r<v.length;r++)out.push({row:r+1,d:ymd_(v[r][0]),s:String(v[r][1]),t:String(v[r][2]),c:norm_(v[r][3]),n:norm_(v[r][4]),st:String(v[r][5]),at:String(v[r][6]),reg:String(v[r][7])});return out;}
function gymCount_(rows,d,s){let n=0,w=0;rows.forEach(r=>{if(r.d===d&&r.s===s){if(r.st==='신청')n++;else if(r.st==='대기')w++;}});return {n:n,w:w};}
function gymAdd_(rows,d,s,c,n,note){const sh=gymSh_('짐 신청');const k=gymCount_(rows,d,s);const st=k.n<GYM.cap?'신청':'대기';const t=now_();
  const slot=GYM.slots.filter(x=>x.id===s)[0];sh.appendRow([d,s,slot?slot.t:'',c,n,st,t,note||'',t]);rows.push({row:sh.getLastRow(),d:d,s:s,c:c,n:n,st:st,reg:note||''});return st;}
function gymSet_(row,st,note){if(note!=null)gymSh_('짐 신청').getRange(row,8).setValue(note);gymSh_('짐 신청').getRange(row,6).setValue(st);gymSh_('짐 신청').getRange(row,9).setValue(now_());}
// ----- 멤버십별 한 달 횟수 -----
// 횟수를 세는 단위(gymKey_) = 달. 체험 기간(12/29~1월)은 한 덩어리로 '2027-01'.
// 횟수 = 체험이면 모두 GYM.n, 아니면 BLACK은 GYM.n, BASIC은 0 + 원장님이 준 패치톡 1회권(짐 추가 탭: 정규 수업 결석·공휴일, 또는 1회 2만 원 입금).
// 남은 횟수는 다음 달로 안 넘어감. 신청과 '아직 마감 전인 대기'를 1회로 셈(자리가 안 난 채 마감된 대기는 안 셈).
function plan_(x){return String(x||'').trim().toUpperCase()==='BLACK'?'BLACK':'BASIC';}
function planOf_(c,n){const st=findStu_(ss_().getSheetByName('학생'),c,n);return plan_(st&&st.v[9]);}
function gymActs_(rows,u,nowS){return rows.filter(r=>r.c===u.c&&r.n===u.n&&(r.st==='신청'||(r.st==='대기'&&!gymClosed_(r.d,nowS))));}
function gymExtras_(){return gymSh_('짐 추가').getDataRange().getValues().slice(1).map((r,i)=>({row:i+2,ym:(r[0] instanceof Date)?ymd_(r[0]).slice(0,7):String(r[0]).slice(0,7),c:norm_(r[1]),n:norm_(r[2]),k:Number(r[3])||0}));}
function gymKey_(d){const e=GYM.trial.end.slice(0,7),ym=d.slice(0,7);return ym<e?e:ym;}
// 한 달(또는 체험 기간) 현황: q=기본 횟수, ex=받은 1회권, used=쓴 횟수, trial=무료 체험 기간인지
function gymMonth_(acts,ex,u,k){const tr=k===gymKey_(GYM.trial.end);
  return {q:tr||u.plan==='BLACK'?GYM.n:0,ex:ex.filter(x=>gymKey_(x.ym)===k&&x.c===u.c&&x.n===u.n).reduce((a,x)=>a+x.k,0),used:acts.filter(r=>gymKey_(r.d)===k).length,trial:tr};}
// d 날짜에 신청할 수 있는지: 'ok' / 'pay' BASIC이라 1회권이 필요함(1회 2만 원) / '' 횟수를 다 씀
function gymCan_(acts,ex,u,d){const m=gymMonth_(acts,ex,u,gymKey_(d));return m.used<m.q+m.ex?'ok':m.trial||u.plan==='BLACK'?'':'pay';}
function gymDrop_(rows,m){const was=m.st;gymSet_(m.row,'취소');m.st='취소';if(was==='신청')gymPromote_(rows,m.d,m.s);}
// 자리가 나면 대기 순서대로 올림. 마감 뒤에는 대기가 횟수에서 빠지므로, 그사이 다른 날로 횟수를 다 쓴 학생은 건너뜀
function gymPromote_(rows,d,s){if(gymCount_(rows,d,s).n>=GYM.cap)return;const nowS=now_();
  const ws=rows.filter(r=>r.d===d&&r.s===s&&r.st==='대기');
  for(let i=0;i<ws.length;i++){const w=ws[i];
    if(gymClosed_(d,nowS)){const u={c:w.c,n:w.n,plan:planOf_(w.c,w.n)};if(gymCan_(gymActs_(rows,u,nowS),gymExtras_(),u,d)!=='ok')continue;}
    gymSet_(w.row,'신청');w.st='신청';return;}}
function gymValid_(d,s,test){return gymDays_(test).some(x=>x.d===d&&x.s===s);}
function gymMine_(u){const rows=gymRows_();const nowS=now_();const today=nowS.slice(0,10);
  const slots=gymDays_(u.test).map(x=>{const k=gymCount_(rows,x.d,x.s);const m=rows.filter(r=>r.d===x.d&&r.s===x.s&&r.c===u.c&&r.n===u.n&&(r.st==='신청'||r.st==='대기'))[0];
    let pos=0;if(m&&m.st==='대기'){pos=rows.filter(r=>r.d===x.d&&r.s===x.s&&r.st==='대기').map(r=>r.row).indexOf(m.row)+1;}
    return {d:x.d,s:x.s,t:x.t,n:k.n,w:k.w,me:m?m.st:'',pos:pos,closed:gymClosed_(x.d,nowS)};});
  const acts=gymActs_(rows,u,nowS),ex=gymExtras_(),months={};
  [today<GYM.start?GYM.start:today].concat(slots.map(x=>x.d)).forEach(d=>{const ym=gymKey_(d);if(!months[ym])months[ym]=gymMonth_(acts,ex,u,ym);});
  slots.forEach(x=>{if(!x.me)x.can=gymCan_(acts,ex,u,x.d);});
  const past=rows.filter(r=>r.c===u.c&&r.n===u.n&&r.st==='신청'&&r.d<today).length;
  return {ok:true,live:gymLive_(),test:!!u.test,plan:u.plan,months:months,cfg:{cap:GYM.cap,open:GYM.open,start:GYM.start,cut:GYM.cut,n:GYM.n,slots:gymSlots_()},today:today,slots:slots,past:past};}
// 원장님 점검: 열쇠 번호로 '테스트 · master' 계정처럼 신청(시작일 전 날짜도 열림)
function gymUser_(b){if(b.k&&String(b.k)===P.getProperty('TEACHER_KEY'))return {c:'테스트',n:'master',test:true,plan:plan_(b.plan)};return auth_(b);}
Object.assign(API,{
  gymList:function(b){const u=gymUser_(b);if(!u)return {ok:false,err:'login'};return gymMine_(u);},
  gymBook:function(b){const u=gymUser_(b);if(!u)return {ok:false,err:'login'};const d=String(b.d||''),s=String(b.s||'');
    if(!gymLive_()&&!u.test)return {ok:false,err:'패치톡 신청은 12월 25일(금) 저녁 6시부터 열려요'};
    if(!gymValid_(d,s,u.test))return {ok:false,err:'아직 신청할 수 없는 날짜예요'};if(gymClosed_(d,now_()))return {ok:false,err:'신청이 마감됐어요 (전날 밤 '+GYM.cut+'까지)'};
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===u.c&&r.n===u.n)[0];let st;
    if(m&&(m.st==='신청'||m.st==='대기'))return Object.assign(gymMine_(u),{msg:'이미 신청했어요'});
    const tr=d<=GYM.trial.end,mm=Number(d.slice(5,7))+'월',can=gymCan_(gymActs_(rows,u,now_()),gymExtras_(),u,d);
    if(can!=='ok')return {ok:false,err:can==='pay'?'BASIC은 패치톡 1회에 2만 원이에요. 원장님께 카톡으로 말씀해 주세요. 입금이 확인되면 1회권을 넣어 드리고, 그때 신청할 수 있어요. 한 달에 '+GYM.n+'번 쓰는 BLACK(월 +4만 원)으로 바꾸고 싶을 때도 말씀해 주세요':tr?'무료 체험 '+GYM.n+'번을 모두 신청했어요. 날짜를 바꾸려면 다른 신청을 먼저 취소해 주세요':mm+' 횟수를 다 썼어요. 날짜를 바꾸려면 '+mm+' 신청을 먼저 취소해 주세요'};
    if(m){const k=gymCount_(rows,d,s);st=k.n<GYM.cap?'신청':'대기';gymSet_(m.row,st,'');}else st=gymAdd_(rows,d,s,u.c,u.n,'');
    return Object.assign(gymMine_(u),{msg:st==='신청'?'신청했어요! 그날 만나요':'자리가 차서 대기로 신청했어요. 자리가 나면 자동으로 신청돼요'});},
  gymCancel:function(b){const u=gymUser_(b);if(!u)return {ok:false,err:'login'};const d=String(b.d||''),s=String(b.s||'');
    if(gymClosed_(d,now_()))return {ok:false,err:'전날 밤 '+GYM.cut+'이 지나서 여기서는 취소할 수 없어요. 원장님께 카톡으로 알려 주세요'};
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===u.c&&r.n===u.n&&(r.st==='신청'||r.st==='대기'))[0];
    if(!m)return Object.assign(gymMine_(u),{msg:'신청 내역이 없어요'});gymDrop_(rows,m);
    return Object.assign(gymMine_(u),{msg:'취소했어요'});},
  gymDash:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const rows=gymRows_();
    const nowS=now_(),today=nowS.slice(0,10),from=addDay_(today,-21);const days=gymDays_();
    const ds={};days.forEach(x=>ds[x.d+'|'+x.s]=1);rows.forEach(r=>{if(r.d>=from)ds[r.d+'|'+r.s]=1;});
    const list=Object.keys(ds).sort().map(k=>{const p=k.split('|');const slot=GYM.slots.filter(x=>x.id===p[1])[0]||{};
      return {d:p[0],s:p[1],t:slot.t||'',past:p[0]<today,closed:gymClosed_(p[0],nowS),ppl:rows.filter(r=>r.d===p[0]&&r.s===p[1]&&r.st!=='취소').map(r=>({c:r.c,n:r.n,st:r.st}))};});
    const ex=gymExtras_();const k1=gymKey_(today);  // 현황판에는 이번 단위와 다음 달
    const yms=[k1,addDay_(k1+'-01',31).slice(0,7)];
    const mem=ss_().getSheetByName('학생').getDataRange().getValues().slice(1).filter(r=>r[2]==='승인').map(r=>{const u={c:norm_(r[0]),n:norm_(r[1]),plan:plan_(r[9])};const acts=gymActs_(rows,u,nowS);
      return Object.assign(u,{mo:yms.map(ym=>gymMonth_(acts,ex,u,ym))});});
    return {ok:true,live:gymLive_(),cfg:{cap:GYM.cap,open:GYM.open,start:GYM.start,cut:GYM.cut,n:GYM.n,slots:gymSlots_()},today:today,list:list,mem:mem,yms:yms};},
  // 원장님이 멤버십(BASIC/BLACK) 바꾸기: 학생 탭 J열
  gymPlan:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const sh=ss_().getSheetByName('학생');const st=findStu_(sh,norm_(b.c),norm_(b.n));
    if(!st)return {ok:false,err:'없음'};sh.getRange(1,10).setValue('멤버십');sh.getRange(st.row,10).setValue(plan_(b.plan));return {ok:true};},
  // 원장님이 타임별 레벨 적기(빈칸 = 레벨 곧 안내)
  gymLevel:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const s=String(b.s||'');if(!GYM.slots.some(x=>x.id===s))return {ok:false,err:'없는 타임이에요'};
    const lv={};gymSlots_().forEach(x=>{if(x.lv)lv[x.id]=x.lv;});const v=norm_(b.lv).slice(0,20);if(v)lv[s]=v;else delete lv[s];P.setProperty('GYM_LEVELS',JSON.stringify(lv));return {ok:true,slots:gymSlots_()};},
  // 원장님이 추가 횟수 주기(+1)/빼기(-1): 짐 추가 탭에 달·학생별 한 줄
  gymExtra:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const c=norm_(b.c),n=norm_(b.n),ym=String(b.ym||''),add=Number(b.add)<0?-1:1;
    if(!/^\d{4}-\d\d$/.test(ym)||!findStu_(ss_().getSheetByName('학생'),c,n))return {ok:false,err:'없음'};const sh=gymSh_('짐 추가'),ex=gymExtras_();
    const u={c:c,n:n,plan:planOf_(c,n)},mm=gymMonth_(gymActs_(gymRows_(),u,now_()),ex,u,ym);
    if(add<0&&(mm.ex<1||mm.used>=mm.q+mm.ex))return {ok:false,err:'뺄 1회권이 없어요 (이미 썼거나 0회)'};
    const x=ex.filter(x=>x.ym===ym&&x.c===c&&x.n===n)[0];if(x){sh.getRange(x.row,4).setValue(x.k+add);sh.getRange(x.row,5).setValue(now_());}else sh.appendRow([ym,c,n,add,now_()]);return {ok:true};},
  gymAdmin:function(b){if(String(b.k)!==P.getProperty('TEACHER_KEY'))return {ok:false,err:'key'};const d=String(b.d||''),s=String(b.s||''),c=norm_(b.c),n=norm_(b.n);
    const rows=gymRows_();const m=rows.filter(r=>r.d===d&&r.s===s&&r.c===c&&r.n===n&&r.st!=='취소')[0];
    if(b.act==='cancel'){if(!m)return {ok:false,err:'없음'};gymDrop_(rows,m);return {ok:true};}
    if(b.act==='in'){if(m&&m.st==='신청')return {ok:true};if(m){gymSet_(m.row,'신청');}else{/* 원장님이 직접 넣을 때는 횟수 제한 없음 */const slot=GYM.slots.filter(x=>x.id===s)[0];const t=now_();
      gymSh_('짐 신청').appendRow([d,s,slot?slot.t:'',c,n,'신청',t,'원장님',t]);}return {ok:true};}
    if(b.act==='cleartest'){gymRows_().forEach(r=>{if(r.c==='테스트'&&r.st!=='취소')gymSet_(r.row,'취소');});return {ok:true};}
    return {ok:false,err:'act'};}
});

// ===== 원장님 수업 보드 (주간 시간표 · 이슈 메모 · 출석) =====
const BOARD_H={'보드 반':['id','요일','시작','끝','TYPE','반','제목','학생','메모','상태','바뀐 시각'],
  '보드 이번주':['id','종류','날짜','반id','새 날짜','시작','끝','제목','학생','메모','바뀐 시각'],
  '보드 이슈':['id','작성일','내용','완료','완료일'],
  '보드 출석':['날짜','반id','학생','출석','메모','바뀐 시각']};
function bSh_(n){const ss=ss_();let sh=ss.getSheetByName(n);if(!sh){sh=ss.insertSheet(n);sh.appendRow(BOARD_H[n]);sh.setFrozenRows(1);
  sh.getRange(1,1,1,BOARD_H[n].length).setFontWeight('bold').setBackground('#FFE200');sh.getRange('A:K').setNumberFormat('@');}return sh;}
function bRows_(n){const v=bSh_(n).getDataRange().getValues();const h=BOARD_H[n];const out=[];
  for(let r=1;r<v.length;r++){const o={_r:r+1};h.forEach((k,i)=>{const x=v[r][i];o[k]=(x instanceof Date)?Utilities.formatDate(x,'Asia/Seoul',k.indexOf('시')>=0||k==='끝'?'HH:mm':'yyyy-MM-dd'):String(x);});out.push(o);}return out;}
function bPut_(n,o,key){const sh=bSh_(n);const h=BOARD_H[n];const rows=bRows_(n);o['바뀐 시각']=now_();
  const row=key?rows.filter(r=>key(r))[0]:null;const vals=h.map(k=>o[k]==null?(row?row[k]:''):o[k]);
  if(row)sh.getRange(row._r,1,1,h.length).setValues([vals]);else sh.appendRow(vals);}
function bDel_(n,key){const sh=bSh_(n);const rows=bRows_(n).filter(r=>key(r)).sort((a,b)=>b._r-a._r);rows.forEach(r=>sh.deleteRow(r._r));return rows.length;}
function bId_(){return Utilities.getUuid().slice(0,8);}
function bKey_(b){return String(b.k)===P.getProperty('TEACHER_KEY');}
const B_CLS=['id','요일','시작','끝','TYPE','반','제목','학생','메모','상태'],B_EX=['id','종류','날짜','반id','새 날짜','시작','끝','제목','학생','메모'];
function bPick_(o,ks){const r={};ks.forEach(k=>{if(o[k]!=null)r[k]=String(o[k]);});return r;}
Object.assign(API,{
  boardGet:function(b){if(!bKey_(b))return {ok:false,err:'key'};const w=String(b.w||'');if(!/^\d{4}-\d\d-\d\d$/.test(w))return {ok:false,err:'w'};
    const we=addDay_(w,6),strip=o=>{const r=Object.assign({},o);delete r._r;return r;};
    const ex=bRows_('보드 이번주').filter(r=>(r['날짜']>=w&&r['날짜']<=we)||(r['새 날짜']>=w&&r['새 날짜']<=we)).map(strip);
    const iss=bRows_('보드 이슈').filter(r=>r['완료']!=='Y'||r['완료일']>=addDay_(now_().slice(0,10),-30)).map(strip);
    const att=bRows_('보드 출석').filter(r=>r['날짜']>=w&&r['날짜']<=we).map(strip);
    const gym=gymRows_().filter(r=>r.d>=w&&r.d<=we&&r.st!=='취소').map(r=>({d:r.d,s:r.s,c:r.c,n:r.n,st:r.st}));
    return {ok:true,today:now_().slice(0,10),w:w,classes:bRows_('보드 반').map(strip),ex:ex,issues:iss,att:att,gym:gym,gymCfg:{cap:GYM.cap,live:gymLive_(),slots:gymSlots_()}};},
  boardSave:function(b){if(!bKey_(b))return {ok:false,err:'key'};const o=b.o||{};
    switch(b.op){
      case 'cls':{const id=o.id||bId_();bPut_('보드 반',Object.assign(bPick_(o,B_CLS),{id:id}),r=>r.id===id);return {ok:true,id:id};}
      case 'clsDel':{bDel_('보드 반',r=>r.id===String(o.id));return {ok:true};}
      case 'ex':{const id=o.id||bId_();bPut_('보드 이번주',Object.assign(bPick_(o,B_EX),{id:id}),r=>r.id===id);return {ok:true,id:id};}
      case 'exDel':{bDel_('보드 이번주',r=>r.id===String(o.id));return {ok:true};}
      case 'iss':{const id=o.id||bId_();const p={id:id};if(o.t!=null)p['내용']=String(o.t);if(!o.id)p['작성일']=now_().slice(0,10);
        if(o.done!=null){p['완료']=o.done?'Y':'';p['완료일']=o.done?now_().slice(0,10):'';}bPut_('보드 이슈',p,r=>r.id===id);return {ok:true,id:id};}
      case 'issDel':{bDel_('보드 이슈',r=>r.id===String(o.id));return {ok:true};}
      case 'att':{const d=String(o.d),id=String(o.id),n=String(o.n);
        if(!o.v&&!o.m){bDel_('보드 출석',r=>r['날짜']===d&&r['반id']===id&&r['학생']===n);return {ok:true};}
        bPut_('보드 출석',{'날짜':d,'반id':id,'학생':n,'출석':String(o.v||''),'메모':String(o.m||'')},r=>r['날짜']===d&&r['반id']===id&&r['학생']===n);return {ok:true};}
      case 'import':{if(bRows_('보드 반').length&&!o.replace)return {ok:false,err:'이미 반이 있어요'};
        if(o.replace){bDel_('보드 반',()=>true);}
        const sh=bSh_('보드 반');(o.classes||[]).forEach(c=>{const x=Object.assign(bPick_(c,B_CLS),{id:c.id||bId_(),'바뀐 시각':now_()});sh.appendRow(BOARD_H['보드 반'].map(k=>x[k]||''));});
        const si=bSh_('보드 이슈');(o.issues||[]).forEach(i=>si.appendRow([bId_(),String(i.d||now_().slice(0,10)),String(i.t),i.done?'Y':'',i.done?now_().slice(0,10):'']));
        return {ok:true,n:(o.classes||[]).length,i:(o.issues||[]).length};}
    }
    return {ok:false,err:'op'};}
});

// ===== 가입 신청 알림 (원장님 Gmail) =====
// 받는 주소: 스크립트 속성 NOTIFY_TO가 있으면 그 주소, 없으면 이 스크립트 주인(원장님) 계정.
// 처음 한 번 편집기에서 setupNotify 실행 → 메일 권한 승인 + 매일 아침 9시 리마인드 설정.
const DASH_URL='https://patchclaude.github.io/patch-shadowing/dash.html';
function notifyTo_(){return P.getProperty('NOTIFY_TO')||Session.getEffectiveUser().getEmail();}
function pendingList_(){return ss_().getSheetByName('학생').getDataRange().getValues().slice(1).filter(r=>norm_(r[2])==='대기').map(r=>({c:norm_(r[0]),n:norm_(r[1]),j:(r[3] instanceof Date)?Utilities.formatDate(r[3],'Asia/Seoul','yyyy-MM-dd HH:mm'):String(r[3])}));}
function esc_(s){return String(s).replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));}
function pendingMail_(subject,intro,list){const to=notifyTo_();if(!to||!list.length)return;
  const rows=list.map(p=>'<li><b>'+esc_(p.n)+'</b> ('+esc_(p.c)+') · 신청 '+esc_(p.j)+'</li>').join('');
  MailApp.sendEmail({to:to,subject:subject,name:'PATCH 쉐도잉 앱',
    body:intro+'\n\n'+list.map(p=>'- '+p.n+' ('+p.c+') 신청 '+p.j).join('\n')+'\n\n현황판에서 승인: '+DASH_URL,
    htmlBody:'<p>'+esc_(intro)+'</p><ul>'+rows+'</ul><p><a href="'+DASH_URL+'" style="display:inline-block;background:#FFE200;color:#111;padding:10px 16px;border-radius:8px;font-weight:bold;text-decoration:none">현황판에서 승인하기 →</a></p><p style="color:#888;font-size:12px">승인 전까지 학생은 로그인할 수 없어요. 승인 대기가 남아 있으면 매일 아침 9시에 다시 알려 드려요.</p>'});}
function notifySignup_(c,n){const list=pendingList_();
  pendingMail_('[PATCH 앱] 가입 신청: '+n+' ('+c+')'+(list.length>1?' · 승인 대기 '+list.length+'명':''),
    n+' ('+c+') 학생이 쉐도잉 앱에 가입 신청했어요. 지금 승인 대기 '+list.length+'명이에요.',list);}
function remindPending(){const list=pendingList_();if(!list.length)return;
  pendingMail_('[PATCH 앱] 승인 대기 '+list.length+'명 리마인드','쉐도잉 앱 가입 승인을 기다리는 학생이 '+list.length+'명 있어요.',list);}
function setupNotify(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='remindPending').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('remindPending').timeBased().everyDays(1).atHour(9).inTimezone('Asia/Seoul').create();
  Logger.log('알림 받는 주소: '+notifyTo_()+' / 메일 남은 횟수: '+MailApp.getRemainingDailyQuota());remindPending();}

// ===== 학생 오류 보고 알림 (원장님 Gmail) =====
// 학생이 '⚠ 오류 보고'를 보내면 바로 메일. 기록 탭(종류 '오류보고')과 현황판 '학생 오류 보고' 목록에도 그대로 남음.
function notifyReport_(u,ep,rp){const to=notifyTo_();if(!to)return;
  const where=ep==='_app'?'앱 화면':ep,who=u.n==='master'?' 계정이':' 학생이';const line=e=>(e.i==null||ep==='_app'?'':(e.i+1)+'번 문장 · ')+String(e.v==null?'':e.v);
  MailApp.sendEmail({to:to,subject:'[PATCH 앱] 오류 보고: '+u.n+' ('+u.c+') · '+where,name:'PATCH 쉐도잉 앱',
    body:u.n+' ('+u.c+')'+who+' '+where+'에서 오류를 보냈어요.\n\n'+rp.map(e=>'- '+line(e)).join('\n')+'\n\n현황판 학생 오류 보고: '+DASH_URL,
    htmlBody:'<p><b>'+esc_(u.n)+'</b> ('+esc_(u.c)+')'+who+' <b>'+esc_(where)+'</b>에서 오류를 보냈어요.</p><ul>'+rp.map(e=>'<li>'+esc_(line(e))+'</li>').join('')+'</ul><p><a href="'+DASH_URL+'" style="display:inline-block;background:#FFE200;color:#111;padding:10px 16px;border-radius:8px;font-weight:bold;text-decoration:none">현황판에서 보기 →</a></p>'});}
function repId_(tm,c,n,ep,i){return [tm,norm_(c),norm_(n),ep,i].join('|');}
const REP_H=['id(시각|반|이름|회차|문장)','상태','처리 내용','바뀐 시각','학생에게 보낼 말','학생 메일','앱에서 봄'];
function repSh_(){const ss=ss_();let sh=ss.getSheetByName('오류 처리');if(!sh){sh=ss.insertSheet('오류 처리');sh.appendRow(REP_H);sh.setFrozenRows(1);}
  else if(sh.getLastColumn()<7)sh.getRange(1,1,1,7).setValues([REP_H]);return sh;}
function tm_(x){if(x instanceof Date)return Utilities.formatDate(x,'Asia/Seoul','yyyy-MM-dd HH:mm');const m=String(x||'').match(/^(\d{4}-\d\d-\d\d)[ T](\d{1,2}):(\d\d)/);return m?m[1]+' '+('0'+m[2]).slice(-2)+':'+m[3]:String(x||'');}
function repRows_(sh){return sh.getDataRange().getValues().map((r,i)=>{const id=String(r[0]||''),p=id.split('|');
  return {row:i+1,id:id,c:norm_(p[1]),n:norm_(p[2]),ep:p[3]||'',i:p[4]||'',st:String(r[1]||'접수'),note:String(r[2]||''),at:tm_(r[3]),msg:String(r[4]||'').trim(),sent:r[5] instanceof Date?tm_(r[5]):String(r[5]||''),seen:tm_(r[6])};}).slice(1).filter(r=>r.id);}
function repStates_(){const o={};repRows_(repSh_()).forEach(r=>{o[r.id]=r;});return o;}

// ===== 학생에게 보내는 알림 (원장님 12-27): 가입 승인 메일 + 오류 해결 메일·앱 알림 =====
// 이메일은 '학생' 탭 K열에만 있음. 저장소·현황판 응답에는 전체 주소를 넣지 않음(현황판은 가린 주소만).
const APP_URL='https://patchclaude.github.io/patch-shadowing/';
const SOLVED_FROM='2026-12-27 08:00'; // 이때부터 '해결'된 보고만 학생에게 알림(옛 보고가 한꺼번에 나가지 않게)
const SOLVED_MSG='보내 주신 내용을 확인하고 처리했어요. 앱을 새로 열고 다시 해 보세요.';
function mail_(x){const s=String(x||'').trim();return s.length<=100&&/^[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/.test(s)?s:'';}
function maskMail_(x){const s=mail_(x);if(!s)return '';const p=s.split('@');return p[0].slice(0,2)+'***@'+p[1];}
function mailCol_(sh){if(sh.getLastColumn()<11)sh.getRange(1,11).setValue('이메일');}
function setMail_(sh,row,em){mailCol_(sh);sh.getRange(row,11).setValue(em);}
function stuMail_(to,subject,lines,btn){MailApp.sendEmail({to:to,subject:subject,name:'PATCH English',body:lines.join('\n')+'\n\n'+btn+': '+APP_URL,
  htmlBody:lines.map(t=>'<p>'+esc_(t)+'</p>').join('')+'<p><a href="'+APP_URL+'" style="display:inline-block;background:#FFE200;color:#111;padding:10px 16px;border-radius:8px;font-weight:bold;text-decoration:none">'+esc_(btn)+' →</a></p><p style="color:#888;font-size:12px">패치 훈련 앱에 이메일을 적어 주셔서 보내 드려요. 앱의 ‘내 정보’에서 이메일을 바꾸거나 지울 수 있어요.</p>'});}
// 돌려주는 값: 'sent' 보냄 / 'none' 이메일 없음 / 'fail' 못 보냄 (현황판이 그대로 알려 줌)
function mailApproved_(c,n,em){if(!em)return 'none';
  try{stuMail_(em,'[PATCH English] 훈련 앱 가입이 승인됐어요 🎉',['안녕하세요, '+n+'님! 패치 훈련 앱 가입이 승인됐어요.','반 '+c+', 이름 '+n+', 가입할 때 정한 숫자 4자리로 로그인하시면 바로 쓰실 수 있어요.'],'앱 열기');return 'sent';}catch(x){return 'fail';}}
// ----- 카카오 알림톡(솔라피) -----
// 스크립트 속성 SOLAPI_KEY·SOLAPI_SECRET·KK_PF(채널)·KK_T_OK(가입 승인 템플릿)·KK_T_FIX(오류 해결 템플릿)이 모두 있고 KK_ON이 'on'일 때만 켜짐. 꺼져 있으면 화면에 휴대폰 칸도 안 나오고 메일만 감
// 휴대폰은 '학생' 탭 L열에만 있음. 저장소·현황판 응답에는 전체 번호를 넣지 않음(현황판은 가린 번호만)
function kkOn_(){return P.getProperty('KK_ON')==='on'&&['SOLAPI_KEY','SOLAPI_SECRET','KK_PF','KK_T_OK','KK_T_FIX'].every(k=>!!P.getProperty(k));}
function phone_(x){const d=String(x||'').replace(/[\s.\-]/g,'').replace(/^\+?82(?=1)/,'0');return /^010\d{8}$/.test(d)?d.slice(0,3)+'-'+d.slice(3,7)+'-'+d.slice(7):'';}
function maskPhone_(x){const s=phone_(x);return s?s.slice(0,4)+'****'+s.slice(8):'';}
function phoneCol_(sh){mailCol_(sh);if(sh.getLastColumn()<12)sh.getRange(1,12).setValue('휴대폰');}
function setPhone_(sh,row,ph){phoneCol_(sh);sh.getRange(row,12).setValue(ph);}
// 솔라피가 접수하면 true. 문자 대체 발송은 끔(해외 서버인 Apps Script에서는 문자가 섞이면 요청 전체가 막힘)
function talk_(ph,tpl,vars){const v={};Object.keys(vars).forEach(k=>{v['#{'+k+'}']=String(vars[k]);});
  const date=new Date().toISOString(),salt=Utilities.getUuid().replace(/-/g,'');const sg=hex_(Utilities.computeHmacSha256Signature(date+salt,P.getProperty('SOLAPI_SECRET')));
  const r=UrlFetchApp.fetch('https://api.solapi.com/messages/v4/send-many/detail',{method:'post',contentType:'application/json',muteHttpExceptions:true,
    headers:{Authorization:'HMAC-SHA256 apiKey='+P.getProperty('SOLAPI_KEY')+', date='+date+', salt='+salt+', signature='+sg},
    payload:JSON.stringify({messages:[{to:ph.replace(/-/g,''),kakaoOptions:{pfId:P.getProperty('KK_PF'),templateId:P.getProperty(tpl),variables:v,disableSms:true}}]})});
  let j={};try{j=JSON.parse(r.getContentText());}catch(x){}
  if(r.getResponseCode()===200&&!(j.failedMessageList||[]).length)return true;
  Logger.log('알림톡 실패 '+r.getResponseCode()+' '+(j.errorCode||((j.failedMessageList||[])[0]||{}).statusCode||''));return false;}
// 편집기에서 직접 실행하는 시험 발송: 스크립트 속성 KK_TEST에 적은 번호로만 두 문구를 한 통씩 보냄(KK_ON과 상관없음, 학생에게는 안 감)
function testTalk(){const ph=phone_(P.getProperty('KK_TEST'));if(!ph){Logger.log('KK_TEST에 받을 휴대폰 번호가 없음');return;}
  Logger.log('가입 승인: '+talk_(ph,'KK_T_OK',{'이름':'테스트','반':'기타'}));
  Logger.log('오류 처리: '+talk_(ph,'KK_T_FIX',{'이름':'테스트','보고일':'12월 29일','위치':'앱 화면','처리결과':'시험 발송이에요. 확인하고 처리했어요.'}));}
function talkApproved_(c,n,ph){if(!kkOn_()||!ph)return 'none';try{return talk_(ph,'KK_T_OK',{'이름':n,'반':c})?'sent':'fail';}catch(x){return 'fail';}}
const SHOW={fr:'프렌즈',of:'오피스',mf:'모던패밀리','it':'인턴',wd:'원더',hb:'글쓰기'};
function epLabel_(r){const m=String(r.ep).match(/^([a-z]+)-(.+)$/);if(!m||!SHOW[m[1]])return '앱 화면';
  const e=m[2].match(/^e(\d+)$/),t=m[1]==='hb'?'':' '+(e?e[1]+'회차':m[2].toUpperCase().replace('-','_'));return SHOW[m[1]]+t+(r.i?' '+r.i+'번':'');}
function solved_(r){return r.st==='해결'&&r.at>=SOLVED_FROM&&r.n!=='master';}
function notices_(u){return repRows_(repSh_()).filter(r=>solved_(r)&&!r.seen&&r.c===u.c&&r.n===u.n).slice(-10).map(r=>({id:r.id,d:r.id.slice(0,10),ep:r.ep,i:r.i,msg:r.msg||SOLVED_MSG}));}
// '해결'인데 아직 안 알린 보고를 학생별로 묶어 메일. only = 그 id만(현황판에서 누를 때)
function notifySolved_(only){const sh=repSh_();const L=repRows_(sh).filter(r=>solved_(r)&&!r.sent&&(!only||r.id===only));if(!L.length)return;
  const st=ss_().getSheetByName('학생');const by={};L.forEach(r=>{(by[r.c+'|'+r.n]=by[r.c+'|'+r.n]||[]).push(r);});
  Object.keys(by).forEach(k=>{const rs=by[k],s=findStu_(st,rs[0].c,rs[0].n),on=!!s&&s.v[2]==='승인',em=on?mail_(s.v[10]):'',ph=on&&kkOn_()?phone_(s.v[11]):'';
    if(em&&!ph&&MailApp.getRemainingDailyQuota()<1)return; // 오늘 보낼 수 있는 메일 수를 다 썼으면 비워 두고 다음에 다시
    const day=r=>Number(r.id.slice(5,7))+'/'+Number(r.id.slice(8,10));let mailed=false;
    if(em){try{stuMail_(em,'[PATCH English] 보내 주신 오류를 처리했어요',['안녕하세요, '+rs[0].n+'님! 앱에서 보내 주신 오류 보고를 처리했어요.'].concat(rs.map(r=>'· '+day(r)+' '+epLabel_(r)+': '+(r.msg||SOLVED_MSG)),['알려 주셔서 고마워요!']),'앱에서 확인하기');mailed=true;}catch(x){}}
    // 알림톡은 보고 1건에 1통(템플릿이 1건짜리). F열에는 '시각 카톡·메일'처럼 간 길을 같이 적음
    rs.forEach(r=>{let talked=false;if(ph){try{talked=talk_(ph,'KK_T_FIX',{'이름':r.n,'보고일':Number(r.id.slice(5,7))+'월 '+Number(r.id.slice(8,10))+'일','위치':epLabel_(r),'처리결과':r.msg||SOLVED_MSG});}catch(x){}}
      const how=(talked?['카톡']:[]).concat(mailed?['메일']:[]);sh.getRange(r.row,6).setValue(how.length?now_()+' '+how.join('·'):em||ph?'보내기 실패':'연락처 없음');});});}
// 현황판을 거치지 않고 시트에 바로 '해결'을 적은 경우(웨비)도 10분 안에 알림. 처음 한 번 편집기에서 setupSolved 실행
function sweepSolved(){const lock=LockService.getScriptLock();if(!lock.tryLock(20000))return;try{notifySolved_();}finally{lock.releaseLock();}}
function setupSolved(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sweepSolved').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sweepSolved').timeBased().everyMinutes(10).create();repSh_();mailCol_(ss_().getSheetByName('학생'));Logger.log('해결 알림: 10분마다 확인 / 메일 남은 횟수: '+MailApp.getRemainingDailyQuota());}
