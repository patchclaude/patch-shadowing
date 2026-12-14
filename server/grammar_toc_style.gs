
// ==== 2026-12-14 목차 16~19강 링크 서식을 15강 줄과 같게 ====
function bmfStyle_(which){
  var doc=DocumentApp.openById(BMF_DOCS[which]);var body=doc.getTabs()[0].asDocumentTab().getBody();
  var links=[];for(var ci=0;ci<Math.min(20,body.getNumChildren());ci++)bmfLinks_(body.getChild(ci),links);
  var rows={};links.forEach(function(L){var n=bmfRowNum_(L.el);(rows[n]=rows[n]||[]).push(L);});
  var tpl=rows[15]||rows[14];var log=[];
  [16,17,18,19].forEach(function(n){var R=rows[n]||[];
    R.forEach(function(L,i){var T=tpl[Math.min(i,tpl.length-1)];
      var col=T.el.getForegroundColor(T.st),ul=T.el.isUnderline(T.st);
      L.el.setForegroundColor(L.st,L.en,col);L.el.setUnderline(L.st,L.en,!!ul);
      log.push(n+':'+i+' "'+L.txt.substring(0,8)+'" <- "'+T.txt.substring(0,8)+'" '+col+' u='+ul);});});
  doc.saveAndClose();
  Logger.log('STY '+which+' tpl='+tpl.length+' '+log.join(' | '));
}
function bmfStyleWs(){bmfStyle_('ws');}
function bmfStyleAns(){bmfStyle_('ans');}
function bmfStyleDr(){bmfStyle_('dr');}
