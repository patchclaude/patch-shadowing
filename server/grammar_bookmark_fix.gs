
// ==== 2026-12-14 문법책 목차 북마크 점검/복구 ====
var BMF_DOCS = {ws:'1nTFm4DLn1apDpOcCHEud2gPrj68gu9ncE3z76J82HCs', ans:'1pguAkjh9wiABeSj036hO_lxZKZEm9r7nC_aCQYcqc90', dr:'1kpKyW94kpe92_p8LMprpRf4lLfyVUQgJOQi-609XuCQ'};
function bmfLinks_(el,out){
  var t=el.getType();
  if(t==DocumentApp.ElementType.TEXT){
    var idx=el.getTextAttributeIndices(), s=el.getText();
    for(var i=0;i<idx.length;i++){var u=el.getLinkUrl(idx[i]);if(u&&u.indexOf('bookmark=')>=0){var e=(i+1<idx.length?idx[i+1]:s.length)-1;out.push({el:el,st:idx[i],en:e,url:u,txt:s.substring(idx[i],e+1)});}}
    return;}
  if(typeof el.getNumChildren=='function'){for(var j=0;j<el.getNumChildren();j++)bmfLinks_(el.getChild(j),out);}
}
function bmfRowNum_(el){var p=el;while(p&&p.getType()!=DocumentApp.ElementType.TABLE_ROW)p=p.getParent();var s=p?p.getText():el.getParent().getText();var m=s.match(/(\d{1,2})\s*강/);return m?+m[1]:0;}
function bmfPar_(el){var p=el;while(p&&p.getType()!=DocumentApp.ElementType.PARAGRAPH&&p.getType()!=DocumentApp.ElementType.LIST_ITEM)p=p.getParent();return p;}
function bmfInTable_(el){var p=el;while(p){if(p.getType()==DocumentApp.ElementType.TABLE)return true;p=p.getParent();}return false;}
function bmfDo_(which,fix){
  var doc=DocumentApp.openById(BMF_DOCS[which]);var tab=doc.getTabs()[0].asDocumentTab();var body=tab.getBody();
  var bms={};tab.getBookmarks().forEach(function(b){bms[b.getId()]=b;});
  var links=[];bmfLinks_(body,links);
  var log=[],bad=0,made={};
  links.forEach(function(L){
    var m=L.url.match(/bookmark=([\w.\-]+)/);var id=m?m[1]:'';var n=bmfRowNum_(L.el);
    var b=bms[id];var tgt=b?String(bmfPar_(b.getPosition().getElement())?bmfPar_(b.getPosition().getElement()).getText():'').substring(0,18):'';
    var ok=b&&n&&tgt.indexOf(n+'강')>=0;
    if(!ok){bad++;log.push('BAD n='+n+' "'+L.txt.substring(0,15)+'" id='+id+' exists='+!!b+' tgt='+tgt);
      if(fix&&n){
        var nb=made[n];
        if(!nb){var r=null,f=null;while((f=body.findText('^'+n+'강: ',f))){if(!bmfInTable_(f.getElement())){r=f;break;}}
          if(!r){log.push('  NOHEAD '+n);return;}
          nb=tab.addBookmark(tab.newPosition(r.getElement(),0));made[n]=nb;}
        var newUrl=L.url.replace(/bookmark=[\w.\-]+/,'bookmark='+nb.getId());
        L.el.setLinkUrl(L.st,L.en,newUrl);log.push('  FIXED -> '+nb.getId());}
    }
  });
  if(fix)doc.saveAndClose();
  Logger.log('BMF '+which+' bookmarks='+Object.keys(bms).length+' links='+links.length+' bad='+bad+'\n'+log.join('\n'));
}
function bmfDryWs(){bmfDo_('ws',false);}
function bmfDryAns(){bmfDo_('ans',false);}
function bmfDryDr(){bmfDo_('dr',false);}
function bmfFixWs(){bmfDo_('ws',true);}
function bmfFixAns(){bmfDo_('ans',true);}
function bmfFixDr(){bmfDo_('dr',true);}
