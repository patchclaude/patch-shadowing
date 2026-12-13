
// ==== 2026-12-13 문법책 파파고 QR -> 짧은 주소 QR 교체 ====
var QRF_MAP = {"ws": {"00e13db1468aea4eb446e51331f35ddb": "01b", "fd2cf1ba7a40b2a4180278703b6dc7c5": "01c", "c0b5087f38e9bbddae06c58c040523bb": "02b", "5e69aa8c7da3961e48f783c4aa873118": "02c", "1e989e0523bd1e27380b1eb3160c2740": "03b", "cbe4e0d5bbae99fad172b24d306a5a05": "03c", "f8ae0fd9ec85ea85b417d3d0b99e7b3a": "04b", "fde32176abfec5bdeb895ac2f090a39c": "04c", "5007f252ad25aa9437d6972775ad680c": "05b", "cea9c20c60569d1ebbcf046eca265c7f": "05c", "62cdc8710d4875bf5bb54cfcb060de65": "06b", "ddf3574d74a8bbfdf04eaa7738e8c519": "06c", "af00161499388e42d3073d9055fa7438": "07b", "5f3632ae9c7afe3dac54a391a84f222a": "07c", "856dce10eb7e6d88fb0aabf1d6b4e7d4": "08b", "55af8e614500955db757e7daa24b650d": "08c", "eca15dfbf60987940bee49400da36b6c": "09b", "e5374be5c4ed883bccf8667afd12ea67": "09c", "97bd1e02161b31c32327f31dbdfa9592": "10b", "4139f2f486175a7ce31df71d4e841b52": "10c", "d59a1e3a9f42902ba24fe041edf25873": "11b", "d8a5e4533300359d3bf38d67df4be590": "11c", "bec540851bb3538a167edbcdb84e2dd1": "12b", "5bdd99ca5b1e5f860953c0d6eab5475b": "12c", "8ae2dc73381f395018ceef365dd718c0": "13b", "c186de74ad53f33256aaa128cbc42c00": "13c", "7eebf87ef7e3d632d040d0443483b60c": "14b", "9dbfaa61150b0961978228a7968f2b44": "14c", "539b741d266e6196f6cfc9827611db34": "15b", "b855d7d3dbf243703bae5f94c90fbe24": "15c", "b2064013800c3f9f8e0ca9b812c58239": "16b", "d4cb86ec6e8f9ac9bfd6e95ca268fff0": "16c", "c99514322ede3ea23041126269a1a8ef": "17b", "89eb120773c325ada24cb886345d5ac0": "17c", "40c9c5117af5e063f37d973653e9c415": "18b", "2f86e29b0d9b8a8e375efdad4f797f3e": "18c", "0c3fbecb86b79ba64846e2c25a565f1e": "19b", "748155679ca427737a49478fd4a395b3": "19c"}, "ans": {"00e13db1468aea4eb446e51331f35ddb": "01b", "fd2cf1ba7a40b2a4180278703b6dc7c5": "01c", "c0b5087f38e9bbddae06c58c040523bb": "02b", "5e69aa8c7da3961e48f783c4aa873118": "02c", "1e989e0523bd1e27380b1eb3160c2740": "03b", "cbe4e0d5bbae99fad172b24d306a5a05": "03c", "f8ae0fd9ec85ea85b417d3d0b99e7b3a": "04b", "fde32176abfec5bdeb895ac2f090a39c": "04c", "5007f252ad25aa9437d6972775ad680c": "05b", "cea9c20c60569d1ebbcf046eca265c7f": "05c", "bfbd8ddf9c846e1f985e44f63eaa3e57": "06b", "ddf3574d74a8bbfdf04eaa7738e8c519": "06c", "af00161499388e42d3073d9055fa7438": "07b", "5f3632ae9c7afe3dac54a391a84f222a": "07c", "856dce10eb7e6d88fb0aabf1d6b4e7d4": "08b", "55af8e614500955db757e7daa24b650d": "08c", "eca15dfbf60987940bee49400da36b6c": "09b", "e5374be5c4ed883bccf8667afd12ea67": "09c", "97bd1e02161b31c32327f31dbdfa9592": "10b", "4139f2f486175a7ce31df71d4e841b52": "10c", "d59a1e3a9f42902ba24fe041edf25873": "11b", "d8a5e4533300359d3bf38d67df4be590": "11c", "bec540851bb3538a167edbcdb84e2dd1": "12b", "5bdd99ca5b1e5f860953c0d6eab5475b": "12c", "8ae2dc73381f395018ceef365dd718c0": "13b", "c186de74ad53f33256aaa128cbc42c00": "13c", "7eebf87ef7e3d632d040d0443483b60c": "14b", "9dbfaa61150b0961978228a7968f2b44": "14c", "539b741d266e6196f6cfc9827611db34": "15b", "b855d7d3dbf243703bae5f94c90fbe24": "15c", "b2064013800c3f9f8e0ca9b812c58239": "16b", "d4cb86ec6e8f9ac9bfd6e95ca268fff0": "16c", "c99514322ede3ea23041126269a1a8ef": "17b", "89eb120773c325ada24cb886345d5ac0": "17c", "40c9c5117af5e063f37d973653e9c415": "18b", "2f86e29b0d9b8a8e375efdad4f797f3e": "18c", "0c3fbecb86b79ba64846e2c25a565f1e": "19b", "748155679ca427737a49478fd4a395b3": "19c"}};
var QRF_DOCS = {ans:'1pguAkjh9wiABeSj036hO_lxZKZEm9r7nC_aCQYcqc90', ws:'1nTFm4DLn1apDpOcCHEud2gPrj68gu9ncE3z76J82HCs'};
function qrfHex_(b){return b.map(function(x){return ('0'+(x&255).toString(16)).slice(-2);}).join('');}
function qrfWalk_(el,out){
  if(el.getType()==DocumentApp.ElementType.INLINE_IMAGE){
    var by=el.getBlob().getBytes();
    out.push({el:el,md:qrfHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,by)),w:el.getWidth(),h:el.getHeight()});return;}
  if(typeof el.getNumChildren=='function'){for(var i=0;i<el.getNumChildren();i++)qrfWalk_(el.getChild(i),out);}
}
function qrfDo_(which,doSwap){
  var doc=DocumentApp.openById(QRF_DOCS[which]);var out=[];qrfWalk_(doc.getBody(),out);
  var map=QRF_MAP[which];var hit=0,keys=[];
  out.forEach(function(o){var k=map[o.md];if(!k)return;hit++;keys.push(k+':'+o.w+'x'+o.h);
    if(doSwap){
      var blob=UrlFetchApp.fetch('https://patchclaude.github.io/patch-shadowing/q/img/'+k+'.png').getBlob();
      var w=o.w,h=o.h; if(w<50||h<50){w=88;h=88;}
      var p=o.el.getParent();var idx=p.getChildIndex(o.el);
      var ni=p.insertInlineImage(idx,blob);ni.setWidth(w).setHeight(h);o.el.removeFromParent();}
  });
  if(doSwap) doc.saveAndClose();
  Logger.log('QRF '+which+' images='+out.length+' matched='+hit+' '+keys.join(' '));
}
function qrfDryAns(){qrfDo_('ans',false);}
function qrfDryWs(){qrfDo_('ws',false);}
function qrfSwapAns(){qrfDo_('ans',true);}
function qrfSwapWs(){qrfDo_('ws',true);}
