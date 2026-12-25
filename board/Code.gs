/** @OnlyCurrentDoc
 * 아빠수저 맛집 지도 "우리 동네 와주세요" 신청판 저장 프로그램.
 * 구글 시트의 확장 프로그램 > Apps Script 에 붙여넣고, setup 을 한 번 실행한 뒤 웹 앱으로 배포합니다.
 * 상태 칸이 '대기'나 '숨김'이면 사이트에 나오지 않습니다. */
const HEAD=['번호','신청일','상태','지역','가게','메뉴','가주세요 이유','인스타 아이디','댓글 단 릴스','추천','다녀온 영상 주소'];
const SHOW=['공개','갈 예정','다녀옴'],NEED=5;
function setup(){
  const b=SpreadsheetApp.getActive();
  const s=b.getSheetByName('신청')||b.insertSheet('신청',0);
  if(!s.getLastRow())s.appendRow(HEAD);
  s.setFrozenRows(1);
  s.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['대기'].concat(SHOW,['숨김']),true).build());
  const v=b.getSheetByName('추천기록')||b.insertSheet('추천기록');
  if(!v.getLastRow())v.appendRow(['번호','기기','날짜']);
}
const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const rows=n=>{const s=SpreadsheetApp.getActive().getSheetByName(n),l=s.getLastRow();return l<2?[]:s.getRange(2,1,l-1,s.getLastColumn()).getValues()};
const clean=(v,n)=>{const t=String(v==null?'':v).replace(/[\u0000-\u001f<>]/g,' ').trim().slice(0,n);return/^[=+\-@']/.test(t)?' '+t:t};
const mask=v=>{const t=String(v).trim();return t.slice(0,2)+'***'};
function doGet(){
  return out({ok:1,list:rows('신청').filter(r=>SHOW.indexOf(r[2])>=0).map(r=>({id:r[0],st:r[2],area:r[3],shop:r[4],menu:r[5],why:r[6],who:mask(r[7]),n:Number(r[9])||0,url:/^https:\/\/www\.instagram\.com\//.test(r[10])?r[10]:''}))});
}
function doPost(e){
  const lock=LockService.getScriptLock();
  try{lock.waitLock(15000)}catch(x){return out({ok:0,msg:'지금 신청이 몰려 있어요. 잠시 뒤에 다시 눌러 주세요.'})}
  try{
    const d=JSON.parse(e.postData.contents);
    return out(d.type==='me'?vote(d):d.type==='new'?add(d):{ok:0,msg:'알 수 없는 요청이에요.'});
  }catch(x){return out({ok:0,msg:'저장하지 못했어요. 다시 시도해 주세요.'})}
  finally{lock.releaseLock()}
}
function add(d){
  if(d.site)return{ok:1};
  const area=clean(d.area,30),shop=clean(d.shop,40),menu=clean(d.menu,30),why=clean(d.why,120),ig=String(d.ig||'').trim().replace(/^@/,'').toLowerCase();
  if(!area||!shop)return{ok:0,msg:'지역과 가게 이름을 적어 주세요.'};
  if(!/^[a-z0-9._]{1,30}$/.test(ig))return{ok:0,msg:'인스타 아이디를 확인해 주세요. 영어, 숫자, 점, 밑줄만 쓸 수 있어요.'};
  const reels=[...new Set((Array.isArray(d.reels)?d.reels:[]).map(x=>String(x)).filter(x=>/^[\w-]{5,20}$/.test(x)))];
  if(reels.length!==NEED)return{ok:0,msg:'댓글 단 릴스를 '+NEED+'개 골라 주세요.'};
  const mine=rows('신청').filter(r=>String(r[7]).trim()===ig);
  if(mine.some(r=>r[2]==='대기'))return{ok:0,msg:'확인을 기다리는 신청이 있어요. 확인이 끝나면 또 신청할 수 있어요.'};
  const used=mine.filter(r=>r[2]!=='숨김').map(r=>String(r[8])).join(' ').split(/\s+/);
  if(reels.some(x=>used.indexOf(x)>=0))return{ok:0,msg:'전에 쓴 릴스가 들어 있어요. 새로 댓글 단 릴스로 골라 주세요.'};
  const s=SpreadsheetApp.getActive().getSheetByName('신청'),id=Utilities.getUuid().slice(0,8),r=s.getLastRow()+1;
  s.getRange(r,1,1,HEAD.length).setNumberFormat('@').setValues([['r'+id,Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm'),'대기',area,shop,menu,why,ig,reels.join(' '),'0','']]);
  return{ok:1};
}
function vote(d){
  const id=String(d.id||''),dev=String(d.dev||'');
  if(!/^[\w-]{10,40}$/.test(dev))return{ok:0,msg:'다시 시도해 주세요.'};
  const all=rows('신청'),i=all.findIndex(r=>r[0]===id&&['공개','갈 예정'].indexOf(r[2])>=0);
  if(i<0)return{ok:0,msg:'지금은 추천할 수 없는 신청이에요.'};
  const n=Number(all[i][9])||0;
  if(rows('추천기록').some(r=>r[0]===id&&r[1]===dev))return{ok:1,n:n};
  SpreadsheetApp.getActive().getSheetByName('추천기록').appendRow([id,dev,new Date()]);
  SpreadsheetApp.getActive().getSheetByName('신청').getRange(i+2,10).setValue(n+1);
  return{ok:1,n:n+1};
}
