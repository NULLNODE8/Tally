// TALLY storefront backend: Sheet as database, action whitelist.
// Security: admin actions require codeHash matching Script Properties ADMIN_CODE_HASH.
// Customer actions (orderCreate/paymentRegister/wishCreate/orderQuery/menuGet) are public.
const SCRIPT_VERSION='tally-v1.0', SCHEMA_VERSION='v7';
const ADMIN_ACTIONS=['statusAdvance','menuSync','archiveGroup','shipExport','shipImport','secondNotify','probeConvert','summarySync','wishQuote','customerExport','customerImport','settingsSync','purgeOld'];
const HELPER_ACTIONS=['statusAdvance','wishQuote'];
function ss_(){const p=PropertiesService.getScriptProperties();let id=p.getProperty('SHEET_ID');
  if(!id){const s=SpreadsheetApp.create('TALLY 店面後台');id=s.getId();p.setProperty('SHEET_ID',id);
    ['訂單','許願','菜單','封存','紀錄'].forEach((n,i)=>{const sh=i===0?s.getSheets()[0]:s.insertSheet(n);
      sh.setName(n);sh.appendRow(['時間','編號','摘要','狀態','內容JSON'])})}
  return SpreadsheetApp.openById(id)}
function sheet_(n){const s=ss_();const sh=s.getSheetByName(n)||s.insertSheet(n);
  const STRUCT=['訂單主表','客戶名單','編號索引','開團表','商品表','商品彙總','許願池表','意向登記','二補表'];
  if(sh.getLastRow()===0&&STRUCT.indexOf(n)<0)sh.appendRow(['時間','編號','摘要','狀態','內容JSON']);return sh}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o))
  .setMimeType(ContentService.MimeType.JSON)}
function summary_(o){o=o||{};const p=[];
 if(o.name)p.push(o.name);if(o.items)p.push(o.items);
 if(o.total!=null)p.push('NT$'+o.total);if(o.last5)p.push('末五碼 '+o.last5);
 if(o.state)p.push('開團 '+(o.state.groups||[]).length+' 團／商品 '+(o.state.extra||[]).length+' 件');
 if(o.catalog)p.push('菜單 '+o.catalog.length+' 件');
 if(o.orderIds)p.push('封存 '+o.orderIds.length+' 筆');
 return p.join('・')||'—'}
function append_(name,id,obj,status){sheet_(name).appendRow([new Date(),id||'',summary_(obj),status||'',JSON.stringify(obj||{})])}
function adminHash_(){return PropertiesService.getScriptProperties().getProperty('ADMIN_CODE_HASH')||''}
function isAdmin_(b){const h=adminHash_();return !!h&&b.codeHash===h}
function helperHash_(){return PropertiesService.getScriptProperties().getProperty('HELPER_CODE_HASH')||''}
function isHelper_(b){const h=helperHash_();return !!h&&b.codeHash===h}
function catalog_(){const rows=sheet_('菜單').getDataRange().getValues();const map={};
  rows.forEach(r=>{try{const o=JSON.parse(r[4]||r[2]||'{}');
    (o.catalog||[]).forEach(p=>{map[p.name]=+p.price||0});
    if(o.name&&o.low)map[o.name]=+o.low}catch(_){}});
  return map}

const MAIN_HEADERS=['時間','訂單編號','暱稱','聯絡方式','商品','規格','數量','單價','應付總額','購買狀態','付款狀態','匯款末五碼','取貨方式','門市/地址','團代號','團名','備註','更新時間'];
const CUST_HEADERS=['客戶編號','暱稱','手機','常用門市/地址','等級','完成訂單數','累計金額','首次下單日','最後完成日','備註'];
const GROUP_HEADERS=['分類短碼','團編號','團名','結單時間','模式','狀態','短連結'];
const PRODUCT_HEADERS=['商品編號','商品名稱','分類','團編號','價格','標籤','規格'];
const SUMMARY_HEADERS=['商品','正式數量','正式金額','待核銷數量','待核銷金額','更新時間'];
const WISH_HEADERS=['編號','名稱/連結','暱稱','手機','外幣金額','試算NT','報價NT','狀態','建立時間','更新時間'];
const INTENT_HEADERS=['時間','暱稱','手機','數量','團編號','狀態'];
const SECOND_HEADERS=['時間','訂單編號','二補金額','狀態'];
const INDEX_HEADERS=['訂單編號','手機','內容指紋','來源分頁','建立時間'];
const SHEET_STYLE={'訂單主表':{color:'#1f4d4a',widths:[170,180,110,130,220,90,60,80,100,110,110,110,110,180,120,140,160,170]},
 '客戶名單':{color:'#1f4d4a',widths:[90,100,110,180,70,90,100,110,110,140]},
 '編號索引':{color:'#1f4d4a',widths:[170,110,260,90,140]}};
function beautify_(sh,name,headers){const st=SHEET_STYLE[name]||{color:'#1f4d4a',widths:[]};
 sh.getRange(1,1,1,headers.length).setBackground(st.color).setFontColor('#ffffff')
  .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
 sh.setRowHeight(1,42);sh.setFrozenRows(1);
 try{if(!sh.getFilter())sh.getRange(1,1,1,headers.length).createFilter()}catch(_){}
 st.widths.forEach((w,i)=>sh.setColumnWidth(i+1,w));
 const phoneCol={'訂單主表':4,'客戶名單':3,'編號索引':2}[name];
 if(phoneCol)sh.getRange(2,phoneCol,Math.max(sh.getMaxRows()-1,1),1).setNumberFormat('@');
 sh.getRange(1,1,Math.max(sh.getMaxRows(),2),headers.length).setFontFamily('Arial').setFontSize(10);
 const band=sh.getBandings();if(!band.length)sh.getRange(1,1,Math.max(sh.getMaxRows(),2),headers.length)
  .applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY)}
function structSheet_(name,headers){const sh=sheet_(name);
  if(sh.getLastRow()===0){sh.appendRow(headers);beautify_(sh,name,headers)}
  else if(String(sh.getRange(1,1).getValue())!==headers[0]){
    sh.insertRowBefore(1);sh.getRange(1,1,1,headers.length).setValues([headers]);
    beautify_(sh,name,headers)}
  return sh}
function fingerprint_(o){const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
  JSON.stringify(o),Utilities.Charset.UTF_8);
  return bytes.map(b=>('0'+(b&255).toString(16)).slice(-2)).join('')}
function writeStructured_(o){
  const main=structSheet_('訂單主表',MAIN_HEADERS);
  const items=Array.isArray(o.itemsList)&&o.itemsList.length?o.itemsList:[{name:o.items||'',qty:1,price:o.subtotal||o.total||0}];
  items.forEach(it=>main.appendRow([new Date(),o.id,o.name||'',String(o.phone||''),
    it.name,it.spec||'',+it.qty||1,+it.price||0,o.total||0,'進行中',
    o.last5?'已登記':'未付',o.last5||'',o.ship||'',o.addr||'',
    (o.cat&&o.groupCode)?o.cat+'/'+o.groupCode:(o.groupCode||''),o.groupName||'',o.note||'',new Date()]));
  structSheet_('編號索引',INDEX_HEADERS).appendRow([o.id,String(o.phone||''),fingerprint_(o),'訂單主表',new Date()]);
  upsertCustomer_(o,false)}
function upsertCustomer_(o,completed){
  if(!o.phone)return;const sh=structSheet_('客戶名單',CUST_HEADERS);
  const rows=sh.getDataRange().getValues();let r=-1;
  for(let i=1;i<rows.length;i++)if(String(rows[i][2])===String(o.phone)){r=i+1;break}
  if(r<0){sh.appendRow(['C'+(rows.length),o.name||'',String(o.phone),o.addr||'','新客',0,0,new Date(),'','']);return}
  if(completed){const done=(+rows[r-1][5]||0)+1;const total=(+rows[r-1][6]||0)+(+o.total||0);
    sh.getRange(r,5).setValue(done>=3||total>=10000?'VIP':done>=1?'回購':'新客');
    sh.getRange(r,6).setValue(done);sh.getRange(r,7).setValue(total);
    sh.getRange(r,9).setValue(new Date())}}
function updateMainStatus_(orderId,status,last5){
  const sh=structSheet_('訂單主表',MAIN_HEADERS);const rows=sh.getDataRange().getValues();
  let found=null;
  for(let i=1;i<rows.length;i++)if(String(rows[i][1])===String(orderId)){
    if(status)sh.getRange(i+1,11).setValue(status==='已付款'?'已核銷':status);
    if(last5)sh.getRange(i+1,12).setValue(last5);
    sh.getRange(i+1,18).setValue(new Date());
    found={phone:rows[i][3],total:rows[i][8]}}
  return found}

function rateOk_(action){const p=PropertiesService.getScriptProperties();
 const limit={orderCreate:20,wishCreate:20,intentCreate:20,orderQuery:60,requestRecovery:3,adminVerify:30}[action];
 if(!limit)return true;
 const key='RATE_'+action+'_'+Math.floor(Date.now()/60000);
 const n=(+p.getProperty(key)||0)+1;p.setProperty(key,String(n));return n<=limit}
function turnstileOk_(b){const secret=PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
 if(!secret)return true; /* sitekey/secret 未設定不啟用 */
 if(!b.turnstileToken)return false;
 try{const r=UrlFetchApp.fetch('https://challenges.cloudflare.com/turnstile/v0/siteverify',
  {method:'post',payload:{secret:secret,response:b.turnstileToken},muteHttpExceptions:true});
  return !!JSON.parse(r.getContentText()).success}catch(_){return false}}
function rebuildSummary_(){const rows=structSheet_('訂單主表',MAIN_HEADERS).getDataRange().getValues();
 const m={};rows.slice(1).forEach(r=>{if(!r[4])return;const k=r[4]+(r[5]?'（'+r[5]+'）':'');
  m[k]=m[k]||[k,0,0,0,0,new Date()];const qty=+r[6]||1,amt=(+r[7]||0)*qty;
  if(r[10]==='已登記'||r[10]==='未付'){m[k][3]+=qty;m[k][4]+=amt}
  else if(String(r[10]).indexOf('取消')<0){m[k][1]+=qty;m[k][2]+=amt}});
 const sh=structSheet_('商品彙總',SUMMARY_HEADERS);
 if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,SUMMARY_HEADERS.length).clearContent();
 Object.values(m).forEach(v=>sh.appendRow(v));return Object.values(m)}
function writeWish_(w,status){const sh=structSheet_('許願池表',WISH_HEADERS);
 const rows=sh.getDataRange().getValues();let r=-1;
 for(let i=1;i<rows.length;i++)if(String(rows[i][0])===String(w.id||'')){r=i+1;break}
 const vals=[w.id||'',w.name||'',w.nick||w.name||'',String(w.phone||''),w.krw||'',w.est||'',
  w.quote||'',status||w.status||'待報價',new Date(),new Date()];
 if(r>0)sh.getRange(r,1,1,vals.length).setValues([vals]);else sh.appendRow(vals)}
function doGet(e){return handle_({action:(e.parameter||{}).action||'menuGet'})}
function doPost(e){const p=(e&&e.parameter)||{};
 if(p.CheckMacValue&&p.MerchantID)return ecpayCallback_(p);
 let b={};try{b=JSON.parse(e.postData.contents)}catch(_){}return handle_(b)}
function handle_(b){const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  if(!rateOk_(b.action))return out_({ok:false,error:'rate-limited'});
  if(['orderCreate','wishCreate','intentCreate','requestRecovery'].indexOf(b.action)>=0&&!turnstileOk_(b))
    return out_({ok:false,error:'turnstile-failed'});
  if(ADMIN_ACTIONS.indexOf(b.action)>=0&&!isAdmin_(b)&&!(HELPER_ACTIONS.indexOf(b.action)>=0&&isHelper_(b)))
    return out_({ok:false,error:'unauthorized'});
  switch(b.action){
  case 'menuGet':{const p=PropertiesService.getScriptProperties();
    if(p.getProperty('BEAUTIFIED')!==SCRIPT_VERSION+'-4'){
      [['訂單主表',MAIN_HEADERS],['客戶名單',CUST_HEADERS],['編號索引',INDEX_HEADERS],['開團表',GROUP_HEADERS],['商品表',PRODUCT_HEADERS],['商品彙總',SUMMARY_HEADERS],['許願池表',WISH_HEADERS],['意向登記',INTENT_HEADERS],['二補表',SECOND_HEADERS]]
      .forEach(([n,h])=>beautify_(structSheet_(n,h),n,h));
      ['訂單','許願','菜單','封存','紀錄'].forEach(n=>{const sh=sheet_(n);
        sh.getRange(1,1,1,5).setBackground('#1f4d4a').setFontColor('#ffffff').setFontWeight('bold');
        sh.setFrozenRows(1);sh.hideColumns(5);[170,180,420,140,10].forEach((w,i)=>sh.setColumnWidth(i+1,w))});
      p.setProperty('BEAUTIFIED',SCRIPT_VERSION+'-4')}
    let state=null;const rows=sheet_('菜單').getDataRange().getValues();
    for(let i=rows.length-1;i>=0;i--){try{const o=JSON.parse(rows[i][4]||rows[i][2]||'{}');
      if(o.state){state=o.state;break}}catch(_){}}
    return out_({ok:true,scriptVersion:SCRIPT_VERSION,schemaVersion:SCHEMA_VERSION,
    sheetUrl:ss_().getUrl(),state:state})}
  case 'orderCreate':{const o=b.order||{};if(!/^09\d{8}$/.test(String(o.phone||'')))return out_({ok:false,error:'phone-must-10'});const cat=catalog_();let serverSubtotal=null;
    if(Array.isArray(o.itemsList)&&Object.keys(cat).length){
      serverSubtotal=o.itemsList.reduce((a,it)=>a+(cat[it.name]!=null?cat[it.name]:+it.price||0)*(+it.qty||1),0);
      o.serverSubtotal=serverSubtotal;
      o.amountMismatch=serverSubtotal!==o.subtotal}
    append_('訂單',o.id,o,'已登記待付款');writeStructured_(o);rebuildSummary_();notifyOrder_(o);
    return out_({ok:true,orderId:o.id,status:'已登記待付款',serverSubtotal:serverSubtotal,
      amountMismatch:!!o.amountMismatch})}
  case 'paymentRegister':append_('訂單',b.orderId,{last5:b.last5},'末五碼已登記');
    updateMainStatus_(b.orderId,'已登記末五碼',b.last5);
    return out_({ok:true,orderId:b.orderId});
  case 'statusAdvance':append_('訂單',b.orderId,{last5:b.last5||''},b.status||'');
    {const f=updateMainStatus_(b.orderId,b.status,b.last5);
     if(f&&b.status==='已付款')upsertCustomer_({phone:f.phone,total:f.total},true)}
    return out_({ok:true,orderId:b.orderId,status:b.status});
  case 'wishCreate':{const w=b.wish||{};append_('許願',w.id,w,'待報價');writeWish_(w,'待報價');return out_({ok:true})}
  case 'menuSync':if(b.state){const gs=structSheet_('開團表',GROUP_HEADERS);
    if(gs.getLastRow()>1)gs.getRange(2,1,gs.getLastRow()-1,GROUP_HEADERS.length).clearContent();
    (b.state.groups||[]).forEach(g=>gs.appendRow([g.cat,g.code,g.name,g.deadline||'',g.mode||'',g.status||'','/'+g.cat+'/'+g.code]));
    const ps=structSheet_('商品表',PRODUCT_HEADERS);
    if(ps.getLastRow()>1)ps.getRange(2,1,ps.getLastRow()-1,PRODUCT_HEADERS.length).clearContent();
    (b.state.extra||[]).forEach(x=>ps.appendRow([x.id,x.name,x.cat||'',x.group||'',x.low||'',x.badge||'',(x.specs||[]).join('、')]))}
    append_('菜單','',b.state?{state:b.state,catalog:b.catalog||[]}:(b.catalog?{catalog:b.catalog}:(b.group||b.product||{})),'已同步');
    return out_({ok:true});
  case 'archiveGroup':{const year=b.year||new Date().getFullYear();
    const target=structSheet_('封存-'+year,MAIN_HEADERS);
    const main=structSheet_('訂單主表',MAIN_HEADERS);
    const rows=main.getDataRange().getValues();const ids=b.orderIds||[];let moved=0;
    for(let i=rows.length-1;i>=1;i--)if(ids.indexOf(String(rows[i][1]))>=0){
      target.appendRow(rows[i]);main.deleteRow(i+1);moved++}
    append_('封存','',{orderIds:ids,year:year,moved:moved},'已封存到 封存-'+year);
    rebuildSummary_();return out_({ok:true,moved:moved,sheet:'封存-'+year})}
  case 'orderQuery':{const rows=structSheet_('訂單主表',MAIN_HEADERS).getDataRange().getValues();
    const hit=rows.slice(1).filter(r=>String(r[1])===String(b.orderId)&&
      String(r[3]).replace(/[^0-9]/g,'')===String(b.phone||'').replace(/[^0-9]/g,'')&&String(b.phone||'').replace(/[^0-9]/g,'').length===10);
    if(!hit.length)return out_({ok:false});
    const r=hit[0];
    return out_({ok:true,order:{id:r[1],name:r[2],phone:String(r[3]),
      items:hit.map(x=>({name:x[4],qty:x[6],price:x[7]})),
      total:r[8],status:r[10]==='已核銷'?'已付款':r[9],last5:String(r[11]||''),
      ship:r[12],addr:r[13]}})}
  case 'adminResetCode':{const h=adminHash_();
    // bootstrap only when no hash set (first setup or owner cleared it in Apps Script);
    // otherwise previous hash must match.
    if(h&&b.prevHash!==h)return out_({ok:false,error:'unauthorized'});
    PropertiesService.getScriptProperties().setProperty('ADMIN_CODE_HASH',b.codeHash||'');
    append_('紀錄','',{event:'adminResetCode'},'存取碼已重置');
    return out_({ok:true})}
  case 'adminVerify':{const p=PropertiesService.getScriptProperties();
    const lockUntil=+p.getProperty('LOGIN_LOCK_UNTIL')||0;
    if(Date.now()<lockUntil)return out_({ok:false,error:'locked'});
    const pathOk=!p.getProperty('ADMIN_PATH')||b.adminPath===p.getProperty('ADMIN_PATH');
    const h=adminHash_();const ok=pathOk&&!!h&&h===b.codeHash;
    const helper=pathOk&&!ok&&isHelper_(b);
    if(ok||helper){p.setProperty('LOGIN_FAILS','0')}
    else{const f=(+p.getProperty('LOGIN_FAILS')||0)+1;p.setProperty('LOGIN_FAILS',String(f));
      if(f>=5){p.setProperty('LOGIN_LOCK_UNTIL',String(Date.now()+10*60*1000));p.setProperty('LOGIN_FAILS','0')}}
    append_('紀錄','',{event:'adminVerify'},ok?'店主登入驗證成功':helper?'小幫手登入驗證成功':'登入驗證失敗');
    return out_({ok:ok||helper,configured:!!h,role:ok?'owner':helper?'helper':''})}
  case 'helperSetCode':{if(!isAdmin_(b))return out_({ok:false,error:'unauthorized'});
    PropertiesService.getScriptProperties().setProperty('HELPER_CODE_HASH',b.helperHash||'');
    append_('紀錄','',{event:'helperSetCode'},b.helperHash?'小幫手碼已設定':'小幫手碼已撤銷');
    return out_({ok:true})}
  case 'payCreate':return payCreate_(b);
  case 'requestRecovery':{const p=PropertiesService.getScriptProperties();
    const last=+p.getProperty('RECOVERY_AT')||0;
    if(Date.now()-last<10*60*1000)return out_({ok:false,error:'too-soon'});
    const code=(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,'').slice(0,32);
    const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
      'tally-admin:'+code,Utilities.Charset.UTF_8);
    const hash=bytes.map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
    p.setProperty('ADMIN_CODE_HASH',hash);p.setProperty('RECOVERY_AT',String(Date.now()));
    const to=Session.getEffectiveUser().getEmail();
    MailApp.sendEmail(to,'TALLY 後台新存取碼',
      '這是專屬於你開啟後台的專屬碼，請勿分享。舊碼已失效。\n\n專屬碼：'+code+
      '\n\n你的後台網址：'+(b.origin||'你的商店網址')+'/'+adminPath_()\n\n請存進密碼管理器。不是你本人操作的，請立刻登入後台重置存取碼，並檢查 Google 帳號安全。');
    append_('紀錄','',{event:'requestRecovery'},'新碼已寄到店主信箱');
    return out_({ok:true})}
  case 'shipExport':append_('紀錄','',{rows:(b.rows||[]).length},'賣貨便清單匯出');
    return out_({ok:true,count:(b.rows||[]).length});
  case 'shipImport':append_('訂單',b.orderId,{cm:b.cm,h:b.h},'已寄出');
    updateMainStatus_(b.orderId,'已寄出','');return out_({ok:true});
  case 'secondNotify':{const sh=structSheet_('二補表',SECOND_HEADERS);
    (b.items||[]).forEach(x=>sh.appendRow([new Date(),x.orderId,x.amount,'待補款']));
    append_('紀錄','',{total:b.total,kg:b.kg},'二補通知已產');return out_({ok:true})}
  case 'probeConvert':append_('紀錄','',{cat:b.cat,code:b.code,summary:b.summary},'探測轉正式團');
    return out_({ok:true});
  case 'summarySync':return out_({ok:true,rows:rebuildSummary_().length});
  case 'wishQuote':{const w=b.wish||{};if(b.quote)w.quote=b.quote;
    writeWish_(w,b.status||(b.quote?'已報價':w.status));
    append_('許願',w.id,w,b.status||'已報價');return out_({ok:true})}
  case 'customerExport':{const rows=structSheet_('客戶名單',CUST_HEADERS).getDataRange().getValues();
    return out_({ok:true,customers:rows.slice(1)})}
  case 'customerImport':(b.customers||[]).forEach(c=>upsertCustomer_(
    {name:c.name,phone:c.phone,addr:c.addr},false));
    return out_({ok:true,count:(b.customers||[]).length});
  case 'intentCreate':{const it=b.intent||{};
    if(!/^09\d{8}$/.test(String(it.phone||'')))return out_({ok:false,error:'phone-must-10'});
    structSheet_('意向登記',INTENT_HEADERS).appendRow(
      [new Date(),it.name||'',String(it.phone),+it.qty||1,it.group||'','已登記']);
    return out_({ok:true})}
  case 'settingsSync':{const p=PropertiesService.getScriptProperties();
    p.setProperty('RETENTION_DAYS',String(b.retentionDays||365));
    p.setProperty('PROBE_THRESHOLD',String(b.probeThreshold||10));
    append_('紀錄','',{turnstile:!!b.turnstileSiteKey},'安全設定已同步');
    return out_({ok:true})}
  case 'purgeOld':{const days=+b.retentionDays||
      +PropertiesService.getScriptProperties().getProperty('RETENTION_DAYS')||365;
    const cut=Date.now()-days*864e5;let removed=0;
    ss_().getSheets().forEach(sh=>{if(sh.getName().indexOf('封存-')!==0)return;
      const rows=sh.getDataRange().getValues();
      for(let i=rows.length-1;i>=1;i--){
        const t=new Date(rows[i][0]).getTime();
        if(t&&t<cut){sh.deleteRow(i+1);removed++}}});
    append_('紀錄','',{days:days,removed:removed},'保留期清理');
    return out_({ok:true,removed:removed})}
  default:return out_({ok:false,error:'unknown action'})}
 }catch(err){return out_({ok:false,error:String(err)})}
 finally{lock.releaseLock()}}
// First-time mail authorization: run this once in the Apps Script editor and allow.
function adminPath_(){const p=PropertiesService.getScriptProperties();
 let v=p.getProperty('ADMIN_PATH');
 if(!v){const c='abcdefghjkmnpqrstuvwxyz23456789';v='';
  for(let i=0;i<5;i++)v+=c[Math.floor(Math.random()*c.length)];
  p.setProperty('ADMIN_PATH',v)}return v}
function authorizeMail(){MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
  'TALLY 寄信授權完成','收到這封信代表寄信功能已授權。你的後台網址路徑是 /'+adminPath_()+'，加在商店網址後面。')}
// ECPay virtual account (ATM) — 開發者尚未實測（2026-12-25），啟用前需以測試商店驗證取號與回呼。
// keys in Script Properties ECPAY_MERCHANT_ID/HASH_KEY/HASH_IV.
// payCreate returns form fields for browser POST to ECPay; payment info + result
// callbacks arrive as form posts to this /exec URL and auto-verify the order.
function ecpayCfg_(){const p=PropertiesService.getScriptProperties();
  return {id:p.getProperty('ECPAY_MERCHANT_ID')||'',key:p.getProperty('ECPAY_HASH_KEY')||'',
    iv:p.getProperty('ECPAY_HASH_IV')||'',stage:p.getProperty('ECPAY_STAGE')==='1'}}
function ecpayMac_(params,key,iv){
  const keys=Object.keys(params).filter(k=>k!=='CheckMacValue')
    .sort((a,b)=>a.toLowerCase()<b.toLowerCase()?-1:1);
  let s='HashKey='+key+'&'+keys.map(k=>k+'='+params[k]).join('&')+'&HashIV='+iv;
  s=encodeURIComponent(s).toLowerCase()
    .replace(/%2d/g,'-').replace(/%5f/g,'_').replace(/%2e/g,'.')
    .replace(/%21/g,'!').replace(/%2a/g,'*').replace(/%28/g,'(').replace(/%29/g,')')
    .replace(/%20/g,'+');
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8);
  return bytes.map(b=>('0'+(b&255).toString(16)).slice(-2)).join('').toUpperCase()}
function payCreate_(b){const c=ecpayCfg_();
  if(!c.id||!c.key||!c.iv)return out_({ok:false,error:'ecpay-not-configured'});
  const o=b.order||{};const now=new Date();
  const pad=n=>('0'+n).slice(-2);
  const date=now.getFullYear()+'/'+pad(now.getMonth()+1)+'/'+pad(now.getDate())+' '+
    pad(now.getHours())+':'+pad(now.getMinutes())+':'+pad(now.getSeconds());
  const self=ScriptApp.getService().getUrl();
  const params={MerchantID:c.id,MerchantTradeNo:String(o.id||'').replace(/-/g,''),
    MerchantTradeDate:date,PaymentType:'aio',TotalAmount:String(Math.round(+o.total||0)),
    TradeDesc:'TALLY order',ItemName:String(o.items||'商品').slice(0,200),
    ReturnURL:self,PaymentInfoURL:self,ChoosePayment:'ATM',EncryptType:'1',
    ExpireDate:'3',CustomField1:String(o.id||'')};
  params.CheckMacValue=ecpayMac_(params,c.key,c.iv);
  return out_({ok:true,action:c.stage?
    'https://payment-stage.ecpay.com.tw/Cashier/AioCheckOut/V5':
    'https://payment.ecpay.com.tw/Cashier/AioCheckOut/V5',fields:params})}
function ecpayCallback_(p){const c=ecpayCfg_();
  if(!c.key||ecpayMac_(p,c.key,c.iv)!==String(p.CheckMacValue||'').toUpperCase())
    return ContentService.createTextOutput('0|CheckMacValueError');
  const orderId=p.CustomField1||p.MerchantTradeNo;
  if(p.BankCode&&p.vAccount){append_('訂單',orderId,
      {bankCode:p.BankCode,vAccount:p.vAccount,expire:p.ExpireDate},'虛擬帳號已取號');
    updateMainStatus_(orderId,'待付款（虛擬帳號）','')}
  if(String(p.RtnCode)==='1'&&p.PaymentType&&String(p.PaymentType).indexOf('ATM')===0){
    append_('訂單',orderId,{tradeNo:p.TradeNo,amt:p.TradeAmt},'已付款');
    const f=updateMainStatus_(orderId,'已付款','');
    if(f)upsertCustomer_({phone:f.phone,total:f.total},true)}
  return ContentService.createTextOutput('1|OK')}

function notifyOrder_(o){try{
 if(MailApp.getRemainingDailyQuota()<2)return;
 const owner=Session.getEffectiveUser().getEmail();
 MailApp.sendEmail(owner,'新訂單 '+o.id,(o.name||'')+' '+(o.phone||'')+'\n'+(o.items||'')+'\n應付 NT$'+(o.total||''));
 if(o.email&&/@/.test(o.email))MailApp.sendEmail(o.email,'訂單已登記 '+o.id,
  '謝謝訂購。訂單編號 '+o.id+'，應付 NT$'+(o.total||'')+'。\n匯款後請登記末五碼，核銷後訂單成立。');
}catch(e){}}
