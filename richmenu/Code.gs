// V4.8.18 - Livelier rich menu images (icons), tab label「一般選單」
// V4.8.17 - Staff page and customer QR open in LINE in-app browser (Safari multi-account issue)
// V4.8.16 - LINE QR scanner button, guided manual redeem with confirm, admin coupon/inventory tabs
// V4.8.15 - Per-role rich menus
// V4.8.14 - LINE QR redeem fix, explicit order prefix, faster webhook, per-session QR lockout, cleanup
const COUPON_IMAGE_BASE_URL = 'https://raw.githubusercontent.com/sfhotpot/coupon-images/main/';
const COUPON_TERMS_IMAGE_STEM = 'term';
const COUPON_IMAGE_EXTENSIONS = ['jpg', 'jpeg', 'png'];
const COUPON_IMAGE_MAX_BYTES = 1000000;

const TZ='Asia/Taipei';
const COUPON_SS='1-cbCOK8JDPO_1K9RQPLtlRqG5FLvKQSz4piiv1VWHTs';
const ORDER_SS='1bGORABMNvDOnj_XU7tI1VPHI8ZZthPyotexJSWJbG5Y';
const SERIAL=/^\d{6}-[A-Z0-9]{10}$/;
const SCHEMA={CouponTypes:['代號','名稱','固定截止時間','領取後天數','啟用'],CouponDataV3:['序號','種類','狀態','持有人','建立時間','領取時間','批次截止','實際截止','核銷時間','核銷人員','動態憑證','憑證截止'],Admins:['User ID','角色','啟用'],ClaimLogs:['時間','序號','使用者'],RedeemLogs:['時間','序號','持有人','核銷人員'],ErrorLogs:['時間','錯誤'],Events:['事件ID','時間']};
function prop_(k){return PropertiesService.getScriptProperties().getProperty(k)||'';}
function ss_(){return SpreadsheetApp.openById(COUPON_SS);}
function sh_(n){const t=ss_().getSheetByName(n);if(!t)throw Error('找不到工作表：'+n);return t;}
function rows_(n){return sh_(n).getDataRange().getValues().slice(1);}
function setupSystem_(){if(!prop_('CHANNEL_ACCESS_TOKEN')||!prop_('ADMIN_USER_ID'))throw Error('請先設定指令碼屬性'); const s=ss_();s.setSpreadsheetTimeZone(TZ);Object.keys(SCHEMA).forEach(n=>{let t=s.getSheetByName(n);if(!t)t=s.insertSheet(n);if(t.getLastRow()===0){t.appendRow(SCHEMA[n]);t.setFrozenRows(1);}else if(JSON.stringify(t.getRange(1,1,1,SCHEMA[n].length).getValues()[0])!==JSON.stringify(SCHEMA[n]))throw Error('欄位不符：'+n);});if(!rows_('CouponTypes').length)sh_('CouponTypes').getRange(2,1,4,5).setValues([['C001','鍋物招待券','','',true],['C002','中興園藝－鮮味爆發券','','',true],['C003','中興園藝－肉量升級','','',true],['C004','抵用券','','',true]]);sh_('CouponDataV3').getRange('A:B').setNumberFormat('@');sh_('CouponDataV3').getRange('E:J').setNumberFormat('yyyy/MM/dd HH:mm:ss');sh_('CouponDataV3').getRange('J:K').setNumberFormat('@');sh_('CouponDataV3').getRange('L:L').setNumberFormat('yyyy/MM/dd HH:mm:ss');}

// Run once from the GAS editor before deploying. Safe to rerun.
// V4.8.14: functions without a trailing underscore can be called from web pages via google.script.run; block non-owners.
function ownerOnly4814_(){const a=Session.getActiveUser().getEmail(),o=Session.getEffectiveUser().getEmail();if(!a||a!==o)throw Error('僅限擁有者於編輯器執行');}
function setupAdminAudit4811(){ownerOnly4814_();return lockRun_(()=>{setupSystem_();ensureAdminAudit4811_();});}
function installAdminEdit4811(){ownerOnly4814_();setupAdminAudit4811();if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='adminEdit4811'&&t.getTriggerSourceId()===COUPON_SS))ScriptApp.newTrigger('adminEdit4811').forSpreadsheet(COUPON_SS).onEdit().create();}
function ensureAdminAudit4811_(){
 const specs=[['Admins',4,['姓名','備註','權限建立時間']],['CouponDataV3',13,['發行人員ID','發行人員姓名','發行批次ID','發行來源']]];
 for(const [name,start,headers] of specs){const sh=sh_(name),end=start+headers.length-1;
  if(sh.getMaxColumns()<end)sh.insertColumnsAfter(sh.getMaxColumns(),end-sh.getMaxColumns());
  const range=sh.getRange(1,start,1,headers.length),old=range.getValues()[0];
  if(old.some((v,i)=>v!==''&&v!==headers[i]))throw Error('欄位衝突：'+name+'，請先備份並確認欄位');
  for(let i=0;i<headers.length;i++)if(old[i]===''&&sh.getLastRow()>1&&sh.getRange(2,start+i,sh.getLastRow()-1,1).getValues().some(r=>r[0]!==''))throw Error('欄位已有資料：'+name);
  range.setValues([headers]);
 }
 const sh=sh_('Admins');sh.getRange('F:F').setNumberFormat('yyyy/MM/dd HH:mm:ss');
}
function adminName4811_(u){const a=rows_('Admins').find(r=>r[0]===u&&active_(r[2]));return a&&a[3]?String(a[3]):u===prop_('ADMIN_USER_ID')?'主管理員':'';}
function identity4811_(u,m){if(m==='我的ID'||m==='我的 ID')return '您的 LINE User ID：\n'+u+'\n請提供給系統管理員設定權限。';const r=role_(u);return '目前權限：'+(u===prop_('ADMIN_USER_ID')?'主管理員':r==='admin'?'管理員':r==='staff'?'門市人員':'一般使用者')+(r&&adminName4811_(u)?'\n姓名：'+adminName4811_(u):'');}
function adminEdit4811(e){if(!e||!e.range)return;const sh=e.range.getSheet();if(sh.getParent().getId()!==COUPON_SS||sh.getName()!=='Admins'||e.range.getColumn()>6)return;if(sh.getRange('F1').getValue()!=='權限建立時間')return;for(let i=Math.max(2,e.range.getRow());i<=e.range.getLastRow();i++){const r=sh.getRange(i,1,1,6).getValues()[0];if(/^U[a-f0-9]{32}$/i.test(String(r[0]))&&['admin','staff'].includes(r[1])&&active_(r[2])&&!r[5])sh.getRange(i,6).setValue(new Date());}try{syncRichMenus4815_();}catch(err){logCouponError_(err);}}

function active_(v){return v===true||String(v).toUpperCase()==='TRUE';}
function role_(u){if(u===prop_('ADMIN_USER_ID'))return 'admin';let a=rows_('Admins').find(r=>r[0]===u&&active_(r[2]));return a&&['admin','staff'].includes(a[1])?a[1]:'';}
function lockRun_(fn){let l=LockService.getScriptLock();l.waitLock(10000);try{return fn();}finally{SpreadsheetApp.flush();l.releaseLock();}}
function find_(n,k){let a=rows_(n);let i=a.findIndex(r=>String(r[0])===k);return i<0?null:{r:a[i],i:i+2};}
function type_(k){let t=find_('CouponTypes',k);if(!t||!active_(t.r[4]))throw Error('優惠券種類不存在或停用');return t.r;}
function dateVal_(v){if(v===''||v==null)return null;if(!(v instanceof Date)||isNaN(v.getTime()))throw Error('期限須為試算表日期時間');return v;}
function earliest_(...a){let d=a.filter(Boolean);return d.length?new Date(Math.min(...d.map(x=>x.getTime()))):null;}
function expired_(d){return d&&d.getTime()<=Date.now();}
function fmt_(d){return d?Utilities.formatDate(d,TZ,'yyyy/MM/dd HH:mm'):'不限期限';}
function randomCode_(){let a='ABCDEFGHJKLMNPQRSTUVWXYZ23456789', out='';while(out.length<10){let h=Utilities.getUuid().replace(/-/g,'');for(let i=0;i< h.length&&out.length<10;i+=2)out+=a[parseInt(h.slice(i,i+2),16)%a.length];}return out;}
function generate_(k,count,batch,actor,source){if(sh_('CouponDataV3').getRange(1,13).getValue()!=='發行人員ID')throw Error('請先在編輯器執行 setupAdminAudit4811');const batchId=Utilities.getUuid(),actorId=String(actor||"GAS operator"),actorName=source==='GAS'?actorId:adminName4811_(actorId);let t=type_(k);if(!Number.isInteger(count)||count<1||count>500)throw Error('數量須為1至500');if(expired_(earliest_(dateVal_(t[2]),batch)))throw Error('期限已過');let used=new Set(rows_('CouponDataV3').map(r=>r[0])),a=[],now=new Date(),prefix=Utilities.formatDate(now,TZ,'yyMMdd');for(let i=0;i<count;i++){let s;do{s=prefix+'-'+randomCode_();}while(used.has(s));used.add(s);a.push([s,k,'未領取','',now,'',batch||'','','','','','',safe_(actorId),safe_(actorName),batchId,source||'LINE']);}sh_('CouponDataV3').getRange(sh_('CouponDataV3').getLastRow()+1,1,a.length,16).setValues(a);return a.map(r=>r[0]);}
function parseBatch_(s){if(!s)return null;if(!/^\d{4}-\d{2}-\d{2}$/.test(s))throw Error('日期格式 YYYY-MM-DD');let d=new Date(s+'T23:59:59+08:00');if(isNaN(d.getTime())||Utilities.formatDate(d,TZ,'yyyy-MM-dd')!==s)throw Error('日期不合法');return d;}
function save_(c){sh_('CouponDataV3').getRange(c.i,1,1,12).setValues([c.r.slice(0,12)]);}
function claim_(s,u){let c=find_('CouponDataV3',s);if(!c)throw Error('查無序號');let r=c.r;if(r[2]==='已領取'&&r[3]===u)return card_(r);if(r[2]!=='未領取')throw Error('序號不可領取');let t=type_(r[1]),now=new Date(),days=t[3]===''?null:Number(t[3]);if(days!==null&&(!Number.isInteger(days)||days<1))throw Error('領取天數設定錯誤');let end=earliest_(dateVal_(t[2]),dateVal_(r[6]),days?new Date(now.getTime()+days*86400000):null);if(expired_(end))throw Error('優惠券已過期');r[2]='已領取';r[3]=u;r[5]=now;r[7]=end||'';r[10]='';r[11]='';save_(c);sh_('ClaimLogs').appendRow([now,s,u]);return card_(r);}
function card_(r,first=false){
 const t=find_('CouponTypes',r[1]), active=r[2]==='已領取'&&!expired_(dateVal_(r[7]));
 const body=[{type:'text',text:t?String(t.r[1]):String(r[1]),weight:'bold',size:'xl',wrap:true},{type:'text',text:first?'優惠券領取成功':active?'已領取・尚未使用':r[2]==='已領取'?'已過期':String(r[2]),color:'#087C54',wrap:true},{type:'text',text:String(r[0]),wrap:true},{type:'text',text:'使用期限：'+fmt_(r[7]),wrap:true}];
 const bubble={type:'bubble',body:{type:'box',layout:'vertical',spacing:'md',contents:body}};
 if(active){body.push({type:'separator'},{type:'text',text:'請於到店消費結帳時，點選下方按鈕取得即時核銷碼。',wrap:true},{type:'text',text:'核銷碼有效期限為5分鐘，請於結帳時再取得。',wrap:true,size:'sm',color:'#B45309'});bubble.footer={type:'box',layout:'vertical',contents:[{type:'button',style:'primary',action:{type:'message',label:'取得即時核銷碼',text:'取得核銷碼 '+r[0]}}]};}
 return {type:'flex',altText:first?'優惠券領取成功':'優惠券 '+r[0],contents:bubble};
}
function validClaim_(c){if(!c||c.r[2]!=='已領取')throw Error('優惠券尚未領取、已核銷或停用');type_(c.r[1]);if(expired_(dateVal_(c.r[7])))throw Error('優惠券已過期');}
function issue_(s,u){return qrClaimCard42_(find_('CouponDataV3',s),u);}
function redeem_(s,u){let c;if(SERIAL.test(s)){c=find_('CouponDataV3',s);}else{let a=rows_('CouponDataV3'),i=a.findIndex(r=>r[10]===s);if(i>=0)c={r:a[i],i:i+2};}validClaim_(c);if(!c.r[10]||expired_(dateVal_(c.r[11]))||!c.r[11])throw Error('請顧客重新出示核銷碼');let now=new Date();c.r[2]='已核銷';c.r[8]=now;c.r[9]=u;c.r[10]='';c.r[11]='';save_(c);sh_('RedeemLogs').appendRow([now,c.r[0],c.r[3],u]);return '核銷成功：'+c.r[0];}
function txt_(s){return {type:'text',text:String(s).slice(0,4900)};}
function reply_(token,m){let res=UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply',{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+prop_('CHANNEL_ACCESS_TOKEN')},payload:JSON.stringify({replyToken:token,messages:Array.isArray(m)?m:[typeof m==='string'?txt_(m):m]}),muteHttpExceptions:true});if(res.getResponseCode()!==200)throw Error('LINE reply_ HTTP '+res.getResponseCode()+' '+res.getContentText().slice(0,500));}
function order_(raw,u,id){let s=SpreadsheetApp.openById(ORDER_SS),now=new Date(),n=Utilities.formatDate(now,TZ,'yyyyMMdd'),t=s.getSheetByName(n)||s.insertSheet(n),a=[];raw.split(/\r?\n/).forEach(l=>{let m=l.match(/^([^:：]+)[:：](.*)$/);if(m)a.push([Utilities.formatDate(now,TZ,'HH:mm:ss'),safe_(m[1]),safe_(m[2])]);});if(a.length)t.getRange(t.getLastRow()+1,1,a.length,3).setValues(a);return '訂單紀錄完成：'+a.length+'筆';}
function safe_(s){return "'"+String(s).trim();}
function dispatchV3_(raw,u,id){let m=raw.trim().normalize('NFKC'),up=m.toUpperCase(),r=role_(u),a;if(SERIAL.test(up))return claim_(up,u);if(m==='我的優惠券'){let a=rows_('CouponDataV3').filter(x=>x[3]===u&&x[2]==='已領取'&&!expired_(dateVal_(x[7])));return a.length?[txt_('共有 '+a.length+' 張；以下顯示最近4張。其他請輸入「查券 序號」。'),...a.slice(-4).map(r=>card_(r))]: '目前沒有可用優惠券';}if(a=up.match(/^查券 (\S+)$/)){let c=find_('CouponDataV3',a[1]);if(!c||c.r[3]!==u)throw Error('查無本人優惠券');return card_(c.r);}if(a=up.match(/^出示 (\S+)$/))return issue_(a[1],u);if(a=m.match(/^核銷\s+(\S+)$/)){if(!r)throw Error('沒有核銷權限');return redeemInput4814_(a[1],u);}if(m==='我的ID')return u;if(r==='admin'){if(m==='優惠券清單')return rows_('CouponTypes').map(x=>x[0]+' '+x[1]).join('\n');if(a=up.match(/^產生序號\s+(C\d+)\s+(\d+)(?:\s+(\d{4}-\d{2}-\d{2}))?$/)){if(Number(a[2])<1||Number(a[2])>LINE_ISSUE_MAX4814)throw Error('數量須為1至'+LINE_ISSUE_MAX4814);let codes=generate_(a[1],Number(a[2]),parseBatch_(a[3]),u,'LINE');return '已產生 '+codes.length+' 組\n'+codes.slice(0,20).join('\n')+'\n完整清單請看試算表';}if(a=up.match(/^停用序號\s+(\S+)$/)){let c=find_('CouponDataV3',a[1]);if(!c||c.r[2]==='已核銷')throw Error('不可停用');const prev=c.r[2];c.r[2]='停用';c.r[10]='';c.r[11]='';save_(c);disableLog4814_(c.r[0],prev,u);return '已停用';}if(a=up.match(/^查詢序號\s+(\S+)$/)){let c=find_('CouponDataV3',a[1]);return c?c.r[0]+' '+c.r[2]:'查無序號';}if(m==='優惠券統計'){let a=rows_('CouponDataV3');return rows_('CouponTypes').map(t=>t[1]+'：'+['未領取','已領取','已核銷','停用'].map(s=>s+' '+a.filter(x=>x[1]===t[0]&&x[2]===s).length).join(' / ')).join('\n');}if(ORDER_PREFIX4814.test(raw.trim()))return order_(raw.trim().replace(ORDER_PREFIX4814,''),u,id);}return {kw:raw};}
function doGet(e){
 const params=(e&&e.parameter)||{}, q=String(params.q||''), staff=params.staff==='1';
 try {const t=HtmlService.createTemplateFromFile(staff?'StaffQR':'CustomerQR');
 if(!staff){const c=qrFind42_(q);t.code=short48_(q);t.qrSvg=qrSvg47_(qrBase42_()+'?staff=1#SF:'+q);t.name=String(type_(c.r[1])[1]);t.expiry=fmt_(c.r[7]);t.remaining=Math.max(0,Math.floor((dateVal_(c.r[11]).getTime()-Date.now())/1000));}
 return t.evaluate().setTitle(staff?'門市核銷':'優惠券 QR Code').addMetaTag('viewport','width=device-width, initial-scale=1');
 }catch(err){return HtmlService.createHtmlOutput('核銷碼無效或已過期，請從 LINE 重新出示優惠券。');}
}
function short48_(q){return String(parseInt(staffHash42_(q).slice(0,12),16)%1000000).padStart(6,'0');}
function resolve48_(input,key){qrAuthorize42_(key);input=String(input||'').trim();const sf=input.match(QR_TEXT4814);if(sf)return qrFind42_(sf[1].toLowerCase()).r[10];if(!/^\d{6}$/.test(input))throw Error('請輸入六位核銷碼');const p=PropertiesService.getScriptProperties(),now=Date.now();return lockRun_(()=>{const k='QR_CODE_FAIL48_'+staffHash42_(key).slice(0,16),f=JSON.parse(p.getProperty(k)||'{}');if(f.until>now)throw Error('查驗次數過多，請稍後再試');const hits=rows_('CouponDataV3').filter(r=>r[2]==='已領取'&&/^[a-f0-9]{64}$/.test(String(r[10]))&&r[11]&&dateVal_(r[11]).getTime()>now&&short48_(r[10])===input);if(hits.length!==1){const n=(f.start&&now-f.start<300000?f.n:0)+1;p.setProperty(k,JSON.stringify({n,start:now,until:n>=10?now+300000:0}));throw Error(hits.length>1?'核銷碼重複，請顧客重新出示':'核銷碼無效或過期');}return qrFind42_(hits[0][10]).r[10];});}
function staffPreview48(input,key){const q=resolve48_(input,key);return Object.assign(qrStaffPreview(q,key),{q});}
function staffStatus48(key){
 const staff=qrAuthorize42_(key),today=Utilities.formatDate(new Date(),TZ,'yyyyMMdd');
 const names=new Map(rows_('CouponTypes').filter(r=>r[0]).map(r=>[String(r[0]).trim(),String(r[1]||r[0])]));
 const stats=new Map(), data=[];
 for(const r of rows_('CouponDataV3')){
  if(!r[0])continue;
  const redeemed=r[2]==='已核銷', claimed=!!r[5]||r[2]==='已領取'||redeemed;
  if(!claimed)continue;
  const k=String(r[1]).trim();
  if(!stats.has(k))stats.set(k,{name:names.get(k)||k,claimed:0,today:0,total:0});
  const t=stats.get(k);t.claimed++;
  if(redeemed){t.total++;const d=dateVal_(r[8]);if(d&&!isNaN(d.getTime())&&Utilities.formatDate(d,TZ,'yyyyMMdd')===today){t.today++;data.push(r);}}
 }
 const types=[...stats.values()];
 const totals=types.reduce((a,t)=>({claimed:a.claimed+t.claimed,today:a.today+t.today,total:a.total+t.total}),{claimed:0,today:0,total:0});
 return {staff,types,totals,total:totals.today,grandTotal:totals.total,records:data.sort((a,b)=>dateVal_(b[8])-dateVal_(a[8])).slice(0,30).map(r=>({serial:r[0],name:names.get(String(r[1]).trim())||String(r[1]),time:fmt_(r[8]),staff:r[9]}))};
}
function revokeAllStaffSessions48_(){lockRun_(()=>PropertiesService.getScriptProperties().deleteProperty('QR_STAFF_SESSIONS'));}

// V3.1 graphical menus; all commands are authorized server-side.
function menuButton_(label,text){const cancel=/取消|停用/.test(label);return {type:'button',height:'sm',style:'primary',color:cancel?'#64748B':'#16865C',action:{type:'message',label:label,text:text}};}
function greenBubble489_(title,contents){return {type:'flex',altText:title,contents:{type:'bubble',size:'mega',header:{type:'box',layout:'vertical',backgroundColor:'#166534',paddingAll:'18px',contents:[{type:'text',text:title,weight:'bold',size:'xl',color:'#FFFFFF',wrap:true}]},body:{type:'box',layout:'vertical',backgroundColor:'#F0FDF4',paddingAll:'16px',spacing:'md',contents}}};}
function menu_(title,items){let contents=[];for(let i=0;i<items.length;i+=2){contents.push({type:'box',layout:'horizontal',spacing:'sm',contents:items.slice(i,i+2).map(x=>menuButton_(x[0],x[1]))});}return greenBubble489_(title,contents);}
function issueText489_(text,extra){return Object.assign({type:'text',text:String(text),wrap:true,size:'sm',color:'#14532D'},extra||{});}
function issueFlex489_(title,lines,buttons){return greenBubble489_(title,[{type:'box',layout:'vertical',backgroundColor:'#FFFFFF',cornerRadius:'12px',paddingAll:'14px',spacing:'md',contents:lines},...buttons]);}
function issueButton489_(label,text,primary){return {type:'button',height:'sm',style:'primary',color:primary?'#06A94D':'#64748B',action:{type:'message',label,text}};}
function issueConfirm489_(kind,count,date,nonce){return issueFlex489_('確認發行優惠券',[
 issueText489_('優惠券種類：'+type_(kind)[1]),issueText489_('發行數量：'+count+' 組'),issueText489_('批次有效期限：'+(date||'不另限制')),issueText489_('請確認資料；確認後將產生獨立序號。',{color:'#A16207'})
 ],[issueButton489_('確認發行','確認發行 '+nonce,true),issueButton489_('取消發行','取消',false)]);}
function issueResult489_(name,codes,date){return [issueFlex489_('優惠券發行成功',[
 issueText489_('優惠券種類：'+name,{weight:'bold',size:'md'}),issueText489_('發行數量：'+codes.length+' 組',{weight:'bold',size:'xl',color:'#166534'}),issueText489_('批次有效期限：'+(date||'不另限制')),issueText489_('發行時間：'+Utilities.formatDate(new Date(),TZ,'yyyy/MM/dd HH:mm')),issueText489_('已儲存至 CouponDataV3；完整序號見下一則訊息。')
 ],[issueButton489_('再次發行優惠券','發行優惠券',true),issueButton489_('返回管理員選單','管理優惠券',false)]),txt_(codes.join('\n'))];}
function stateKey_(u){return 'ui:'+u;}
function state_(u,s){CacheService.getScriptCache().put(stateKey_(u),JSON.stringify(s),300);}
function clearState_(u){CacheService.getScriptCache().remove(stateKey_(u));}
function getState_(u){return JSON.parse(CacheService.getScriptCache().get(stateKey_(u))||'null');}
function mainMenu_(r){return r==='admin'?menu_('優惠券管理中心',[['產生序號','選擇優惠券'],['優惠券設定','設定優惠券'],['掃描核銷','核銷說明'],['查詢序號','查詢序號'],['停用優惠券','停用序號'],['發放統計','優惠券統計'],['核銷紀錄','核銷紀錄'],['庫存管理','庫存管理']]):r==='staff'?menu_('門市核銷中心',[['掃描核銷','核銷說明'],['手動核銷','手動核銷'],['本人核銷紀錄','核銷紀錄']]):menu_('優惠券中心',[['領取優惠券','領取優惠券'],['我的優惠券','我的優惠券'],['使用說明','使用說明']]);}
function typeMenu_(title,prefix){let a=rows_('CouponTypes').filter(x=>prefix==='編輯種類'||active_(x[4]));if(!a.length)return '沒有優惠券種類';return menu_(title,a.slice(0,16).map(x=>[String(x[1]).slice(0,20),prefix+' '+x[0]]));}
function managementKeyword4812_(m){return ['管理選單','管理員選單','門市選單','管理優惠券'].includes(m);}
function managementMenu4812_(u){
 const r=role_(u);if(!r)return '此功能僅限管理員及門市人員使用。';
 clearState_(u);try{richResume4815_(u,r);}catch(err){logCouponError_(err);}const menu=mainMenu_(r),name=adminName4811_(u)||'未設定姓名';
 menu.contents.body.contents.unshift(issueText489_((r==='admin'?'管理員':'門市人員')+'：'+name,{weight:'bold'}));
 return menu;
}
// Inventory menu shortcuts; authorization is checked on every request.
function inventoryMenuCommand4813_(m){return ['庫存管理','目前庫存','進貨登記','出庫登記','庫存盤點','訂單紀錄','訂單記錄','訂單管理','返回管理選單'].includes(m);}
function inventoryMenu4813_(m,u){
 if(role_(u)!=='admin')return '此功能僅限管理員使用。';
 clearState_(u);
 if(m==='返回管理選單')return managementMenu4812_(u);
 if(m==='庫存管理')return menu_('庫存管理中心',[
 ['目前庫存','目前庫存'],['庫存不足','庫存不足'],['建議進貨','建議進貨'],['庫存履歷','庫存履歷'],['進貨登記','進貨登記'],['出庫登記','出庫登記'],['庫存盤點','庫存盤點'],['訂單記錄','訂單記錄'],['返回管理選單','返回管理選單']]);
 if(m==='目前庫存')return inventory44_('庫存',u);
 if(m==='進貨登記')return '請輸入：進貨 商品名稱 數量\n例如：進貨 牛肉 2\n數量使用進貨單位。';
 if(m==='出庫登記')return '請輸入：出庫 商品名稱 數量\n例如：出庫 牛肉 3\n數量使用庫存單位。';
 if(m==='庫存盤點')return '請輸入：盤點 商品名稱 數量\n例如：盤點 牛肉 10\n數量為實際庫存（庫存單位）。';
 return ORDER_HELP4814;
}
function dispatch_(raw,u,id){let m=raw.trim().normalize('NFKC'),r=role_(u),a,s=getState_(u);if(s&&REDEEM_MODES4816.includes(s.mode)&&looksLikeRedeemCode4816_(m)){const c=lineRedeemTarget4816_(m),nonce=Utilities.getUuid();state_(u,{mode:'confirmRedeem4816',q:c.r[10],nonce:nonce});return redeemConfirm4816_(c,nonce);}if(/^確認核銷(?: |$)/.test(m)){if(!s||s.mode!=='confirmRedeem4816'||m!=='確認核銷 '+s.nonce)return '此核銷確認已失效或已使用，請重新輸入核銷碼。';const done=redeem_(s.q,u);state_(u,{mode:'redeem4816'});return done+'\n可直接輸入下一組核銷碼，或輸入「取消」離開。';}if(m==='一般選單'||m==='切換一般選單'){richPause4815_(u);return '已切換為一般選單。\n需要管理功能時，輸入「管理選單」即可切回。';}if(QR_TEXT4814.test(m)){if(!r)throw Error('沒有核銷權限');return redeemInput4814_(m,u);}if(inventoryMenuCommand4813_(m))return inventoryMenu4813_(m,u);if(managementKeyword4812_(m))return managementMenu4812_(u);if(['選單','取消'].includes(m)){clearState_(u);return mainMenu_(r);}if(m==='領取優惠券'||m==='使用說明')return '請輸入 YYMMDD-XXXXXXXXXX 序號。領取後可輸入「我的優惠券」。';if(m==='手動核銷'){if(!r)throw Error('沒有核銷權限');state_(u,{mode:'redeem4816'});return '請輸入顧客的六位核銷碼或序號。\n確認券名後再按「確認核銷」。輸入「取消」離開。';}if(m==='核銷說明'){if(!r)throw Error('沒有核銷權限');return '核銷方式：\n1. 按選單「掃描核銷」掃描顧客的 QR Code，會開啟門市核銷頁\n2. 也可用手機相機直接掃描\n3. 按「手動核銷」後輸入六位核銷碼或序號';}if(m==='核銷紀錄'){if(!r)throw Error('沒有權限');const myName=adminName4811_(u);let a=rows_('RedeemLogs').filter(x=>r==='admin'||x[3]===u||(myName&&String(x[3])===myName)).slice(-20).reverse();return a.length?a.map(x=>fmt_(x[0])+' '+x[1]+' '+x[3]).join('\n'):'沒有核銷紀錄';}if(r==='admin'){
if(m==='選擇優惠券'||m==='發行優惠券'){clearState_(u);return typeMenu_('選擇優惠券','選定種類');}
if(a=m.match(/^選定種類 (C\d+)$/)){type_(a[1]);state_(u,{mode:'generate_',kind:a[1]});return menu_('選擇數量',[['1 組','數量 1'],['5 組','數量 5'],['10 組','數量 10'],['20 組','數量 20'],['50 組','數量 50'],['自訂數量','自訂數量']]);}
if(s&&s.mode==='generate_'&&(a=m.match(/^(?:數量 )?(\d+)$/))){let n=Number(a[1]);if(n<1||n>LINE_ISSUE_MAX4814)throw Error('數量須為1至'+LINE_ISSUE_MAX4814);state_(u,{mode:'expiry',kind:s.kind,count:n});return menu_('批次有效期限',[['不另限制','期限 無'],['指定日期','指定日期']]);}
if(s&&s.mode==='generate_'&&m==='自訂數量')return '請輸入 1 至 '+LINE_ISSUE_MAX4814+' 的數量。';
if(s&&s.mode==='expiry'&&m==='指定日期')return '請輸入日期 YYYY-MM-DD，例如 2026-12-31。';
if(s&&s.mode==='expiry'&&(m==='期限 無'||/^\d{4}-\d{2}-\d{2}$/.test(m))){
 let d=m==='期限 無'?'':m;parseBatch_(d);const nonce=Utilities.getUuid();
 state_(u,{mode:'confirmGenerate',kind:s.kind,count:s.count,date:d,nonce});
 return issueConfirm489_(s.kind,s.count,d,nonce);
}
if(/^確認(?:產生|發行)(?: |$)/.test(m)){
 if(!s||s.mode!=='confirmGenerate'||!s.nonce||m!=='確認發行 '+s.nonce)return '此發行確認已失效或已使用，請重新選擇發行優惠券。';
 clearState_(u);const codes=generate_(s.kind,s.count,parseBatch_(s.date),u,'LINE');
 return issueResult489_(String(type_(s.kind)[1]),codes,s.date);
}
if(m==='查詢序號'||m==='停用序號'){state_(u,{mode:m});return '請輸入完整序號，或輸入「取消」。';}
if(s&&['查詢序號','停用序號'].includes(s.mode)&&SERIAL.test(m.toUpperCase())){let c=find_('CouponDataV3',m.toUpperCase());if(!c)throw Error('查無序號');if(s.mode==='停用序號'){state_(u,{mode:'confirmDisable',serial:c.r[0]});return menu_('確認停用 '+c.r[0],[['確認停用','確認停用'],['取消','取消']]);}clearState_(u);return [c.r[0],c.r[1],c.r[2],'持有人：'+c.r[3],'領取：'+fmt_(c.r[5]),'期限：'+fmt_(c.r[7]),'核銷：'+fmt_(c.r[8])].join('\n');}
if(m==='確認停用'&&s&&s.mode==='confirmDisable'){clearState_(u);return dispatchV3_('停用序號 '+s.serial,u,id);}
if(m==='設定優惠券'){clearState_(u);return menu_('優惠券設定',[['新增種類','新增種類'],['修改種類','修改種類']]);}
if(m==='修改種類')return typeMenu_('選擇修改種類','編輯種類');
if(m==='新增種類'||(a=m.match(/^編輯種類 (C\d+)$/))){let k=a?a[1]:'';state_(u,{mode:'editType',kind:k});let t=k?find_('CouponTypes',k):null;return (t?'目前：'+t.r[0]+' | '+t.r[1]+' | '+fmt_(t.r[2])+' | '+t.r[3]+' | '+t.r[4]+'\n':'')+'請輸入：代號|名稱|固定期限(YYYY-MM-DD或無)|領取天數(或無)|TRUE或FALSE';}
if(s&&s.mode==='editType'&&m.includes('|')){let p=m.split('|').map(x=>x.trim());if(p.length!==5||!/^C\d+$/.test(p[0])||!p[1]||!['TRUE','FALSE'].includes(p[4].toUpperCase()))throw Error('格式錯誤');let old=find_('CouponTypes',p[0]);if(s.kind?s.kind!==p[0]||!old:!!old)throw Error('代號不符或已存在');let d=p[2]==='無'?null:parseBatch_(p[2]);let days=p[3]==='無'?'':Number(p[3]);if(days!==''&&(!Number.isInteger(days)||days<1))throw Error('天數錯誤');let row=[p[0],safe_(p[1]),d||'',days,p[4].toUpperCase()==='TRUE'];if(old)sh_('CouponTypes').getRange(old.i,1,1,5).setValues([row]);else sh_('CouponTypes').appendRow(row);clearState_(u);return '優惠券設定已儲存。';}
if(m==='訂單管理')return ORDER_HELP4814;
}return dispatchV3_(raw,u,id);}

// GAS editor direct operations; no webhook required.
// Edit these parameters before running the corresponding function.
// count 預設 0：未修改就執行 generateDirect_ 會被擋下，避免誤發。
const DIRECT = {kind:'C001', count:0, batchEnd:'', serial:'', userId:''};
function generateDirect_(){setupSystem_(); const codes=lockRun_(()=>generate_(DIRECT.kind,Number(DIRECT.count),parseBatch_(DIRECT.batchEnd),Session.getEffectiveUser().getEmail()||'GAS operator','GAS')); console.log(codes.join('\n')); return codes;}
function redeemDirect_(){setupSystem_();const s=DIRECT.serial.trim().toUpperCase(),u=DIRECT.userId.trim();if(!SERIAL.test(s)||!/^U[a-f0-9]{32}$/i.test(u))throw Error('請先確認顧客身分並設定序號及 User ID');lockRun_(()=>{const c=find_('CouponDataV3',s);validClaim_(c);if(c.r[3]!==u)throw Error('持有人不符');const now=new Date(),actor=Session.getEffectiveUser().getEmail()||'GAS operator';c.r[2]='已核銷';c.r[8]=now;c.r[9]=actor;c.r[10]='';c.r[11]='';save_(c);sh_('RedeemLogs').appendRow([now,s,u,actor]);});console.log('核銷成功：'+s);}

// All webhook POST events require the trusted proxy key.
function doPost(e){
 const ok=()=>ContentService.createTextOutput('OK');
 if(!e||!e.postData)return ok();
 const authenticated=!!prop_('PROXY_KEY')&&e.parameter&&e.parameter.key===prop_('PROXY_KEY');
 if(!authenticated)return ContentService.createTextOutput('denied');
 let events;try{events=JSON.parse(e.postData.contents).events||[];}catch(_){return ok();}
 for(const ev of events){
  if(ev.type!=='message'||!ev.message||ev.message.type!=='text'||!ev.source||ev.source.type!=='user'||!/^U[a-f0-9]{32}$/i.test(ev.source.userId||'')||!ev.replyToken)continue;
  const u=ev.source.userId, raw=String(ev.message.text), m=raw.trim().normalize('NFKC'), serial=m.replace(/[\s\u200B\uFEFF]/g,'').toUpperCase();
  try{
   let answer=lockRun_(()=>{
    const id=ev.webhookEventId;if(id&&find_('Events',id))return null;
    if(id)sh_('Events').appendRow([id,new Date()]);
    try{
     if(['我的ID','我的 ID','我的權限'].includes(m))return identity4811_(u,m);
     if(managementKeyword4812_(m))return managementMenu4812_(u);
     if(SERIAL.test(serial)&&role_(u)&&REDEEM_MODES4816.includes((getState_(u)||{}).mode))return dispatch_(raw,u,id);
     if(SERIAL.test(serial)){
      const before=find_('CouponDataV3',serial),again=before&&before.r[2]==='已領取'&&before.r[3]===u;
      claim_(serial,u);const c=find_('CouponDataV3',serial);return {card:card_(c.r,!again),imageKind:again?null:String(c.r[1])};
     }
     const match=m.match(/^(?:取得核銷碼|出示) (\S+)$/);if(match)return qrClaimCard42_(find_('CouponDataV3',match[1].toUpperCase()),u);
     if(m==='我的優惠券'||/^查券 \S+$/.test(m))return dispatchV3_(m,u,id);
     if(inventoryMenuCommand4813_(m))return inventoryMenu4813_(m,u);
     if(inventoryCommand44_(raw)){if(role_(u)!=='admin')return '此功能僅限管理員使用。';return inventory44_(raw,u);}
     if(role_(u))return dispatch_(raw,u,id);
     if(m==='領取優惠券'||m==='使用說明')return '請輸入 YYMMDD-XXXXXXXXXX 序號。領取後可輸入「我的優惠券」。';
     if(/^(發行優惠券|管理優惠券|選擇優惠券|產生序號|確認發行|確認產生|選定種類)/.test(m))return '此功能僅限管理員使用。';
     return {kw:raw};
    }catch(err){return '操作未完成：'+err.message;}
   });
   // Keyword/business replies only read data and call LINE profile: run them outside the script lock.
   if(answer&&answer.kw!==undefined){try{answer=keywordReply43_(answer.kw,u);}catch(err){answer='操作未完成：'+err.message;}}
   if(answer&&answer.card)answer=[answer.card,...(answer.imageKind?couponImages486_(answer.imageKind):[])];
   if(answer)reply_(ev.replyToken,answer);
  }catch(err){logCouponError_(err);}
 }return ok();
}

function logCouponError_(err){
  const msg=String(err.message||err);console.error(msg);
  try {const book=ss_();let t=book.getSheetByName('ErrorLogs');if(!t){t=book.insertSheet('ErrorLogs');t.appendRow(['時間','錯誤']);}t.appendRow([new Date(),msg]);}catch(e){console.error('ErrorLogs: '+e.message);}
}
function checkCouponSystem_(){
  const book=ss_();console.log('Database: '+book.getName()+' / '+book.getId());
  console.log('Sheets: '+book.getSheets().map(t=>t.getName()).join(', '));
  Object.keys(SCHEMA).forEach(n=>{const t=book.getSheetByName(n);console.log(n+': '+(!t?'MISSING':JSON.stringify(t.getRange(1,1,1,SCHEMA[n].length).getValues()[0])===JSON.stringify(SCHEMA[n])?'OK; rows_='+Math.max(0,t.getLastRow()-1):'HEADER MISMATCH'));});
  const token=prop_('CHANNEL_ACCESS_TOKEN');if(!token){console.error('CHANNEL_ACCESS_TOKEN missing');return;}
  const r=UrlFetchApp.fetch('https://api.line.me/v2/bot/info',{headers:{Authorization:'Bearer '+token},muteHttpExceptions:true});console.log('LINE bot info HTTP '+r.getResponseCode());if(r.getResponseCode()===200)console.log('LINE bot: '+JSON.parse(r.getContentText()).displayName);
}

// V4.2: separate high-entropy staff credentials, never trust unsigned LINE staff commands.
function qrBase42_(){const u=String(prop_('PUBLIC_URL')||ScriptApp.getService().getUrl()||'').trim();if(!u||!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(u))throw Error('請確認 GAS 正式部署網址');return u;}
function qrClaimCard42_(c,u){
  validClaim_(c);if(c.r[3]!==u)throw Error('非本人優惠券');
  const used=new Set(rows_('CouponDataV3').filter(r=>r[10]&&r[11]&&r[11]>new Date()).map(r=>short48_(String(r[10]))));let q;do{q=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}while(used.has(short48_(q)));
  const url=qrBase42_()+'?q='+q;
  c.r[10]=q;c.r[11]=new Date(Date.now()+300000);save_(c);
  return {type:'flex',altText:'即時核銷憑證',contents:{type:'bubble',body:{type:'box',layout:'vertical',spacing:'md',contents:[{type:'text',text:String(type_(c.r[1])[1]),weight:'bold',size:'xl',wrap:true},{type:'text',text:'即時核銷憑證',color:'#087C54'},{type:'text',text:c.r[0],wrap:true},{type:'text',text:'期限：'+fmt_(c.r[7]),wrap:true},{type:'text',text:short48_(q),size:'3xl',weight:'bold',color:'#087C54',align:'center'},{type:'text',text:'有效至 '+Utilities.formatDate(c.r[11],TZ,'HH:mm:ss')+'（5分鐘）',wrap:true},{type:'text',text:'核銷時請出示 LINE 訊息上的 QR Code 或核銷碼，使用截圖等其他方式恕不接受。',wrap:true,size:'sm',color:'#B45309'}]},footer:{type:'box',layout:'vertical',contents:[{type:'button',style:'primary',action:{type:'uri',label:'出示核銷 QR Code',uri:url}},{type:'button',action:{type:'message',label:'重新取得核銷碼',text:'取得核銷碼 '+c.r[0]}}]}}};
}
function staffHash42_(v){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
function setupStaffQR_(){
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('QR_STAFF_HASH'))throw Error('門市密碼已建立；如需輪替請執行 rotateStaffQR_');
  rotateStaffQR_();
}
function rotateStaffQR_(){const key=Utilities.getUuid().replace(/-/g,'');const p=PropertiesService.getScriptProperties();p.setProperty('QR_STAFF_HASH',staffHash42_(key));p.deleteProperty('QR_STAFF_SALT');p.deleteProperty('QR_STAFF_SESSIONS');p.deleteProperty('QR_STAFF_FAIL');console.log('門市核銷密碼（請私下交給店員）：'+key);}
function setStaffPassword(){
 ownerOnly4814_();const p=PropertiesService.getScriptProperties(), key=p.getProperty('QR_STAFF_PASSWORD');
 if(!key||key.length<12||key.length>128||key.trim()!==key)throw Error('請設定12至128碼密碼，前後不可有空白');
 lockRun_(()=>{const salt=Utilities.getUuid();p.setProperties({QR_STAFF_SALT:salt,QR_STAFF_HASH:staffHash42_(salt+':'+key),QR_STAFF_EPOCH:Utilities.getUuid()});p.deleteProperty('QR_STAFF_PASSWORD');p.deleteProperty('QR_STAFF_FAIL');p.deleteProperty('QR_STAFF_SESSIONS');});console.log('門市密碼設定成功');
}
function staffSessionHash_(token){return staffHash42_(prop_('QR_STAFF_HASH')+':'+prop_('QR_STAFF_EPOCH')+':'+token);}
function qrStaffLogin(q,key,staff){return lockRun_(()=>{const p=PropertiesService.getScriptProperties(),now=Date.now(),f=JSON.parse(prop_('QR_STAFF_FAIL')||'{}');if(f.until>now)throw Error('密碼錯誤次數過多，請15分鐘後再試');const salt=prop_('QR_STAFF_SALT'),h=prop_('QR_STAFF_HASH');if(!h)throw Error('門市密碼尚未設定');if(typeof key!=='string'||key.length>128||staffHash42_(salt?salt+':'+key:key)!==h){const n=(f.start&&now-f.start<900000?f.n:0)+1;p.setProperty('QR_STAFF_FAIL',JSON.stringify({n:n,start:now,until:n>=5?now+900000:0}));throw Error('門市密碼錯誤');}staff=String(staff||'').trim();if(!staff||staff.length>50)throw Error('請輸入店員姓名');p.deleteProperty('QR_STAFF_FAIL');const token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');const expiry=now+30*86400000;const all=JSON.parse(prop_('QR_STAFF_SESSIONS')||'{}');Object.keys(all).forEach(k=>{if(all[k].expiry<=now)delete all[k];});if(Object.keys(all).length>=30)throw Error('登入裝置過多');all[staffSessionHash_(token)]={staff,expiry};p.setProperty('QR_STAFF_SESSIONS',JSON.stringify(all));return {token,staff,expiry};});}
function qrAuthorize42_(key){if(typeof key!=='string'||! /^[a-f0-9]{64}$/.test(key))throw Error('請先登入門市');const a=JSON.parse(prop_('QR_STAFF_SESSIONS')||'{}')[staffSessionHash_(key)];if(!a||a.expiry<=Date.now())throw Error('登入已失效，請重新登入');return a.staff;}
function qrStaffLogout(key){return lockRun_(()=>{const p=PropertiesService.getScriptProperties(),a=JSON.parse(prop_('QR_STAFF_SESSIONS')||'{}');delete a[staffSessionHash_(String(key))];p.setProperty('QR_STAFF_SESSIONS',JSON.stringify(a));return true;});}
function qrFind42_(q){if(typeof q!=='string'||! /^[a-f0-9]{64}$/.test(q))throw Error('核銷碼無效');const a=rows_('CouponDataV3'),i=a.findIndex(r=>r[10]===q);if(i<0)throw Error('核銷碼已失效或已使用');const c={r:a[i],i:i+2};validClaim_(c);if(!c.r[11]||expired_(dateVal_(c.r[11])))throw Error('核銷碼已過期，請顧客重新輸入序號');return c;}
function qrStaffPreview(q,key){qrAuthorize42_(key);const c=qrFind42_(q);return {name:String(type_(c.r[1])[1]),serial:c.r[0],expiry:fmt_(c.r[7])};}
function qrStaffRedeem(q,key){let staff;const result=lockRun_(()=>{staff=qrAuthorize42_(key);const c=qrFind42_(q);const now=new Date();c.r[2]='已核銷';c.r[8]=now;c.r[9]=safe_(staff);c.r[10]='';c.r[11]='';save_(c);sh_('RedeemLogs').appendRow([now,c.r[0],c.r[3],safe_(staff)]);return {serial:c.r[0],user:c.r[3]};});let notified=false;try{const r=UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push',{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+prop_('CHANNEL_ACCESS_TOKEN')},payload:JSON.stringify({to:result.user,messages:[txt_('優惠券核銷成功：'+result.serial)]}),muteHttpExceptions:true});notified=r.getResponseCode()===200;if(!notified)logCouponError_(Error('QR push HTTP '+r.getResponseCode()));}catch(e){logCouponError_(e);}return {serial:result.serial,notified: notified};}

const KEYWORD_SS43 = '1DoNi7-iPpK23_CLku8fiHKnkcfU2DfF7IdTf0jSgT3M';
function keywordNormalize43_(v){return String(v).normalize('NFKC').trim().toUpperCase();}
// Standalone HTTPS image URLs become image messages; other lines remain text.
function keywordMessages4810_(content){
  const original=String(content||'');
  const lines=original.split(/\r\n|\n|\r/);
  const messages=[]; let buffer=[];
  const flush=()=>{const text=buffer.join('\n').trim();if(text)messages.push(txt_(text));buffer=[];};
  for(const line of lines){
    const url=line.trim();
    if(url.length<=2000 && /^https:\/\/[^\s?#]+\.(?:jpg|jpeg|png)(?:\?[^\s#]*)?(?:#[^\s]*)?$/i.test(url)){
      flush();messages.push({type:'image',originalContentUrl:url,previewImageUrl:url});
    }else buffer.push(line);
  }
  flush();
  if(!messages.some(m=>m.type==='image'))return original;
  // Never silently discard messages or send additional Push API calls.
  if(messages.length>5)return '此關鍵字回覆設定超過 5 則訊息，請洽門市。';
  return messages;
}
function keywordReply43_(raw,userId){
  const key=keywordNormalize43_(raw);
  if(!key)return null;
  const book=SpreadsheetApp.openById(KEYWORD_SS43);
  if(['營業資訊','營業時間','今日營業時間','今天有營業嗎','今天有開嗎'].includes(key)){
    const t=book.getSheetByName('營業時間');
    if(!t)throw Error('找不到營業時間');
    const today=Utilities.formatDate(new Date(),TZ,'yyyy/MM/dd');
    const data=t.getLastRow()>1?t.getRange(2,1,t.getLastRow()-1,2).getValues():[];
    for(const row of data){
      const d=row[0];
      let day='';
      if(d instanceof Date && !isNaN(d.getTime()))day=Utilities.formatDate(d,TZ,'yyyy/MM/dd');
      else {const m=String(d||'').trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})$/);if(m)day=m[1]+'/'+m[2].padStart(2,'0')+'/'+m[3].padStart(2,'0');}
      if(day===today && String(row[1]??'').trim())return businessReply482_(String(row[1]),userId);
    }
    return businessReply482_('今日營業狀態尚未公告，請洽門市。',userId);
  }
  const sheet=book.getSheetByName('KeywordReply');
  if(!sheet)throw Error('找不到 KeywordReply');
  for(const row of sheet.getDataRange().getDisplayValues().slice(1)){
    if(keywordNormalize43_(row[0])===key && String(row[1]).trim())return keywordMessages4810_(row[1]);
  }
  return null;
}
function checkKeywordSystem_(){console.log('KeywordReply: '+keywordReply43_('測試'));console.log('營業資訊: '+keywordReply43_('營業資訊'));}
function checkBusinessHours(){ownerOnly4814_();console.log('台灣日期：'+Utilities.formatDate(new Date(),TZ,'yyyy/MM/dd'));console.log(keywordReply43_('營業資訊'));}

// V4.4 inventory: existing sheets, authenticated proxy only for LINE commands.
const INV_HEADERS44 = ['商品名稱','目前庫存','安全庫存','庫存單位','進貨單位','換算係數','建議進貨量','最後更新時間'];
const INV_LOG_HEADERS44 = ['時間戳記','品項名稱','盤點庫存','較上次變動/消耗','盤點人員'];
function inventorySheets44_(){
  const b=SpreadsheetApp.openById(KEYWORD_SS43);
  return [['庫存表',INV_HEADERS44],['庫存履歷',INV_LOG_HEADERS44]].map(([n,h])=>{const s=b.getSheetByName(n);if(!s||JSON.stringify(s.getRange(1,1,1,h.length).getDisplayValues()[0])!==JSON.stringify(h))throw Error('庫存欄位不符：'+n);return s;});
}
function inventoryCommand44_(raw){return /^(庫存履歷|庫存不足|建議進貨|庫存|進貨|出庫|盤點)(?:\s|$)/.test(String(raw).normalize('NFKC').trim());}
function inventory44_(raw,actor){
  const m=String(raw).normalize('NFKC').trim(), [s,h]=inventorySheets44_();
  const data=s.getDataRange().getValues().slice(1).map((r,i)=>({r,i:i+2})).filter(x=>String(x.r[0]).trim());
  const match=(x,n)=>keywordNormalize43_(x.r[0])===keywordNormalize43_(n);
  const line=x=>x.r[0]+'：'+x.r[1]+' '+x.r[3];
  if(m==='庫存不足'||m==='建議進貨'){const a=data.filter(x=>x.r[1]!==''&&x.r[2]!==''&&Number(x.r[1])<=Number(x.r[2]));return a.length?a.map(x=>line(x)+(m==='建議進貨'?'；建議 '+x.r[6]+' '+x.r[4]:'' )).join('\n'):'目前沒有低於或等於安全庫存的品項';}
  let a=m.match(/^庫存履歷(?:\s+(.+))?$/);if(a){const r=h.getDataRange().getDisplayValues().slice(1).filter(x=>!a[1]||keywordNormalize43_(x[1])===keywordNormalize43_(a[1])).slice(-20).reverse();return r.length?r.map(x=>x.join(' | ')).join('\n'):'沒有異動紀錄';}
  a=m.match(/^庫存(?:\s+(.+))?$/);if(a){const r=data.filter(x=>!a[1]||match(x,a[1]));return r.length?r.map(line).join('\n'):'找不到商品';}
  a=m.match(/^(進貨|出庫|盤點)\s+(.+?)\s+(\d+(?:\.\d+)?)$/);if(!a)throw Error('格式：進貨／出庫／盤點 商品名稱 數量');
  const hits=data.filter(x=>match(x,a[2]));if(hits.length!==1)throw Error('商品不存在或名稱重複');const x=hits[0],r=x.r,old=Number(r[1]),q=Number(a[3]),factor=Number(r[5]);
  if(r[1]===''||!Number.isFinite(old)||!Number.isFinite(q)||(a[1]!=='盤點'&&q<=0))throw Error('庫存或數量無效');
  if(a[1]==='進貨'&&(!Number.isFinite(factor)||factor<=0))throw Error('換算係數無效');
  const next=Math.round((a[1]==='盤點'?q:a[1]==='進貨'?old+q*factor:old-q)*1e8)/1e8;if(!Number.isFinite(next)||next<0)throw Error('庫存不足或數量無效');
  const delta=Math.round((next-old)*1e8)/1e8, now=new Date(), desc=(delta>0?'+':'')+delta+' '+r[3]+' ('+a[1]+')';
  const b=s.getRange(x.i,2),t=s.getRange(x.i,8),prevTime=t.getValue();if(b.getFormula()||t.getFormula())throw Error('庫存或更新時間為公式，拒絕覆寫');
  const lr=h.getLastRow()+1;try{b.setValue(next);t.setValue(now);h.getRange(lr,4,1,2).setNumberFormat('@');h.getRange(lr,1,1,5).setValues([[now,safe_(r[0]),next,safe_(desc),safe_(actor)]]);SpreadsheetApp.flush();}catch(err){try{b.setValue(old);t.setValue(prevTime);h.getRange(lr,1,1,5).clearContent();SpreadsheetApp.flush();}catch(rollback){logCouponError_(rollback);}throw err;}
  return r[0]+'：'+old+' → '+next+' '+r[3]+'\n'+desc;
}
// Editor-only functions (trailing underscore prevents HTML RPC invocation).
const INVENTORY_DIRECT44={command:'庫存'};
function inventoryDirect_(){const actor=Session.getEffectiveUser().getEmail()||'GAS operator';const result=lockRun_(()=>inventory44_(INVENTORY_DIRECT44.command,actor));console.log(result);return result;}
function checkInventorySystem_(){const [s,h]=inventorySheets44_();console.log('庫存表：'+(s.getLastRow()-1)+' 筆；庫存履歷：'+(h.getLastRow()-1)+' 筆');}

// Embedded QR encoder: Kazuhiko Arase, MIT license (notice in module).
function qrSvg47_(url){
const modules={'./QR8bitByte':function(module,exports,require){
var QRMode = require('./QRMode');

function QR8bitByte(data) {
	this.mode = QRMode.MODE_8BIT_BYTE;
	this.data = data;
}

QR8bitByte.prototype = {

	getLength : function() {
		return this.data.length;
	},
	
	write : function(buffer) {
		for (var i = 0; i < this.data.length; i++) {
			// not JIS ...
			buffer.put(this.data.charCodeAt(i), 8);
		}
	}
};

module.exports = QR8bitByte;

},
'./QRBitBuffer':function(module,exports,require){
function QRBitBuffer() {
	this.buffer = [];
	this.length = 0;
}

QRBitBuffer.prototype = {

	get : function(index) {
		var bufIndex = Math.floor(index / 8);
		return ( (this.buffer[bufIndex] >>> (7 - index % 8) ) & 1) == 1;
	},
	
	put : function(num, length) {
		for (var i = 0; i < length; i++) {
			this.putBit( ( (num >>> (length - i - 1) ) & 1) == 1);
		}
	},
	
	getLengthInBits : function() {
		return this.length;
	},
	
	putBit : function(bit) {
	
		var bufIndex = Math.floor(this.length / 8);
		if (this.buffer.length <= bufIndex) {
			this.buffer.push(0);
		}
	
		if (bit) {
			this.buffer[bufIndex] |= (0x80 >>> (this.length % 8) );
		}
	
		this.length++;
	}
};

module.exports = QRBitBuffer;

},
'./QRErrorCorrectLevel':function(module,exports,require){
module.exports = {
	L : 1,
	M : 0,
	Q : 3,
	H : 2
};


},
'./QRMaskPattern':function(module,exports,require){
module.exports = {
	PATTERN000 : 0,
	PATTERN001 : 1,
	PATTERN010 : 2,
	PATTERN011 : 3,
	PATTERN100 : 4,
	PATTERN101 : 5,
	PATTERN110 : 6,
	PATTERN111 : 7
};

},
'./QRMath':function(module,exports,require){
var QRMath = {

	glog : function(n) {
	
		if (n < 1) {
			throw new Error("glog(" + n + ")");
		}
		
		return QRMath.LOG_TABLE[n];
	},
	
	gexp : function(n) {
	
		while (n < 0) {
			n += 255;
		}
	
		while (n >= 256) {
			n -= 255;
		}
	
		return QRMath.EXP_TABLE[n];
	},
	
	EXP_TABLE : new Array(256),
	
	LOG_TABLE : new Array(256)

};
	
for (var i = 0; i < 8; i++) {
	QRMath.EXP_TABLE[i] = 1 << i;
}
for (var i = 8; i < 256; i++) {
	QRMath.EXP_TABLE[i] = QRMath.EXP_TABLE[i - 4]
		^ QRMath.EXP_TABLE[i - 5]
		^ QRMath.EXP_TABLE[i - 6]
		^ QRMath.EXP_TABLE[i - 8];
}
for (var i = 0; i < 255; i++) {
	QRMath.LOG_TABLE[QRMath.EXP_TABLE[i] ] = i;
}

module.exports = QRMath;

},
'./QRMode':function(module,exports,require){
module.exports = {
    MODE_NUMBER :       1 << 0,
    MODE_ALPHA_NUM :    1 << 1,
    MODE_8BIT_BYTE :    1 << 2,
    MODE_KANJI :        1 << 3
};

},
'./QRPolynomial':function(module,exports,require){
var QRMath = require('./QRMath');

function QRPolynomial(num, shift) {
	if (num.length === undefined) {
		throw new Error(num.length + "/" + shift);
	}

	var offset = 0;

	while (offset < num.length && num[offset] === 0) {
		offset++;
	}

	this.num = new Array(num.length - offset + shift);
	for (var i = 0; i < num.length - offset; i++) {
		this.num[i] = num[i + offset];
	}
}

QRPolynomial.prototype = {

	get : function(index) {
		return this.num[index];
	},
	
	getLength : function() {
		return this.num.length;
	},
	
	multiply : function(e) {
	
		var num = new Array(this.getLength() + e.getLength() - 1);
	
		for (var i = 0; i < this.getLength(); i++) {
			for (var j = 0; j < e.getLength(); j++) {
				num[i + j] ^= QRMath.gexp(QRMath.glog(this.get(i) ) + QRMath.glog(e.get(j) ) );
			}
		}
	
		return new QRPolynomial(num, 0);
	},
	
	mod : function(e) {
	
		if (this.getLength() - e.getLength() < 0) {
			return this;
		}
	
		var ratio = QRMath.glog(this.get(0) ) - QRMath.glog(e.get(0) );
	
		var num = new Array(this.getLength() );
		
		for (var i = 0; i < this.getLength(); i++) {
			num[i] = this.get(i);
		}
		
		for (var x = 0; x < e.getLength(); x++) {
			num[x] ^= QRMath.gexp(QRMath.glog(e.get(x) ) + ratio);
		}
	
		// recursive call
		return new QRPolynomial(num, 0).mod(e);
	}
};

module.exports = QRPolynomial;

},
'./QRRSBlock':function(module,exports,require){
var QRErrorCorrectLevel = require('./QRErrorCorrectLevel');

function QRRSBlock(totalCount, dataCount) {
	this.totalCount = totalCount;
	this.dataCount  = dataCount;
}

QRRSBlock.RS_BLOCK_TABLE = [

	// L
	// M
	// Q
	// H

	// 1
	[1, 26, 19],
	[1, 26, 16],
	[1, 26, 13],
	[1, 26, 9],
	
	// 2
	[1, 44, 34],
	[1, 44, 28],
	[1, 44, 22],
	[1, 44, 16],

	// 3
	[1, 70, 55],
	[1, 70, 44],
	[2, 35, 17],
	[2, 35, 13],

	// 4		
	[1, 100, 80],
	[2, 50, 32],
	[2, 50, 24],
	[4, 25, 9],
	
	// 5
	[1, 134, 108],
	[2, 67, 43],
	[2, 33, 15, 2, 34, 16],
	[2, 33, 11, 2, 34, 12],
	
	// 6
	[2, 86, 68],
	[4, 43, 27],
	[4, 43, 19],
	[4, 43, 15],
	
	// 7		
	[2, 98, 78],
	[4, 49, 31],
	[2, 32, 14, 4, 33, 15],
	[4, 39, 13, 1, 40, 14],
	
	// 8
	[2, 121, 97],
	[2, 60, 38, 2, 61, 39],
	[4, 40, 18, 2, 41, 19],
	[4, 40, 14, 2, 41, 15],
	
	// 9
	[2, 146, 116],
	[3, 58, 36, 2, 59, 37],
	[4, 36, 16, 4, 37, 17],
	[4, 36, 12, 4, 37, 13],
	
	// 10		
	[2, 86, 68, 2, 87, 69],
	[4, 69, 43, 1, 70, 44],
	[6, 43, 19, 2, 44, 20],
	[6, 43, 15, 2, 44, 16],

	// 11
	[4, 101, 81],
	[1, 80, 50, 4, 81, 51],
	[4, 50, 22, 4, 51, 23],
	[3, 36, 12, 8, 37, 13],

	// 12
	[2, 116, 92, 2, 117, 93],
	[6, 58, 36, 2, 59, 37],
	[4, 46, 20, 6, 47, 21],
	[7, 42, 14, 4, 43, 15],

	// 13
	[4, 133, 107],
	[8, 59, 37, 1, 60, 38],
	[8, 44, 20, 4, 45, 21],
	[12, 33, 11, 4, 34, 12],

	// 14
	[3, 145, 115, 1, 146, 116],
	[4, 64, 40, 5, 65, 41],
	[11, 36, 16, 5, 37, 17],
	[11, 36, 12, 5, 37, 13],

	// 15
	[5, 109, 87, 1, 110, 88],
	[5, 65, 41, 5, 66, 42],
	[5, 54, 24, 7, 55, 25],
	[11, 36, 12],

	// 16
	[5, 122, 98, 1, 123, 99],
	[7, 73, 45, 3, 74, 46],
	[15, 43, 19, 2, 44, 20],
	[3, 45, 15, 13, 46, 16],

	// 17
	[1, 135, 107, 5, 136, 108],
	[10, 74, 46, 1, 75, 47],
	[1, 50, 22, 15, 51, 23],
	[2, 42, 14, 17, 43, 15],

	// 18
	[5, 150, 120, 1, 151, 121],
	[9, 69, 43, 4, 70, 44],
	[17, 50, 22, 1, 51, 23],
	[2, 42, 14, 19, 43, 15],

	// 19
	[3, 141, 113, 4, 142, 114],
	[3, 70, 44, 11, 71, 45],
	[17, 47, 21, 4, 48, 22],
	[9, 39, 13, 16, 40, 14],

	// 20
	[3, 135, 107, 5, 136, 108],
	[3, 67, 41, 13, 68, 42],
	[15, 54, 24, 5, 55, 25],
	[15, 43, 15, 10, 44, 16],

	// 21
	[4, 144, 116, 4, 145, 117],
	[17, 68, 42],
	[17, 50, 22, 6, 51, 23],
	[19, 46, 16, 6, 47, 17],

	// 22
	[2, 139, 111, 7, 140, 112],
	[17, 74, 46],
	[7, 54, 24, 16, 55, 25],
	[34, 37, 13],

	// 23
	[4, 151, 121, 5, 152, 122],
	[4, 75, 47, 14, 76, 48],
	[11, 54, 24, 14, 55, 25],
	[16, 45, 15, 14, 46, 16],

	// 24
	[6, 147, 117, 4, 148, 118],
	[6, 73, 45, 14, 74, 46],
	[11, 54, 24, 16, 55, 25],
	[30, 46, 16, 2, 47, 17],

	// 25
	[8, 132, 106, 4, 133, 107],
	[8, 75, 47, 13, 76, 48],
	[7, 54, 24, 22, 55, 25],
	[22, 45, 15, 13, 46, 16],

	// 26
	[10, 142, 114, 2, 143, 115],
	[19, 74, 46, 4, 75, 47],
	[28, 50, 22, 6, 51, 23],
	[33, 46, 16, 4, 47, 17],

	// 27
	[8, 152, 122, 4, 153, 123],
	[22, 73, 45, 3, 74, 46],
	[8, 53, 23, 26, 54, 24],
	[12, 45, 15, 28, 46, 16],

	// 28
	[3, 147, 117, 10, 148, 118],
	[3, 73, 45, 23, 74, 46],
	[4, 54, 24, 31, 55, 25],
	[11, 45, 15, 31, 46, 16],

	// 29
	[7, 146, 116, 7, 147, 117],
	[21, 73, 45, 7, 74, 46],
	[1, 53, 23, 37, 54, 24],
	[19, 45, 15, 26, 46, 16],

	// 30
	[5, 145, 115, 10, 146, 116],
	[19, 75, 47, 10, 76, 48],
	[15, 54, 24, 25, 55, 25],
	[23, 45, 15, 25, 46, 16],

	// 31
	[13, 145, 115, 3, 146, 116],
	[2, 74, 46, 29, 75, 47],
	[42, 54, 24, 1, 55, 25],
	[23, 45, 15, 28, 46, 16],

	// 32
	[17, 145, 115],
	[10, 74, 46, 23, 75, 47],
	[10, 54, 24, 35, 55, 25],
	[19, 45, 15, 35, 46, 16],

	// 33
	[17, 145, 115, 1, 146, 116],
	[14, 74, 46, 21, 75, 47],
	[29, 54, 24, 19, 55, 25],
	[11, 45, 15, 46, 46, 16],

	// 34
	[13, 145, 115, 6, 146, 116],
	[14, 74, 46, 23, 75, 47],
	[44, 54, 24, 7, 55, 25],
	[59, 46, 16, 1, 47, 17],

	// 35
	[12, 151, 121, 7, 152, 122],
	[12, 75, 47, 26, 76, 48],
	[39, 54, 24, 14, 55, 25],
	[22, 45, 15, 41, 46, 16],

	// 36
	[6, 151, 121, 14, 152, 122],
	[6, 75, 47, 34, 76, 48],
	[46, 54, 24, 10, 55, 25],
	[2, 45, 15, 64, 46, 16],

	// 37
	[17, 152, 122, 4, 153, 123],
	[29, 74, 46, 14, 75, 47],
	[49, 54, 24, 10, 55, 25],
	[24, 45, 15, 46, 46, 16],

	// 38
	[4, 152, 122, 18, 153, 123],
	[13, 74, 46, 32, 75, 47],
	[48, 54, 24, 14, 55, 25],
	[42, 45, 15, 32, 46, 16],

	// 39
	[20, 147, 117, 4, 148, 118],
	[40, 75, 47, 7, 76, 48],
	[43, 54, 24, 22, 55, 25],
	[10, 45, 15, 67, 46, 16],

	// 40
	[19, 148, 118, 6, 149, 119],
	[18, 75, 47, 31, 76, 48],
	[34, 54, 24, 34, 55, 25],
	[20, 45, 15, 61, 46, 16]
];

QRRSBlock.getRSBlocks = function(typeNumber, errorCorrectLevel) {
	
	var rsBlock = QRRSBlock.getRsBlockTable(typeNumber, errorCorrectLevel);
	
	if (rsBlock === undefined) {
		throw new Error("bad rs block @ typeNumber:" + typeNumber + "/errorCorrectLevel:" + errorCorrectLevel);
	}

	var length = rsBlock.length / 3;
	
	var list = [];
	
	for (var i = 0; i < length; i++) {

		var count = rsBlock[i * 3 + 0];
		var totalCount = rsBlock[i * 3 + 1];
		var dataCount  = rsBlock[i * 3 + 2];

		for (var j = 0; j < count; j++) {
			list.push(new QRRSBlock(totalCount, dataCount) );	
		}
	}
	
	return list;
};

QRRSBlock.getRsBlockTable = function(typeNumber, errorCorrectLevel) {

	switch(errorCorrectLevel) {
	case QRErrorCorrectLevel.L :
		return QRRSBlock.RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 0];
	case QRErrorCorrectLevel.M :
		return QRRSBlock.RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 1];
	case QRErrorCorrectLevel.Q :
		return QRRSBlock.RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 2];
	case QRErrorCorrectLevel.H :
		return QRRSBlock.RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 3];
	default :
		return undefined;
	}
};

module.exports = QRRSBlock;

},
'./QRUtil':function(module,exports,require){
var QRMode = require('./QRMode');
var QRPolynomial = require('./QRPolynomial');
var QRMath = require('./QRMath');
var QRMaskPattern = require('./QRMaskPattern');

var QRUtil = {

    PATTERN_POSITION_TABLE : [
        [],
        [6, 18],
        [6, 22],
        [6, 26],
        [6, 30],
        [6, 34],
        [6, 22, 38],
        [6, 24, 42],
        [6, 26, 46],
        [6, 28, 50],
        [6, 30, 54],        
        [6, 32, 58],
        [6, 34, 62],
        [6, 26, 46, 66],
        [6, 26, 48, 70],
        [6, 26, 50, 74],
        [6, 30, 54, 78],
        [6, 30, 56, 82],
        [6, 30, 58, 86],
        [6, 34, 62, 90],
        [6, 28, 50, 72, 94],
        [6, 26, 50, 74, 98],
        [6, 30, 54, 78, 102],
        [6, 28, 54, 80, 106],
        [6, 32, 58, 84, 110],
        [6, 30, 58, 86, 114],
        [6, 34, 62, 90, 118],
        [6, 26, 50, 74, 98, 122],
        [6, 30, 54, 78, 102, 126],
        [6, 26, 52, 78, 104, 130],
        [6, 30, 56, 82, 108, 134],
        [6, 34, 60, 86, 112, 138],
        [6, 30, 58, 86, 114, 142],
        [6, 34, 62, 90, 118, 146],
        [6, 30, 54, 78, 102, 126, 150],
        [6, 24, 50, 76, 102, 128, 154],
        [6, 28, 54, 80, 106, 132, 158],
        [6, 32, 58, 84, 110, 136, 162],
        [6, 26, 54, 82, 110, 138, 166],
        [6, 30, 58, 86, 114, 142, 170]
    ],

    G15 : (1 << 10) | (1 << 8) | (1 << 5) | (1 << 4) | (1 << 2) | (1 << 1) | (1 << 0),
    G18 : (1 << 12) | (1 << 11) | (1 << 10) | (1 << 9) | (1 << 8) | (1 << 5) | (1 << 2) | (1 << 0),
    G15_MASK : (1 << 14) | (1 << 12) | (1 << 10)    | (1 << 4) | (1 << 1),

    getBCHTypeInfo : function(data) {
        var d = data << 10;
        while (QRUtil.getBCHDigit(d) - QRUtil.getBCHDigit(QRUtil.G15) >= 0) {
            d ^= (QRUtil.G15 << (QRUtil.getBCHDigit(d) - QRUtil.getBCHDigit(QRUtil.G15) ) );    
        }
        return ( (data << 10) | d) ^ QRUtil.G15_MASK;
    },

    getBCHTypeNumber : function(data) {
        var d = data << 12;
        while (QRUtil.getBCHDigit(d) - QRUtil.getBCHDigit(QRUtil.G18) >= 0) {
            d ^= (QRUtil.G18 << (QRUtil.getBCHDigit(d) - QRUtil.getBCHDigit(QRUtil.G18) ) );    
        }
        return (data << 12) | d;
    },

    getBCHDigit : function(data) {

        var digit = 0;

        while (data !== 0) {
            digit++;
            data >>>= 1;
        }

        return digit;
    },

    getPatternPosition : function(typeNumber) {
        return QRUtil.PATTERN_POSITION_TABLE[typeNumber - 1];
    },

    getMask : function(maskPattern, i, j) {
        
        switch (maskPattern) {
            
        case QRMaskPattern.PATTERN000 : return (i + j) % 2 === 0;
        case QRMaskPattern.PATTERN001 : return i % 2 === 0;
        case QRMaskPattern.PATTERN010 : return j % 3 === 0;
        case QRMaskPattern.PATTERN011 : return (i + j) % 3 === 0;
        case QRMaskPattern.PATTERN100 : return (Math.floor(i / 2) + Math.floor(j / 3) ) % 2 === 0;
        case QRMaskPattern.PATTERN101 : return (i * j) % 2 + (i * j) % 3 === 0;
        case QRMaskPattern.PATTERN110 : return ( (i * j) % 2 + (i * j) % 3) % 2 === 0;
        case QRMaskPattern.PATTERN111 : return ( (i * j) % 3 + (i + j) % 2) % 2 === 0;

        default :
            throw new Error("bad maskPattern:" + maskPattern);
        }
    },

    getErrorCorrectPolynomial : function(errorCorrectLength) {

        var a = new QRPolynomial([1], 0);

        for (var i = 0; i < errorCorrectLength; i++) {
            a = a.multiply(new QRPolynomial([1, QRMath.gexp(i)], 0) );
        }

        return a;
    },

    getLengthInBits : function(mode, type) {

        if (1 <= type && type < 10) {

            // 1 - 9

            switch(mode) {
            case QRMode.MODE_NUMBER     : return 10;
            case QRMode.MODE_ALPHA_NUM  : return 9;
            case QRMode.MODE_8BIT_BYTE  : return 8;
            case QRMode.MODE_KANJI      : return 8;
            default :
                throw new Error("mode:" + mode);
            }

        } else if (type < 27) {

            // 10 - 26

            switch(mode) {
            case QRMode.MODE_NUMBER     : return 12;
            case QRMode.MODE_ALPHA_NUM  : return 11;
            case QRMode.MODE_8BIT_BYTE  : return 16;
            case QRMode.MODE_KANJI      : return 10;
            default :
                throw new Error("mode:" + mode);
            }

        } else if (type < 41) {

            // 27 - 40

            switch(mode) {
            case QRMode.MODE_NUMBER     : return 14;
            case QRMode.MODE_ALPHA_NUM  : return 13;
            case QRMode.MODE_8BIT_BYTE  : return 16;
            case QRMode.MODE_KANJI      : return 12;
            default :
                throw new Error("mode:" + mode);
            }

        } else {
            throw new Error("type:" + type);
        }
    },

    getLostPoint : function(qrCode) {
        
        var moduleCount = qrCode.getModuleCount();
        var lostPoint = 0;
        var row = 0; 
        var col = 0;

        
        // LEVEL1
        
        for (row = 0; row < moduleCount; row++) {

            for (col = 0; col < moduleCount; col++) {

                var sameCount = 0;
                var dark = qrCode.isDark(row, col);

                for (var r = -1; r <= 1; r++) {

                    if (row + r < 0 || moduleCount <= row + r) {
                        continue;
                    }

                    for (var c = -1; c <= 1; c++) {

                        if (col + c < 0 || moduleCount <= col + c) {
                            continue;
                        }

                        if (r === 0 && c === 0) {
                            continue;
                        }

                        if (dark === qrCode.isDark(row + r, col + c) ) {
                            sameCount++;
                        }
                    }
                }

                if (sameCount > 5) {
                    lostPoint += (3 + sameCount - 5);
                }
            }
        }

        // LEVEL2

        for (row = 0; row < moduleCount - 1; row++) {
            for (col = 0; col < moduleCount - 1; col++) {
                var count = 0;
                if (qrCode.isDark(row,     col    ) ) count++;
                if (qrCode.isDark(row + 1, col    ) ) count++;
                if (qrCode.isDark(row,     col + 1) ) count++;
                if (qrCode.isDark(row + 1, col + 1) ) count++;
                if (count === 0 || count === 4) {
                    lostPoint += 3;
                }
            }
        }

        // LEVEL3

        for (row = 0; row < moduleCount; row++) {
            for (col = 0; col < moduleCount - 6; col++) {
                if (qrCode.isDark(row, col) && 
                        !qrCode.isDark(row, col + 1) && 
                         qrCode.isDark(row, col + 2) && 
                         qrCode.isDark(row, col + 3) && 
                         qrCode.isDark(row, col + 4) && 
                        !qrCode.isDark(row, col + 5) && 
                         qrCode.isDark(row, col + 6) ) {
                    lostPoint += 40;
                }
            }
        }

        for (col = 0; col < moduleCount; col++) {
            for (row = 0; row < moduleCount - 6; row++) {
                if (qrCode.isDark(row, col) &&
                        !qrCode.isDark(row + 1, col) &&
                         qrCode.isDark(row + 2, col) &&
                         qrCode.isDark(row + 3, col) &&
                         qrCode.isDark(row + 4, col) &&
                        !qrCode.isDark(row + 5, col) &&
                         qrCode.isDark(row + 6, col) ) {
                    lostPoint += 40;
                }
            }
        }

        // LEVEL4
        
        var darkCount = 0;

        for (col = 0; col < moduleCount; col++) {
            for (row = 0; row < moduleCount; row++) {
                if (qrCode.isDark(row, col) ) {
                    darkCount++;
                }
            }
        }
        
        var ratio = Math.abs(100 * darkCount / moduleCount / moduleCount - 50) / 5;
        lostPoint += ratio * 10;

        return lostPoint;       
    }

};

module.exports = QRUtil;

},
'./index':function(module,exports,require){
//---------------------------------------------------------------------
// QRCode for JavaScript
//
// Copyright (c) 2009 Kazuhiko Arase
//
// URL: http://www.d-project.com/
//
// Licensed under the MIT license:
//   http://www.opensource.org/licenses/mit-license.php
//
// The word "QR Code" is registered trademark of 
// DENSO WAVE INCORPORATED
//   http://www.denso-wave.com/qrcode/faqpatent-e.html
//
//---------------------------------------------------------------------
// Modified to work in node for this project (and some refactoring)
//---------------------------------------------------------------------

var QR8bitByte = require('./QR8bitByte');
var QRUtil = require('./QRUtil');
var QRPolynomial = require('./QRPolynomial');
var QRRSBlock = require('./QRRSBlock');
var QRBitBuffer = require('./QRBitBuffer');

function QRCode(typeNumber, errorCorrectLevel) {
	this.typeNumber = typeNumber;
	this.errorCorrectLevel = errorCorrectLevel;
	this.modules = null;
	this.moduleCount = 0;
	this.dataCache = null;
	this.dataList = [];
}

QRCode.prototype = {
	
	addData : function(data) {
		var newData = new QR8bitByte(data);
		this.dataList.push(newData);
		this.dataCache = null;
	},
	
	isDark : function(row, col) {
		if (row < 0 || this.moduleCount <= row || col < 0 || this.moduleCount <= col) {
			throw new Error(row + "," + col);
		}
		return this.modules[row][col];
	},

	getModuleCount : function() {
		return this.moduleCount;
	},
	
	make : function() {
		// Calculate automatically typeNumber if provided is < 1
		if (this.typeNumber < 1 ){
			var typeNumber = 1;
			for (typeNumber = 1; typeNumber < 40; typeNumber++) {
				var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, this.errorCorrectLevel);

				var buffer = new QRBitBuffer();
				var totalDataCount = 0;
				for (var i = 0; i < rsBlocks.length; i++) {
					totalDataCount += rsBlocks[i].dataCount;
				}

				for (var x = 0; x < this.dataList.length; x++) {
					var data = this.dataList[x];
					buffer.put(data.mode, 4);
					buffer.put(data.getLength(), QRUtil.getLengthInBits(data.mode, typeNumber) );
					data.write(buffer);
				}
				if (buffer.getLengthInBits() <= totalDataCount * 8)
					break;
			}
			this.typeNumber = typeNumber;
		}
		this.makeImpl(false, this.getBestMaskPattern() );
	},
	
	makeImpl : function(test, maskPattern) {
		
		this.moduleCount = this.typeNumber * 4 + 17;
		this.modules = new Array(this.moduleCount);
		
		for (var row = 0; row < this.moduleCount; row++) {
			
			this.modules[row] = new Array(this.moduleCount);
			
			for (var col = 0; col < this.moduleCount; col++) {
				this.modules[row][col] = null;//(col + row) % 3;
			}
		}
	
		this.setupPositionProbePattern(0, 0);
		this.setupPositionProbePattern(this.moduleCount - 7, 0);
		this.setupPositionProbePattern(0, this.moduleCount - 7);
		this.setupPositionAdjustPattern();
		this.setupTimingPattern();
		this.setupTypeInfo(test, maskPattern);
		
		if (this.typeNumber >= 7) {
			this.setupTypeNumber(test);
		}
	
		if (this.dataCache === null) {
			this.dataCache = QRCode.createData(this.typeNumber, this.errorCorrectLevel, this.dataList);
		}
	
		this.mapData(this.dataCache, maskPattern);
	},

	setupPositionProbePattern : function(row, col)  {
		
		for (var r = -1; r <= 7; r++) {
			
			if (row + r <= -1 || this.moduleCount <= row + r) continue;
			
			for (var c = -1; c <= 7; c++) {
				
				if (col + c <= -1 || this.moduleCount <= col + c) continue;
				
				if ( (0 <= r && r <= 6 && (c === 0 || c === 6) ) || 
                     (0 <= c && c <= 6 && (r === 0 || r === 6) ) || 
                     (2 <= r && r <= 4 && 2 <= c && c <= 4) ) {
					this.modules[row + r][col + c] = true;
				} else {
					this.modules[row + r][col + c] = false;
				}
			}		
		}		
	},
	
	getBestMaskPattern : function() {
	
		var minLostPoint = 0;
		var pattern = 0;
	
		for (var i = 0; i < 8; i++) {
			
			this.makeImpl(true, i);
	
			var lostPoint = QRUtil.getLostPoint(this);
	
			if (i === 0 || minLostPoint >  lostPoint) {
				minLostPoint = lostPoint;
				pattern = i;
			}
		}
	
		return pattern;
	},
	
	createMovieClip : function(target_mc, instance_name, depth) {
	
		var qr_mc = target_mc.createEmptyMovieClip(instance_name, depth);
		var cs = 1;
	
		this.make();

		for (var row = 0; row < this.modules.length; row++) {
			
			var y = row * cs;
			
			for (var col = 0; col < this.modules[row].length; col++) {
	
				var x = col * cs;
				var dark = this.modules[row][col];
			
				if (dark) {
					qr_mc.beginFill(0, 100);
					qr_mc.moveTo(x, y);
					qr_mc.lineTo(x + cs, y);
					qr_mc.lineTo(x + cs, y + cs);
					qr_mc.lineTo(x, y + cs);
					qr_mc.endFill();
				}
			}
		}
		
		return qr_mc;
	},

	setupTimingPattern : function() {
		
		for (var r = 8; r < this.moduleCount - 8; r++) {
			if (this.modules[r][6] !== null) {
				continue;
			}
			this.modules[r][6] = (r % 2 === 0);
		}
	
		for (var c = 8; c < this.moduleCount - 8; c++) {
			if (this.modules[6][c] !== null) {
				continue;
			}
			this.modules[6][c] = (c % 2 === 0);
		}
	},
	
	setupPositionAdjustPattern : function() {
	
		var pos = QRUtil.getPatternPosition(this.typeNumber);
		
		for (var i = 0; i < pos.length; i++) {
		
			for (var j = 0; j < pos.length; j++) {
			
				var row = pos[i];
				var col = pos[j];
				
				if (this.modules[row][col] !== null) {
					continue;
				}
				
				for (var r = -2; r <= 2; r++) {
				
					for (var c = -2; c <= 2; c++) {
					
						if (Math.abs(r) === 2 || 
                            Math.abs(c) === 2 ||
                            (r === 0 && c === 0) ) {
							this.modules[row + r][col + c] = true;
						} else {
							this.modules[row + r][col + c] = false;
						}
					}
				}
			}
		}
	},
	
	setupTypeNumber : function(test) {
	
		var bits = QRUtil.getBCHTypeNumber(this.typeNumber);
        var mod;
	
		for (var i = 0; i < 18; i++) {
			mod = (!test && ( (bits >> i) & 1) === 1);
			this.modules[Math.floor(i / 3)][i % 3 + this.moduleCount - 8 - 3] = mod;
		}
	
		for (var x = 0; x < 18; x++) {
			mod = (!test && ( (bits >> x) & 1) === 1);
			this.modules[x % 3 + this.moduleCount - 8 - 3][Math.floor(x / 3)] = mod;
		}
	},
	
	setupTypeInfo : function(test, maskPattern) {
	
		var data = (this.errorCorrectLevel << 3) | maskPattern;
		var bits = QRUtil.getBCHTypeInfo(data);
        var mod;
	
		// vertical		
		for (var v = 0; v < 15; v++) {
	
			mod = (!test && ( (bits >> v) & 1) === 1);
	
			if (v < 6) {
				this.modules[v][8] = mod;
			} else if (v < 8) {
				this.modules[v + 1][8] = mod;
			} else {
				this.modules[this.moduleCount - 15 + v][8] = mod;
			}
		}
	
		// horizontal
		for (var h = 0; h < 15; h++) {
	
			mod = (!test && ( (bits >> h) & 1) === 1);
			
			if (h < 8) {
				this.modules[8][this.moduleCount - h - 1] = mod;
			} else if (h < 9) {
				this.modules[8][15 - h - 1 + 1] = mod;
			} else {
				this.modules[8][15 - h - 1] = mod;
			}
		}
	
		// fixed module
		this.modules[this.moduleCount - 8][8] = (!test);
	
	},
	
	mapData : function(data, maskPattern) {
		
		var inc = -1;
		var row = this.moduleCount - 1;
		var bitIndex = 7;
		var byteIndex = 0;
		
		for (var col = this.moduleCount - 1; col > 0; col -= 2) {
	
			if (col === 6) col--;
	
			while (true) {
	
				for (var c = 0; c < 2; c++) {
					
					if (this.modules[row][col - c] === null) {
						
						var dark = false;
	
						if (byteIndex < data.length) {
							dark = ( ( (data[byteIndex] >>> bitIndex) & 1) === 1);
						}
	
						var mask = QRUtil.getMask(maskPattern, row, col - c);
	
						if (mask) {
							dark = !dark;
						}
						
						this.modules[row][col - c] = dark;
						bitIndex--;
	
						if (bitIndex === -1) {
							byteIndex++;
							bitIndex = 7;
						}
					}
				}
								
				row += inc;
	
				if (row < 0 || this.moduleCount <= row) {
					row -= inc;
					inc = -inc;
					break;
				}
			}
		}
		
	}

};

QRCode.PAD0 = 0xEC;
QRCode.PAD1 = 0x11;

QRCode.createData = function(typeNumber, errorCorrectLevel, dataList) {
	
	var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, errorCorrectLevel);
	
	var buffer = new QRBitBuffer();
	
	for (var i = 0; i < dataList.length; i++) {
		var data = dataList[i];
		buffer.put(data.mode, 4);
		buffer.put(data.getLength(), QRUtil.getLengthInBits(data.mode, typeNumber) );
		data.write(buffer);
	}

	// calc num max data.
	var totalDataCount = 0;
	for (var x = 0; x < rsBlocks.length; x++) {
		totalDataCount += rsBlocks[x].dataCount;
	}

	if (buffer.getLengthInBits() > totalDataCount * 8) {
		throw new Error("code length overflow. (" + 
            buffer.getLengthInBits() + 
            ">" +  
            totalDataCount * 8 + 
            ")");
	}

	// end code
	if (buffer.getLengthInBits() + 4 <= totalDataCount * 8) {
		buffer.put(0, 4);
	}

	// padding
	while (buffer.getLengthInBits() % 8 !== 0) {
		buffer.putBit(false);
	}

	// padding
	while (true) {
		
		if (buffer.getLengthInBits() >= totalDataCount * 8) {
			break;
		}
		buffer.put(QRCode.PAD0, 8);
		
		if (buffer.getLengthInBits() >= totalDataCount * 8) {
			break;
		}
		buffer.put(QRCode.PAD1, 8);
	}

	return QRCode.createBytes(buffer, rsBlocks);
};

QRCode.createBytes = function(buffer, rsBlocks) {

	var offset = 0;
	
	var maxDcCount = 0;
	var maxEcCount = 0;
	
	var dcdata = new Array(rsBlocks.length);
	var ecdata = new Array(rsBlocks.length);
	
	for (var r = 0; r < rsBlocks.length; r++) {

		var dcCount = rsBlocks[r].dataCount;
		var ecCount = rsBlocks[r].totalCount - dcCount;

		maxDcCount = Math.max(maxDcCount, dcCount);
		maxEcCount = Math.max(maxEcCount, ecCount);
		
		dcdata[r] = new Array(dcCount);
		
		for (var i = 0; i < dcdata[r].length; i++) {
			dcdata[r][i] = 0xff & buffer.buffer[i + offset];
		}
		offset += dcCount;
		
		var rsPoly = QRUtil.getErrorCorrectPolynomial(ecCount);
		var rawPoly = new QRPolynomial(dcdata[r], rsPoly.getLength() - 1);

		var modPoly = rawPoly.mod(rsPoly);
		ecdata[r] = new Array(rsPoly.getLength() - 1);
		for (var x = 0; x < ecdata[r].length; x++) {
            var modIndex = x + modPoly.getLength() - ecdata[r].length;
			ecdata[r][x] = (modIndex >= 0)? modPoly.get(modIndex) : 0;
		}

	}
	
	var totalCodeCount = 0;
	for (var y = 0; y < rsBlocks.length; y++) {
		totalCodeCount += rsBlocks[y].totalCount;
	}

	var data = new Array(totalCodeCount);
	var index = 0;

	for (var z = 0; z < maxDcCount; z++) {
		for (var s = 0; s < rsBlocks.length; s++) {
			if (z < dcdata[s].length) {
				data[index++] = dcdata[s][z];
			}
		}
	}

	for (var xx = 0; xx < maxEcCount; xx++) {
		for (var t = 0; t < rsBlocks.length; t++) {
			if (xx < ecdata[t].length) {
				data[index++] = ecdata[t][xx];
			}
		}
	}

	return data;

};

module.exports = QRCode;

}};
const cache={}; function require(name){if(!cache[name]){const m={exports:{}};cache[name]=m;modules[name](m,m.exports,require);}return cache[name].exports;}
const QR=require("./index"); const qr=new QR(-1,require("./QRErrorCorrectLevel").M);qr.addData(url);qr.make();const n=qr.getModuleCount();let path="";for(let y=0;y<n;y++)for(let x=0;x<n;x++)if(qr.isDark(y,x))path+="M"+(x+4)+" "+(y+4)+"h1v1h-1z";return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 '+(n+8)+' '+(n+8)+'" width="320" height="320" style="max-width:100%;height:auto" shape-rendering="crispEdges" role="img" aria-label="門市核銷 QR Code"><rect width="'+(n+8)+'" height="'+(n+8)+'" fill="white"/><path d="'+path+'" fill="black"/></svg>';
}

function businessReply482_(status,userId){
  let name='顧客';
  if(userId){try{const r=UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/'+encodeURIComponent(userId),{headers:{Authorization:'Bearer '+prop_('CHANNEL_ACCESS_TOKEN')},muteHttpExceptions:true});if(r.getResponseCode()===200){const n=String(JSON.parse(r.getContentText()).displayName||'').trim();if(n)name=n;}}catch(e){console.log('LINE profile unavailable');}}
  const label=String(status).trim().replace(/^‼️\s*|\s*‼️$/g,'').trim().replace(/^【|】$/g,'').trim();
  return `${name} 您好：
感謝您的關心 😊

‼️ 【${label}】 ‼️
（今日狀態以此行為準）

靚鮮常規營業時間如下：
🍲 11:00～14:00
🍲 17:00～22:00
⏰ 最晚收客時間：13:30、21:30

※ 若營業時間有異動，
將同步更新於 Google 商家／官方 LINE／店門口跑馬燈

📍 地址：台中市南區復新街75號
🔗 https://maps.app.goo.gl/s5EJCrxBPrXedVhL9

📞 訂位專線：0900-622-858`;
}

// V4.8.7: optional public images; first valid format per image.
function couponImages486_(kind){
 const cache=CacheService.getScriptCache(),ck='img4814:'+kind,hit=cache.get(ck);if(hit)return JSON.parse(hit);
 const base=COUPON_IMAGE_BASE_URL.replace(/\/+$/, '')+'/',out=[];
 const stems=[/^C[0-9]+$/.test(kind)?kind:'',COUPON_TERMS_IMAGE_STEM].filter(Boolean);
 for(const stem of stems){
  for(const ext of COUPON_IMAGE_EXTENSIONS){
   const file=stem+'.'+ext,url=base+file;
   try{
    const r=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
    if(r.getResponseCode()!==200)continue;
    const blob=r.getBlob();
    if(!/^image\/(png|jpeg)$/i.test(blob.getContentType())||blob.getBytes().length>COUPON_IMAGE_MAX_BYTES)continue;
    out.push({type:'image',originalContentUrl:url,previewImageUrl:url});
    break;
   }catch(e){console.warn('Image unavailable: '+file);}
  }
 }
 cache.put(ck,JSON.stringify(out),21600);
 return out;
}

// ===== V4.8.14 additions =====
const LINE_ISSUE_MAX4814 = 100;
const ORDER_PREFIX4814 = /^訂單\s*\r?\n/;
const ORDER_HELP4814 = '請輸入訂單，第一行輸入「訂單」，下一行開始每行格式「項目：內容」。\n例如：\n訂單\n牛肉：10盒\n高麗菜：5顆\n此功能僅記錄訂單，不會變更庫存。';
// Matches SF:<64 hex> alone or inside a pasted staff-page URL.
const QR_TEXT4814 = /(?:^|#)SF:([a-fA-F0-9]{64})$/;

// LINE redeem input: SF:QR text / staff-page URL / six-digit code / serial.
function redeemInput4814_(input,u){return redeem_(lineRedeemTarget4816_(input).r[10],u);}

function disableLog4814_(serial,prev,actor){
 const book=ss_();let t=book.getSheetByName('DisableLogs');
 if(!t){t=book.insertSheet('DisableLogs');t.appendRow(['時間','序號','原狀態','操作人員','操作人員姓名']);t.setFrozenRows(1);}
 t.appendRow([new Date(),serial,prev,safe_(actor),safe_(adminName4811_(actor))]);
}

// Daily cleanup of webhook dedupe rows older than 7 days (run by time trigger).
function trimEvents4814(){lockRun_(()=>{const sh=sh_('Events'),n=sh.getLastRow()-1;if(n<1)return;const cut=Date.now()-7*86400000,v=sh.getRange(2,2,n,1).getValues();let k=0;while(k<n&&v[k][0] instanceof Date&&v[k][0].getTime()<cut)k++;if(k)sh.deleteRows(2,k);});try{syncRichMenus4815_();}catch(err){logCouponError_(err);}}
// Run once from the editor.
function installTrimEvents4814(){ownerOnly4814_();if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='trimEvents4814'))ScriptApp.newTrigger('trimEvents4814').timeBased().everyDays(1).atHour(4).inTimezone(TZ).create();trimEvents4814();}
// Clear cached coupon image lookups after uploading new images to GitHub.
function clearCouponImageCache4814(){ownerOnly4814_();const c=CacheService.getScriptCache();c.removeAll(rows_('CouponTypes').map(r=>'img4814:'+r[0]));}

// ===== V4.8.15: per-role rich menus =====
// Customers keep the rich menu set in LINE Official Account Manager.
// Admins/staff get their own menu. Its "切換一般選單" tab unlinks it so the original menu shows;
// typing「管理選單」links it again.
// Images: upload <name>.png to the coupon-images GitHub repo under richmenu/ (2500x1686, PNG, under 1MB).
// RICH_CONFIG_BEGIN
const RICH_W4815 = 2500, RICH_H4815 = 1686, RICH_TAB4815 = 240;
// tabs: [顯示文字, 動作, 圖示]：'' = 目前分頁；'@MENU:名稱' = 在手機上直接切換到另一張專屬選單；其他文字 = 傳送該訊息
// buttons: [按鈕文字, 動作, 圖片上的小字說明, 圖示]（圖示只用於產生選單圖片）：'@STAFF_URL' = 門市核銷頁；'@SCAN' = LINE 掃描器；其他文字 = 傳送該訊息
const ADMIN_TABS4816 = [['優惠券','@MENU:sf-admin','🎟'],['庫存','@MENU:sf-admin-inv','📦'],['一般選單','一般選單','🏠']];
const RICH_MENUS4815 = {
 'sf-admin':{chat:'管理選單',active:0,tabs:ADMIN_TABS4816,buttons:[
  ['掃描核銷','@SCAN','開啟掃描器','📷'],
  ['手動核銷','手動核銷','輸入核銷碼或序號','🔢'],
  ['門市核銷頁','@STAFF_URL','開啟核銷網頁','📱'],
  ['發行優惠券','發行優惠券','選擇種類與數量','🎟'],
  ['查詢序號','查詢序號','狀態與持有人','🔍'],
  ['發放統計','優惠券統計','領取與核銷數量','📊'],
  ['核銷紀錄','核銷紀錄','最近 20 筆','🧾'],
  ['停用優惠券','停用序號','停用指定序號','🚫'],
  ['完整選單','管理選單','所有管理功能','📋']
 ]},
 'sf-admin-inv':{chat:'庫存選單',active:1,tabs:ADMIN_TABS4816,buttons:[
  ['目前庫存','目前庫存','所有品項數量','📦'],
  ['庫存不足','庫存不足','低於安全庫存','🚨'],
  ['建議進貨','建議進貨','建議進貨數量','🛒'],
  ['進貨登記','進貨登記','進貨單位','📥'],
  ['出庫登記','出庫登記','庫存單位','📤'],
  ['庫存盤點','庫存盤點','輸入實際數量','📝'],
  ['庫存履歷','庫存履歷','最近 20 筆異動','🕒'],
  ['訂單記錄','訂單記錄','記錄訂貨內容','📒'],
  ['完整選單','管理選單','所有管理功能','📋']
 ]},
 'sf-staff':{chat:'門市選單',active:0,tabs:[['門市','','🍲'],['一般選單','一般選單','🏠']],buttons:[
  ['掃描核銷','@SCAN','開啟掃描器','📷'],
  ['手動核銷','手動核銷','輸入核銷碼或序號','🔢'],
  ['門市核銷頁','@STAFF_URL','開啟核銷網頁','📱'],
  ['本人核銷紀錄','核銷紀錄','最近 20 筆','🧾'],
  ['我的權限','我的權限','確認目前身分','👤'],
  ['完整選單','管理選單','門市核銷中心','📋']
 ]}
};
// RICH_CONFIG_END
const RICH_ROLE4815 = {admin:'sf-admin', staff:'sf-staff'};
const RICH_NAME_PREFIX4815 = 'SF4815 ';

function lineApi4815_(method,path,body,host){
 const opt={method:method,headers:{Authorization:'Bearer '+prop_('CHANNEL_ACCESS_TOKEN')},muteHttpExceptions:true};
 if(body!==undefined){if(body&&typeof body.getBytes==='function'){opt.contentType=body.getContentType();opt.payload=body.getBytes();}else{opt.contentType='application/json';opt.payload=JSON.stringify(body);}}
 const r=UrlFetchApp.fetch((host||'https://api.line.me')+path,opt),c=r.getResponseCode(),t=r.getContentText();
 if(c<200||c>=300)throw Error('LINE '+method.toUpperCase()+' '+path+' HTTP '+c+' '+t.slice(0,300));
 return t?JSON.parse(t):{};
}
const LINE_QR_READER4816 = 'https://line.me/R/nv/QRCodeReader';
function richAction4816_(label,act){
 if(act.indexOf('@MENU:')===0){const alias=act.slice(6);return {type:'richmenuswitch',richMenuAliasId:alias,data:'tab='+alias};}
 if(act==='@STAFF_URL')return {type:'uri',label:label,uri:qrBase42_()+'?staff=1'};
 if(act==='@SCAN')return {type:'uri',label:label,uri:LINE_QR_READER4816};
 return {type:'message',label:label,text:act};
}
function richAreas4815_(def){
 const areas=[],tw=Math.floor(RICH_W4815/def.tabs.length);
 def.tabs.forEach((t,i)=>{if(i!==def.active&&t[1])areas.push({bounds:{x:i*tw,y:0,width:i===def.tabs.length-1?RICH_W4815-i*tw:tw,height:RICH_TAB4815},action:richAction4816_(t[0],t[1])});});
 const n=def.buttons.length,cols=n<=4?2:3,rows=Math.ceil(n/cols),cw=Math.floor(RICH_W4815/cols),ch=Math.floor((RICH_H4815-RICH_TAB4815)/rows);
 def.buttons.forEach((b,i)=>{areas.push({bounds:{x:(i%cols)*cw,y:RICH_TAB4815+Math.floor(i/cols)*ch,width:cw,height:ch},action:richAction4816_(b[0],b[1])});});
 return areas;
}
function deleteRichMenus4815_(){
 for(const a of (lineApi4815_('get','/v2/bot/richmenu/alias/list').aliases||[]))if(RICH_MENUS4815[a.richMenuAliasId]||/^sf-/.test(a.richMenuAliasId))lineApi4815_('delete','/v2/bot/richmenu/alias/'+encodeURIComponent(a.richMenuAliasId));
 for(const m of (lineApi4815_('get','/v2/bot/richmenu/list').richmenus||[]))if(String(m.name).indexOf(RICH_NAME_PREFIX4815)===0)lineApi4815_('delete','/v2/bot/richmenu/'+m.richMenuId);
 const p=PropertiesService.getScriptProperties();['RICHMENU_IDS4815','RICHMENU_LINKED4815','RICHMENU_PAUSED4815'].forEach(k=>p.deleteProperty(k));
}
// Run from the editor after uploading the images. Safe to rerun (rebuilds everything).
function setupRichMenus4815(){
 ownerOnly4814_();
 const base=COUPON_IMAGE_BASE_URL.replace(/\/+$/,'')+'/richmenu/',images={};
 // Fetch every image first so a missing image stops before anything is deleted.
 for(const name of Object.keys(RICH_MENUS4815)){
  const r=UrlFetchApp.fetch(base+name+'.png',{muteHttpExceptions:true});
  if(r.getResponseCode()!==200)throw Error('找不到選單圖片：'+base+name+'.png');
  const b=r.getBlob().setContentType('image/png');if(b.getBytes().length>1000000)throw Error('選單圖片超過 1MB：'+name);
  images[name]=b;
 }
 qrBase42_();
 deleteRichMenus4815_();
 const ids={};
 for(const name of Object.keys(RICH_MENUS4815)){
  const def=RICH_MENUS4815[name];
  const id=lineApi4815_('post','/v2/bot/richmenu',{size:{width:RICH_W4815,height:RICH_H4815},selected:true,name:RICH_NAME_PREFIX4815+name,chatBarText:def.chat,areas:richAreas4815_(def)}).richMenuId;
  lineApi4815_('post','/v2/bot/richmenu/'+id+'/content',images[name],'https://api-data.line.me');
  ids[name]=id;
 }
 for(const name of Object.keys(ids))lineApi4815_('post','/v2/bot/richmenu/alias',{richMenuAliasId:name,richMenuId:ids[name]});
 PropertiesService.getScriptProperties().setProperty('RICHMENU_IDS4815',JSON.stringify(ids));
 console.log('選單建立完成，已綁定 '+syncRichMenus4815_()+' 位人員');
}
// Rollback: admins/staff go back to the normal menu.
function removeRichMenus4815(){ownerOnly4814_();const st=richState4815_();for(const u of Object.keys(st.linked)){try{lineApi4815_('delete','/v2/bot/user/'+u+'/richmenu');}catch(e){logCouponError_(e);}}deleteRichMenus4815_();console.log('已移除管理員／店員專屬選單');}
// Manual resync from the editor (normally automatic on Admins edits and daily).
function syncRichMenus4815(){ownerOnly4814_();console.log('本次綁定 '+syncRichMenus4815_()+' 位人員');}

function richState4815_(){const p=PropertiesService.getScriptProperties();return {p:p,ids:JSON.parse(p.getProperty('RICHMENU_IDS4815')||'null'),linked:JSON.parse(p.getProperty('RICHMENU_LINKED4815')||'{}'),paused:JSON.parse(p.getProperty('RICHMENU_PAUSED4815')||'{}')};}
function richSave4815_(st){st.p.setProperties({RICHMENU_LINKED4815:JSON.stringify(st.linked),RICHMENU_PAUSED4815:JSON.stringify(st.paused)});}
function desiredRichMenus4815_(){
 const want={};for(const r of rows_('Admins'))if(/^U[a-f0-9]{32}$/i.test(String(r[0]))&&active_(r[2])&&RICH_ROLE4815[r[1]])want[String(r[0])]=r[1];
 const admin=prop_('ADMIN_USER_ID');if(admin)want[admin]='admin';return want;
}
// The next three functions expect the caller to hold the script lock.
function richSyncCore4815_(){
 const st=richState4815_();if(!st.ids)return 0;const want=desiredRichMenus4815_();let n=0;
 for(const u of Object.keys(st.linked))if(!want[u]){try{lineApi4815_('delete','/v2/bot/user/'+u+'/richmenu');}catch(e){logCouponError_(e);}delete st.linked[u];}
 for(const u of Object.keys(st.paused))if(!want[u])delete st.paused[u];
 for(const u of Object.keys(want))if(!st.paused[u]&&st.linked[u]!==want[u]){try{lineApi4815_('post','/v2/bot/user/'+u+'/richmenu/'+st.ids[RICH_ROLE4815[want[u]]]);st.linked[u]=want[u];n++;}catch(e){logCouponError_(e);}}
 richSave4815_(st);return n;
}
// 「切換一般選單」: unlink so the menu set in LINE Official Account Manager shows.
function richPause4815_(u){
 const st=richState4815_();if(!st.ids)throw Error('專屬選單尚未設定');
 lineApi4815_('delete','/v2/bot/user/'+u+'/richmenu');delete st.linked[u];st.paused[u]=true;richSave4815_(st);
}
// 「管理選單」: link the role menu again.
function richResume4815_(u,role){
 const st=richState4815_();if(!st.ids||!RICH_ROLE4815[role])return;
 delete st.paused[u];
 if(st.linked[u]!==role){lineApi4815_('post','/v2/bot/user/'+u+'/richmenu/'+st.ids[RICH_ROLE4815[role]]);st.linked[u]=role;}
 richSave4815_(st);
}
function syncRichMenus4815_(){return lockRun_(richSyncCore4815_);}

// ===== V4.8.16: guided manual redeem =====
const REDEEM_MODES4816 = ['redeem4816','confirmRedeem4816'];
function looksLikeRedeemCode4816_(m){const v=String(m).replace(/\s+/g,'');return /^\d{6}$/.test(v)||SERIAL.test(v.toUpperCase())||QR_TEXT4814.test(v);}
// Resolve SF:QR text / staff-page URL / six-digit code / serial to a claimed coupon with a live redeem code.
function lineRedeemTarget4816_(input){
 const v=String(input).replace(/\s+/g,''),a=rows_('CouponDataV3'),sf=v.match(QR_TEXT4814);let i=-1;
 if(sf){const q=sf[1].toLowerCase();i=a.findIndex(r=>r[10]===q);}
 else if(/^\d{6}$/.test(v)){const now=Date.now(),hits=[];a.forEach((r,k)=>{if(r[2]==='已領取'&&/^[a-f0-9]{64}$/.test(String(r[10]))&&r[11]&&dateVal_(r[11]).getTime()>now&&short48_(r[10])===v)hits.push(k);});if(hits.length>1)throw Error('核銷碼重複，請顧客重新出示');i=hits.length?hits[0]:-1;}
 else if(SERIAL.test(v.toUpperCase())){const k=v.toUpperCase();i=a.findIndex(r=>String(r[0])===k);}
 else throw Error('請輸入六位核銷碼或序號');
 if(i<0)throw Error('核銷碼無效或過期，請顧客重新出示');
 const c={r:a[i],i:i+2};validClaim_(c);
 if(!c.r[10]||!c.r[11]||expired_(dateVal_(c.r[11])))throw Error('請顧客重新出示核銷碼');
 return c;
}
function redeemConfirm4816_(c,nonce){
 const t=find_('CouponTypes',c.r[1]);
 return issueFlex489_('確認核銷',[
  issueText489_('優惠券：'+(t?t.r[1]:c.r[1]),{weight:'bold',size:'md'}),
  issueText489_('序號：'+c.r[0]),
  issueText489_('使用期限：'+fmt_(c.r[7])),
  issueText489_('請確認顧客在場後再按下確認核銷。',{color:'#A16207'})
 ],[issueButton489_('確認核銷','確認核銷 '+nonce,true),issueButton489_('取消','取消',false)]);
}
