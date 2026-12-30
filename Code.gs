// Travel Companion Journal · Google Apps Script V8
// Bind to a new, private spreadsheet. Run setup_ once as the owner.
function tripKey_(){return Utilities.getUuid().replace(/-/g,'')}
function hash_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)))}
function locked_(fn){
  const l=LockService.getScriptLock();l.waitLock(25000);
  try{return fn()}finally{l.releaseLock()}
}
function need_(yes,why){if(!yes)throw Error(why||'此身分無法進行該操作')}
function blank_(){
  return {itinerary:[],bookings:[],transport:[],tasks:[],expenses:[],expenseSplits:[],repayments:[],wishes:[],places:[],checks:{},guides:[],stages:{},budgets:[],pocket:[],shops:{},rates:{},audit:[]};
}
function onOpen(){SpreadsheetApp.getUi().createMenu('旅伴手帳').addItem('初始化空白手帳','setup_').addToUi()}
function setup_(){
  return locked_(()=>{
    const book=SpreadsheetApp.getActiveSpreadsheet(),props=PropertiesService.getScriptProperties();
    need_(book,'請從空白試算表開啟 Apps Script');
    if(props.getProperty('book')===book.getId())return;
    for(const name of ['Members','Settings','Journal','Photos'])need_(!book.getSheetByName(name),'已有同名表格，請另開全新試算表');
    const ms=book.insertSheet('Members');
    ms.getRange(1,1,5,4).setNumberFormat('@').setValues([['固定 ID','暱稱','補發信箱（選填）','專屬邀請碼，勿公開'],...['旅伴甲','旅伴乙','家長','小旅伴'].map((n,i)=>['guest-'+i,n,'',tripKey_()])]);
    ms.autoResizeColumns(1,4);
    const config=book.insertSheet('Settings');
    config.getRange(1,1,6,2).setNumberFormat('@').setValues([['標題','旅伴手帳'],['出發日','2027-01-15'],['結束日','2027-01-24'],['出發時間（台灣）','10:40'],['備用日圓兌台幣匯率','0.22'],['地區','大阪・京都・宇治']]);
    config.getRange('B7').setFormula('=GOOGLEFINANCE("CURRENCY:JPYTWD")');
    config.getRange('A7').setValue('自動參考匯率');config.autoResizeColumns(1,2);
    const journal=book.insertSheet('Journal');
    journal.getRange('A1').setValue('快照｜下方為兩個交替備份，請勿直接編輯');
    const images=book.insertSheet('Photos');
    images.getRange(1,1,1,3).setValues([['owner','photo','base64 parts']]);
    persist_(journal,blank_());props.setProperty('book',book.getId());
  })
}
// Never expose owner routines for setup, snapshots or member records as public RPCs.
function store_(){const id=PropertiesService.getScriptProperties().getProperty('book');need_(id,'請先完成 setup_');return SpreadsheetApp.openById(id)}
function persist_(sheet,state){
  const chunks=Utilities.base64Encode(Utilities.newBlob(JSON.stringify(state)).getBytes()).match(/.{1,38000}/g);
  need_(chunks.length<490,'手帳資料已滿，請備份後分團');
  const slot=Number(sheet.getRange('B1').getValue())===2?502:2;
  sheet.getRange(slot,1,chunks.length,1).setValues(chunks.map(c=>[':'+c]));
  SpreadsheetApp.flush();sheet.getRange('B1:C1').setValues([[slot,chunks.length]]);SpreadsheetApp.flush()
}
function read_(sheet){
  const [row,n]=sheet.getRange('B1:C1').getValues()[0];
  const b=sheet.getRange(row,1,n,1).getValues().map(r=>r[0].slice(1)).join('');
  return JSON.parse(Utilities.newBlob(Utilities.base64Decode(b)).getDataAsString('UTF-8'))
}
function members_(book){
  return book.getSheetByName('Members').getRange(2,1,4,4).getDisplayValues().map(([id,nickname,email,code],i)=>{
    need_(id==='guest-'+i&&/^[a-z0-9]{32}$/i.test(code)&&nickname.trim()&&!/[<>&"'\\]/.test(nickname),'請檢查 Members 設定');
    return {id,nickname:nickname.trim(),email:email.trim(),code,row:i+2}
  })
}
function config_(b){
  const rows=b.getSheetByName('Settings').getRange('B1:B7').getValues().map(x=>x[0]);
  const [title,start,end,time,manual,region,auto]=rows;
  const date=/^\d{4}-\d\d-\d\d$/,days=(Date.parse(end)-Date.parse(start))/86400000+1;
  need_(date.test(start)&&date.test(end)&&days>0&&days<=60&&/^([01]\d|2[0-3]):[0-5]\d$/.test(time),'請用純文字設定日期與時間，限 1–60 天');
  const rate=Number(auto)>0?Number(auto):Number(manual);
  need_(rate>0,'請填備用匯率');
  return {title:String(title),start,end,time,region:String(region),days,rate,source:Number(auto)>0?'Google Finance 參考':'手動備用'}
}
function doGet(e){
  const book=store_(),cfg=config_(book),names=members_(book).map(m=>m.nickname);
  const token=String(e&&e.parameter&&e.parameter.recover||'');
  const safe=x=>JSON.stringify(x).replace(/</g,'\\u003c');
  const html=HtmlService.createHtmlOutputFromFile('Journal').getContent()
    .replace('/*CONFIG_JSON*/null',()=>safe({space:hash_(book.getId()).slice(0,16)}))
    .replace('__KANSAI_RECOVERY_TOKEN__',/^[a-f0-9]{64}$/.test(token)?token:'');
  const esc=t=>String(t).replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
  const rendered=html.replaceAll('@@START@@',cfg.start).replaceAll('@@END@@',cfg.end).replaceAll('@@TIME@@',cfg.time).replaceAll('@@TITLE@@',()=>esc(cfg.title)).replaceAll('@@REGION@@',()=>esc(cfg.region)).replaceAll('@@DAYS@@',cfg.days+' 天 '+(cfg.days-1)+' 夜').replace(/@@P([0-3])@@/g,(_,i)=>esc(names[i]));
  return HtmlService.createHtmlOutput(rendered).setTitle(cfg.title).addMetaTag('viewport','width=device-width,initial-scale=1')
}
function auth_(book,roster,method,args,session){
  const cache=CacheService.getScriptCache(),props=PropertiesService.getScriptProperties();
  const pub=m=>({id:m.id,nickname:m.nickname}), issue=m=>{
    const token=tripKey_()+tripKey_();cache.put('login'+hash_(token),hash_(m.code),21600);
    return {ok:true,token,member:pub(m)}
  };
  if(method==='loginTravelerByCode'){
    const m=roster.find(r=>r.code===String(args[0]).trim().toLowerCase());need_(m,'邀請碼不正確');return issue(m)
  }
  if(method==='requestTravelerInviteRecovery'){
    const m=roster.find(r=>r.id===args[0]&&r.email&&r.email.toLowerCase()===String(args[1]).trim().toLowerCase());
    const msg={message:'若資料符合，將寄出驗證信，請至信箱確認。'};
    if(!m||cache.get('sent'+m.id))return msg;
    const token=tripKey_()+tripKey_(),url=ScriptApp.getService().getUrl();
    need_(url,'尚未部署');cache.put('sent'+m.id,'1',180);
    props.setProperty('reset'+m.id,JSON.stringify([hash_(token),Date.now()+900000,hash_(m.code),hash_(m.email)]));
    MailApp.sendEmail(m.email,'旅伴手帳｜確認補發邀請碼','請於 15 分鐘內開啟並確認。若非本人申請請忽略。\n'+url+'?recover='+token);return msg
  }
  if(['confirmTravelerInviteRecovery','checkTravelerInviteRecovery'].includes(method)){
    const m=roster.find(r=>{const [t,exp,code,email]=JSON.parse(props.getProperty('reset'+r.id)||'[]');return exp>Date.now()&&code===hash_(r.code)&&email===hash_(r.email)&&t===hash_(args[0])});
    need_(m,'連結失效或過期');if(method==='checkTravelerInviteRecovery')return {ok:true,nickname:m.nickname};
    const code=tripKey_();MailApp.sendEmail(m.email,'旅伴手帳｜新邀請碼','請妥善保管新碼：'+code);
    book.getSheetByName('Members').getRange(m.row,4).setValue(code);SpreadsheetApp.flush();props.deleteProperty('reset'+m.id);
    return {ok:true,message:'已寄出新邀請碼，請查收。'}
  }
  const key='login'+hash_(session),digest=cache.get(key),m=roster.find(x=>hash_(x.code)===digest);
  need_(m,'請重新登入');if(method==='signOut'){cache.remove(key);return {ok:true}}
  if(method==='getTravelerSession')return {ok:true,member:pub(m)};
  return {actor:pub(m)}
}
function rpc(method,args,session){
  return locked_(()=>{
    const book=store_(),roster=members_(book);
    const result=auth_(book,roster,method,args,session);
    if(!result.actor)return result;
    const members=roster.map(({id,nickname})=>({id,nickname}));
    const journal=book.getSheetByName('Journal'),state=read_(journal);
    const r=dispatch_(state,members,result.actor,method,args,book);
    if(!method.startsWith('get'))persist_(journal,state);
    return JSON.parse(JSON.stringify(r))
  })
}
function picture_(book,who,key,data){
  const sheet=book.getSheetByName('Photos');
  if(data){
    const raw=JSON.stringify([data.thumbnail,data.photo]);
    need_(raw.length<1600000,'相片太大');
    const chunks=raw.match(/.{1,37500}/g).map(x=>':'+x);
    const n=sheet.getLastRow()+1;if(n>sheet.getMaxRows())sheet.insertRowsAfter(n-1,100);
    const len=chunks.length+2;if(sheet.getMaxColumns()<len)sheet.insertColumnsAfter(sheet.getMaxColumns(),len-sheet.getMaxColumns());
    sheet.getRange(n,1,1,len).setValues([[who,key,...chunks]]);return
  }
  const row=sheet.getRange('B:B').createTextFinder(key).matchEntireCell(true).findNext();need_(row,'照片不存在');
  const [owner,,...chunks]=sheet.getRange(row.getRow(),1,1,sheet.getLastColumn()).getValues()[0];need_(owner===who);
  return JSON.parse(chunks.map(c=>String(c).slice(1)).join(''))
}
function dispatch_(db,members,user,method,args,book){
 const {itinerary,bookings,transport,tasks,expenses,expenseSplits,repayments,wishes,places,checks,guides,stages,budgets,pocket,shops,rates,audit}=db;
 const uid=tripKey_,find=(a,id)=>a.find(v=>v.id===id),drop=(a,id)=>{const i=a.findIndex(x=>x.id===id);if(i>=0)a.splice(i,1)};
 const who=user.id,kid=who==='guest-3',parent=who==='guest-2',canTarget=x=>x===who||(parent&&x==='guest-3');
 const p=typeof args[0]==='object'&&args[0]!==null?JSON.parse(JSON.stringify(args[0])):{};
 for(const k of ['created_by','created_by_nickname','token','_revision','__proto__','constructor','prototype'])delete p[k];
 const id=p.id,resetMsg='資料已更新，請重整後再試';
 const validKey=x=>typeof x==='string'&&/^[\w-]{1,120}$/.test(x)&&!Object.prototype.hasOwnProperty.call(Object.prototype,x);
 if(id)need_(validKey(id)||(/PocketMoneyEntry$/.test(method)&&typeof id==='string'&&id.startsWith('shopping:')&&validKey(id.slice(9))),'編號有誤');
 if(p.group_id)need_(validKey(p.group_id),'交通區段有誤');
 if(kid&&!method.startsWith('get'))need_(['addSharedWish','updateSharedWish','setSharedWishInterest','deleteSharedWish','updateTravelChecklistItem','addPocketMoneyEntry','updatePocketMoneyEntry','deletePocketMoneyEntry','saveShoppingItem','addShoppingCategory','saveShoppingPreferences','deleteShoppingItem','reorderShoppingItems','moveShoppingItem','saveShoppingReceipt'].includes(method));
 const verify=(o,rev)=>{if(rev!==undefined)need_(o?String(o._revision)===String(rev):!rev,resetMsg)};
 function put(a,v,initial={}){
   const {token,expected_revision,expected_financial_revision,create,...values}=v;
   let obj=find(a,v.id);if(a!==repayments)verify(obj,expected_revision);
   if(!obj){obj={created_by:who,...initial};a.push(obj)}
   const revision=Number(obj.revision||0)+1;
   Object.assign(obj,values,{id:v.id||uid(),_revision:uid(),revision});return obj
 }
 const shop=shops[who] ||= {items:[],categories:[],receipts:[],preferences:{twd_per_jpy:'',card_fee_pct:1.5}};
 const oldWish=find(wishes,id);
 if(['deleteSharedWish','updateSharedWish'].includes(method)){need_(oldWish?.created_by===who);verify(oldWish,p.expected_revision)}
 if(method==='updateTravelChecklistItem')need_(canTarget(p.member_id));
 if(method.includes('PocketMoneyEntry')){
   const old=find(pocket,id),target=old?.member_id||p.target_member_id||who;
   need_(canTarget(target)&&(!kid||(old?.kind||p.kind)==='expense'));
   if(method!=='addPocketMoneyEntry')need_(old);
   if(method!=='deletePocketMoneyEntry')need_(Number(p.amount)>0&&['income','expense'].includes(p.kind)&&(!kid||p.kind==='expense'));
   p.member_id=target;p.target_member_id=target;
   if(method==='addPocketMoneyEntry')p.id=uid()
 }
 if(p.expected_financial_revision!=null){
   const revisions=rows=>rows.filter(x=>x.expense_id===(p.expense_id||id)).map(x=>JSON.stringify([x.id,x._revision])).sort();
   need_(JSON.stringify([revisions(expenseSplits),revisions(repayments)])===p.expected_financial_revision,resetMsg)
 }
 const rowChecks={deleteSharedItinerary:itinerary,deleteSharedBooking:bookings,selectTransportOption:transport,deleteTransportOption:transport,deleteSharedTask:tasks,deleteNearbyPlace:places,voidCreatedExpense:expenses,deleteIsolatedExpense:expenses};
 if(Object.prototype.hasOwnProperty.call(rowChecks,method)){const row=find(rowChecks[method],id);need_(row,resetMsg);verify(row,p.expected_revision)}
 if(method==='saveTransportStage')need_((stages[p.group_id]?.revision||'')===(p.expected_revision||''),resetMsg);
 if(method==='updateTransportGroup')p.expected_revisions.forEach(v=>verify(find(transport,v.id),v.revision));
 if(method==='reorderSharedItinerary')p.items.forEach(v=>verify(find(itinerary,v.id),v.expected_revision));
 if(['saveSharedExpense','correctSharedExpenseAmount','deleteIsolatedExpense','voidCreatedExpense'].includes(method)){
   const old=find(expenses,id),live=repayments.filter(r=>r.expense_id===id&&r.status==='confirmed');
   if(method==='voidCreatedExpense')need_(old?.created_by===who&&!live.length,'限登錄者作廢未還款支出');
   if(method==='deleteIsolatedExpense')need_(old&&canTarget(old.beneficiary_id)&&canTarget(old.paid_by)&&!live.length&&expenseSplits.filter(s=>s.expense_id===id).every(s=>canTarget(s.member_id)));
   if(old)audit.push({actor:who,time:Date.now(),method,old:{...old},splits:expenseSplits.filter(s=>s.expense_id===id)});
   if(method==='saveSharedExpense'||method==='correctSharedExpenseAmount'){
     need_(Number(p.amount)>0&&['TWD','JPY'].includes(p.currency),'金額或幣別錯誤');
     if(method==='saveSharedExpense')need_(find(members,p.paid_by));
     if(live.length&&method==='saveSharedExpense')need_(!p.splits&&old.amount===p.amount&&old.currency===p.currency&&old.paid_by===p.paid_by,'請改用更正支出');
     if(!old||p.splits){
       need_(p.splits?.length&&new Set(p.splits.map(x=>x.member_id)).size===p.splits.length&&p.splits.every(x=>find(members,x.member_id)&&find(members,x.settlement_member_id)&&Number(x.share_amount)>=0)&&p.splits.reduce((a,x)=>a+Math.round(x.share_amount*100),0)===Math.round(p.amount*100),'請核對分攤金額與對象')
     }
     if(method==='correctSharedExpenseAmount')need_(old&&p.reason&&p.splits&&live.every(x=>x.payment_currency===p.currency||Number(p.exchange_rate)>0),'請輸入更正原因與匯率')
   }
 }
 if(['recordExpenseRepayment','correctExpenseRepayment','voidExpenseRepayment'].includes(method)){
   const old=find(repayments,id);
   if(method!=='recordExpenseRepayment'){need_(old&&old.status==='confirmed');verify(old,p.expected_revision);audit.push({actor:who,time:Date.now(),method,old:{...old}})}
   else {need_(!old,resetMsg);verify(find(expenses,p.expense_id),p.expected_revision)}
   if(method!=='voidExpenseRepayment'){
     const exp=find(expenses,old?.expense_id||p.expense_id),from=old?.from_member_id||p.from_member_id;
     need_(exp&&from!==exp.paid_by&&Number(p.payment_amount)>0);
     p.expense_id=exp.id;p.from_member_id=from;p.to_member_id=exp.paid_by;p.debt_currency=exp.currency;
     p.payment_currency=old?.payment_currency||p.payment_currency;
     if(p.payment_currency===exp.currency)p.exchange_rate=1;
     need_(Number(p.exchange_rate)>0,'請輸入匯率');
     const due=expenseSplits.filter(x=>x.expense_id===exp.id&&x.settlement_member_id===from).reduce((n,x)=>n+Math.round(x.share_amount*100),0);
     const paid=repayments.filter(x=>x.id!==id&&x.expense_id===exp.id&&x.from_member_id===from&&x.status==='confirmed').reduce((n,x)=>n+Math.round(x.amount*100),0);
     need_(paid+Math.round(p.payment_amount*100/p.exchange_rate)<=due,'已超過尚欠金額，請重整');
     exp._revision=uid()
   }
 }
 if(method==='saveShoppingItem'||method==='deleteShoppingItem'||method==='moveShoppingItem')need_((find(shop.items,id)?.revision||0)===(p.revision||0),resetMsg);
 if(method==='saveShoppingReceipt'){
   need_((find(shop.receipts,id)?.revision||0)===(p.revision||0),resetMsg);
   if(!p.remove)need_(p.item_ids?.length&&p.item_ids.every(x=>find(shop.items,x)?.purchased&& !shop.receipts.some(r=>r.id!==id&&r.item_ids.includes(x))));
   if(p.linked_expense_id)need_(pocket.some(r=>r.id===p.linked_expense_id&&r.member_id===who))
 }
 const rate=()=>{const c=config_(book);return {ok:true,rate:args[0]==='TWD'?1/c.rate:c.rate,source:c.source,rate_date:Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd')}};
 const day=()=>Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd');
const ok={ok:true,message:'已儲存'},wrap=board=>({...ok,board}),it=()=>({schema_version:'itinerary-edit-delete-v2',itinerary}),stay=()=>({schema_version:'stay-card-v2',bookings}),money=()=>({ok:true,members,expenses,expenseSplits,repayments});
 const wishlist=()=>wishes.map(w=>({...w,my_interest:w.interested_member_ids.includes(who),interested_count:w.interested_member_ids.length,interested_nicknames:w.interested_member_ids.map(id=>find(members,id)?.nickname)}));
 switch(method){
 case 'getAppData':return {members,itinerary,bookings,transport,tasks,expenses,expenseSplits,expenseRepayments:repayments,settings:[]};
 case 'getItineraryEditorData':return it();
 case 'saveSharedItinerary':put(itinerary,p,{sort_order:itinerary.length+1});return {...wrap(it()),date:p.date};
 case 'deleteSharedItinerary':drop(itinerary,id);wishes.forEach(w=>{if(w.itinerary_id===id)w.itinerary_id=''});return wrap(it());
 case 'reorderSharedItinerary':p.items.forEach((o,i)=>find(itinerary,o.id).sort_order=i+1);return wrap(it());
 case 'getSharedWishes':return wishlist();
 case 'addSharedWish':case 'updateSharedWish':if(method==='addSharedWish')need_(!oldWish);put(wishes,{id:p.id,title:p.title,region:p.region,reason:p.reason,reference_url:p.reference_url,category:p.category},{created_by_nickname:user.nickname,interested_member_ids:[],itinerary_id:''});return wishlist();
 case 'deleteSharedWish':drop(wishes,id);return wishlist();
 case 'setSharedWishInterest':{let w=find(wishes,id);w.interested_member_ids=w.interested_member_ids.filter(x=>x!==who);if(p.interested)w.interested_member_ids.push(who);return wishlist()}
 case 'addSharedWishToItinerary':{let w=find(wishes,id);if(!w.itinerary_id)w.itinerary_id=put(itinerary,{id:"wish-"+uid(),title:w.title,location:w.region,category:w.category,date:'',time_mode:'flexible',sort_order:itinerary.length+1,status:'pending',priority:'optional',notes:w.reason}).id;return {itinerary:it(),wishes:wishlist()}}
 case 'getTransportStages':return {ok:true,stages};
 case 'saveTransportStage':if(p.stage&&p.stage!=='auto')stages[p.group_id]={stage:p.stage,revision:uid()};else delete stages[p.group_id];return {...ok,stages};
 case 'getTransportBoard':return {ok:true,transport};
 case 'saveTransportOption':{let v=put(transport,p,{selection_status:'candidate'});if(!v.group_id||v.group_id==='new')v.group_id=uid();return wrap({transport})}
 case 'deleteTransportOption':drop(transport,id);return wrap({transport});
 case 'updateTransportGroup':transport.filter(t=>t.group_id===p.group_id).forEach(t=>put(transport,{...p,id:t.id}));return wrap({transport});
 case 'selectTransportOption':{let t=find(transport,id);transport.filter(o=>o.group_id===t.group_id).forEach(o=>o.selection_status=p.selected===false?'candidate':o===t?'selected':'rejected');return wrap({transport})}
 case 'getBookingBoardData':return stay();
 case 'saveSharedBooking':put(bookings,p);return wrap(stay());
 case 'deleteSharedBooking':drop(bookings,id);bookings.filter(x=>x.parent_booking_id===id).forEach(x=>drop(bookings,x.id));return wrap(stay());
 case 'saveNearbyPlace':case 'deleteNearbyPlace':case 'getNearbyPlaces':
 if(method==='saveNearbyPlace')put(places,p);if(method==='deleteNearbyPlace')drop(places,id);return {...ok,places:places.filter(x=>x.booking_id===p.booking_id),booking_id:p.booking_id,candidates:[],canEdit:!kid};
 case 'getTaskBoardData':return {tasks,members};
 case 'saveSharedTask':case 'deleteSharedTask':case 'setSharedTaskCompleted':
 if(method==='deleteSharedTask')drop(tasks,id);else put(tasks,method==='saveSharedTask'?p:{id,status:p.completed?'done':'todo'});return wrap({tasks,members});
 case 'getTravelChecklistData':case 'updateTravelChecklistItem':{
 if(method==='updateTravelChecklistItem')put(checks[p.member_id] ||= [],p);return {...ok,items:Object.values(checks).flat().filter(x=>canTarget(x.member_id)),members}}
 case 'getTravelGuide':case 'updateTravelGuide':if(method==='updateTravelGuide')put(guides,{...p,status:p.mode==='archive'?'archived':'active'});return {...ok,items:guides,canEdit:!kid};
case 'getExpenseBoardData':return money();
 case 'getPersonalBudgetReferenceRate':case 'getExpenseReferenceRate':return rate();
 case 'saveSharedExpense':case 'correctSharedExpenseAmount':{
 const {splits,...rest}=p;let obj=put(expenses,rest,{status:'confirmed'});
 if(splits){expenseSplits.filter(x=>x.expense_id===id).forEach(x=>drop(expenseSplits,x.id));splits.forEach(x=>put(expenseSplits,{member_id:x.member_id,settlement_member_id:x.settlement_member_id,share_amount:x.share_amount,expense_id:obj.id,currency:p.currency,status:'pending'}))}
 if(method==='correctSharedExpenseAmount')repayments.filter(x=>x.expense_id===id).forEach(x=>{x.currency=p.currency;x.amount=x.settled_amount=x.payment_currency===p.currency?x.payment_amount:Math.round(x.payment_amount/p.exchange_rate*100)/100});
 return wrap(money())}
 case 'voidCreatedExpense':case 'deleteIsolatedExpense':drop(expenses,id);expenseSplits.filter(x=>x.expense_id===id).forEach(x=>drop(expenseSplits,x.id));return wrap(money());
 case 'correctExpenseRepayment':case 'recordExpenseRepayment':{
 const v=put(repayments,p,{status:'confirmed'});v.currency=v.debt_currency;v.settled_amount=v.amount=Math.round(v.payment_amount/(v.payment_currency===v.currency?1:v.exchange_rate||1)*100)/100;return wrap(money())}
 case 'voidExpenseRepayment':Object.assign(find(repayments,id),{status:'void',_revision:uid()});return wrap(money());
 case 'getPersonalFinance':return {...ok,budgets:budgets.filter(x=>x.member_id===who),pocket:pocket.filter(x=>x.member_id===who),childPocket:who==='guest-2'?pocket.filter(x=>x.member_id==='guest-3'):[],rateSettings:rates[who]?.mode==='manual'?rates[who]:{...rate(),mode:'auto'}};
 case 'savePersonalBudgetRate':rates[who]={mode:p.mode,rate:p.rate||rate().rate};return {...ok,...rates[who]};
 case 'savePersonalBudget':put(budgets,{...p,id:who+p.currency+p.scope,member_id:who});return ok;
 case 'updatePocketMoneyEntry':case 'addPocketMoneyEntry':put(pocket,p,{member_id:p.target_member_id||who});return ok;
 case 'deletePocketMoneyEntry':drop(pocket,id);return ok;
 case 'getShoppingBoard':return shop;
 case 'getShoppingPhoto':{let v=find(shop.items,args[1]);need_(v?.photo_version&&v.photo_version===args[3]);return picture_(book,who,v.photo_version)[args[2]==='full'?1:0]}
 case 'addShoppingCategory':if(!shop.categories.includes(p.name))shop.categories.push(p.name);return {...shop,category:p.name};
 case 'saveShoppingPreferences':shop.preferences={twd_per_jpy:p.twd_per_jpy,card_fee_pct:p.card_fee_pct};return shop;
 case 'saveShoppingItem':{
 let from=find(shop.items,p.copy_from_id),item=put(shop.items,{...from,...p.changes,id},{purchased:false,photo_version:''});
 if(from){item.purchased=false;item.photo_version=from.photo_version}
 if(p.purchased!==undefined){item.purchased=p.purchased;item.purchased_on=p.purchased?day(0):'';item.purchased_estimate_twd=p.estimate_twd}
 if(p.photo_action==='replace'){item.photo_version=uid();picture_(book,who,item.photo_version,p)}
 if(p.photo_action==='remove'){item.photo_version=''}
 return shop}
 case 'deleteShoppingItem':drop(shop.items,id);return shop;
 case 'moveShoppingItem':{let a=shop.items,i=a.findIndex(x=>x.id===id),j=i+(p.direction==='up'||p.direction===-1?-1:1);if(a[j])[a[i],a[j]]=[a[j],a[i]];return shop}
 case 'reorderShoppingItems':{need_(p.ordered_ids.length===new Set(p.ordered_ids).size&&p.ordered_ids.every(x=>find(shop.items,x)));let rows=p.ordered_ids.map(x=>find(shop.items,x));shop.items=shop.items.map(x=>p.ordered_ids.includes(x.id)?rows.shift():x);return shop}
 case 'saveShoppingReceipt':{const previous=pocket.find(x=>x.id==='shopping:'+id&&x.member_id===who);if(previous)pocket.splice(pocket.indexOf(previous),1);need_(!pocket.some(x=>x.id==='shopping:'+id))}if(p.remove)drop(shop.receipts,id);else{put(shop.receipts,p);if(!p.linked_expense_id)put(pocket,{id:'shopping:'+id,member_id:who,title:p.title,date:p.date,kind:'expense',amount:p.settled_twd||p.paid_jpy,currency:p.settled_twd?'TWD':'JPY'})}return shop;
 default:throw Error('無此操作')
 }
}
