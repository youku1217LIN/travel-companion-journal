// Run locally with node test.cjs. This test never connects to Google.
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict'),crypto=require('node:crypto');
const file=n=>fs.readFileSync(__dirname+'/'+n,'utf8');
const sheets={},props=new Map(),cache=new Map(),mail=[];
function sheet(){
 const cells={};
 return {autoResizeColumns(){},getRange(r,c,h=1,w=1){
  if(typeof r==='string'){const [a,b=a]=r.split(':');c=a.charCodeAt()-64;r=+a.slice(1);w=b.charCodeAt()-63-c;h=+b.slice(1)-r+1}
  const k=(i,j)=>[r+i,c+j].join();
  return {setNumberFormat(){return this},setFormula(){},setValue(x){cells[k(0,0)]=x},setValues(rows){assert.equal(rows.length,h);rows.forEach((row,i)=>{assert.equal(row.length,w);row.forEach((v,j)=>cells[k(i,j)]=v)})},getValue(){return cells[k(0,0)]},getValues(){return Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>cells[k(i,j)]??''))},getDisplayValues(){return this.getValues()}}
 }}
}
const book={getId:()=>'mock',insertSheet:n=>sheets[n]=sheet(),getSheetByName:n=>sheets[n]};
const gs={
 SpreadsheetApp:{flush(){},getActiveSpreadsheet:()=>book,openById:id=>{assert.equal(id,'mock');return book}},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},
 LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
 CacheService:{getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})},
 Utilities:{getUuid:crypto.randomUUID,formatDate:()=> '2027-01-15',DigestAlgorithm:{SHA_256:'sha256'},computeDigest:(a,s)=>crypto.createHash(a).update(s).digest(),base64EncodeWebSafe:x=>x.toString('base64url'),base64Encode:x=>x.toString('base64'),base64Decode:x=>Buffer.from(x,'base64'),newBlob:x=>({getBytes:()=>Buffer.from(x),getDataAsString:()=>x.toString()})},
 HtmlService:{createHtmlOutputFromFile:n=>({getContent:()=>file(n+'.html')}),createHtmlOutput:html=>({html,setTitle(){return this},addMetaTag(){return this}})},
 ScriptApp:{getService:()=>({getUrl:()=> 'https://example.org/exec'})},MailApp:{sendEmail:(...x)=>mail.push(x)}
};
vm.runInNewContext(file('Code.gs'),gs);
gs.setup_();gs.setup_();
sheets.Members.getRange('C2').setValue('test@example.org');
const roster=gs.members_(book),html=gs.doGet({}).html;
assert(!html.includes('test@example.org')&&!html.includes('@@START@@')&&!html.includes('/*CONFIG_JSON*/'));
for(const m of roster)assert(!html.includes(m.code));
for(const page of [html,file('index.html')]){
 for(const [,attrs,js] of page.matchAll(/<script([^>]*)>([\s\S]*?)<\/script>/g)){
   if(attrs.includes('application/json'))JSON.parse(js);else new vm.Script(js);
 }
}
const login=code=>gs.rpc('loginTravelerByCode',[code],'').token;
assert.throws(()=>login('wrong'));assert.throws(()=>gs.rpc('getAppData',[],''));
const tokens=roster.map(m=>login(m.code));
const call=(i,m,...a)=>gs.rpc(m,a,tokens[i]);
const trip={id:'day1',title:'散步',date:'2027-01-15',expected_revision:null};
call(0,'saveSharedItinerary',trip);assert.throws(()=>call(1,'saveSharedItinerary',trip));
assert.equal(call(1,'getAppData').itinerary[0].title,trip.title);
assert.throws(()=>call(3,'deleteSharedItinerary',{id:trip.id}));
call(2,'addPocketMoneyEntry',{target_member_id:'guest-3',kind:'income',amount:500,currency:'JPY'});
assert.equal(call(3,'getPersonalFinance').pocket[0].amount,500);
assert.equal(call(1,'getPersonalFinance').pocket.length,0);
assert.throws(()=>call(3,'addPocketMoneyEntry',{kind:'income',amount:5}));
call(0,'saveShoppingItem',{id:'hat',revision:0,changes:{name:'帽子'}});
assert.equal(call(1,'getShoppingBoard').items.length,0);
assert.equal(call(0,'getShoppingBoard').items[0].name,'帽子');
const task={member_id:'guest-3',id:'socks',title:'襪子',status:'todo'};
call(2,'updateTravelChecklistItem',task);
assert.throws(()=>call(0,'updateTravelChecklistItem',task));
assert.equal(call(3,'getTravelChecklistData').items.length,1);
assert.equal(call(1,'getTravelChecklistData').items.length,0);
const expense={id:'lunch',amount:200,currency:'JPY',paid_by:'guest-0',splits:[{member_id:'guest-1',settlement_member_id:'guest-1',share_amount:200}]};
assert.throws(()=>call(0,'saveSharedExpense',{...expense,amount:250}));
call(0,'saveSharedExpense',expense);
const debt={id:'pay',expense_id:'lunch',payment_amount:200,payment_currency:'JPY',from_member_id:'guest-1'};
call(1,'recordExpenseRepayment',debt);
assert.throws(()=>call(1,'recordExpenseRepayment',{...debt,id:'again'}));
call(0,'requestTravelerInviteRecovery','guest-0','test@example.org');
const recovery=mail[0][2].split('?recover=')[1];
call(0,'confirmTravelerInviteRecovery',recovery);
assert.throws(()=>login(roster[0].code));assert.throws(()=>call(0,'getAppData'));
assert.throws(()=>call(0,'confirmTravelerInviteRecovery',recovery));
call(1,'signOut');assert.throws(()=>call(1,'getAppData'));
console.log('PASS · mock Sheets, templates, access, revisions, wallet, shopping, checklist, repayment and recovery');
