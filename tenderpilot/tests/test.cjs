// Local adapter for the bound Apps Script. No network, packages or credentials.
const path=require('node:path')
const source=process.argv[2]||path.join(__dirname,'..','src','Code.gs')
const fs=require('fs'),vm=require('vm'),crypto=require('crypto'),a=require('assert/strict')
let count=0
function ok(test,msg){a.ok(test,msg);count++}
function eq(got,expected,msg){a.equal(got,expected,msg);count++}
const shops={}, mail=[], timers=[], store={}, credentials={}
let docs=[], failCode=0,timeout=false,aiOut={},aiCode=200,cfCalls=0,tedCalls=0,aiPayload='',badTotal=false
const chain=()=>new Proxy({}, {get:(x,k)=>()=>chain()})
function sheet(name){
 const cells={};let last=0;
 const t={cells,formulas:{},getSheetId:()=>name,insertColumnAfter(i){for(const key of Object.keys(cells).sort((a,b)=>+b.split(',')[1]-a.split(',')[1])){
  const [r,col]=key.split(',').map(Number)
  if(col>i){cells[[r,col+1]]=cells[key];delete cells[key]}
 }},getLastRow:()=>last,getMaxRows:()=>1000,
  getRange(...args){
    let [r,c,n=1,m=1]=args;
    if(typeof r==='string'){const p=r.match(/^([A-Z])(\d+)(?::([A-Z])(\d+))?$/);a.ok(p);c=p[1].charCodeAt()-64;r=Number(p[2]);if(p[3]){m=p[3].charCodeAt()-63-c;n=Number(p[4])-r+1}}
    function set(i,j,x){cells[[r+i,c+j]]=x;last=Math.max(last,r+i)}
    return {getFormulas(){return Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=> t.formulas?.[[r+i,c+j]]||''))},getValue(){return cells[[r,c]]},setValue(x){set(0,0,x)},
      setValues(rs){a.equal(rs.length,n);rs.forEach((v,i)=>{a.equal(v.length,m);v.forEach((x,j)=>set(i,j,x))});return this},
      getValues(){return Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>cells[[r+i,c+j]]??''))},
      clearContent(){for(let i=0;i<n;i++)for(let j=0;j<m;j++)delete cells[[r+i,c+j]];if(c===1)last=r-1},
      setBackgrounds:chain,setWrap:chain,setFontFamily:chain,setNumberFormat:chain,setBackground:chain,setFontWeight:chain};
   },setColumnWidth(){},setFrozenRows(){},setFrozenColumns(){},setTabColor(){},autoResizeRows(){},setRowHeight(){}};
 return t
}
const book={getSheetByName:n=>shops[n],insertSheet:n=>shops[n]=sheet(n),toast(){},getUrl:()=> 'https://docs.google.com/my-test',setActiveSheet(){}}
const resp=(x,code=200)=>({getResponseCode:()=>code,getContentText:()=>JSON.stringify(x)})
const sandbox={
 SpreadsheetApp:{getActiveSpreadsheet:()=>book,getUi:chain},
 LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
 Utilities:{sleep(){},DigestAlgorithm:{},Charset:{},formatDate:()=> '2026-12-17 04:00',computeDigest:(algo,s)=>crypto.createHash('sha256').update(s).digest(),base64EncodeWebSafe:b=>b.toString('base64')},
 PropertiesService:{getScriptProperties:()=>({getProperties:()=>credentials}),getUserProperties:()=>({getProperty:k=>store[k],setProperty:(k,v)=>store[k]=v})},
 UrlFetchApp:{fetch(url,opt){let q=JSON.parse(opt.payload);
   if(url.includes('cloudflare.com')){cfCalls++;aiPayload=opt.payload;return resp({choices:[{message:{content:JSON.stringify(aiOut)}}]},aiCode)}
   a.equal(url,'https://api.ted.europa.eu/v3/notices/search');tedCalls++;
   a.equal(q.scope,'ACTIVE');a.ok(q.onlyLatestVersions && q.query.includes('HUN'));
   return resp({totalNoticeCount:docs.length+(badTotal?1:0),notices:docs.slice((q.page-1)*q.limit,q.page*q.limit),timedOut:timeout},failCode||200)
 }},
 Session:{getEffectiveUser:()=>({getEmail:()=> 'private@example.test'})},
 MailApp:{sendEmail:(...params)=>{a.equal(params[0],'private@example.test');mail.push(params)}},
 ScriptApp:{getProjectTriggers:()=>timers.slice(),deleteTrigger:x=>timers.splice(timers.indexOf(x),1),newTrigger:name=>({timeBased(){return this},inTimezone(z){a.equal(z,'Europe/Budapest');return this},atHour(h){a.equal(h,name==="tpMailDaily"?10:8);return this},everyDays(){return this},create(){timers.push({getHandlerFunction:()=>name})}})}
}
const revenue='P.2. Alkalmas az Ajánlattevő, ha rendelkezik az elmúlt 3 évben összesen legalább 500 millió forint takarításból származó nettó árbevétellel.'
const reference='M/1: három évben (36 hónapban) a következő referenciákkal: legalább 5000 m2-t meghaladó mértékben takarítási feladatok ellátására vonatkozó referenciával.'
const site='7 621 m² takarítása.'
const lehel={'publication-number':'847502-2026','buyer-name':{hun:['Önkormányzat']},'notice-title':{eng:'Market',hun:'Lehel Csarnok'},'identifier-lot':['LOT-0001'],'selection-criterion-description-lot':{hun:[revenue]},'deadline-receipt-tender-date-lot':['2027-01-05+01:00']}
docs=[lehel]

const sentForTranslation=[]
let translateFail=false
sandbox.LanguageApp={translate:(s,from,to)=>{
  a.equal(from,'hu');a.equal(to,'en');sentForTranslation.push(s)
  if(translateFail) throw Error('mock quota exhausted')
  if(s==='Lehel Csarnok')return 'Lehel Market Hall'
  if(s==='Önkormányzat')return 'Municipality'
  if(s==='wrong 900') return 'new 820'
  return 'Translated '+s
}}
const build=(file)=>{const ctx={...sandbox};vm.createContext(ctx);vm.runInContext(fs.readFileSync(file,'utf8'),ctx);return ctx}

const f=build(source)
f.setup()
eq(sentForTranslation.length,0);eq(tedCalls+cfCalls+mail.length,0)
eq(Object.keys(shops).length,5)
if (shops.Prospects.cells['2,1']==='Demo Clean A') {
  eq(shops.Prospects.getLastRow(),3)
} else {
  eq(shops.Prospects.getLastRow(),11)
}
const sampleEdition=shops.Prospects.cells['2,1']==='Demo Clean A'
eq(shops.Prospects.cells['2,2'],sampleEdition?'Minta Egyetem':'Fővárosi Törvényszék')
eq(shops.Prospects.cells['2,3'],sampleEdition?'Sample University':'Budapest Metropolitan Court')
shops.Pitch.cells['9,3']='Keep my wording'
f.setup();eq(shops.Pitch.cells['9,3'],'Keep my wording')
eq(shops.Prospects.cells['2,3'],sampleEdition?'Sample University':'Budapest Metropolitan Court')
a.throws(f.startDaily,/test/)
const home=shops['Start here'], ex=shops.Examples, live=shops.Live;
ok(ex.cells['12,2'].includes('200 000 000'));ok(ex.cells['5,2'].includes('meghaladja'))
ok(ex.cells['12,3'].includes('200,000,000'));ok(ex.cells['5,3'].includes('exceeds'))
home.cells['2,2']=550000000;f.refreshExamples();ok(ex.cells['12,2'].includes('eléri'));ok(ex.cells['12,3'].includes('meets'))
home.cells['2,2']=300000000;home.cells['3,2']='abc';a.throws(f.refreshLive,/whole/);home.cells['3,2']=6000;
docs=[];f.refreshLive();eq(live.getLastRow(),1)
docs=[lehel]
f.refreshLive();eq(live.cells['2,2'],'Lehel Csarnok');eq(live.cells['2,3'],'Lehel Market Hall')
ok(live.cells['4,3'].includes('2027-01-05'));eq(live.cells['3,2'],'Önkormányzat');eq(live.cells['3,3'],'Municipality')
ok(live.cells['8,3'].includes('AI off'));eq(cfCalls,0);eq(mail.length,0)
credentials.CF_ACCOUNT_ID='a'.repeat(32);credentials.CF_API_TOKEN='fake-test-token';aiOut={revenue}
f.refreshLive();ok(live.cells['5,2'].includes('200 000 000'));ok(live.cells['5,3'].includes('200,000,000'));eq(cfCalls,1);ok(!aiPayload.includes('300000000')&&!aiPayload.includes('private@example.test'))
eq(live.cells['6,2'],revenue);ok(live.cells['6,3'].startsWith('Translated'))
eq(f.limits_({reference}).area,5000);eq(f.limits_({reference:site}).area,undefined)
eq(f.limits_({revenue:revenue.replace('összesen','évente')}).turnover,undefined)
eq(f.limits_({revenue:revenue.replace('500 millió','500 000 000')}).turnover,500000000)
eq(f.limits_({revenue:revenue.replace('500 millió','500.000.000')}).turnover,500000000)
eq(f.limits_({revenue:revenue.replace('forint','EUR')}).turnover,undefined)

aiOut={revenue:revenue.replace('500','300')};f.refreshLive();ok(live.cells['8,3'].includes('No exact quote'));ok(live.cells['5,2'].includes('Kézi'));ok(live.cells['5,3'].includes('Manual review'))
aiOut={revenue};aiCode=429;f.refreshLive();ok(live.cells['8,3'].includes('429'));aiCode=200;
docs.push({...lehel,'publication-number':'111-2026','identifier-lot':['LOT-0001','LOT-0002'],'notice-title':'=1+1<script>'})
f.refreshLive();ok(live.cells['5,2'].includes('külön'));eq(live.cells['2,2'],"'=1+1<script>");ok(live.cells['5,3'].includes('separately'))
f.emailMeATest();eq(mail.length,1);f.startDaily();f.startDaily();eq(timers.length,1)
const html=mail[0][3].htmlBody
ok(!html.includes('<script>'));ok(html.includes('&lt;script&gt;'))
ok(html.includes('lang="hu"'));ok(html.includes('lang="en"'));ok(html.includes('Lehel Market Hall'));ok(html.includes('Lehel Csarnok'))
ok(mail[0][2].includes('EN  Lehel Market Hall'))
f.dailyCheck();eq(mail.length,1);docs=[lehel];f.dailyCheck();eq(mail.length,2);eq(live.getLastRow(),8)
failCode=503;const prev=tedCalls;a.throws(f.refreshLive,/503/);eq(tedCalls-prev,3);eq(live.cells['2,2'],'Lehel Csarnok');failCode=0;
timeout=true;a.throws(f.refreshLive,/incomplete/);timeout=false;badTotal=true;a.throws(f.refreshLive,/Incomplete TED/);badTotal=false;
f.stopDaily();eq(timers.length,0);eq(mail.length,2)
docs=Array.from({length:51},(_,i)=>({...lehel,'publication-number':String(1000+i)+'-2026'}))
const aiBefore=cfCalls,tedBefore=tedCalls
f.refreshLive();eq(live.getLastRow(),358);eq(tedCalls-tedBefore,2);eq(cfCalls-aiBefore,8)
aiOut={revenue:'A feltétel az elmúlt 3 évben összesen legalább 500 millió forint takarításból származó nettó árbevétel.'}
f.testAI();ok(home.cells['18,2'].includes('PASS'))
aiOut={revenue:'Teljesen kitalált szöveg szerepel ebben a példában.'}
f.testAI();ok(home.cells['18,2'].includes('REVIEW'))

eq(mail.length,2)
ok(f.english_('wrong 900',new Map()).includes('changed the digits'))
translateFail=true;docs=[lehel];aiOut={revenue};f.refreshLive();eq(live.cells['2,3'],'Market');ok(live.cells['6,3'].includes('Translation unavailable'))
ok(live.cells['5,3'].includes('200,000,000'));eq(live.cells['6,2'],revenue)

console.log('Owner report and TED processing • '+count+' assertions')
let owner='private@example.test', selected=2, busy=false, decision=true, mailQuota=100, afterConfirm, serial=0
let simulated=Date.parse('2026-12-21T11:00:00Z'), gmailDown=false, deliveryFault=false, missingId=false
const day=86400000
class Clock extends Date {
  constructor(...args){ super(...(args.length?args:[simulated])) }
  static now(){return simulated}
}
f.Date=Clock
f.Utilities.getUuid=()=> (++serial).toString(16).padStart(14,'0')+'abcdef012'
f.Utilities.formatDate=(d,zone,pat)=>{
  a.equal(zone,'Europe/Budapest')
  const s=new Intl.DateTimeFormat('sv-SE',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'}).format(d)
  return s.slice(0,pat==='yyyy-MM-dd'?10:16)
}
const properties={
  setProperty(k,v){a.ok(Buffer.byteLength(v)<9000);store[k]=v},getProperty:k=>store[k]??null,
  getProperties:()=>({...store}),deleteProperty:k=>delete store[k]
}
f.PropertiesService.getUserProperties=()=>properties
f.SpreadsheetApp.flush=()=>{}
book.getOwner=()=>({getEmail:()=>owner})
book.getId=()=>'owner-private'
book.getActiveRange=()=>({getSheet:()=>shops.Mail,getRow:()=>selected,getNumRows:()=>1})
const prompts=[]
f.SpreadsheetApp.getUi=()=>({createMenu:chain,Button:{YES:1},ButtonSet:{YES_NO:2},alert(title,body){
  prompts.push([title,body])
  if(afterConfirm){const x=afterConfirm;afterConfirm=null;x()}
  return decision?1:0
}})
f.LockService.getScriptLock=()=>({tryLock:()=>!busy,releaseLock(){}})
f.MailApp.getRemainingDailyQuota=()=>mailQuota
const out=[],inbound=[],queries=[]
function gmailMessage(from,subject,id,when,extra={}) {
  const m={getId:()=>id,getSubject:()=>subject,getDate:()=>new Date(when),isDraft:()=>false,isInTrash:()=>false,
    getFrom:()=>from,getThread:()=>({getMessages:()=>[m,...inbound.filter(x=>x.thread===id)]}),...extra}
  return m
}
function reply(addr,thread,from=addr) {
  inbound.push(gmailMessage(from,'Re: sample reply',String(++serial),simulated,{thread,addr}))
}
f.GmailApp={
  createDraft(to,subject,body,options) {
    if(to===owner){
      a.ok(subject.includes('TP DEMO'))
      return {send(){mail.push([to,subject,body,options]);return gmailMessage(owner,subject,'sample',simulated)}}
    }
    a.ok(!to.includes(','))
    a.ok(!options.cc && !options.bcc)
    a.equal(JSON.parse(store[f.tpKey_(to)]).stage,'Check Sent')
    return {send(){
      const id='out'+(++serial), msg=gmailMessage('Demo <'+owner+'>',subject,id,simulated)
      out.push({to,subject,body,html:options.htmlBody,id,msg})
      if(deliveryFault) throw Error('Gmail result unknown')
      return msg
    }}
  },
  getMessageById(id){if(missingId)throw Error('Missing');return out.find(x=>x.id===id).msg},
  search(q,start,max){
    if(gmailDown)throw Error('Gmail unavailable')
    if(q==='in:sent subject:"TP DEMO"' && max===1)return []
    queries.push(q)
    a.ok(q.includes('in:anywhere after:'));a.equal(start,0);a.equal(max,51)
    return inbound.filter(x=>q.includes('from:'+x.addr)).map(m=>({getMessages:()=>[m]}))
  }
}
function throws(fn,rx) {a.throws(fn,rx);count++}
function select(n){selected=n}
function contact(n,email,rev='',area='') {
  select(n)
  shops.Mail.getRange(n,1,1,4).setValues([['Demo '+n,email,rev,area]])
}
function state(n) {return JSON.parse(store[f.tpKey_(shops.Mail.cells[[n,2]])]||'null')}
function stage(n) {return state(n)?.stage}
function delivered(to){return out.filter(x=>x.to===to)}
function run(delta=0){simulated+=delta;f.tpMailDaily()}
function checkMail(){
  const before=mail.length
  timers.push({getHandlerFunction:()=> 'dailyCheck'})
  const touch=shops.Prospects
  touch.cells['2,5']='private notes hidden'
  f.setupMail()
  eq(shops.Mail.cells['2,1'],touch.cells['2,1']);eq(shops.Mail.cells['2,2'],'')
  contact(2,'first@example.test')
  f.setupMail()
  eq(shops.Mail.cells['2,2'],'first@example.test');eq(touch.cells['2,5'],'private notes hidden')
  run()
  eq(mail.length,before);eq(out.length,0)
  throws(f.tpFirst,/off/);throws(f.tpStart,/sample/)
  owner='stranger@example.test';throws(f.tpSample,/owner/);owner='private@example.test'
  mailQuota=5;throws(f.tpSample,/quota/);mailQuota=100
  f.tpSample();eq(mail.length,before+1)
  ok(mail.at(-1)[2].includes('Fictional example'));ok(!mail.at(-1)[2].includes('docs.google.com'))
  f.tpStart();f.tpStart();eq(timers.length,2)
  aiOut={hu:'Érdekelné Önöket egy kétnyelvű minta a takarítási pályázatokról?',en:'May we send you a bilingual sample report on cleaning tenders?'}
  const beforeDrafts=cfCalls
  decision=false;f.tpFirst();eq(out.length,0)
  eq(cfCalls,beforeDrafts+1)
  ok(!aiPayload.includes('example.test')&&!aiPayload.includes('Demo 2'))
  ok(prompts.at(-1)[1].includes(aiOut.en));ok(prompts.at(-1)[1].includes(aiOut.hu))
  ok(prompts.at(-1)[1].includes('AI draft'))
  ok(prompts.at(-1)[1].includes('REMINDER'));ok(prompts.at(-1)[1].includes('STOP'))
  decision=true;afterConfirm=()=>{shops.Mail.cells['2,2']='wrong@example.test'}
  throws(f.tpFirst,/Row changed/);eq(out.length,0)
  contact(2,'first@example.test')
  busy=true;throws(f.tpFirst,/busy/);busy=false
  mailQuota=4;throws(f.tpFirst,/quota/);eq(state(2),null);mailQuota=100
  f.tpFirst();eq(cfCalls,beforeDrafts+1);eq(stage(2),'Waiting');eq(out.length,1);throws(f.tpFirst,/recorded/)
  ok(out[0].html.includes('lang="hu"')&&out[0].html.includes('lang="en"'))
  ok(out[0].subject.includes(state(2).ref));ok(!out[0].body.includes('https://docs.google.com'))
  contact(3,'first@EXAMPLE.test');throws(f.tpFirst,/Duplicate/)
  contact(3,'one@example.test,\ntwo@example.test');throws(f.tpFirst,/one valid/)
  contact(3,'private@example.test');throws(f.tpFirst,/own address/)
  eq(f.tpKey_('D.emo+tag@gmail.com'),f.tpKey_('demo@googlemail.com'))
  contact(3,'reply@example.test',3000);throws(f.tpTrial,/whole/)
  contact(3,'reply@example.test')
  shops.Mail.formulas['3,2']='=A1';throws(f.tpFirst,/plain values/);delete shops.Mail.formulas['3,2']
  f.tpFirst();contact(4,'bounce@example.test');f.tpFirst()
  contact(5,'missing@example.test');f.tpFirst()
  contact(6,'paused@example.test');f.tpFirst();f.tpPause()
  contact(7,'blocked@example.test');f.tpBlock();throws(f.tpTrial,/blocked/)
  contact(8,'nothing@example.test');shops.Mail.cells['8,5']='Ongoing'
  contact(9,'edited@example.test');f.tpFirst();shops.Mail.cells['9,1']='Another company'
  contact(10,'late@example.test');f.tpFirst()
  simulated+=day
  reply('reply@example.test')
  reply('bounce@example.test',state(4).lastId,'mailer-daemon@example.test')
  const cannotFind=out.find(x=>x.to==='missing@example.test')
  cannotFind.msg.isInTrash=()=>true
  run()
  eq(stage(3),'Review');eq(stage(4),'Review');eq(stage(5),'Review');eq(stage(6),'Paused');eq(stage(9),'Review')
  eq(delivered('nothing@example.test').length,0)
  select(3);f.tpBlock();throws(f.tpFirst,/blocked/)
  run(4*day-1);eq(delivered('first@example.test').length,1)
  f.tpStop();eq(timers.length,1);eq(timers[0].getHandlerFunction(),'dailyCheck')
  run(1);eq(delivered('first@example.test').length,1);f.tpStart()
  reply('late@example.test',state(10).lastId,'assistant@example.test')
  run();run()
  eq(delivered('first@example.test').length,2);eq(stage(2),'Closed');eq(stage(10),'Review')
  ok(delivered('first@example.test')[1].body.includes('only reminder'))
  ok(delivered('first@example.test')[1].body.includes(aiOut.en))
  aiOut={hu:'not valid',en:'https://test.invalid'}
  eq(f.tpReminderDraft_(f.tpContext_()),null)
  eq(delivered('reply@example.test').length,1);eq(delivered('bounce@example.test').length,1)
  contact(11,'outage@example.test');f.tpFirst();ok(prompts.at(-1)[1].includes('standard'));gmailDown=true;run(5*day)
  eq(stage(11),'Review');eq(delivered('outage@example.test').length,1);gmailDown=false
  contact(12,'fault@example.test');deliveryFault=true;throws(f.tpFirst,/unknown/);deliveryFault=false
  eq(stage(12),'Check Sent');throws(f.tpFirst,/uncertain/);throws(f.tpOngoing,/uncertain/)
  run(day);eq(delivered('fault@example.test').length,1)
  decision=false;f.tpResolve();eq(stage(12),'Check Sent');decision=true
  f.tpResolve();eq(stage(12),'Paused');throws(f.tpFirst,/recorded/)
  throws(f.tpResolve,/Check Sent/)
  contact(13,'expired@example.test');f.tpFirst();run(10*day);eq(stage(13),'Expired');eq(delivered('expired@example.test').length,1)
  eq(delivered('first@example.test').length,2)
}
checkMail()
console.log('Approvals and reminders checked • '+count+' cumulative assertions')
function checkReports(){
  translateFail=false;aiOut={revenue};aiCode=200
  const doc={...lehel,'deadline-receipt-tender-date-lot':['2030-01-05+01:00']}
  const clone=(id,change={})=>({...doc,'publication-number':id+'-2027',...change})
  const due=date=>({'deadline-receipt-tender-date-lot':[date]})
  docs=[doc,clone(101,due('2020-01-01')),clone(102,due('2030-02-31')),
    clone(103,due('tomorrow')),clone(104,{'identifier-lot':['a','b']}),clone(105,due(f.tpDate_(simulated,'yyyy-MM-dd')))]
  eq(f.tpCandidates_(docs.map(d=>[d['publication-number'],d]),simulated).length,1)
  contact(14,'big@example.test',555000000,6000);f.tpTrial()
  const expiry=state(14).until
  contact(15,'small@example.test',200000000,6000);f.tpOngoing()
  contact(16,'general@example.test');f.tpTrial()
  const calls=cfCalls, base=out.length
  const priorData=sentForTranslation.length
  run()
  eq(cfCalls-calls,1);eq(out.length-base,3)
  ok(!aiPayload.includes('example.test')&&!aiPayload.includes('555000000'))
  ok(!sentForTranslation.slice(priorData).join(' ').includes('example.test'))
  const big=delivered('big@example.test')[0], small=delivered('small@example.test')[0], general=delivered('general@example.test')[0]
  ok(big.body.includes('Revenue meets'));ok(small.body.includes('300,000,000'))
  ok(!general.body.includes('Revenue meets')&&!general.body.includes('short of'))
  ok(!big.body.includes('300,000,000')&&!small.body.includes('555000000'))
  for(const x of [big,small,general]){
    ok(!/docs\.google|owner-private|private notes|example.test/.test(x.body+x.html))
    ok(x.html.includes('https://ted.europa.eu/en/')&&x.html.includes('https://ted.europa.eu/hu/'))
    ok(!x.body.includes('101-2027'));ok(x.body.includes('STOP'))
  }
  run();run(day);eq(out.length-base,3);eq(cfCalls-calls,1)
  select(14);f.tpTrial();eq(state(14).until,expiry)
  docs=[{...doc,'notice-title':{hun:'Edited <script>alert(1)</script>'}}]
  reply('small@example.test',state(15).lastId)
  run();eq(stage(15),'Review');eq(delivered('small@example.test').length,1)
  eq(delivered('big@example.test').length,2);ok(!out.at(-1).html.includes('<script>'))
  docs=[clone(120)]
  run();eq(delivered('big@example.test').length,2)
  shops.Mail.cells['14,3']=1000
  run(day);eq(stage(14),'Review');eq(delivered('big@example.test').length,2)
  select(14);f.tpTrial();eq(state(14).until,expiry)
  const before=out.length
  failCode=503;throws(()=>run(),/503/);failCode=0;eq(out.length,before)
  translateFail=true;run();eq(out.length,before);translateFail=false
  aiCode=429;run();eq(out.length,before+1);ok(out.at(-1).body.includes('Manual review'))
  docs=[clone(121)];simulated=expiry;run()
  eq(stage(14),'Expired');eq(stage(16),'Expired');throws(f.tpTrial,/ended/);eq(out.length,before+1)
  contact(17,'batches@example.test');f.tpOngoing()
  aiCode=200;docs=Array.from({length:10},(_,i)=>clone(600+i))
  run();eq(state(17).seen.length,8);run(day);eq(state(17).seen.length,10)
  run(day);eq(delivered('batches@example.test').length,2)
  docs.push(clone(610));deliveryFault=true;throws(()=>run(day),/unknown/);deliveryFault=false
  eq(stage(17),'Check Sent');run(day);eq(delivered('batches@example.test').length,3)
  contact(18,'none@example.test');f.tpOngoing();docs=[];run();eq(delivered('none@example.test').length,0)
  contact(19,'blocked2@example.test');f.tpBlock()
  shops.Mail.cells['19,5']='Ongoing'
  docs=[clone(220)];run();eq(delivered('blocked2@example.test').length,0)
  ok(queries.some(q=>q.includes('from:reply@example.test')))
  f.tpStop()
}
checkReports()
console.log('Subscriber checks complete • '+count+' assertions passed offline. No external calls.')
