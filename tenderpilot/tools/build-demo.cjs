// Bundle the pure screening functions and a fictional report. No hosted dependencies.
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm')
const root=path.join(__dirname,'..'), ctx=vm.createContext({})
vm.runInContext(fs.readFileSync(path.join(root,'src/Code.gs'),'utf8'),ctx)
const funcs=['formatNumber_', 'limits_', 'compare_', 'tpLetter_', 'tpFooter_', 'tpReport_', 'link_', 'escape_']
const day=86400000
const actions=[
  ['Day 3','Waiting',3,'The first email was approved. The five-day wait is still running.'],
  ['Day 5','Waiting',5,'The check found no reply or delivery issue. One approved reminder is due. It closes the sequence.'],
  ['Reply','Review',5,'Any detected reply pauses this contact. Read the message and block the address if they opted out.'],
  ['Trial ends','Trial',14,'The 14-day trial has expired. Ongoing reports require a separate approval.'],
  ['Send failed?','Check Sent',1,'Gmail may have accepted the message. Check Sent and Drafts before resolving it.']
].map(([label,stage,days,why])=>{
  const result=ctx.tpDue_({stage,lastAt:day,until:15*day},(days+1)*day)
  const title={wait:'Wait two more days',remind:'Send one reminder',expired:'End trial delivery',skip:stage==='Review'?'Pause for review':'Hold for verification'}[result]
  return {label,stage,why,result,title}
})
const core=funcs.map(n=>ctx[n].toString()).join('\n')+'\nconst PITCH='+JSON.stringify(vm.runInContext('PITCH.map((line,i)=>i===6?line:null)',ctx))+';\nconst choices='+JSON.stringify(actions)+';'
const template=fs.readFileSync(path.join(__dirname,'demo.template.html'),'utf8')
fs.writeFileSync(path.join(root,'docs/index.html'),template.replace('/* SCREENING ENGINE */',()=>core))
