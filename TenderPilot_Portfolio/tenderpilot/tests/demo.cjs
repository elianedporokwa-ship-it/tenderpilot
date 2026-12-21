// Exercise the packaged HTML script in a minimal DOM. This checks logic, not CSS.
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),assert=require('node:assert/strict')
const html=fs.readFileSync(path.join(__dirname,'..','docs','index.html'),'utf8')
const script=html.split('<script>')[1].split('</script>')[0]
class Element {
  constructor(text='',value=''){this.children=[];this.textContent=text;this.value=value;this.attrs={}}
  get valueAsNumber(){return Number(this.value)}
  append(...values){this.children.push(...values)}
  replaceChildren(...values){this.children=values}
  setAttribute(name,v){this.attrs[name]=v}
  showModal(){this.open=true}
  close(){this.open=false}
}
const ids=new Map()
for(const m of html.matchAll(/<[^<>]+?id="([\w-]+)"([^<>]*)>([^<]*)/g)) {
  const [,id,attr,text]=m
  assert.ok(!ids.has(id),'Duplicate '+id)
  ids.set(id,new Element(text,attr.match(/value="(\d+)"/)?.[1]))
}
const get=id=>ids.get(id)
const document={getElementById:get,createElement:()=>new Element()}
vm.runInNewContext(script,{document})
assert.equal(get('moneyCheck').className,'results amber')
assert.match(get('moneyCheck').children[1].children[1],/200,000,000/)
assert.equal(get('areaCheck').className,'results green')
get('area').value=5000
get('area').oninput()
assert.match(get('areaCheck').children[1].children[1],/does not exceed/)
get('rev').value=500
get('rev').oninput()
assert.equal(get('moneyCheck').className,'results green')
get('preview').onclick()
assert.ok(get('modal').open)
assert.match(get('letter').innerHTML,/Revenue meets/)
assert.match(get('letter').innerHTML,/does not exceed/)
assert.doesNotMatch(get('letter').innerHTML,/href=|docs\.google\.com|@/)
get('close').onclick()
assert.equal(get('modal').open,false)
const choices=['Wait two more days','Send one reminder','Pause for review','End trial delivery','Hold for verification']
assert.equal(get('controls').children.length,choices.length)
for (const [i,title] of choices.entries()) {
  get('controls').children[i].onclick()
  assert.equal(get('title').textContent,title)
  assert.equal(get('controls').children.filter(c=>c.attrs['aria-pressed']==='true').length,1)
}
get('reset').onclick()
assert.equal(get('area').value,6000)
assert.equal(get('rev').value,300)
assert.equal(get('title').textContent,choices[1])
console.log('Demo checks passed • both thresholds, email preview, five scenarios and reset.')
