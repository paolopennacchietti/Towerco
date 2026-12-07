const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const pg=await b.newPage({viewport:{width:900,height:1400}});const errs=[];pg.on('pageerror',e=>errs.push(e.message));
await pg.addInitScript(()=>{window.__w=[];const old={id:'QA-OLD-1',name:'Old',category:'BTS',stype:'GBT - Monopole',structure:'GBT',height:30,landlord:'Private',route:'SR',acc:'A1',tenant:'Ooredoo',hlease:'Acquired',zone:'Khor',ms:{},start:'2026-01-01',tcd:'2027-01-01',outcome:'W1',pw:{grid:'On-grid',encl:['Shelter','Outdoor cabinet'],racks:6}};
const fz=v=>{if(v&&typeof v==='object'){Object.values(v).forEach(fz);Object.freeze(v)}return v};
let cb;const state=JSON.parse(JSON.stringify(old));
const push=()=>cb&&cb({size:1,docs:[{id:'QA-OLD-1',data:()=>fz(JSON.parse(JSON.stringify(state)))}]});
window.claude={use:async n=>{if(n==='db')return{collection:()=>({onSnapshot:ok=>{cb=ok;setTimeout(push,10)}}),doc:p=>({id:p,onSnapshot:()=>{},update:async d=>{window.__w.push(JSON.parse(JSON.stringify(d)));Object.keys(d).forEach(k=>{state[k]=(d[k]&&typeof d[k]==='object'&&!Array.isArray(d[k]))?{...state[k],...d[k]}:d[k]});setTimeout(push,5)},set:async()=>{}})};if(n==='user')return{can:async()=>true,id:async()=>'u'};return null}}});
await pg.goto('file:///home/claude/register_clean.html');await pg.waitForTimeout(800);
await pg.evaluate(()=>{activeId='QA-OLD-1';view='site';activePhase='Power System';renderAll()});await pg.waitForTimeout(300);
const fill=async(lab,idx,val)=>{const el=pg.locator('label.f:text-is("'+lab+'") + input').nth(idx);await el.fill(val);await el.press('Tab');await pg.waitForTimeout(300)};
await fill('Manufacturer',0,'Eki-Struct');await fill('Footprint length (m)',0,'6');await fill('Footprint width (m)',0,'3');
await fill('Footprint length (m)',1,'-2');console.log('toast',await pg.evaluate(()=>document.getElementById('toast').textContent));
await fill('Manufacturer',1,'Hayat');await fill('Footprint length (m)',1,'1.2');await fill('Footprint width (m)',1,'0.8');
console.log(await pg.evaluate(()=>[...document.querySelectorAll('.meta')].map(m=>m.textContent).filter(t=>/Footprint|Enclosure/.test(t)).join(' || ')));
console.log(JSON.stringify(await pg.evaluate(()=>window.__w.slice(-1)[0].pw.ed)),JSON.stringify(await pg.evaluate(()=>window.__w.slice(-1)[0].pw.encl)));
// remove handling: add third enclosure then remove
await pg.getByText('Add another enclosure').click();await pg.waitForTimeout(200);
await pg.locator('select:has(option:text-is("Select enclosure type…"))').nth(2).selectOption('Room');await pg.waitForTimeout(300);
await fill('Manufacturer',2,'RoomCo');
console.log(JSON.stringify(await pg.evaluate(()=>window.__w.slice(-1)[0].pw.ed)));
console.log('rm count',await pg.locator('.row:has(span:text-is("Enclosure 3")) button').count());await pg.locator('.row:has(span:text-is("Enclosure 3")) button').first().click();await pg.locator('.row:has(span:text-is("Enclosure 3")) button').first().click();await pg.waitForTimeout(400);console.log('after remove',JSON.stringify(await pg.evaluate(()=>window.__w.slice(-1)[0].pw.ed)),JSON.stringify(await pg.evaluate(()=>window.__w.slice(-1)[0].pw.encl)));
// summary text
console.log(await pg.evaluate(()=>pwText(sites['QA-OLD-1'].pw).slice(-2).join(' / ')));
console.log(await pg.evaluate(()=>powerRows([sites['QA-OLD-1']])[1].filter(x=>/Shelter/.test(String(x)))));
await pg.screenshot({path:'/tmp/encl.png'});
console.log('errs',errs);await b.close()})();
