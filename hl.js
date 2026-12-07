const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const pg=await b.newPage();const errs=[];pg.on('pageerror',e=>errs.push(e.message));
await pg.addInitScript(()=>{window.__w=[];const old={id:'QA-OLD-1',name:'Old',category:'BTS',stype:'GBT - Monopole',structure:'GBT',height:30,landlord:'Private',route:'SR',acc:'A1',tenant:'Ooredoo',hlease:'Acquired',zone:'Khor',ms:{M15:{p:'2026-05-01'}},start:'2026-01-01',tcd:'2027-01-01',outcome:'W1'};
const fz=v=>{if(v&&typeof v==='object'){Object.values(v).forEach(fz);Object.freeze(v)}return v};
window.claude={use:async n=>{if(n==='db')return{collection:()=>({onSnapshot:ok=>setTimeout(()=>ok({size:1,docs:[{id:'QA-OLD-1',data:()=>fz(JSON.parse(JSON.stringify(old)))}]}),10)}),doc:p=>({id:p,onSnapshot:()=>{},update:async d=>{window.__w.push(['update',p,d])},set:async d=>{window.__w.push(['set',p,d])}})};if(n==='user')return{can:async()=>true,id:async()=>'u'};if(n==='downloads')return{save:async o=>{window.__dl=o}};return null}}});
await pg.goto('file:///home/claude/register_clean.html');await pg.waitForTimeout(800);
// open the site, details tab
await pg.evaluate(()=>{activeId='QA-OLD-1';view='site';activePhase='Site Details';renderAll()});
const t=await pg.evaluate(()=>document.querySelector('.card').innerText);console.log(t.replace(/\n+/g,' | ').slice(0,700));
const inp=async(lab,val)=>{const el=pg.locator('div:has(> label.f:text-is("'+lab+'")) > input').first();await el.fill(val);await el.dispatchEvent('change');await pg.waitForTimeout(150)};
await inp('Head Lessor','Al Mana Land');await inp('Annual rent (QAR)','120000');await inp('Lease start','2026-01-01');await inp('Lease end','2025-01-01');
console.log('toast',await pg.evaluate(()=>document.getElementById('toast').textContent));
await inp('Lease end','2036-12-31');await inp('Annual escalation (%)','250');console.log('toast',await pg.evaluate(()=>document.getElementById('toast').textContent));await inp('Annual escalation (%)','2.5');
await pg.locator('div:has(> label.f:text-is("Payment frequency")) > select').selectOption('Quarterly');await pg.waitForTimeout(150);
console.log(JSON.stringify(await pg.evaluate(()=>window.__w)));
// import
await pg.click('#portBtn').catch(()=>{});await pg.evaluate(()=>{view='portfolio';renderAll()});await pg.click('#impBtn');await pg.setInputFiles('.ov input[type=file]','/tmp/t_hl.xlsx');await pg.waitForTimeout(2500);
console.log((await pg.evaluate(()=>document.querySelector('.modal').innerText)).slice(0,900));
await b.close();console.log('errs',errs)})();
