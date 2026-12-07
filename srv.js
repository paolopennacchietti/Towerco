const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const errs=[];
async function login(u,p){const c=await b.newContext();const pg=await c.newPage();pg.on('pageerror',e=>errs.push(u+': '+e.message));await pg.goto('http://localhost:8099/');await pg.fill('input[name=u]',u);await pg.fill('input[name=p]',p);await pg.click('form button');await pg.waitForFunction(()=>window.sites&&Object.keys(window.sites).length>0,null,{timeout:8000}).catch(()=>{});return pg}
const ana=await login('ana','Passw0rd-2'),vic=await login('vic','Passw0rd-3');
console.log('ana sees',await ana.evaluate(()=>Object.keys(sites)),'vic sees',await vic.evaluate(()=>Object.keys(sites)));
// shared edit + live sync
await ana.evaluate(async()=>{const d=await claude.use('db');await d.doc('sites/QA-KHR-002').update({ms:{m1:{done:true}},bldg:12})});
await vic.waitForTimeout(800);console.log('vic live sees ms/bldg',await vic.evaluate(()=>JSON.stringify([sites['QA-KHR-002'].ms,sites['QA-KHR-002'].bldg,sites['QA-KHR-002'].name])));
// viewer cannot write
console.log('vic write ->',await vic.evaluate(async()=>{try{const d=await claude.use('db');await d.doc('sites/QA-KHR-002').update({bldg:99});return 'WROTE'}catch(e){return e.code+': '+e.message}}));
// run RISA from card as ana
await ana.evaluate(()=>{const c=window.risaCard({...sites['QA-KHR-002'],id:'QA-KHR-002'},false);c.id='testcard';document.body.prepend(c)});
await ana.waitForTimeout(500);
console.log('agent chip:',await ana.evaluate(()=>document.getElementById('testcard').innerText.split('\n').filter(x=>/agent/i.test(x))[0]));
await ana.evaluate(()=>[...document.querySelectorAll('#testcard button')].find(x=>x.textContent==='Run analysis').click());
await ana.waitForFunction(()=>/Pole rating/.test(document.getElementById('testcard').innerText),null,{timeout:30000});
console.log((await ana.evaluate(()=>document.getElementById('testcard').innerText)).replace(/\n+/g,' | ').slice(0,900));
console.log('vic sees result too:',await vic.evaluate(()=>JSON.stringify(sites['QA-KHR-002'].risa&&sites['QA-KHR-002'].risa.sum&&sites['QA-KHR-002'].risa.sum.rows)));
const link=await ana.evaluate(()=>document.querySelector('#testcard a[href^="/_blob"]').href);
const r=await ana.evaluate(async u=>{const x=await fetch(u);return x.status+' '+x.headers.get('content-disposition')},link);console.log('download',r);
// viewer card read-only
await vic.evaluate(()=>{const c=window.risaCard({...sites['QA-KHR-002'],id:'QA-KHR-002'},false);c.id='vc';document.body.prepend(c)});await vic.waitForTimeout(400);
console.log('viewer run disabled:',await vic.evaluate(()=>[...document.querySelectorAll('#vc button')].find(x=>x.textContent==='Run analysis').disabled));
console.log('errors',errs);await b.close()})();
