const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const pg=await b.newPage();const errs=[];pg.on('pageerror',e=>errs.push(e.message));
await pg.addInitScript(()=>{window.__u=[];const old={id:'S1',name:'Old',category:'BTS',stype:'GBT - Monopole',structure:'GBT',height:35,landlord:'Private',route:'SR',acc:'A1',ms:{},pw:{grid:'On-grid',btech:'VRLA',bblk:8,bblkah:100,bah:800}};
 window.claude={use:async n=>n==='db'?{collection:()=>({onSnapshot:ok=>setTimeout(()=>ok({size:1,docs:[{id:'S1',data:()=>old}]}),10)}),doc:p=>({onSnapshot:()=>{},update:async d=>{window.__u.push(d)},set:async()=>{}})}:n==='user'?{can:async()=>true}:null}});
await pg.goto('file:///home/claude/register_tt.html');await pg.waitForTimeout(700);
console.log(await pg.evaluate(()=>[battAh('VRLA',8,100),battAh('Lithium',8,100),battF('VRLA',8,100),pwText(sites.S1.pw).filter(x=>/Battery/.test(x))]));
await pg.evaluate(()=>{activeId='S1';view='site';activePhase='Power System';renderAll()});
const t=await pg.evaluate(()=>[...document.querySelectorAll('div')].filter(d=>/Ah$/.test(d.textContent)&&d.children.length===0).map(d=>d.textContent));console.log(t);
// switch to lithium
await pg.selectOption('select:has(option[value=Lithium])','Lithium');await pg.waitForTimeout(300);console.log(JSON.stringify(await pg.evaluate(()=>window.__u.map(u=>[u.pw.btech,u.pw.bah]))));console.log(errs);await b.close()})();
