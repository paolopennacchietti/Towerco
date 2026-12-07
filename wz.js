const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const pg=await b.newPage();const errs=[];pg.on('pageerror',e=>errs.push(e.message));
await pg.addInitScript(()=>{window.__set=[];
 window.claude={use:async n=>n==='db'?{collection:()=>({onSnapshot:ok=>setTimeout(()=>ok({size:0,docs:[]}),10)}),doc:p=>({id:p,onSnapshot:ok=>setTimeout(()=>ok({exists:false,data:()=>({})}),10),update:async()=>{},set:async d=>{window.__set.push([p,d])}})}:n==='user'?{can:async()=>true}:null}});
await pg.goto('file:///home/claude/register_tt.html');await pg.waitForTimeout(600);
await pg.click('#addSite');
const ans={'Site ID':'QA-KHR-00002','site name':'Al Khor Corniche','OpCo':'','municipality':'Al Khor','region is the site':'Region 1','Which zone':'Khor','Build-to-Suit':'BTS','structure type':'RTT - Rooftop Tower','Structure detail':'','Structure height':'24','Building height':'18','Loading':'Medium','landlord':'Government','landlord2':'Private','order route':'SR','Acceptance':'A1','Order start':'2026-12-01','Target Completion':'2027-03-01','Latitude':'25.68','Longitude':'51.5','on-grid':'On-grid','connected to the grid':'Directly with Kahramaa','contract number':'K-12345','connection date':'2025-06-01','Contracted power':'100','power unit':'kVA','genset on site':'Yes','owned or rented':'Owned','Genset manufacturer':'Pramac','Genset model':'P40','Genset rating':'40','CDC site':'Yes','bank 1: manufacturer':'Huawei','Is there a second battery':'Yes','bank 2: manufacturer':'Shoto','bank 2: model':'M2','bank 2: technology':'VRLA','bank 2: number':'2','bank 2: rating':'50','bank 2: installation':'2025-05-01','bank 1: installation':'2025-01-01','bank 1: model':'ESM-48100','bank 1: technology':'Lithium','bank 1: number':'4','bank 1: rating':'100','Rectifier system 1: manufacturer':'Eltek','Rectifier system 1: model':'Flatpack2','Rectifier system 1: max':'12','Rectifier system 1: rating unit':'kW','Rectifier system 1: number':'4','second rectifier':'No','Remote Monitoring':'Yes','RMS manufacturer':'Huawei','RMS model':'SMU02','enclosure type':'Shelter','Second equipment':'','energy service':'No','Strategic Site':'No','Vodafone Qatar on':'Yes','Vodafone Qatar: tenant type':'Cash','Vodafone Qatar: monthly':'1000','MOI on':'No','Kahramaa on':'No'};
let gov=0,log=[];
for(let i=0;i<90;i++){
 const t=await pg.evaluate(()=>{const m=document.querySelector('.modal');return m?m.querySelector('h3').textContent+'||'+m.firstChild.textContent:''});
 if(/Review the new site/.test(t))break;
 const [lab,meta]=t.split('||');log.push(meta.replace('New site · ','')+' :: '+lab);
 let a=null;for(const k of Object.keys(ans)){if(lab.toLowerCase().includes(k.toLowerCase())){a=ans[k];if(k==='landlord'){a=gov++?'Private':'Government'}break}}
 if(/landlord/i.test(lab)&&!/Government|Private/.test(String(a)))a='Private';
 const el=await pg.$('.modal select, .modal input');
 if(a===null){log.push('   (no answer mapped)');}
 else{const tag=await el.evaluate(e=>e.tagName);if(tag==='SELECT'){await el.selectOption(a||'').catch(async()=>{log.push('   !! option '+a+' missing')})}else await el.fill(a)}
 await pg.keyboard.press('Enter');await pg.waitForTimeout(40);
 const toast=await pg.evaluate(()=>{const t=document.getElementById('toast');return t?t.textContent:''});
 if(/Government landlord/.test(toast)){log.push('   toast: '+toast);}
}
console.log(log.length,'questions asked');console.log(log.join('\n'));
await pg.evaluate(()=>[...document.querySelectorAll('.modal button')].find(b=>b.textContent==='Create site').click());await pg.waitForTimeout(300);
console.log(JSON.stringify(await pg.evaluate(()=>window.__set),null,0).slice(0,1800));
console.log('errors',errs);await b.close()})();
