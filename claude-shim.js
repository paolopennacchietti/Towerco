// Local stand-in for the claude.ai artifact runtime (window.claude.use).
// db is backed by localStorage; downloads trigger a normal browser download.
(function(){
  const KEY='smr-dev-db-v1';
  const load=()=>{try{return JSON.parse(localStorage.getItem(KEY)||'{}')}catch(e){return {}}};
  const save=s=>localStorage.setItem(KEY,JSON.stringify(s));
  const subs=[];
  const notify=()=>subs.slice().forEach(f=>f());
  const merge=(a,b)=>{const o=Object.assign({},a);for(const k in b){const v=b[k];
    o[k]=(v&&typeof v==='object'&&!Array.isArray(v)&&o[k]&&typeof o[k]==='object'&&!Array.isArray(o[k]))?merge(o[k],v):v}return o};
  const freeze=o=>{if(o&&typeof o==='object'&&!Object.isFrozen(o)){Object.freeze(o);Object.values(o).forEach(freeze)}return o};
  const snapDoc=(id,data)=>({id,exists:true,data:()=>freeze(JSON.parse(JSON.stringify(data)))});
  const docRef=(col,id)=>({
    id,
    async get(){const d=(load()[col]||{})[id];return d?snapDoc(id,d):{id,exists:false,data:()=>undefined}},
    async set(v){const s=load();(s[col]=s[col]||{})[id]=JSON.parse(JSON.stringify(v));save(s);notify()},
    async update(v){const s=load();const c=(s[col]=s[col]||{});c[id]=merge(c[id]||{},JSON.parse(JSON.stringify(v)));save(s);notify()},
    async delete(){const s=load();if(s[col])delete s[col][id];save(s);notify()},
    onSnapshot(cb){const f=()=>{const d=(load()[col]||{})[id];cb(d?snapDoc(id,d):{id,exists:false,data:()=>undefined})};subs.push(f);setTimeout(f,0);return()=>{const i=subs.indexOf(f);if(i>=0)subs.splice(i,1)}}
  });
  const colRef=col=>({
    doc:id=>docRef(col,id),
    async get(){const c=load()[col]||{};return{docs:Object.keys(c).map(i=>snapDoc(i,c[i]))}},
    onSnapshot(cb){const f=()=>{const c=load()[col]||{};cb({docs:Object.keys(c).map(i=>snapDoc(i,c[i]))})};subs.push(f);setTimeout(f,0);return()=>{const i=subs.indexOf(f);if(i>=0)subs.splice(i,1)}}
  });
  const db={collection:colRef,doc:p=>{const [c,i]=p.split('/');return docRef(c,i)}};
  const downloads={async save({filename,data}){
    const blob=data instanceof Blob?data:new Blob([data]);const a=document.createElement('a');
    a.href=URL.createObjectURL(blob);a.download=filename;document.body.appendChild(a);a.click();a.remove();}};
  const user={can:()=>true,id:async()=>'local-dev'};
  const caps={db,downloads,user};
  window.claude={use:async n=>caps[n]||null};
  // dev helpers: __smrDb.export() / __smrDb.import(obj) / __smrDb.clear()
  window.__smrDb={export:()=>load(),import:o=>{save(o);notify()},clear:()=>{localStorage.removeItem(KEY);notify()}};
})();
