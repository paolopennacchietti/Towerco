// node dev/serve.js  ->  http://localhost:8080  (no dependencies)
const http=require('http'),fs=require('fs'),path=require('path');
const root=path.join(__dirname,'..');
http.createServer((req,res)=>{
  const u=req.url.split('?')[0];
  if(u==='/dev/claude-shim.js'){res.setHeader('content-type','text/javascript');return res.end(fs.readFileSync(path.join(__dirname,'claude-shim.js')));}
  let html=fs.readFileSync(path.join(root,'src','index.html'),'utf8');
  html=html.replace('<body>','<body><script src="/dev/claude-shim.js"></script>');
  res.setHeader('content-type','text/html');res.end(html);
}).listen(8080,()=>console.log('http://localhost:8080'));
