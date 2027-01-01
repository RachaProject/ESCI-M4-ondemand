const fs=require('fs'),vm=require('vm'),crypto=require('crypto'),http=require('http'),path=require('path');
function Sheet(){this.v=[];}
Sheet.prototype={appendRow(r){this.v.push(r)},getLastRow(){return this.v.length},getLastColumn(){return Math.max(0,...this.v.map(r=>r.length))},getDataRange(){const s=this;return{getValues:()=>{const w=s.getLastColumn();return s.v.map(r=>{const x=r.slice();while(x.length<w)x.push('');return x})}}},
 getRange(r,c,n,m){const s=this;if(typeof r==='string')return{setNumberFormat(){}};return{setValues(a){for(let i=0;i<a.length;i++){const row=s.v[r-1+i]||(s.v[r-1+i]=[]);a[i].forEach((v,k)=>row[c-1+k]=v)}},setFontWeight(){},setNumberFormat(){}}},deleteRow(i){this.v.splice(i-1,1)},clearContents(){this.v=[]},setFrozenRows(){},setFrozenColumns(){},hideSheet(){}};
const sheets={};const ss={getUrl:()=>'https://docs.google.com/spreadsheets/d/x',getSheetByName:n=>sheets[n]||null,insertSheet:n=>(sheets[n]=new Sheet())};const props={};
const files={},dirs={};let nid=0;const dir=(path)=>({getFoldersByName:n=>{const k=path+'/'+n;let u=!dirs[k];return{hasNext:()=>!u,next:()=>dir(k)}},createFolder:n=>{dirs[path+'/'+n]=1;return dir(path+'/'+n)},createFile:b=>{if(props.NODRIVE)throw new Error('no permission');const id='f'+(++nid);files[id]={path,b};return{getId:()=>id}}});
const ctx={DriveApp:{...dir(''),getFileById:id=>({getBlob:()=>files[id].b})},SpreadsheetApp:{getActiveSpreadsheet:()=>ss},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}}),getDocumentLock:()=>({waitLock(){},releaseLock(){}})},Session:{getScriptTimeZone:()=>'Asia/Bangkok'},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>props[k]=v})},
 ContentService:{MimeType:{JSON:1},createTextOutput:(t)=>({t,setMimeType(){return this}})},
 Utilities:{base64Decode:s=>[...Buffer.from(s,'base64')].map(b=>b>127?b-256:b),base64Encode:a=>Buffer.from(a.map(b=>b&255)).toString('base64'),newBlob:(b,t,n)=>({name:n,getBytes:()=>b,getContentType:()=>t}),formatDate:(d,tz,f)=>{const t=new Date(+d+7*36e5),z=n=>String(n).padStart(2,'0');return f.replace(/yyyy|MM|dd|HH|mm|M|d/g,k=>({yyyy:t.getUTCFullYear(),MM:z(t.getUTCMonth()+1),dd:z(t.getUTCDate()),HH:z(t.getUTCHours()),mm:z(t.getUTCMinutes()),M:t.getUTCMonth()+1,d:t.getUTCDate()})[k])},getUuid:()=>crypto.randomUUID(),DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s).digest()].map(b=>b>127?b-256:b)},console};
if(process.env.CR)ctx.Classroom=require(process.env.CR);vm.createContext(ctx);const gs=(f)=>fs.readFileSync(path.join(__dirname,'..','apps-script',f),'utf8');vm.runInContext(gs('Code.gs')+'\n'+gs('Exam.gs')+'\n'+gs('Score.gs')+'\n'+gs('ClassroomPull.gs')+'\n'+gs('Physics.gs')+'\n'+gs('PhysicsBank.gs')+';this.doPost=doPost;this.sheets=null',ctx);
let down=false;   // GET /net?down=1 cuts the API (to test a lost connection), /shift?ms=n moves every exam start back in time
const D=path.join(__dirname,'..');
http.createServer((q,r)=>{ if(q.url.startsWith('/net')){down=q.url.includes('down=1');r.end(String(down));return;}
 if(q.url.startsWith('/shift')){const m=+q.url.split('ms=')[1];(sheets['ข้อสอบรายคน']?sheets['ข้อสอบรายคน'].v.slice(1):[]).forEach(x=>x[1]-=m);(sheets['ฟิสิกส์รายคน']?sheets['ฟิสิกส์รายคน'].v.slice(1):[]).forEach(x=>{x[2]-=m});r.end('ok');return;}
 if(q.url.startsWith('/set?')){const u=new URL('http://x'+q.url).searchParams,sh=sheets[u.get('tab')];JSON.parse(u.get('cells')).forEach(([r,c,v])=>{(sh.v[r-1]||(sh.v[r-1]=[]))[c-1]=v});r.end('ok');return;}
 if(q.url.startsWith('/prop?')){for(const [k,v] of new URL('http://x'+q.url).searchParams)props[k]=v;r.end('ok');return;}
 if(q.url.startsWith('/tab?')){r.setHeader('Content-Type','application/json; charset=utf-8');r.end(JSON.stringify((sheets[new URL('http://x'+q.url).searchParams.get('tab')]||{v:[]}).v));return;}
 if(q.url==='/files'){r.setHeader('Content-Type','application/json; charset=utf-8');r.end(JSON.stringify(Object.values(files).map(f=>[f.path,f.b.name,f.b.getBytes().length])));return;}
 if(q.url==='/exam'){r.setHeader('Content-Type','application/json; charset=utf-8');r.end(JSON.stringify({tab:(sheets['สอบกลางภาค']||{v:[]}).v,hid:(sheets['ข้อสอบรายคน']||{v:[]}).v}));return;}
 if(q.method==='POST'){ if(down){q.resume();r.writeHead(503);r.end();return;}let b='';q.on('data',d=>b+=d);q.on('end',()=>{const o=ctx.doPost({postData:{contents:b}});r.writeHead(200,{'Content-Type':'application/json','Access-Control-Allow-Origin':'*'});r.end(o.t)});return;}
 if(q.url==='/dump'){r.end(JSON.stringify(sheets['ผลการเรียน']?sheets['ผลการเรียน'].v:[]));return;}
 let p=decodeURIComponent(q.url.split('?')[0]); if(p==='/')p='/index.html'; const f=path.join(D,p);
 if(p==='/config.js'){r.writeHead(200,{'Content-Type':'text/javascript'});r.end(fs.readFileSync(f,'utf8').replace(/api: '[^']*'/,"api: 'http://localhost:"+(process.env.PORT||8765)+"/api'"));return;}
 fs.readFile(f,(e,d)=>{if(e){r.writeHead(404);r.end();return;} r.writeHead(200,{'Content-Type':p.endsWith('.html')?'text/html; charset=utf-8':p.endsWith('.js')?'text/javascript':'video/mp4'});r.end(d);});
}).listen(+process.env.PORT||8765,()=>console.log('up'));
