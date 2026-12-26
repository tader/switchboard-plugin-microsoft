import assert from 'node:assert/strict';
import {tmpdir} from 'node:os';
import {mkdtempSync,rmSync,readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {randomBytes} from 'node:crypto';
const core=resolve(process.env.SWITCHBOARD_CORE);
const root=mkdtempSync(join(tmpdir(),'office-content-'));
process.env.SWITCHBOARD_DATA_DIR=root;
const db=await import(pathToFileURL(join(core,'server/db.ts')).href);
db.initDb();
process.on('exit',()=>{db.db.close();rmSync(root,{recursive:true,force:true});});
const load=name=>import(pathToFileURL(join(core,'server/plugins/sandbox',name+'.ts')).href);
const {webPolicy}=await load('web-api-policy');
const {isolatedPackage}=await load('approval');
const {directDownload,mappedTransfer}=await load('transfer');
function pkg(id) {
  const path='plugins/'+id;
  return isolatedPackage(path,JSON.parse(readFileSync(path+'/plugin.json')),{type:'github',repo:'tader/switchboard-plugin-microsoft',path,commit:'a'.repeat(40)});
}
const {code:source,bundle}=pkg('microsoft');
const graph='https://graph.microsoft.com/v1.0',link='https://example.sharepoint.com/content?signed=test';
const value='Bearer synthetic-access';
const signal=new AbortController().signal;
const local=path=>new URL('https://isolated.invalid'+path);
const mock={id:'item',parentReference:{driveId:'drive'},eTag:'"version-1"'};
let bytes=randomBytes(150000),name;
async function send(_grants,url,signal,method,_body,_cookies,_values,_stream,upload,_check,headers) {
  signal.throwIfAborted();
  if (url===link) {
    assert.equal(headers.authorization,undefined);
    return new Response(bytes);
  }
  assert.equal(headers.authorization,value);
  assert.ok(url.startsWith(graph+'/'));
  const path=new URL(url).pathname.slice('/v1.0'.length);
  if(path==='/me/drive') return Response.json({id:'drive'});
  if(path==='/me') return Response.json({id:'user',displayName:'Test'});
  if(method==='PUT') {
    assert.equal(headers['if-match'],path.endsWith(':/content')?'"switchboard-create-only"':mock.eTag);
    bytes=Buffer.from(await new Response(upload.stream).arrayBuffer());
    assert.equal(bytes.length,upload.length);
    return Response.json({...mock,size:bytes.length,name});
  }
  if(path==='/drives/drive/items/item/content') return Response.redirect(link);
  assert.equal(path,'/drives/drive/items/item');
  return Response.json({...mock,size:bytes.length,name});
}
const file=await directDownload(webPolicy(pkg('sharepoint')),local('/files/drive/item/content'),'GET',
  {access:'read',authenticationSource:'source'},value,signal,send);
assert.deepEqual(Buffer.from(await file.arrayBuffer()),bytes);
for(const id of ['word','powerpoint','org-explorer']) {
  const policy=webPolicy(pkg(id));
  const invoke=(path,body,access='read')=>mappedTransfer(policy,{source,bundle},local(path),body?'POST':'GET',
    {access},body?JSON.stringify(body):undefined,value,signal,send);
  if(id==='org-explorer') {
    const result=await invoke('/people/me');
    assert.equal(result.status,200);
    assert.match(JSON.stringify(await result.json()),/Test/);
    continue;
  }
  name=id==='word'?'Test.docx':'Test.pptx';
  const base=id==='word'?'/documents':'/presentations';
  const path=base+'/drive/item';
  const body={name,parent:'root',drive:'drive',content:id==='word'?{paragraphs:['Test']}:{slides:[{title:'Test'}]}};
  await assert.rejects(invoke(base,body));
  const created=await invoke(base,body,'full');
  assert.equal(created.status,200,await created.clone().text());
  const read=await invoke(path);
  assert.equal(read.status,200,await read.clone().text());
  assert.match(JSON.stringify(await read.json()),/Test/);
  const conflict=await invoke(path+'/edits',{version:'wrong'},'full');
  assert.equal(conflict.status,412);
  assert.equal((await invoke(base+'/other/item')).status,403);
}
console.log('Verified isolated document creation, downloads, permissions, versions and directory');
