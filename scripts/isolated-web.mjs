import {execFileSync} from 'node:child_process';
import {mkdirSync,mkdtempSync,readFileSync,rmSync,cpSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {randomUUID} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import assert from 'node:assert/strict';

const core=resolve(process.env.SWITCHBOARD_CORE);
const load=name=>import(pathToFileURL(join(core,'server',name+'.ts')).href);
const root=mkdtempSync(join(tmpdir(),'web-api-test-'));
process.env.SWITCHBOARD_DATA_DIR=root;
const db=await load('db');
const {run,one,initDb}=db;
const {initKey,encrypt,decrypt}=await load('crypto');
const {connectionStamp,protectSettings}=await load('plugins/upgrade-settings');
const {approve,saveDecision,isolatedPackage}=await load('plugins/sandbox/approval');
const {isolatedInstance}=await load('plugins/sandbox/instance');
const {validateManifest,plugins}=await load('plugins/manager');
const {inspectHost}=await load('plugins/migrate-host');
const {webApiService}=await load('plugins/sandbox/web-api');
const {connectionBindings}=await load('plugins/sandbox/local');
const {createUser}=await load('users');
const {startConnect,completeRedirect,pollDevice,loadConnection}=await load('connections');
const oauth=await import(pathToFileURL(join(core,'plugins/oauth2/index.ts')).href);
const instances=new Map(),old=new Map(),packages=new Map();
const original=globalThis.fetch;
const identity={tenant:randomUUID(),oid:randomUUID()};
const account={id:identity.tenant+':'+identity.oid,label:'Synthetic'};
const graph='https://graph.microsoft.com', issuer='https://login.microsoftonline.com';
const config={clientId:'synthetic-client',clientSecret:'synthetic-secret',tenant:'organizations'};
const bundle={format:'microsoft/web-session/v1',identity,origin:'https://teams.microsoft.com',clientId:'5e3ce6c0-2b1f-4285-8d4b-75ee78787346',
  refreshToken:'synthetic-refresh',accessToken:'synthetic-access',expiresAt:Date.now()+3600000,generation:randomUUID(),
  scope:'User.Read User.ReadBasic.All Files.ReadWrite.All Sites.Read.All Mail.Read Calendars.Read Tasks.Read'};
globalThis.fetch=async (url,options)=>{
  if(String(url).startsWith(graph+'/v1.0/me?')) return Response.json({id:identity.oid,displayName:'Synthetic'});
  assert.ok(String(url).startsWith(issuer+'/organizations/oauth2/v2.0/'));
  if(String(url).endsWith('/devicecode')) return Response.json({verification_uri:'https://microsoft.com/devicelogin',
    user_code:'sample',device_code:'fixture',expires_in:900,interval:1});
  assert.equal(String(url),issuer+'/organizations/oauth2/v2.0/token');
  assert.equal(options.body.get('client_id'),config.clientId);
  return Response.json({access_token:'synthetic-access',refresh_token:'synthetic-refresh',token_type:'Bearer',expires_in:3600,scope:bundle.scope});
};
const get=id=>one('SELECT * FROM connections WHERE id=?',id);
const getShared=id=>one('SELECT * FROM credentials WHERE id=?',id);
try {
  initKey();initDb();
  const user=createUser('sample','admin');
  const oldRoot=join(root,'previous');mkdirSync(oldRoot);
  const repo='tader/switchboard-plugin-microsoft',to='b'.repeat(40);
  for(const id of ['microsoft-authentication','microsoft','outlook-mail','outlook-calendar','microsoft-todo','excel','onedrive','sharepoint','word','powerpoint','org-explorer']) {
    const path='plugins/'+id;
    const source={type:'github',repo,path,commit:to};
    const dir=join(root,'plugins',id);
    cpSync(path,dir,{recursive:true});
    const manifest=JSON.parse(readFileSync(join(dir,'plugin.json')));
    const from=execFileSync('git',['rev-parse',id+'-v'+manifest.version+'^{}'],{encoding:'utf8'}).trim();
    execFileSync('tar',['-xf','-','-C',oldRoot],{input:execFileSync('git',['archive',from,path],{maxBuffer:10*1024*1024})});
    const before=JSON.parse(readFileSync(join(oldRoot,path,'plugin.json')));
    const setup=(await import(pathToFileURL(join(oldRoot,path,'index.ts')).href)).default;
    const legacy=await setup({dataDir:root,dir:join(oldRoot,path),settings:id==='microsoft'?config:{},capabilities:{deviceBrowser:true},
      credentials:{obtain:async()=>({format:bundle.format,bundle,account})},
      require:name=>name==='oauth2'?oauth:old.get(name).exports});
    old.set(id,legacy);
    const mapper=manifest.permissions.required[0].rules[0].webApi?.mapper;
    for(const previous of legacy.services)
    plugins.services.set(previous.id,{pluginId:id,service:previous});
    const rows=[];
    if(id==='microsoft-authentication') {
      run("INSERT INTO browser_profiles(id,user_id,created_at) VALUES('profile',?,1)",user.id);
      run(`INSERT INTO connections(id,user_id,service_id,method_id,name,account_id,account_label,config_enc,credentials_enc,browser_profile_id,created_at,updated_at)
        VALUES('source',?,?,'browser','source',?,?,?,?,'profile',1,1)`,user.id,id,account.id,account.label,encrypt({}),
          encrypt({profile:randomUUID(),coreProfile:true,bundle}));
      rows.push(get('source'));
    } else for(const previous of legacy.services) for(const method of mapper?['authentication-source']:['authentication-source','oauth','device']) {
      const values=id==='microsoft'?{scopes:'Files.Read'}:{access:'read'};
      if(method==='authentication-source') values.authenticationSource='source';
      const flow=await startConnect(user,{service:previous.id,method,name:previous.id+'-'+method,config:values});
      const view=flow.status==='redirect'?await completeRedirect(flow.flowId,{code:'sample'},user):
        flow.status==='device'?(await pollDevice(flow.flowId,user)).connection:flow.connection;
      rows.push(get(view.id));
    }
    const retired=protectSettings({manifest:before,source:{...source,commit:from}},{manifest,source},
      encrypt(id==='microsoft'?config:{}),rows.map(connectionStamp));
    run('INSERT INTO plugins(id,source,settings_enc) VALUES(?,?,?)',id,JSON.stringify(source),retired);
    validateManifest(manifest);
    const pkg=isolatedPackage(dir,manifest,source);
    saveDecision(id,approve(pkg,'admin',[]));
    packages.set(id,{from,to,repo,id,path,digest:pkg.digest,manifest,rows});
    const instance=await isolatedInstance({id,manifest,source,dir,enabled:true,origin:'installed',services:[],logs:[],status:'active'},
      undefined,name=>instances.get(name),'synthetic-secret','synthetic-client',false,'organizations');
    instances.set(id,instance);
    const live=instance.services[0];
    assert.equal(live.id,id==='microsoft'?'microsoft-graph':id);
    if(id==='microsoft-authentication') continue;
    assert.equal(live.authMethods.length,mapper?1:3);
    const conn={serviceId:live.id,methodId:live.authMethods[0].id,config:{authenticationSource:'source',backend:'graph'}};
    assert.ok(connectionBindings.get(live)(conn));
    assert.equal(live.authMethods[0].credentialConsumer.format,instances.get('microsoft-authentication').services[0].authMethods[0].credentialProvider.format);
    const ref=live.openapi(conn);
    assert.ok(ref?.paths);
    console.log(id,Object.keys(ref.paths).length,'operations paths');
  }
  globalThis.fetch=()=>{throw Error('Unexpected fetch')};
  function sibling(key) {
    const {id,path,to,digest}=packages.get(key);
    return {id,path,to,digest};
  }
  const owner={...sibling('microsoft'),from:packages.get('microsoft').from};
  const source=sibling('microsoft-authentication');
  let count=0;
  for(const [id,{path,from,digest,manifest,rows}] of packages) {
    for(const service of instances.get(id).services)
    plugins.services.set(service.id,{pluginId:id,service});
    for(const row of rows) {
      const service=instances.get(id).services.find(s=>s.id===row.service_id);
      const method=row.method_id;
      const pin={id,repo,path,from,to,permissions:manifest.permissions};
      if(method==='browser') pin.webAccount={method,format:bundle.format,digest,background:false,identity:graph+'/v1.0/me',issuer};
      else pin.webApi={method,digest,service:service.id,backend:'graph',target:graph+'/v1.0',owner,application:true,
        ...(method==='authentication-source'?{provider:source,shared:row.credential_id??undefined}:{})};
      const review=await inspectHost(pin,row.id);
      const shared=row.credential_id?getShared(row.credential_id):undefined;
      assert.doesNotMatch(JSON.stringify(review),/synthetic/);
      if(pin.webApi) for(const change of [{target:'https://other.invalid'},{digest:'f'.repeat(64)},{owner:{...owner,to:'0'.repeat(40)}}])
        await assert.rejects(inspectHost({...pin,webApi:{...pin.webApi,...change}},row.id));
      db.db.exec('BEGIN IMMEDIATE');
      try {await inspectHost(pin,row.id,review.review);db.db.exec('COMMIT');}
      catch(e) {db.db.exec('ROLLBACK');throw e;}
      const current=get(row.id);
      for(const field of ['user_id','account_id','credentials_enc','binding_revision','credential_id','browser_profile_id']) assert.equal(current[field],row[field]);
      if(shared) assert.equal(getShared(row.credential_id).credentials_enc,shared.credentials_enc);
      if(method==='browser') continue;
      const {conn,method:auth}=loadConnection(user.id,row.id);
      assert.equal(conn.credentials.accessToken,'synthetic-access');
      const pathByService={microsoft:'/me/drive',onedrive:'/me/drive',excel:'/me/drive','microsoft-todo':'/me/todo/lists',
        sharepoint:'/sites','outlook-mail':'/me/messages','outlook-calendar':'/me/events'};
      const mapped=service.id==='sharepoint-download'?'/files/drive/item/content':id==='org-explorer'?'/people/me':!pathByService[id]?'/capabilities':null;
      const req={method:'GET',url:new URL(mapped?'https://isolated.invalid'+mapped:graph+'/v1.0'+pathByService[id]),headers:new Headers()};
      await auth.authorize(req,conn,{});
      assert.equal(req.headers.get('authorization'),'Bearer synthetic-access');
      await assert.rejects(async()=>auth.authorize({...req,url:new URL('https://other.invalid/v1.0/me')},conn,{}));
      if(id!=='microsoft'||method==='authentication-source') await assert.rejects(async()=>auth.authorize({...req,method:'DELETE'},conn,{}));
      if(method==='authentication-source' && service.contracts) {
        const operations=service.contracts.available(conn);
        const calendar=id==='outlook-calendar';
        const first=calendar?'calendar.calendars.list':'email.messages.list';
        assert.ok(operations.includes(first));
        assert.ok(!operations.some(n=>n.endsWith('.update')));
        let calls=0;
        const listing=service.contracts.operations[first];
        const ctx={connection:conn,signal:new AbortController().signal,checkAccess:async()=>{},
          async request({url,method,headers}) {
            calls++;
            assert.equal(method,'GET');
            assert.ok(!new Headers(headers).has('authorization'));
            assert.ok(url.startsWith(graph+'/v1.0/me/'));
            const next=graph+'/v1.0/me/'+(calendar?'calendars':'messages')+'?$skip=1';
            return Response.json({value:[],...calls===1?{'@odata.nextLink':next}:{}});
          }};
        const page=await listing.invoke({},ctx);
        assert.equal(page.coverage.complete,false);
        const next=await listing.invoke({cursor:page.nextCursor},ctx);
        assert.equal(next.coverage.complete,true);
        const batch=await service.contracts.collect({},ctx);
        assert.equal(batch.events[0].event.type,'invalidated');
        assert.equal(calls,3);
      }
      count++;
    }
  }
  console.log(count,'Graph upgrades verified offline');
} finally {globalThis.fetch=original;for(const i of old.values()) await i.dispose?.();for(const i of instances.values()) await i.dispose();db.db.close();rmSync(root,{recursive:true,force:true});}
