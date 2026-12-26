import {execFileSync} from 'node:child_process';
import {writeFileSync,mkdirSync,mkdtempSync,readFileSync,rmSync,cpSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {randomUUID,createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import assert from 'node:assert/strict';

// Pin historical sources so release PRs never test the new manifest as its own predecessor.
const baseline={
  'outlook-calendar':'e308de0fdfd6bcaaf641e5cdc62c82f7c2760ab9',
  'sharepoint':'54862bf0251f1bc5dd7ccfcff763885a47a5a26e',
  'microsoft-todo':'ee67289c4687eb72dc0746db2df353e2473920d7',
  'org-explorer':'ee67289c4687eb72dc0746db2df353e2473920d7',
  'word':'ee67289c4687eb72dc0746db2df353e2473920d7',
};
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
const ledger={[createHash('sha256').update('synthetic-idempotency-key').digest('hex')]:{fingerprint:'previous',status:'prepared'}};
const identity={tenant:randomUUID(),oid:randomUUID()};
const account={id:identity.tenant+':'+identity.oid,label:'Synthetic'};
const graph='https://graph.microsoft.com', issuer='https://login.microsoftonline.com';
const config={clientId:'synthetic-client',clientSecret:'synthetic-secret',tenant:'organizations'};
const bundle={format:'microsoft/web-session/v1',identity,origin:'https://teams.microsoft.com',clientId:'5e3ce6c0-2b1f-4285-8d4b-75ee78787346',
  refreshToken:'synthetic-refresh',accessToken:'synthetic-access',expiresAt:Date.now()+3600000,generation:randomUUID(),
  scope:'User.Read User.ReadBasic.All Files.ReadWrite.All Sites.Read.All Mail.Read Calendars.Read Tasks.Read'};
const chatToken='e30.'+Buffer.from(JSON.stringify({skypeid:'orgid:'+identity.oid,tid:identity.tenant})).toString('base64url')+'.fixture';
const exchange='https://teams.microsoft.com/api/authsvc/v1.0/authz';
const directory='https://teams.microsoft.com/api/csa/api/v1/teams/users/me?isPrefetch=false&enableMembershipSummary=true';
const renew=issuer+'/'+identity.tenant+'/oauth2/v2.0/token';
const fixture=globalThis.fetch=async (url,options)=>{
  if(String(url)===exchange) return Response.json({tokens:{skypeToken:chatToken,expiresIn:3600},region:'emea'});
  if(String(url)===directory) return Response.json({chats:[],teams:[]});
  if(String(url)===renew) return Response.json({access_token:'synthetic-'+new URL(options.body.get('scope').split(' ')[0]).hostname,
    refresh_token:'synthetic-next',token_type:'Bearer',expires_in:3600,scope:options.body.get('scope')});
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
  for(const id of ['microsoft-authentication','microsoft','outlook-mail','outlook-calendar','microsoft-todo','excel','onedrive','sharepoint','word','powerpoint','org-explorer','teams-web']) {
    const teams=id==='teams-web';
    const path='plugins/'+(teams?'teams':id);
    const source={type:'github',repo,path,commit:to};
    const dir=join(root,'plugins',id);
    cpSync(path,dir,{recursive:true});
    const manifest=JSON.parse(readFileSync(join(dir,'plugin.json')));
    const from=baseline[id]??'ebb22cccb74a3a66f139df3a236363b2c38b9ae1';
    execFileSync('tar',['-xf','-','-C',oldRoot],{input:execFileSync('git',['archive',from,path],{maxBuffer:10*1024*1024})});
    const before=JSON.parse(readFileSync(join(oldRoot,path,'plugin.json')));
    const setup=(await import(pathToFileURL(join(oldRoot,path,teams?'index.js':'index.ts')).href)).default;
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
    } else for(const previous of legacy.services) for(const method of mapper||teams?['authentication-source']:['authentication-source','oauth','device']) {
      const values=id==='microsoft'?{scopes:'Files.Read'}:{access:'read'};
      if(method==='authentication-source') values.authenticationSource='source';
      const flow=await startConnect(user,{service:previous.id,method,name:previous.id+'-'+method,config:values});
      const view=flow.status==='redirect'?await completeRedirect(flow.flowId,{code:'sample'},user):
        flow.status==='device'?(await pollDevice(flow.flowId,user)).connection:flow.connection;
      rows.push(get(view.id));
      if(teams) {
        const profile=decrypt(get(view.id).credentials_enc).profile;
        const folder=join(root,'plugin-data',id,'profiles',profile);
        mkdirSync(folder,{recursive:true});
        writeFileSync(join(folder,'send-ledger.json'),JSON.stringify(ledger));
      }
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
    assert.equal(live.authMethods.length,mapper||teams?1:3);
    const conn={serviceId:live.id,methodId:live.authMethods[0].id,config:{authenticationSource:'source',backend:'graph'}};
    assert.ok(connectionBindings.get(live)(conn));
    assert.equal(live.authMethods[0].credentialConsumer.format,instances.get('microsoft-authentication').services[0].authMethods[0].credentialProvider.format);
    if(['microsoft','onedrive','outlook-calendar','word','powerpoint','teams-web'].includes(id)) {
      assert.equal(live.outputPreviews.length,1);
      assert.deepEqual(live.outputPreviews[0].authMethods,live.authMethods.map(m=>m.id));
    }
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
      if(id==='teams-web') {
        pin.webApi.owner={...sibling(id),from};
        pin.webApi.application=false;
        pin.webApi.profile={directory:'profiles',profile:'profile',envelope:'microsoft',file:'send-ledger.json'};
      }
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
      if(id==='teams-web') {
        const pkg=isolatedPackage(join(root,'plugins',id),manifest,{type:'github',repo,path,to,commit:to});
        const {storageFor}=await load('plugins/sandbox/storage');
        const storage=storageFor(root,pkg.identity,user.id,row.id);
        const snapshot=storage({type:'storage',op:'get',area:'persistent',key:'snapshot/0'});
        assert.deepEqual(JSON.parse(Buffer.from(snapshot,'base64')),ledger);
        const controller=new AbortController();
        const calls=[];
        const send=async(_g,url,_signal,method,body,_cookies,_values,_stream,_upload,_check,headers)=>{
          calls.push(url);
          if(url===exchange) assert.equal(headers.authorization,'Bearer synthetic-api.spaces.skype.com');
          if(url===directory) assert.equal(headers.authorization,'Bearer synthetic-chatsvcagg.teams.microsoft.com');
          if(url.startsWith('https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations?')) {
            assert.equal(headers.authentication,'skypetoken='+chatToken);
            return Response.json({conversations:[]});
          }
          return fixture(url,{method,headers,body});
        };
        const target=await webApiService(id,'Teams',pkg,controller.signal,{},undefined,send);
        const live=target.service.authMethods[0];
        const invoke=async(path,method='GET',body)=>{
          const req={method,url:new URL('https://isolated.invalid'+path),headers:new Headers()};
          const rotation=await live.authorize(req,conn,{});
          if(rotation?.credentials) conn.credentials=rotation.credentials;
          return target.dispatch(req.url,req.method,controller.signal,{headers:req.headers,connection:conn.id,user:user.id,values:conn.config,body});
        };
        await assert.rejects(invoke('/chats/test/messages','POST'));
        assert.equal(calls.length,0);
        const result=await invoke('/chats/discovery?limit=1');
        assert.equal(result.status,200,await result.clone().text());
        assert.deepEqual((await result.json()).items,[]);
        const channels=await invoke('/channels');
        assert.equal(channels.status,200,await channels.clone().text());
        assert.ok(calls.includes(directory));
        const first='messaging.conversations.list';
        assert.ok(service.contracts.available(conn).includes(first));
        assert.ok(!service.contracts.available(conn).includes('messaging.messages.send'));
        const page=await service.contracts.operations[first].invoke({},{
          connection:conn,signal:controller.signal,checkAccess:async()=>{},
          request:({url,method})=>invoke(url.slice('https://isolated.invalid'.length),method)});
        assert.deepEqual(page.items,[]);
        const status=await invoke('/status');
        assert.equal((await status.json()).authMode,'microsoft');
        conn.config.access='write';
        const start=calls.length;
        const replay=await invoke('/chats/synthetic/messages','POST',JSON.stringify({text:'example',idempotencyKey:'synthetic-idempotency-key'}));
        assert.equal((await replay.json()).error.code,'idempotency_conflict');
        assert.deepEqual(calls.slice(start),[exchange]);
        controller.abort();
        count++;
        continue;
      }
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
