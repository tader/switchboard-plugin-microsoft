// Exercise a previously released sign-in, offline transition and renewal with synthetic responses.
import {execFileSync} from 'node:child_process';
import {mkdtempSync,readFileSync,rmSync,mkdirSync,writeFileSync,cpSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {randomUUID} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import assert from 'node:assert/strict';

const core=resolve(process.env.SWITCHBOARD_CORE);
const load=name=>import(pathToFileURL(join(core,'server',name+'.ts')).href);
const root=mkdtempSync(join(tmpdir(),'account-test-'));
process.env.SWITCHBOARD_DATA_DIR=root;
const db=await load('db');
const {run,one,initDb}=db;
const {initKey,encrypt,decrypt}=await load('crypto');
const {connectionStamp,protectSettings,recoveryKey}=await load('plugins/upgrade-settings');
const {approve,saveDecision,isolatedPackage}=await load('plugins/sandbox/approval');
const {isolatedInstance}=await load('plugins/sandbox/instance');
const {inspectHost}=await load('plugins/migrate-host');
const {webAccountService}=await load('plugins/sandbox/web-account');
const {connectionBindings}=await load('plugins/sandbox/local');

const id='microsoft-authentication',repo='tader/switchboard-plugin-microsoft',path='plugins/'+id;
const from='ebb22cccb74a3a66f139df3a236363b2c38b9ae1',to='b'.repeat(40);
const identity='https://graph.microsoft.com/v1.0/me',issuer='https://login.microsoftonline.com';
const account={tenant:randomUUID(),oid:randomUUID()};
const original=globalThis.fetch;
let clientId,origin;
function reply(url,options={}) {
  if(url===identity+'?$select=id,displayName,mail,userPrincipalName') {
    assert.equal(new Headers(options.headers).get('authorization'),'Bearer synthetic-access');
    return Response.json({id:account.oid,displayName:'Fixture'});
  }
  assert.equal(url,issuer+'/'+account.tenant+'/oauth2/v2.0/token');
  assert.equal(options.method,'POST');
  assert.equal(new Headers(options.headers).get('origin'),origin);
  assert.equal(options.body.get('client_id'),clientId);
  assert.equal(options.body.get('refresh_token'),'synthetic-refresh');
  assert.equal(options.body.get('scope'),'https://graph.microsoft.com/.default openid profile offline_access');
  return Response.json({access_token:'synthetic-access',refresh_token:'synthetic-refresh',expires_in:3600,scope:'User.Read',token_type:'Bearer'});
}
try {
  initKey();initDb();
  run("INSERT INTO users(id,username,created_at) VALUES('u','sample',1)");
  const get=cid=>one('SELECT * FROM connections WHERE id=?',cid);
  const old=join(root,'previous');
  mkdirSync(join(old,'lib'),{recursive:true});
  for(const file of execFileSync('git',['ls-tree','-r','--name-only',from,path],{encoding:'utf8'}).trim().split('\n')) {
    if(!/\.(js|ts|json)$/.test(file)||file.endsWith('.d.ts')) continue;
    writeFileSync(join(old,file.slice(path.length+1)),execFileSync('git',['show',from+':'+file]));
  }
  const setup=(await import(pathToFileURL(join(old,'index.ts')).href)).default;
  const {CLIENT_ID,ORIGINS,TEAMS_CLIENT_ID,TEAMS_ORIGINS,FORMAT}=await import(pathToFileURL(join(old,'lib/session.js')).href);
  const before=JSON.parse(readFileSync(join(old,'plugin.json')));
  const dir=join(root,'plugins',id);
  cpSync(path,dir,{recursive:true});
  const manifest=JSON.parse(readFileSync(join(path,'plugin.json')));
  const source={type:'github',repo,path,commit:to};
  const pkg=isolatedPackage(dir,manifest,source);
  saveDecision(id,approve(pkg,'admin',[]));
  const rows=[];
  for([clientId,origin] of [[CLIENT_ID,ORIGINS[0]],[TEAMS_CLIENT_ID,TEAMS_ORIGINS[0]]]) {
    globalThis.fetch=async (url,options)=>reply(url,options);
    const legacy=setup({dataDir:old,settings:{},browserProfiles:{},capabilities:{deviceBrowser:true}},
      {captureBrowser:async()=>({clientId,origin,identity:account,refreshToken:'synthetic-refresh'})});
    const auth=legacy.services[0].authMethods[0];
    const {pending}=await auth.connect({browserProfile:{id:clientId}});
    await new Promise(resolve=>setImmediate(resolve));
    const result=await auth.poll({pending});
    await legacy.dispose();
    run("INSERT INTO browser_profiles(id,user_id,created_at) VALUES(?,'u',1)",clientId);
    run(`INSERT INTO connections(id,user_id,service_id,method_id,name,account_id,account_label,config_enc,credentials_enc,browser_profile_id,created_at,updated_at)
      VALUES(?,'u',?,?,?,?,?,?,?,?,1,1)`,clientId,id,auth.id,clientId,result.account.id,result.account.label,encrypt(result.config),encrypt(result.credentials),clientId);
    rows.push(get(clientId));
  }
  globalThis.fetch=()=>{throw new Error('Unexpected request')};
  const retired=protectSettings({manifest:before,source:{...source,commit:from}},{manifest,source},
    encrypt({browserPath:'synthetic-path'}),rows.map(connectionStamp));
  assert.equal(decrypt(retired)[recoveryKey][0].values.browserPath,'synthetic-path');
  run('INSERT INTO plugins(id,source,settings_enc) VALUES(?,?,?)',id,JSON.stringify(source),retired);
  const instance=await isolatedInstance({id,manifest,source,dir,enabled:true,origin:'installed',services:[],logs:[],status:'active'});
  const live=instance.services[0];
  const {service}=webAccountService(id,manifest.name,isolatedPackage(dir,manifest,source),new AbortController().signal,
    async (_grants,url,_signal,method,body,_cookies,_values,_stream,_upload,_check,headers)=>reply(url,{method,body,headers}));
  for(const row of rows) {
    const webAccount={digest:pkg.digest,method:row.method_id,format:FORMAT,identity,issuer,background:false};
    const pin={id,repo,path,from,to,permissions:manifest.permissions,webAccount};
    for(const change of [{issuer:'https://example.invalid'},{digest:'0'.repeat(64)},{background:true}])
      await assert.rejects(inspectHost({...pin,webAccount:{...webAccount,...change}},row.id));
    const review=await inspectHost(pin,row.id);
    assert.doesNotMatch(JSON.stringify(review),/synthetic/);
    db.db.exec('BEGIN IMMEDIATE');
    try {
      await inspectHost(pin,row.id,review.review);
      db.db.exec('COMMIT');
    } catch(error) {db.db.exec('ROLLBACK');throw error;}
    await assert.rejects(inspectHost(pin,row.id));
    const current=get(row.id);
    for(const field of ['id','account_id','credentials_enc','binding_revision','user_id','browser_profile_id']) assert.equal(current[field],row[field]);
    const conn={id:row.id,serviceId:row.service_id,methodId:current.method_id,credentials:decrypt(current.credentials_enc),
      config:decrypt(current.config_enc),account:{id:current.account_id},browserProfileId:current.browser_profile_id};
    ({clientId,origin}=conn.credentials.bundle);
    assert.ok(connectionBindings.get(live)(conn));
    const auth=service.authMethods[0];
    const request=url=>({url:new URL(url),method:'GET',headers:new Headers()});
    const req=request(identity);
    await auth.authorize(req,conn,{force:true});
    assert.equal(req.headers.get('authorization'),'Bearer synthetic-access');
    const result=await auth.credentialProvider.provide(conn,{forceAuthentication:false});
    assert.equal(result.account.id,row.account_id);
    assert.equal(result.bundle.refreshToken,'synthetic-refresh');
    assert.equal(result.bundle.profile,undefined);
    await assert.rejects(auth.authorize(request(identity+'/messages'),conn,{}));
    await assert.rejects(auth.authorize(request(identity+'?$expand=messages'),conn,{}));
  }
  await instance.dispose();
  console.log('Both browser client migrations and renewals verified offline');
} finally {globalThis.fetch=original;db.db.close();rmSync(root,{recursive:true,force:true});}
