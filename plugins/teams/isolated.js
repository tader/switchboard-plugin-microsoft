import {Buffer} from 'node:buffer';
import {gzipSync,gunzipSync} from 'node:zlib';
import {TeamsAPI,capabilities as apiCapabilities} from './lib/teams-api.js';
import {TeamsTriage,triageCapabilities} from './lib/triage.js';
import {SendLedger} from './lib/ledger.js';
import {operationFor} from './lib/dispatch.js';
import {createMessaging} from './lib/messaging.js';
import {AdapterError} from './lib/errors.js';

globalThis.Buffer=Buffer;
const capabilities={...apiCapabilities,authModes:['microsoft'],triage:triageCapabilities,
  supported:[...apiCapabilities.supported,'triage_inbox','batch_reply_contexts','batch_chat_replies',
    'quoted_chat_replies','channel_thread_reads','chat_mark_read','chat_mark_unread'],
  unsupported:apiCapabilities.unsupported.filter(name=>!['quoted_replies','mark_unread'].includes(name))};

async function read(storage,key,compressed=false) {
  const size=Number(await storage.get(key));
  if(!size) return {};
  const data=[];
  for(let i=0;i<size;i++) {
    const next=await storage.get(key+'/'+i);
    if(!next) throw Error('Incomplete storage');
    data.push(next);
  }
  const bytes=Buffer.from(data.join(''),'base64');
  return JSON.parse((compressed?gunzipSync(bytes,{maxOutputLength:32*1024*1024}):bytes).toString());
}
async function write(storage,key,values,compressed=false) {
  const bytes=Buffer.from(JSON.stringify(values));
  const parts=(compressed?gzipSync(bytes):bytes).toString('base64').match(/.{1,40960}/g);
  const old=Number(await storage.get(key));
  const commands=[{op:'set',key,value:String(parts.length)},...parts.map((value,i)=>({op:'set',key:key+'/'+i,value}))];
  for(let i=parts.length;i<old;i++) commands.push({op:'delete',key:key+'/'+i});
  if(!await storage.batch(commands)) throw Error('Storage update rejected');
}
class Ledger extends SendLedger {
  constructor(store){super('.');this.storage=store;}
  read(){return read(this.storage,'snapshot');}
  write(records){return write(this.storage,'snapshot',records);}
}

async function contract(ctx,args,contracts) {
  const {connection,access,origin,subject}=args.account;
  const context={connection:{id:connection,methodId:'authentication-source',config:{access},
    credentials:{authMode:'microsoft',profile:connection,identity:subject}},
    signal:new AbortController().signal,idempotencyKey:args.idempotencyKey,
    request:({url,method,headers,body})=>ctx.http.fetch(origin+url,{method,headers:Object.fromEntries(new Headers(headers)),body})};
  if(args.action==='collect') return contracts.collect({checkpoint:args.checkpoint},context);
  return contracts.operations[args.operation].invoke(args.input,context);
}

export default async function isolated(ctx,args) {
  const contracts=createMessaging(ctx.storage);
  if(args.action==='describe') return {name:'Teams',contracts:Object.keys(contracts.operations),collect:true};
  if(args.action==='contract'||args.action==='collect') return contract(ctx,args,contracts);
  if(args.action!=='relay') throw Error('Unsupported request');
  const call=(op,input)=>ctx.call('relay',op,input);
  let pending=Promise.resolve();
  function fetcher(url,{method='GET',body}) {
    const result=pending.then(async()=>{
      let reply=await call('request',{url,method,body});
      const {status,retry}=reply;
      const parts=[];
      for(;;) {
        parts.push(Buffer.from(reply.data,'base64'));
        if(!reply.more) break;
        reply=await call('next',null);
      }
      return new Response(status===204?null:Buffer.concat(parts),{status,headers:retry?{'retry-after':retry}:{}});
    });
    pending=result.catch(()=>{});
    return result;
  }
  const controller=new AbortController();
  const url=new URL(args.url);
  const request={method:args.method,async *[Symbol.asyncIterator](){if(args.body) yield args.body;}};
  const credentials={identity:args.identity,region:args.zone,messageOrigin:args.origin,
    chatToken:{},tokens:{substrate:{value:'host'}}};
  const api=new TeamsAPI({credentials},{fetcher,maxResponseMiB:16});
  const ledger=new Ledger(ctx.storage.persistent);
  const triage=new TeamsTriage(api,ledger);
  const state=await read(ctx.storage.cache,'state',true);
  const entries=[[api,'cursors','history'],[api,'searchResults','search'],[api,'discoveryCursors','discovery'],
    [triage,'targets','targets'],[triage,'cursors','triage'],[triage,'localSends','sent']];
  for(const [owner,key,name] of entries) owner[key]=new Map(state[name]??[]);
  let result,status=200;
  try {
    if(args.method==='GET' && url.pathname==='/capabilities') result=capabilities;
    else if(args.method==='GET' && ['/status','/diagnostics'].includes(url.pathname))
      result={ready:true,authenticating:false,authMode:'microsoft',tokenImportRequired:false,transport:'api',
        browserOpen:false,tokenExpiresAt:new Date(args.expiresAt).toISOString(),renewalAvailable:true,renewalMethod:'microsoft_authentication_source',signInRequired:false,capabilities};
    else if(args.method==='POST' && url.pathname==='/login')
      throw new AdapterError('signin_required','Reconnect your Microsoft Authentication account to sign in.',503);
    else {
      const operation=await operationFor(request,url,api,ledger,triage,()=>controller.signal.throwIfAborted(),controller);
      result=await operation();
    }
  } catch(error) {
    status=error.status??500;
    result={error:{code:error instanceof AdapterError?error.code:'adapter_error',
      message:error instanceof AdapterError?error.message:'Teams adapter failed.',
      ...(error.reauthenticationRequired?{reauthenticationRequired:true}:{}),
      ...(error.retryAfterMs?{retryAfterMs:error.retryAfterMs}:{})}};
  }
  for(const [owner,key,name] of entries) state[name]=[...owner[key]];
  await write(ctx.storage.cache,'state',state,true);
  const output=Buffer.from(JSON.stringify(result));
  for(let i=0;i<output.length;i+=96*1024) await call('reply',output.subarray(i,i+96*1024).toString('base64'));
  return {status};
}
