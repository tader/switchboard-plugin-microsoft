const origins=[['https://graph.microsoft.com','/v1.0'],['https://outlook.office.com','/api/v2.0']];
const pages=['$top','$skip','$skiptoken'];
const all=['read','full'],write=['full'],send=['send','full'],mail=['read','send','full'];
function route(path,methods=['GET'],query) {
  return origins.map(([origin,base])=>({origin,path:base+path,methods,headers:['content-type','prefer','if-match'],query}));
}
const get='/me/messages/{id}',folders='/me/mailFolders',box=folders+'/{id}';
const find=[...pages,'$filter'];
const events='/me/calendars/{id}/events',event=events+'/{id}';
const mailOperations={
  'mailboxes.list':[mail,...route(folders,['GET'],[...pages,'includeHiddenFolders']),...route(box,['GET'],['$select']),
    ...route(box+'/childFolders',['GET'],[...pages,'includeHiddenFolders'])],
  'messages.list':[mail,...route('/me/messages',['GET'],find),...route(box+'/messages',['GET'],find)],
  'messages.get':[mail,...route(get)],
  'messages.update':[write,...route(get,['PATCH'])],
  'messages.move':[write,...route(get),...route(get+'/move',['POST'])],
  'messages.trash':[write,...route(get+'/move',['POST'])],
  'messages.send':[send,...route('/me/sendMail',['POST'])],
  'messages.reply':[send,...route(get+'/reply',['POST']),...route(get+'/replyAll',['POST'])],
  'messages.forward':[send,...route(get+'/forward',['POST'])],
  'drafts.list':[mail,...route('/me/messages',['GET'],find),...route(box+'/messages',['GET'],find)],
  'drafts.get':[mail,...route(get)],
  'drafts.create':[write,...route('/me/messages',['POST'])],
  'drafts.update':[write,...route(get,['GET','PATCH'])],
  'drafts.delete':[write,...route(get,['GET','DELETE'])],
  'drafts.send':[send,...route(get),...route(get+'/send',['POST'])],
  collect:[mail,...route(folders,['GET'],['$top'])],
};
const calendarOperations={
  'calendars.list':[all,...route('/me/calendars',['GET'],pages)],
  'events.list':[all,...route('/me/calendars/{id}/calendarView',['GET'],[...pages,'startDateTime','endDateTime'])],
  'events.get':[all,...route(event)],
  'events.create':[write,...route(events,['POST'])],
  'events.update':[write,...route(event,['GET','PATCH'])],
  'events.delete':[write,...route(event,['DELETE'])],
  collect:[all,...route('/me/calendars',['GET'],['$top'])],
};
const omitted={'messages.update':['changes.isFlagged'],'messages.reply':['html'],'messages.forward':['html','cc','bcc']};

export function contracts(id,manifest,policy) {
  const email=id==='outlook-mail';
  if(!email && id!=='outlook-calendar') return;
  const kind=email?'email':'calendar';
  manifest.modules=['contracts.ts',kind+'-schema.ts',kind+'-v1.json',email?'cursors.ts':'windows-zones.json'];
  const operations=Object.entries(email?mailOperations:calendarOperations).map(([op,[access,...routes]])=>({
    name:op==='collect'?op:kind+'.'+op,access,routes,
    ...(omitted[op]?{omit:[{backend:'outlook',fields:omitted[op]}]}:{}),
  }));
  policy.contracts={operations,...(email?{storage:true}:{})};
  return `${email?"import {createContracts} from './contracts.ts';":"import {contracts} from './contracts.ts';"}
import type {ContractContext} from './types/api.d.ts';

export default async function isolated(host: any, args: any) {
${email?"  const contracts = createContracts('', {isolatedStorage:host.storage.private});":""}
  if (args.action === 'describe') return {
    name: '${manifest.name}', contracts: Object.keys(contracts.operations), collect: true,
  };
  const {connection,backend,access,scopes}=args.account;
  const token={scope:scopes.join(' ')};
  const ctx:ContractContext & {idempotencyKey?: string}={
    connection:{id:connection, name:'', serviceId:'${id}', methodId:'authentication-source',
      config:{access,backend}, credentials:backend==='outlook'?{resources:{outlook:token}}:token},
    idempotencyKey:args.idempotencyKey,
    signal:new AbortController().signal,
    request:({url,method,headers,body})=>host.http.fetch(url,{method,headers:Object.fromEntries(new Headers(headers)),body}),
  };
  if(args.action==='collect') return contracts.collect!({checkpoint:args.checkpoint},ctx);
  if(args.action==='contract') return contracts.operations[args.operation].invoke(args.input,ctx);
  throw Error('Unsupported request');
}
`;
}
