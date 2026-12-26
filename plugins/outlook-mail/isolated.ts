import {createContracts} from './contracts.ts';
import type {ContractContext} from './types/api.d.ts';

export default async function isolated(host: any, args: any) {
  const contracts = createContracts('', {isolatedStorage:host.storage.private});
  if (args.action === 'describe') return {
    name: 'Outlook Mail', contracts: Object.keys(contracts.operations), collect: true,
  };
  const {connection,backend,access,scopes}=args.account;
  const token={scope:scopes.join(' ')};
  const ctx:ContractContext & {idempotencyKey?: string}={
    connection:{id:connection, name:'', serviceId:'outlook-mail', methodId:'authentication-source',
      config:{access,backend}, credentials:backend==='outlook'?{resources:{outlook:token}}:token},
    idempotencyKey:args.idempotencyKey,
    signal:new AbortController().signal,
    request:({url,method,headers,body})=>host.http.fetch(url,{method,headers:Object.fromEntries(new Headers(headers)),body}),
  };
  if(args.action==='collect') return contracts.collect!({checkpoint:args.checkpoint},ctx);
  if(args.action==='contract') return contracts.operations[args.operation].invoke(args.input,ctx);
  throw Error('Unsupported request');
}
