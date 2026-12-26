import {Buffer} from 'node:buffer';
import {GraphClient} from './graph.js';
import {dispatch} from './service.js';

globalThis.Buffer = Buffer;
const chunk = 96 * 1024;
export default async function isolated(ctx, args) {
  if (args.action === 'describe') return {name:'Microsoft Graph'};
  if (args.action !== 'map' || !['word','powerpoint','org-explorer'].includes(args.service))
    throw Error('Unknown operation');
  const call = (op, value) => ctx.call('transfer', op, value);
  async function send(op, data) {
    for (let i=0; i<data.length; i+=chunk)
      await call(op,data.subarray(i,i+chunk).toString('base64'));
  }
  async function fetcher(url, {method,headers,body}) {
    if (body) await send('append',Buffer.from(body));
    const version = new Headers(headers).get('if-match');
    let reply = await call('request',{url:url.href,method,...version?{version}:{}});
    const {status} = reply;
    const blocks = [];
    for (;;) {
      blocks.push(Buffer.from(reply.data,'base64'));
      if (!reply.more) break;
      reply = await call('next',null);
    }
    return new Response(status===204?null:Buffer.concat(blocks),{status});
  }
  const graph = new GraphClient(undefined,{access:args.access,org:args.service==='org-explorer',fetcher});
  try {
    const input = args.body ? JSON.parse(args.body) : {};
    const reply = await dispatch(args.service,graph,args.method,new URL(args.url),input);
    await send('reply',Buffer.from(JSON.stringify(reply)));
    return {status:200};
  } catch (error) {
    if (error instanceof SyntaxError) return {status:400,value:{error:{code:'invalid_json',message:'Invalid JSON.'}}};
    if (!error.code || !Number.isInteger(error.status)) throw error;
    return {status:error.status,value:{error:{code:error.code,message:error.message}}};
  }
}
