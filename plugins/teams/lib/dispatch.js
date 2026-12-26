import {unsupported} from './teams-api.js';
import {AdapterError} from './errors.js';
import {messageText, messageId, recipientEmail, reactionInput, peopleQuery, messageQuery} from './input.js';
import {messageContent} from './content.js';

function conversationKind(id){try{const value=JSON.parse(Buffer.from(id,'base64url'));if(!['chat','channel'].includes(value.kind))throw Error();return value.kind;}catch{throw new AdapterError('invalid_conversation','Use a returned conversation id.',400);}}
function integer(url, name, fallback, min, max) {
  const raw = url.searchParams.get(name);
  if (raw === null) return fallback;
  if (!/^\d+$/.test(raw) || Number(raw) < min || Number(raw) > max) throw new AdapterError('invalid_query', `${name} must be between ${min} and ${max}.`, 400);
  return Number(raw);
}
function boolean(url, name) {
  const raw = url.searchParams.get(name);
  if (raw === null) return false;
  if (!['true', 'false'].includes(raw)) throw new AdapterError('invalid_query', `${name} must be true or false.`, 400);
  return raw === 'true';
}
async function body(request, allowed) {
  let size = 0; const chunks = [];
  for await (const chunk of request) {
    size += Buffer.byteLength(chunk);
    if (size > 128 * 1024) throw new AdapterError('body_too_large', 'Maximum body size is 128 KiB.', 413);
    chunks.push(Buffer.from(chunk));
  }
  let value;
  try { value = JSON.parse(Buffer.concat(chunks).toString()); }
  catch { throw new AdapterError('invalid_json', 'Body must be JSON.', 400); }
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !allowed.includes(key))) throw new AdapterError('invalid_body', `Only ${allowed.join(', ')} are accepted.`, 400);
  return value;
}
function contentInput(input) {
  if (input.replyToMessageId !== undefined) input.replyToMessageId = messageId(input.replyToMessageId);
  const validated = messageContent(input);
  return input.format === 'markdown' ? input : { ...input, ...validated };
}

  const describeConversation=async(api,id)=>{
    const kind=conversationKind(id),raw=await api.resolve(id,kind);
    let type='channel';
    if(kind==='chat'){
      if(typeof raw.isOneOnOne==='boolean')type=raw.isOneOnOne?'direct':'group';
      else {const roster=await api.request('messages',`threads/${encodeURIComponent(raw.id)}/members`);
        if(!Array.isArray(roster?.members)||!roster.members.some(m=>m.id===api.selfMri()))throw new AdapterError('conversation_unavailable','Current membership was not verified.',404);
        type=new Set(roster.members.map(m=>m.id)).size<=2?'direct':'group';}
    }
    return {id,title:await api.conversationTitle(raw),kind:type,unreadCount:Number.isSafeInteger(raw.unreadCount)?raw.unreadCount:null,time:raw.lastMessage?.originalArrivalTime??null};
  };

export async function operationFor(request, url, api, ledger, triage, checkCancelled, controller) {
      const contractConversation = url.pathname.match(/^\/contract\/conversations\/([^/]+)$/);
      const contractMessage = url.pathname.match(/^\/contract\/conversations\/([^/]+)\/messages\/([^/]+)$/);
      const messages = url.pathname.match(/^\/chats\/([^/]+)\/messages$/);
      const mutation = url.pathname.match(/^\/chats\/([^/]+)\/messages\/([^/]+)(\/reactions)?$/);
      const history = url.pathname.match(/^\/(chats|channels)\/([^/]+)\/history$/);
      const threads = url.pathname.match(/^\/channels\/([^/]+)\/threads(?:\/([^/]+)\/(messages|history))?$/);
      let operation;
      if (request.method==='GET' && contractConversation) {
        const id=decodeURIComponent(contractConversation[1]);
        operation=()=>describeConversation(api,id);
      } else if(request.method==='GET' && contractMessage){
        const id=decodeURIComponent(contractMessage[1]),mid=messageId(decodeURIComponent(contractMessage[2]));
        const parent=url.searchParams.get('threadId');
        operation=async()=>{const kind=conversationKind(id);const source=parent?await api.threadSource(id,messageId(parent)):await api.resolve(id,kind);const thread=parent?source.threadId:source.id;
          const raw=await api.request('messages',`${api.messagePath(thread)}/${encodeURIComponent(mid)}`);
          if(!raw||String(raw.id)!==mid)throw new AdapterError('message_unavailable','Exact message was not returned.',404);
          return {raw,account:api.selfMri()};};
      } else if (request.method === 'GET' && url.pathname === '/search/messages') {
        const query = messageQuery(url.searchParams.get('query')), limit = integer(url, 'limit', 50, 1, 200), maxPages = integer(url, 'maxPages', 3, 1, 10);
        operation = () => api.search(query, limit, maxPages);
      } else if (request.method === 'POST' && url.pathname === '/search/messages/open') {
        const input = await body(request, ['resultId']);
        if (typeof input.resultId !== 'string' || !/^[a-f0-9-]{36}$/.test(input.resultId)) throw new AdapterError('invalid_search_result', 'Use a returned search resultId.', 400);
        operation = () => api.openSearchResult(input.resultId);
      } else if (request.method === 'POST' && threads?.[2] && threads[3] === 'messages') {
        const id = decodeURIComponent(threads[1]), parentMessageId = messageId(decodeURIComponent(threads[2]));
        const input = contentInput(await body(request, ['text', 'content', 'idempotencyKey']));
        operation = () => ledger.run(input.idempotencyKey, ['api-channel-reply', api.account(), id, parentMessageId, input],
          () => api.prepareChannelReply(id, parentMessageId, input), prepared => { checkCancelled(); return api.send(prepared, controller.signal); },
          'send_uncertain', (result, context) => api.confirm(result, context, controller.signal));
      } else if (request.method === 'GET' && threads) {
        const id = decodeURIComponent(threads[1]), parentMessageId = threads[2] ? messageId(decodeURIComponent(threads[2])) : null;
        const limit = integer(url, 'limit', 100, 1, 200), format = url.searchParams.get('format') ?? 'json', cursor = url.searchParams.get('cursor') ?? undefined;
        if (!['json', 'ndjson'].includes(format) || cursor && !/^[a-f0-9-]{36}$/.test(cursor)) throw new AdapterError('invalid_query', 'Use a returned cursor and json or ndjson format.', 400);
        operation = threads[3] === 'messages' ? () => api.threadMessages(id, parentMessageId, limit) :
          () => api.history(id, { limit, format, cursor, kind: 'channel', parentMessageId, rootsOnly: !parentMessageId });
      } else if (request.method === 'GET' && url.pathname === '/chats/discovery') {
        const limit = integer(url, 'limit', 100, 1, 100), cursor = url.searchParams.get('cursor') ?? undefined; operation = () => api.discoverChats({ limit, cursor, signal: controller.signal });
      } else if (request.method === 'GET' && ['/chats', '/unread/chats'].includes(url.pathname)) {
        const unread = url.pathname === '/unread/chats' || boolean(url, 'unreadOnly'); operation = () => api.chats(unread);
      } else if (request.method === 'GET' && url.pathname === '/channels') operation = () => api.channels();
      else if (request.method === 'GET' && url.pathname === '/triage/inbox') {
        const limit = integer(url, 'limit', 10, 1, 20), contextLimit = integer(url, 'contextLimit', 5, 1, 20), cursor = url.searchParams.get('cursor') ?? undefined;
        operation = () => triage.inbox({ limit, contextLimit, cursor, signal: controller.signal });
      } else if (request.method === 'POST' && url.pathname === '/triage/contexts') {
        const input = await body(request, ['targets', 'contextLimit']); operation = () => triage.contexts(input, controller.signal);
      } else if (request.method === 'POST' && url.pathname === '/triage/replies') {
        const input = await body(request, ['replies']); operation = () => triage.replies(input, { signal: controller.signal, checkCancelled });
      } else if (request.method === 'POST' && url.pathname === '/triage/read-state') {
        const input = await body(request, ['updates']); operation = () => triage.readState(input, { signal: controller.signal, checkCancelled });
      }
      else if (request.method === 'GET' && url.pathname === '/unread/messages') {
        const max = integer(url, 'maxChats', 3, 1, 5), limit = integer(url, 'limitPerChat', 50, 1, 100); operation = () => api.unread(max, limit);
      } else if (request.method === 'GET' && messages) {
        const id = decodeURIComponent(messages[1]), limit = integer(url, 'limit', 50, 1, 200), older = integer(url, 'olderPages', 0, 0, 5); operation = () => api.messages(id, limit, older);
      } else if (request.method === 'GET' && history) {
        const id = decodeURIComponent(history[2]), limit = integer(url, 'limit', 100, 1, 200), format = url.searchParams.get('format') ?? 'json', cursor = url.searchParams.get('cursor') ?? undefined;
        if (!['json', 'ndjson'].includes(format) || cursor && !/^[a-f0-9-]{36}$/.test(cursor)) throw new AdapterError('invalid_query', 'Use a returned cursor and json or ndjson format.', 400);
        operation = () => api.history(id, { limit, format, cursor, kind: history[1] === 'chats' ? 'chat' : 'channel' });
      } else if (request.method === 'GET' && url.pathname === '/people') {
        const query = peopleQuery(url.searchParams.get('query')); operation = () => api.people(query);
      } else if (request.method === 'POST' && messages) {
        const id = decodeURIComponent(messages[1]), input = contentInput(await body(request, ['text', 'format', 'content', 'replyToMessageId', 'idempotencyKey']));
        operation = () => ledger.run(input.idempotencyKey, ['api-send', id, input], () => api.prepareSend(id, input), prepared => { checkCancelled(); return api.send(prepared); }, 'send_uncertain', (result, context) => api.confirm(result, context, controller.signal));
      } else if (request.method === 'POST' && url.pathname === '/conversations') {
        const input = await body(request, ['email', 'text', 'idempotencyKey']); input.email = recipientEmail(input.email);
        if (input.text === undefined) {
          if (input.idempotencyKey !== undefined) throw new AdapterError('invalid_body', 'idempotencyKey requires text.', 400);
          operation = () => api.existingConversation(input.email);
        } else {
          input.text = messageText(input.text);
          operation = () => ledger.run(input.idempotencyKey, ['api-person-send', input], async () => {
            const conversation = await api.existingConversation(input.email);
            return { ...await api.prepareSend(conversation.chatId, input), conversation };
          }, async prepared => { checkCancelled(); return { ...prepared.conversation, ...await api.send(prepared), messageSent: true }; }, 'send_uncertain', (result, context) => api.confirm(result, context, controller.signal));
        }
      } else if (mutation) {
        const id = decodeURIComponent(mutation[1]), mid = messageId(decodeURIComponent(mutation[2]));
        if (request.method === 'GET' && mutation[3]) operation = () => api.reactions(id, mid);
        else {
          const kind = request.method === 'POST' && mutation[3] ? 'reaction' : request.method === 'PATCH' && !mutation[3] ? 'edit' : request.method === 'DELETE' && !mutation[3] ? 'delete' : null;
          if (!kind) throw new AdapterError('not_found', 'Unknown Teams operation.', 404);
          let input = await body(request, kind === 'reaction' ? ['reaction', 'selected', 'idempotencyKey'] : kind === 'edit' ? ['text', 'content', 'expectedText', 'idempotencyKey'] : ['expectedText', 'idempotencyKey']);
          if (kind === 'reaction') input = { ...input, ...reactionInput(input.reaction, input.selected) };
          else { input.expectedText = messageText(input.expectedText, 'expectedText', true); if (kind === 'edit') input = contentInput(input); }
          operation = () => ledger.mutate(input.idempotencyKey, ['api', kind, id, mid], input, () => api.prepareMutation(id, mid, kind, input), prepared => { checkCancelled(); return api.mutate(prepared); }, (result, context) => api.confirm(result, context, controller.signal));
        }
      } else if (url.pathname.startsWith('/search/') || /\/(threads|unread)(\/|$)/.test(url.pathname)) unsupported();
      else throw new AdapterError('not_found', 'Unknown Teams operation.', 404);
  return operation;
}
