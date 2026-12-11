/** Local usage guidance applied after slimming the upstream Graph description. */
export function applyGuidance(spec: { paths: Record<string, any> }) {
  for (const [path, methods] of Object.entries(spec.paths)) {
    for (const [method, operation] of Object.entries<any>(methods)) {
      let guidance = '';
      if (method === 'get' && /^\/(?:me\/drive\/(?:sharedWithMe\(\)|root\/children|items\/\{driveItem-id\}(?:\/workbook)?)|drives\/\{drive-id\}\/items\/\{driveItem-id\}(?:\/workbook)?)$/.test(path)) {
        guidance = 'Use /me/drive for your own drive. For shared files, discover /me/drive/sharedWithMe(), then use remoteItem.parentReference.driveId and remoteItem.id with /drives/{drive-id}/items/{driveItem-id}; retain that drive for workbook calls. Shared access requires the all-files connection access level. Do not use a shared item ID under /me/drive/items.';
      }
      if (/\/messages\/\{message-id\}\/createReply(?:All)?$/.test(path) && method === 'post') {
        guidance = 'Creates a reply draft, not a sent reply. PATCH /me/messages/{message-id} using the returned draft ID and body, then POST its /send action. Graph uses lower-camel-case body fields.';
      }
      if (/\/messages\/\{message-id\}\/replyAll$/.test(path) && method === 'post') {
        guidance = 'Sends a reply-all directly, preserving provider reply recipients. Use comment for a text reply; to edit a draft first use createReplyAll, update its body, then send. This is the Graph API; Outlook web connections use PascalCase Comment and /replyall.';
      }
      if (/\/messages\/\{message-id\}$/.test(path) && method === 'get') {
        guidance = 'The Microsoft Authentication mail boundary permits this slash-form single-message read. Use /me/messages/{message-id}; OData parenthesized /me/messages(\'id\') is outside that boundary. Meeting accept/decline actions belong to calendar events, not mail messages; /me/people is outside the mail connection boundary.';
      }
      if (guidance && !operation.description?.endsWith(guidance)) operation.description = [operation.description, guidance].filter(Boolean).join(' ');
    }
  }
  return spec;
}
