export default function isolated(_context: unknown, request: {action: string}) {
  if (request?.action === 'describe') return {name: "SharePoint"};
  throw Error('Use Switchboard to access this API.');
}
