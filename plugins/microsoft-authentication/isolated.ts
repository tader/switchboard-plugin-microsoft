export default function isolated(_context: unknown, request: {action: string}) {
  if (request?.action === 'describe') return {name: 'Microsoft Authentication'};
  throw Error('Use Switchboard to manage Microsoft sign-in.');
}
