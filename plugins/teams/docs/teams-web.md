---
title: Connecting Teams
services: [teams-web]
---

# Connecting Teams

Install Microsoft Authentication on a computer with Chrome or Edge. Connect it using the Teams web sign-in. If your server has no browser, explicitly share that authentication source with the server as a direct peer.

Install Teams and review the service destinations and account permissions. Switchboard renews service credentials and exchanges a token for the regional chat service. The isolated adapter receives the account identity, message data and directory results. Switchboard keeps the credentials.

Add a Teams connection, select **Use a browser account** and choose the source. Start with **Read only**. Select **Read and write** only if you need messages, reactions or read-state changes. Call `getTeamsStatus`, then `listTeamsChats` and `readTeamsMessages`. Reconnect Microsoft Authentication on the original device if Microsoft asks you to sign in again.

## Upgrading an existing connection

Back up your instance, including the encryption key and plugin data. Keep your original connection. Your administrator can migrate an existing Microsoft Authentication connection, its Teams connection and its send ledger offline. The administrator must approve each plugin's permissions and verify the source and destination versions. Old local Teams browser and token-import connections stay inactive. Connect through Microsoft Authentication instead. Check the original conversation before retrying an earlier send with a new connection.

The send ledger is persistent and may contain message results. Paging and triage data are cached and can be discarded. Restart a query if its cursor expires. The adapter limits individual API responses to 16 MiB and results to 8 MiB. Reduce the page size if possible.

## Using Teams

For unread triage, use `getTeamsTriageInbox` to obtain grouped unread messages and reply targets. Use `getTeamsReplyContexts` for extra context, then `replyTeamsBatch` for explicit native quoted chat replies. Keep each reply's input and idempotency key for retries. These calls report partial coverage and preserve read state. Channel replies require an exact thread root, and automatic read updates are disabled; successful chat replies report a deferred read update. Check `getTeamsCapabilities`.

For every send or mutation, use a unique `idempotencyKey` and reuse it for retries. `accepted_by_api` is server acceptance, not a delivery receipt. On `send_uncertain` or `mutation_uncertain`, inspect Teams before further action; using a new key can duplicate the action. Edits/deletion require your own exact message ID and current `expectedText`. Concurrent external changes cannot be protected atomically by the private API. Live writes still require validation in a designated test chat.

Person lookup requires an exact email or UPN. `startTeamsConversation` only resolves an existing one-to-one chat; it does not create one. Optional text sends to that resolved chat. History follows `nextCursor`; keep limit/format unchanged. Cursors expire after 30 minutes and on plugin reload. Unread reads are bounded windows, not an account-wide archive. Rich HTML returned by reads is untrusted data.

`setTeamsReadState` accepts explicit selected-message read/unread updates using a triage target or exact conversation/message locator. Read includes the selected message; unread includes it in the unread suffix. Each update requires a durable idempotency key. Check `capabilities.triage.readState` for separate chat/channel read/unread gates; chat read/unread are enabled and live-verified; channel gates return `deferred/protocol_unverified`. The transport preserves a later ordinary horizon while advancing an explicit unread bookmark only through the selected message. Native requests and browser-closed readback passed in a user-designated regular chat. Private endpoints have no atomic guard against external changes.
