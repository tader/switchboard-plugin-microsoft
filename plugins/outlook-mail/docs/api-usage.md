---
title: Mail API usage
services: [outlook-mail]
order: 30
---

# Mail API usage

Check the connection's operation reference before writing requests. App-registration connections use Graph at `https://graph.microsoft.com/v1.0`. Microsoft Authentication selects Graph when the session grants the required Graph mail scopes; otherwise it can select the Outlook web compatibility backend at `https://outlook.office.com/api/v2.0`. Backend IDs and bodies are not interchangeable. Graph uses lower-camel-case fields; Outlook web uses PascalCase (`Subject`, `Body`, `Comment`).

Outlook web list operations expose `$filter`, `$select`, `$orderby`, `$top` and `$skip`. Query expressions pass through unchanged; use fields from that backend's reference. The adapter does not translate Graph fields or validate provider query combinations.

Single-message reads use `/me/messages/{message-id}`. The Microsoft Authentication boundary permits this slash form; `/me/messages('id')` is outside it. A boundary error is not evidence that all single-message reads are blocked. Narrow list queries can reduce returned data, but do not widen access.

Graph `createReply` and `createReplyAll` create drafts. Use the returned draft ID to PATCH its `body`, then POST `/me/messages/{draft-id}/send`. The Outlook web operation reference currently exposes direct `/reply` and `/replyall` actions, not draft-reply creation. `/replyall` with `{"Comment":"Reply text"}` sends directly using the provider's reply recipients. Updating an existing Outlook web draft uses `{"Body":{"ContentType":"Text","Content":"Reply text"}}` followed by its `/send` action. Acceptance does not prove delivery.

Meeting accept/decline actions belong to calendar events, not mail message actions. `/me/people` is outside the mail connection boundary. A configured access-boundary error requires an allowed route or a connection-owner change to access/sharing permissions where supported; retrying unchanged requests will not help. Provider permissions still apply after widening local access.
