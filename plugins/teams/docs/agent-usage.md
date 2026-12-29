---
title: Teams inbox and chat usage
services: [teams-web]
order: 30
---

# Teams inbox and chat usage

For inbox-zero review, prefer `getTeamsTriageInbox` over listing unread chats. It groups unread chat messages and channel threads with context and `replyTarget` values. Use `getTeamsReplyContexts` for more context, `replyTeamsBatch` to reply, and `setTeamsReadState` for explicit read/unread changes. Reads never mark messages read (`mayMarkRead: false`). Chat read/unread is enabled; channel read state and automatic read-after-reply defer with `protocol_unverified`, so replied items can resurface.

Use the raw chat layer for group/meeting chats, finding a one-to-one conversation, server message search and exact message reads outside unread triage. `listTeamsChats` returns opaque chat IDs. `startTeamsConversation` resolves an exact directory email without sending when text is omitted. Do not construct thread IDs: account order matters and new conversations use account-bound virtual IDs. `searchTeamsMessages` and `openTeamsSearchResult` locate current exact context. Its public route accepts only returned result UUIDs, not arbitrary deep links.

`readTeamsMessages` returns a chronological window, selecting the newest messages from the initial API page by default. With `olderPages > 0`, it returns the oldest collected window instead. Check `hasMore`; use chat history and its cursors for continued paging. Unread triage includes only chats explicitly reported unread and channels with usable unread metadata. Unknown flags or horizons appear in coverage issues. Meeting chats are not categorically excluded; use raw reads when their unread metadata is unavailable.

Follow triage `nextCursor` with unchanged `limit` and `contextLimit`, including after `items: []` with `hasMore: true`. Each scan consumes at most 20 sources; channel root traversal stops on repeated links, 1,000 continuation links or 100,000 roots. Cursors expire after 30 minutes or reload, and may be evicted at capacity. Replaying a cursor repeats the same page. After several consecutive empty pages, you may stop and explicitly report partial coverage; an empty page alone does not establish inbox zero.

Reply targets expire after 30 minutes, reload or eviction. Reply and read-state errors `context_changed`, `invalid_reply_target` and `message_unavailable` carry `error.details.fallback` with `{ conversationId, messageId }` (plus `parentMessageId` for channel threads) when still known; unknown or fully evicted targets omit it. Read current context with the chat messages operation before replying through `sendTeamsMessage`, using `conversationId` as `chatId` and `messageId` as `replyToMessageId` for chats; no fallback write happens automatically. Never use a new key to bypass an uncertain send.

`sendTeamsMessage` requires an `idempotencyKey` of 8–128 characters using letters, digits, `.`, `_`, `:` or `-`. Reuse the same key and input for retries. The body accepts only `text`, `format`, `content`, `replyToMessageId` and `idempotencyKey`; exactly one of `text` or `content` is required. Text defaults to `format: "plain"`: Markdown is literal, and eligible bare HTTP(S) URLs are linked automatically. Use `format: "markdown"` next to `text` on `sendTeamsMessage` or inside each `replyTeamsBatch` reply item to render Markdown. `format` is invalid with `content`, including `format: "plain"`. Keep the original text and format unchanged on retries.

Markdown supports blank-line separated paragraphs, single newline line breaks, `**bold**`, `*italic*` or `_italic_`, `~~strike~~`, inline backtick code, `[label](https://example.com)` links, bare HTTP(S) URLs, flat `- ` or `* ` bullet lists, numbered lists and `> ` quotes. Only HTTP(S) links become explicit links; other schemes remain literal. Headings become bold paragraphs; fenced code becomes code-marked text with line breaks. Tables, images, nested lists and other unsupported syntax remain literal text. HTML is escaped. Conversion uses the same content limits and validation as structured content.

```json
{"text":"**Hello**\n\n- First\n- Second","format":"markdown","idempotencyKey":"message-markdown-001"}
```

For explicit formatting or mentions, use structured `content`, for example:

```json
{"content":[{"type":"paragraph","runs":[{"text":"Hello","marks":["bold"]}]}],"idempotencyKey":"message-001"}
```

Paragraph and quote blocks use `runs`; bulletedList and numberedList blocks use `items`, an array of run arrays. Text runs accept `text`, optional `marks` (`bold`, `italic`, `underline`, `strike`, `code`) and optional HTTP(S) `link`. Mention runs use only `mention: {"email":"person@example.com","name":"Example Person"}`; the adapter resolves identity again by exact email. Limits are 100 blocks, 500 runs and 20,000 text characters. Caller HTML is unsupported.

For `setTeamsReadState`, put a separate `idempotencyKey` in each `updates[]` item, never at the top level. Select a triage target or exact conversation/message locator. Read advances through the selected message; unread leaves it and later messages unread.

Reactions use adapter IDs: `like`, `heart`, `laugh`, `surprised`, `sad`, `angry`, or custom IDs returned by `listTeamsMessageReactions` with `canSet: true`. Raw emoji are rejected. The catalog is incomplete; input compatibility does not guarantee server support.

A 503 `signin_required` needs a person to sign in on the device holding the browser session. For an authentication source, reconnect that source on its device; for a legacy local browser connection, use Teams login or reconnect locally. Retrying data calls alone will not complete sign-in. Imported-token connections require a replacement token bundle instead.
