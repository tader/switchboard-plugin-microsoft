import test from 'node:test';
import assert from 'node:assert/strict';
import { richContent, contentText, messageContent } from '../lib/content.js';
import { markdownContent } from '../lib/markdown.js';
import { messagePayload } from '../lib/teams-api.js';

test('structured messages canonicalize formatting and person identity without accepting arbitrary markup', () => {
  const content = richContent([{ type: 'paragraph', runs: [{ text: '<hello>', marks: ['italic', 'bold'] }, { mention: { email: 'Alice@Example.COM', name: 'Alice Example' } }] }, { type: 'numberedList', items: [[{ text: 'One', link: 'https://example.com' }], [{ text: 'Two' }]] }]);
  assert.deepEqual(content[0].runs[0].marks, ['bold', 'italic']);
  assert.equal(content[0].runs[1].mention.email, 'alice@example.com');
  assert.equal(contentText(content), '<hello>Alice Example\nOne\nTwo');
  for (const value of [[], [{ type: 'html', runs: [{ text: '<script>' }] }], [{ type: 'paragraph', runs: [{ text: 'x', marks: ['script'] }] }], [{ type: 'paragraph', runs: [{ text: 'x', link: 'javascript:alert(1)' }] }], [{ type: 'paragraph', runs: [{ mention: { email: 'everyone', name: 'Everyone' } }] }], [{ type: 'paragraph', runs: [{ text: 'x', mention: { email: 'alice@example.com', name: 'Alice' } }] }], [{ type: 'paragraph', runs: [{ text: 'x'.repeat(20001) }] }]]) assert.throws(() => richContent(value));
});

test('Markdown converts blocks and preserves paragraph line breaks', () => {
  const blocks = richContent(markdownContent('First\nline\n\n**bold** *italic* _other_ ~~gone~~ `code`\n\n- One\n* Two\n1. Three\n2. Four\n> Quote\n> next\n\n# Heading'));
  assert.deepEqual(blocks.map(block => block.type), ['paragraph', 'paragraph', 'bulletedList', 'numberedList', 'quote', 'paragraph']);
  assert.equal(blocks[0].runs[0].text, 'First\nline');
  assert.deepEqual(blocks[1].runs.filter(run => run.text !== ' ').map(run => run.marks), [['bold'], ['italic'], ['italic'], ['strike'], ['code']]);
  assert.equal(blocks[4].runs[0].text, 'Quote\nnext');
  assert.deepEqual(blocks[5].runs, [{ text: 'Heading', marks: ['bold'] }]);
  assert.equal(messagePayload({ text: 'First\nline', format: 'markdown' }, 'Self').content, '<p>First<br>line</p>');
});

test('Markdown renders safely and leaves unsupported constructs readable', () => {
  const input = { format: 'markdown', text: '[**label**](https://example.com) [bad](javascript:alert)\n\n![image](https://example.com/image)\n\n| A | B |\n| --- | --- |\n\n- parent\n  - nested\n\n```js\n<script>\nhttps://example.com\n```\n\n<b>HTML</b>\n\n**unclosed' };
  const { content } = messageContent(input);
  assert.deepEqual(content[0].runs[0], { text: 'label', marks: ['bold'], link: 'https://example.com/' });
  assert.ok(contentText(content).includes('[bad](javascript:alert)'));
  assert.ok(contentText(content).includes('![image]'));
  assert.ok(contentText(content).includes('- parent\n  - nested'));
  const html = messagePayload(input, 'Self').content;
  assert.ok(html.includes('<code>&lt;script&gt;<br>https://example.com</code>'));
  assert.ok(html.includes('&lt;b&gt;HTML&lt;/b&gt;'));
  assert.ok(!html.includes('<script>'));
  assert.ok(html.includes('**unclosed'));
  assert.equal(messagePayload({ text: 'https://example.com', format: 'markdown' }, 'Self').content, '<p><a href="https://example.com/">https://example.com</a></p>');
});

test('Markdown shares input and structured limits; plain remains the default', () => {
  for (const input of [{ text: '' }, { text: 'x', format: 'html' }, { text: 'x', format: null }, { content: [{ type: 'paragraph', runs: [{ text: 'x' }] }], format: 'plain' }, { text: 'x'.repeat(20001), format: 'markdown' }, { text: 'x\u0000', format: 'markdown' }, { text: Array(101).fill('p').join('\n\n'), format: 'markdown' }, { text: Array(101).fill('- item').join('\n'), format: 'markdown' }, { text: Array(51).fill(Array(10).fill('**b** *i*').join(' ')).join('\n\n'), format: 'markdown' }]) assert.throws(() => messageContent(input));
  assert.equal(messagePayload({ text: '**literal**' }, 'Self').content, '**literal**');
  assert.equal(messagePayload({ text: '**literal**', format: 'plain' }, 'Self').content, '**literal**');
  assert.equal(contentText(messageContent({ text: 'snake_case_name\r\nnext', format: 'markdown' }).content), 'snake_case_name\nnext');
});

test('Markdown links balance parentheses, code stays literal and unfinished fences retain text', () => {
  const content = messageContent({ format: 'markdown', text: '[one](http://example.com/a(b))[two](https://example.com) ` **literal** `\n\n```\nunclosed' }).content;
  assert.equal(messagePayload({ text: 'https://example.com/a*b*c', format: 'markdown' }, 'Self').content, '<p><a href="https://example.com/a*b*c">https://example.com/a*b*c</a></p>');
  assert.equal(content[0].runs[0].link, 'http://example.com/a(b)');
  assert.equal(content[0].runs[1].link, 'https://example.com/');
  assert.equal(content[0].runs.at(-1).text, ' **literal** ');
  assert.deepEqual(content[0].runs.at(-1).marks, ['code']);
  assert.equal(contentText(content).split('\n').slice(-2).join('\n'), '```\nunclosed');
});
