import { linkedText } from './linkify.js';

// A deliberately small Markdown subset. Output is data, never caller HTML.
function inlineLink(text) {
  const start = text.match(/^(!?)\[([^\]\n]+)\]\(/);
  if (!start) return null;
  let depth = 1;
  for (let i = start[0].length; i < text.length; i++) {
    if (/\s/.test(text[i])) return null;
    if (text[i] === '(') depth++;
    if (text[i] === ')' && --depth === 0) return [text.slice(0, i + 1), start[1], start[2], text.slice(start[0].length, i)];
  }
  return null;
}

function inline(text, marks = [], depth = 0) {
  const runs = [];
  const append = (value, selected = marks, link) => {
    if (!value) return;
    const previous = runs.at(-1);
    if (previous && !link && !previous.link && JSON.stringify(previous.marks ?? []) === JSON.stringify(selected)) previous.text += value;
    else runs.push({ text: value, ...(selected.length ? { marks: selected } : {}), ...(link ? { link } : {}) });
  };
  if (depth > 12) return [{ text, marks }];
  let position = 0;
  while (position < text.length) {
    const rest = text.slice(position);
    // Leave bare URLs intact for the existing renderer's URL detection.
    if (/^https?:\/\//i.test(rest) && !/\w/.test(text[position - 1] ?? '')) {
      const bare = linkedText(rest)[0];
      if (bare?.link) { append(bare.text); position += bare.text.length; continue; }
    }
    const link = inlineLink(rest);
    if (link) {
      let safe = false;
      try { const url = new URL(link[3]); safe = !link[1] && ['http:', 'https:'].includes(url.protocol) && !url.username && !url.password && link[3].length <= 2000; } catch {}
      if (safe) runs.push(...inline(link[2], marks, depth + 1).map(run => ({ ...run, link: link[3] })));
      else append(link[0]);
      position += link[0].length; continue;
    }
    const delimiter = ['`', '**', '~~', '*', '_'].find(value => rest.startsWith(value));
    if (delimiter && !(delimiter === '_' && /[\p{L}\p{N}]/u.test(text[position - 1] ?? ''))) {
      const end = text.indexOf(delimiter, position + delimiter.length);
      if (end > position + delimiter.length && (delimiter === '`' || !/\s/.test(text[position + delimiter.length]) && !/\s/.test(text[end - 1]))) {
        const value = text.slice(position + delimiter.length, end);
        const mark = { '`': 'code', '**': 'bold', '~~': 'strike', '*': 'italic', '_': 'italic' }[delimiter];
        const selected = [...new Set([...marks, mark])];
        if (mark === 'code') append(value, selected);
        else runs.push(...inline(value, selected, depth + 1));
        position = end + delimiter.length; continue;
      }
    }
    append(text[position++]);
  }
  return runs;
}

export function markdownContent(text) {
  const blocks = [], lines = text.replace(/\r\n?/g, '\n').split('\n');
  const paragraph = (value, marks) => blocks.push({ type: 'paragraph', runs: marks ? [{ text: value, marks }] : inline(value) });
  for (let i = 0; i < lines.length;) {
    if (!lines[i].trim()) { i++; continue; }
    if (/^\s*(```|~~~)/.test(lines[i])) {
      const fence = lines[i].trim().slice(0, 3), start = i++;
      const code = [];
      while (i < lines.length && !lines[i].startsWith(fence)) code.push(lines[i++]);
      if (i < lines.length) { i++; paragraph(code.join('\n') || lines[start], ['code']); }
      else paragraph(lines.slice(start).join('\n'));
      continue;
    }
    const chunk = [];
    while (i < lines.length && lines[i].trim() && !/^\s*(```|~~~)/.test(lines[i])) chunk.push(lines[i++]);
    // Tables, images and nested lists remain readable literal text.
    if (chunk.some(line => /\|.*\||!\[|^\s+(?:[-*]|\d+\.)\s|^>\s*>/.test(line))) { paragraph(chunk.join('\n'), []); continue; }
    for (let j = 0; j < chunk.length;) {
      const line = chunk[j], heading = line.match(/^#{1,6}\s+(.+)$/);
      if (heading) { paragraph(heading[1], ['bold']); j++; continue; }
      const kind = value => /^[-*] /.test(value) ? 'bulletedList' : /^\d+\. /.test(value) ? 'numberedList' : /^> /.test(value) ? 'quote' : 'paragraph';
      const type = kind(line), group = [];
      do { group.push(chunk[j++]); } while (j < chunk.length && kind(chunk[j]) === type && !/^#{1,6}\s/.test(chunk[j]));
      if (type.endsWith('List')) blocks.push({ type, items: group.map(value => inline(value.replace(/^(?:[-*]|\d+\.) /, '') || ' ')) });
      else blocks.push({ type, runs: inline(group.map(value => type === 'quote' ? value.slice(2) : value).join('\n') || ' ') });
    }
  }
  return blocks;
}
