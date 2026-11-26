import DOMPurify from 'dompurify';
import katex from 'katex';
import { Marked } from 'marked';

export function escapeHtml(str: string): string {
  return (str || '').replace(/[&<>"']/g, (m) => {
    switch (m) {
      case '&':
        return '&amp;';
      case '<':
        return '&lt;';
      case '>':
        return '&gt;';
      case '"':
        return '&quot;';
      case "'":
        return '&#39;';
      default:
        return m;
    }
  });
}

export function stripOfficeEdit(txt: string): string {
  return (txt || '')
    .replace(/<office_query\b[\s\S]*?<\/office_query>/gi, '')
    .replace(/<office_query\b[\s\S]*$/gi, '')
    .replace(/<office_script\b[\s\S]*?<\/office_script>/gi, '')
    .replace(/<office_script\b[\s\S]*$/gi, '')
    .replace(/<office_edit\b[\s\S]*?<\/office_edit>/gi, '')
    .replace(/<office_edit\b[\s\S]*$/gi, '')
    .trim();
}

const mdRenderer = (() => {
  const instance = new Marked({ gfm: true, breaks: true });
  instance.use({
    renderer: {
      table(token) {
        const headerHtml = token.header.map((cell) => this.tablecell(cell)).join('');
        const bodyHtml = token.rows
          .map((row) => `<tr>${row.map((cell) => this.tablecell(cell)).join('')}</tr>`)
          .join('');
        const tbody = bodyHtml ? `<tbody>${bodyHtml}</tbody>` : '';
        return `<div class="md-table-wrap"><table><thead><tr>${headerHtml}</tr></thead>${tbody}</table></div>`;
      },
      link(token) {
        const href = token.href || '';
        const text = this.parser.parseInline(token.tokens);
        const titleAttr = token.title ? ` title="${escapeHtml(token.title)}"` : '';
        return `<a href="${escapeHtml(href)}"${titleAttr} target="_blank" rel="noopener noreferrer">${text}</a>`;
      }
    }
  });
  return instance;
})();

interface MathSegment {
  tex: string;
  displayMode: boolean;
}

function findUnescapedDelim(src: string, start: number, delim: string, stopOnBlankLine: boolean): number {
  let i = start;
  while (i < src.length) {
    if (src[i] === '\\') {
      i += 2;
      continue;
    }
    if (stopOnBlankLine && src[i] === '\n' && src[i + 1] === '\n') {
      return -1;
    }
    if (src.startsWith(delim, i)) {
      return i;
    }
    i += 1;
  }
  return -1;
}

function findInlineDollarClose(src: string, start: number): number {
  let i = start;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '\\') {
      i += 2;
      continue;
    }
    if (ch === '\n') {
      return -1;
    }
    if (ch === '$') {
      if (src[i + 1] === '$') {
        return -1;
      }
      const nextAfterClose = src[i + 1];
      if (nextAfterClose && /[0-9]/.test(nextAfterClose)) {
        return -1;
      }
      if (i > start && !/\s/.test(src[i - 1])) {
        return i;
      }
      return -1;
    }
    i += 1;
  }
  return -1;
}

function extractMathSegments(src: string): { text: string; segments: MathSegment[] } {
  const segments: MathSegment[] = [];
  let out = '';
  let i = 0;
  const n = src.length;

  const addPlaceholder = (tex: string, displayMode: boolean) => {
    const id = segments.length;
    segments.push({ tex, displayMode });
    return displayMode ? `KATEXDISP${id}ENDPH` : `KATEXINL${id}ENDPH`;
  };

  const isLineStart = (idx: number) => idx === 0 || src[idx - 1] === '\n';

  while (i < n) {
    // 1. Skip fenced code blocks (``` or ~~~) so math inside code stays literal.
    if (isLineStart(i)) {
      let indent = 0;
      while (indent < 3 && i + indent < n && src[i + indent] === ' ') indent++;
      const ch = src[i + indent];
      if (ch === '`' || ch === '~') {
        let fenceLen = 0;
        while (i + indent + fenceLen < n && src[i + indent + fenceLen] === ch) fenceLen++;
        if (fenceLen >= 3) {
          const fence = ch.repeat(fenceLen);
          const lineEnd = src.indexOf('\n', i);
          let pos = lineEnd === -1 ? n : lineEnd + 1;
          let closeIdx = -1;
          while (pos < n) {
            const nextNl = src.indexOf('\n', pos);
            const line = src.slice(pos, nextNl === -1 ? n : nextNl).trim();
            if (line.startsWith(fence) && line.slice(fenceLen).trim() === '') {
              closeIdx = nextNl === -1 ? n : nextNl + 1;
              break;
            }
            if (nextNl === -1) break;
            pos = nextNl + 1;
          }
          const end = closeIdx === -1 ? n : closeIdx;
          out += src.slice(i, end);
          i = end;
          continue;
        }
      }
    }

    // 2. Skip inline code spans (`...`).
    if (src[i] === '`') {
      let ticks = 0;
      while (i + ticks < n && src[i + ticks] === '`') ticks++;
      const needle = '`'.repeat(ticks);
      let search = i + ticks;
      let matchedEnd = -1;
      while (search < n) {
        const idx = src.indexOf(needle, search);
        if (idx === -1) break;
        if (src[idx - 1] !== '`' && src[idx + ticks] !== '`') {
          matchedEnd = idx + ticks;
          break;
        }
        search = idx + 1;
      }
      const end = matchedEnd === -1 ? n : matchedEnd;
      out += src.slice(i, end);
      i = end;
      continue;
    }

    // 3. Handle backslash escapes and \(...\) / \[...\] math delimiters.
    if (src[i] === '\\' && i + 1 < n) {
      const next = src[i + 1];
      if (next === '(' || next === '[') {
        const isDisplay = next === '[';
        const closeDelim = isDisplay ? '\\]' : '\\)';
        const closeIdx = findUnescapedDelim(src, i + 2, closeDelim, !isDisplay);
        if (closeIdx !== -1) {
          const tex = src.slice(i + 2, closeIdx);
          if (tex.trim()) {
            out += addPlaceholder(tex, isDisplay);
            i = closeIdx + 2;
            continue;
          }
        }
      }
      out += src[i] + next;
      i += 2;
      continue;
    }

    // 4. Display math $$...$$
    if (src[i] === '$' && src[i + 1] === '$') {
      const closeIdx = findUnescapedDelim(src, i + 2, '$$', false);
      if (closeIdx !== -1) {
        const tex = src.slice(i + 2, closeIdx);
        if (tex.trim()) {
          out += addPlaceholder(tex, true);
          i = closeIdx + 2;
          continue;
        }
      }
      out += '$$';
      i += 2;
      continue;
    }

    // 5. Inline math $...$ (avoid matching currency like "$100 và $200")
    if (src[i] === '$') {
      const afterOpen = src[i + 1];
      if (afterOpen && !/\s/.test(afterOpen)) {
        const closeIdx = findInlineDollarClose(src, i + 1);
        if (closeIdx !== -1) {
          const tex = src.slice(i + 1, closeIdx);
          if (tex.trim()) {
            out += addPlaceholder(tex, false);
            i = closeIdx + 1;
            continue;
          }
        }
      }
      out += '$';
      i += 1;
      continue;
    }

    out += src[i];
    i += 1;
  }

  return { text: out, segments };
}

function renderLatexSegment(tex: string, displayMode: boolean): string {
  try {
    return katex.renderToString(tex.trim(), {
      displayMode,
      throwOnError: false,
      strict: 'ignore'
    });
  } catch {
    const delim = displayMode ? '$$' : '$';
    return `<span class="md-math-raw">${escapeHtml(delim + tex + delim)}</span>`;
  }
}

export function renderMarkdownHtml(md: string): string {
  if (!md) return '';
  const normalized = String(md).replace(/\r\n/g, '\n');
  const { text, segments } = extractMathSegments(normalized);
  const parsed = mdRenderer.parse(text, { async: false });
  let html = DOMPurify.sanitize(typeof parsed === 'string' ? parsed : '', {
    ADD_ATTR: ['target', 'rel', 'start']
  });

  if (segments.length > 0) {
    html = html.replace(/<p>\s*KATEXDISP(\d+)ENDPH\s*<\/p>/g, (_, idx) => {
      const seg = segments[Number(idx)];
      return seg ? `<div class="md-math-block">${renderLatexSegment(seg.tex, true)}</div>` : '';
    });
    html = html.replace(/KATEXDISP(\d+)ENDPH/g, (_, idx) => {
      const seg = segments[Number(idx)];
      return seg ? `<div class="md-math-block">${renderLatexSegment(seg.tex, true)}</div>` : '';
    });
    html = html.replace(/KATEXINL(\d+)ENDPH/g, (_, idx) => {
      const seg = segments[Number(idx)];
      return seg ? renderLatexSegment(seg.tex, false) : '';
    });
  }

  return html;
}
