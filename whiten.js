// Turns the quote marks around listed sentences white in a .docx. Runs entirely in the browser.
(function (root) {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const XML = 'http://www.w3.org/XML/1998/namespace';
  const PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
  const Q = '["\u201C\u201D\u201E\u201F]';
  // rPr children that the schema places before w:color
  const BEFORE_COLOR = new Set(['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike',
    'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden']);

  const isW = (n, name) => n && n.nodeType === 1 && n.namespaceURI === W && n.localName === name;
  // Every replacement is one character for one character, so offsets stay valid.
  const normalize = s => s.replace(/[\u2018\u2019]/g, "'").replace(/[\u2010\u2011]/g, '-');

  function parseSentences(text) {
    const out = [];
    for (const line of text.split(/\r?\n/)) {
      for (const part of line.split(new RegExp(`${Q}\\s*[,;]?\\s+${Q}|${Q}[,;]${Q}`))) {
        const s = part.trim().replace(new RegExp(`^${Q}`), '').replace(new RegExp(`${Q}\\s*[,;]?$`), '').trim();
        if (s && !out.includes(s)) out.push(s);
      }
    }
    return out;
  }

  function toRegex(sentence) {
    const core = normalize(sentence).replace(/[\s.,;:!?]+$/, '') || normalize(sentence);
    const body = core.split(/\s+/).map(w => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('\\s+');
    return new RegExp(`${Q}\\s*${body}[\\s.,;:!?]*${Q}`, 'g');
  }

  function ancestor(node, name) {
    let n = node.parentNode;
    while (n && !isW(n, name)) n = n.parentNode;
    return n;
  }
  function inFallback(node) {
    for (let n = node; n; n = n.parentNode) if (n.localName === 'Fallback') return true;
    return false;
  }

  // One entry per character. Tabs and breaks count as a space.
  function paragraphChars(p) {
    const chars = [];
    for (const el of Array.from(p.getElementsByTagNameNS(W, '*'))) {
      if (!isW(el.parentNode, 'r') || ancestor(el, 'p') !== p) continue;
      if (el.localName === 't') {
        const s = el.textContent;
        for (let i = 0; i < s.length; i++) chars.push({ ch: s[i], t: el, i });
      } else if (el.localName === 'tab' || el.localName === 'br' || el.localName === 'cr') {
        chars.push({ ch: ' ' });
      } else if (el.localName === 'noBreakHyphen') {
        chars.push({ ch: '-' });
      }
    }
    return chars;
  }

  function setText(t, s) {
    t.textContent = s;
    t.setAttributeNS(XML, 'xml:space', 'preserve');
  }

  function makeWhite(run) {
    const doc = run.ownerDocument;
    const prefix = run.prefix ? run.prefix + ':' : '';
    let rPr = Array.from(run.childNodes).find(n => isW(n, 'rPr'));
    if (!rPr) {
      rPr = doc.createElementNS(W, prefix + 'rPr');
      run.insertBefore(rPr, run.firstChild);
    }
    for (const n of Array.from(rPr.childNodes)) {
      // w14:textFill would override w:color
      if (isW(n, 'color') || n.localName === 'textFill') rPr.removeChild(n);
    }
    const color = doc.createElementNS(W, prefix + 'color');
    color.setAttributeNS(W, 'w:val', 'FFFFFF');
    const next = Array.from(rPr.childNodes).find(n =>
      n.nodeType === 1 && !(n.namespaceURI === W && BEFORE_COLOR.has(n.localName)));
    rPr.insertBefore(color, next || null);
  }

  // The original run keeps the text before the quote, so earlier offsets still work.
  function isolateQuote(t, i) {
    const run = t.parentNode, parent = run.parentNode, text = t.textContent;
    const rPr = Array.from(run.childNodes).find(n => isW(n, 'rPr'));
    const newRun = () => {
      const r = run.cloneNode(false);
      if (rPr) r.appendChild(rPr.cloneNode(true));
      return r;
    };
    const quote = newRun(), after = newRun();
    const qt = t.cloneNode(false);
    setText(qt, text[i]);
    quote.appendChild(qt);
    makeWhite(quote);

    const following = [];
    for (let n = t.nextSibling; n; n = n.nextSibling) following.push(n);
    if (i + 1 < text.length) {
      const at = t.cloneNode(false);
      setText(at, text.slice(i + 1));
      after.appendChild(at);
    }
    following.forEach(n => after.appendChild(n));

    const has = r => Array.from(r.childNodes).some(n => n.nodeType === 1 && !isW(n, 'rPr'));
    parent.insertBefore(quote, run.nextSibling);
    if (has(after)) parent.insertBefore(after, quote.nextSibling);
    if (i > 0) setText(t, text.slice(0, i)); else run.removeChild(t);
    if (!has(run)) parent.removeChild(run);
  }

  const allText = doc => Array.from(doc.getElementsByTagNameNS(W, 't')).map(t => t.textContent).join('');

  // ---- Reasons for "Not found". Only used to explain a miss, never to change the document. ----
  const ZERO_WIDTH = /[\u00AD\u200B-\u200D\u2060\uFEFF]/g;
  const isWordChar = c => !!c && /[\p{L}\p{N}]/u.test(c);
  const escapeRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  function looseRegex(sentence, chars, flags) {
    let core = normalize(sentence);
    if (chars) core = core.replace(ZERO_WIDTH, '');
    core = core.trim().replace(chars ? /[\s.,;:!?\u2026]+$/ : /[\s.,;:!?]+$/, '') || core.trim();
    let body = core.split(/\s+/).map(escapeRe).join('\\s+');
    if (chars) {
      body = body.replace(/\u2026|(?:\\\.){3}/g, '(?:\u2026|\\.{3})')
        .replace(/[-\u2012-\u2015\u2212]/g, '[-\u2012-\u2015\u2212]')
        .replace(new RegExp(Q, 'g'), Q);
    }
    return new RegExp(body, flags);
  }

  // How the text at [start, end) is quoted: 'quoted', 'part', 'other', 'oneSide' or 'none'.
  function quoteStatus(text, start, end) {
    const before = text.slice(0, start), after = text.slice(end);
    const open = new RegExp(`${Q}\\s*$`).test(before);
    const close = new RegExp(`^[\\s.,;:!?\u2026]*${Q}`).test(after);
    if (open && close) return 'quoted';
    if (/['\u2039\u203A\u00AB\u00BB\u201A]\s*$/.test(before) && /^[\s.,;:!?\u2026]*['\u2039\u203A\u00AB\u00BB]/.test(after)) return 'other';
    const marks = before.match(new RegExp(Q, 'g')) || [];
    const last = marks[marks.length - 1];
    const inside = last === '"' ? marks.filter(m => m === '"').length % 2 === 1 : !!last && last !== '\u201D';
    if (inside && new RegExp(Q).test(after)) return 'part';
    return open || close ? 'oneSide' : 'none';
  }

  function bestStatus(paras, sentence, chars, ignoreCase) {
    const order = ['quoted', 'part', 'other', 'oneSide', 'none'];
    const re = looseRegex(sentence, chars, ignoreCase ? 'gi' : 'g');
    let best = null;
    for (const p of paras) {
      const text = chars ? normalize(p.text).replace(ZERO_WIDTH, '') : normalize(p.text);
      for (const m of text.matchAll(re)) {
        const end = m.index + m[0].length;
        if ((isWordChar(m[0][0]) && isWordChar(text[m.index - 1])) ||
            (isWordChar(m[0][m[0].length - 1]) && isWordChar(text[end]))) continue;
        const s = quoteStatus(text, m.index, end);
        if (!best || order.indexOf(s) < order.indexOf(best)) best = s;
      }
    }
    return best;
  }

  const wordsOf = s => normalize(s).toLowerCase().match(/[\p{L}\p{N}']+/gu) || [];

  // The passage sharing the most words with the sentence, if it is close enough.
  function mostSimilar(paras, sentence) {
    const want = wordsOf(sentence);
    if (want.length < 3) return null;
    let best = null, bestScore = 0.7;
    for (const p of paras) {
      const pieces = p.text.split(new RegExp(Q)).concat(p.text.match(/[^.!?]+[.!?]*/g) || []);
      for (const piece of pieces) {
        const have = wordsOf(piece);
        const left = new Map();
        have.forEach(w => left.set(w, (left.get(w) || 0) + 1));
        let common = 0;
        for (const w of want) if (left.get(w)) { common++; left.set(w, left.get(w) - 1); }
        const score = 2 * common / (want.length + have.length);
        if (score > bestScore) { bestScore = score; best = piece.trim(); }
      }
    }
    return best && best.length > 200 ? best.slice(0, 200) + '\u2026' : best;
  }

  const QUOTE_REASONS = {
    part: 'It is only part of a longer quote. List everything between the quote marks on one line.',
    other: 'It uses single or other quote marks. Only double quote marks are changed.',
    oneSide: 'It has a double quote mark on one side only.',
    none: 'It is in the document, but without quote marks around it.'
  };

  function explainMiss(sentence, paras) {
    const passes = [
      [false, false, ''],
      [false, true, 'Capital letters differ from the document.'],
      [true, false, 'Dashes, dots or inner quote marks differ from the document.'],
      [true, true, 'Capital letters and dashes, dots or inner quote marks differ from the document.']
    ];
    for (const [chars, ignoreCase, difference] of passes) {
      const status = bestStatus(paras, sentence, chars, ignoreCase);
      if (status) return [difference, QUOTE_REASONS[status]].filter(Boolean).join(' ');
    }
    const parts = new Map();
    for (const p of paras) parts.set(p.part, (parts.get(p.part) || '') + ' ' + p.text);
    const joined = Array.from(parts.values(), text => ({ text }));
    if (bestStatus(joined, sentence, true, true)) return 'It runs across two or more paragraphs. A quote must sit within one paragraph.';
    const similar = mostSimilar(paras, sentence);
    if (similar) return `The wording differs. Similar text in the document: ${similar}`;
    return 'This text is not in the document. Check for a sentence split over two lines, a number at the start, or text inside an image or comment.';
  }

  function processXml(xml, sentences, counts, env, paras, part) {
    xml = xml.replace(/^\uFEFF/, '');
    const doc = new env.DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('The document contains XML that could not be read.');
    const before = allText(doc);
    const regexes = sentences.map(toRegex);
    let changed = false;
    for (const p of Array.from(doc.getElementsByTagNameNS(W, 'p'))) {
      const chars = paragraphChars(p);
      const raw = chars.map(c => c.ch).join('');
      const text = normalize(raw);
      if (!inFallback(p)) paras.push({ part, text: raw });
      const marks = new Set();
      regexes.forEach((re, k) => {
        for (const m of text.matchAll(re)) {
          marks.add(m.index);
          marks.add(m.index + m[0].length - 1);
          if (!inFallback(p)) counts[k]++;
        }
      });
      for (const pos of Array.from(marks).sort((a, b) => b - a)) {
        isolateQuote(chars[pos].t, chars[pos].i);
        changed = true;
      }
    }
    if (!changed) return null;
    if (allText(doc) !== before) throw new Error('Safety check failed: the text would have changed, so no file was made.');
    const decl = (xml.match(/^\s*<\?xml[^>]*\?>\s*/) || [''])[0];
    return decl + new env.XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^>]*\?>\s*/, '');
  }

  async function whitenDocx(data, sentences, env = root) {
    const zip = await env.JSZip.loadAsync(data);
    if (!zip.file('word/document.xml')) throw new Error('This is not a Word .docx file.');
    const counts = sentences.map(() => 0);
    const paras = [];
    for (const name of Object.keys(zip.files).filter(n => PARTS.test(n))) {
      const out = processXml(await zip.file(name).async('string'), sentences, counts, env, paras, name);
      if (out !== null) zip.file(name, out, { date: zip.files[name].date });
    }
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const results = sentences.map((sentence, i) => counts[i]
      ? { sentence, count: counts[i] }
      : { sentence, count: 0, reason: explainMiss(sentence, paras) });
    return { bytes, results };
  }

  const api = { parseSentences, whitenDocx };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.QuoteWhitener = api;
})(typeof window !== 'undefined' ? window : globalThis);
