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

  function processXml(xml, sentences, counts, env) {
    xml = xml.replace(/^\uFEFF/, '');
    const doc = new env.DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('The document contains XML that could not be read.');
    const before = allText(doc);
    const regexes = sentences.map(toRegex);
    let changed = false;
    for (const p of Array.from(doc.getElementsByTagNameNS(W, 'p'))) {
      const chars = paragraphChars(p);
      const text = normalize(chars.map(c => c.ch).join(''));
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
    for (const name of Object.keys(zip.files).filter(n => PARTS.test(n))) {
      const out = processXml(await zip.file(name).async('string'), sentences, counts, env);
      if (out !== null) zip.file(name, out, { date: zip.files[name].date });
    }
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return { bytes, results: sentences.map((sentence, i) => ({ sentence, count: counts[i] })) };
  }

  const api = { parseSentences, whitenDocx };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.QuoteWhitener = api;
})(typeof window !== 'undefined' ? window : globalThis);
