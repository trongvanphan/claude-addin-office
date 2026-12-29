// Decides which steps the user is asked about. This saves clicks; it is not a security barrier,
// because code can always be written in a way that a text search does not see.
(() => {
  const DELETES = /\bdelete\b|\breplaces\s*:|\.(clear\w*|deleteText|removeDuplicates|replaceAll|acceptAll|rejectAll|acceptAllChanges|rejectAllChanges|convertToRange|close)\(/;
  const HIDDEN_CALL = /\]\s*\(|\beval\b|\bFunction\s*\(|\bconstructor\b/; // x['delete'](), x[name]()
  const REGEX = /(?<=(?:[(=,:]|=>|\breturn)\s*)\/(?![*/])(?:\\.|\[(?:\\.|[^\]\\\n])*\]|[^/\\\n[])+\//g; // /[A-Z](\d+)/ is no call
  // Track Changes does not cover these.
  const NOT_TRACKED = /\.(acceptAll\w*|rejectAll\w*|accept|close)\(|(?<!\bPromise)\.reject\(|\bcomments?\b[^;\n]*\.delete\(/i;

  const SWITCHES_TRACKING = /\bchangeTrackingMode\b['"]?\s*\]?\s*=(?!=)|(?:\.set|\bObject\.assign)\([^;]*\bchangeTrackingMode\s*:/;
  const REPLACES_ALL = /(?:\bdocument\.|(?<![\w$.]))body\.insert\w+\([^;]*,\s*(?:['"]Replace['"]|[\w.]*\bInsertLocation\.replace\b)/;
  // The security policy of the page covers neither Office's own browser windows nor what a document loads.
  // Pictures that are part of the code or come from an attached file load nothing.
  const WEB = /\b(openBrowserWindow|displayDialogAsync)\b|\b(?:WEBSERVICE|IMAGE)\s*\(|<img\b(?![^>]*(?:\bdata:|dataUrl))/;

  // Where the expression that ends at `end` begins: names, dots and whole (...) or [...] parts.
  function startOf(code, end) {
    let i = end;
    for (let depth = 0; i > 0; i--) {
      const c = code[i - 1];
      if (c === ')' || c === ']') depth++;
      else if (c === '(' || c === '[') { if (!depth--) break; }
      else if (!depth && !/[\w$.?!]/.test(c) && !(/\s/.test(c) && /^\s*\??\./.test(code.slice(i, end)))) break;
    }
    return i;
  }

  // Follows the code back to what the expression that ends at `end` is: 'slide', 'shape' or '' (unknown).
  function kindOf(code, end, hops = 6) {
    let chain = code.slice(startOf(code, end), end);
    for (let before; before !== chain;) { before = chain; chain = chain.replace(/\([^()]*\)|\[[^[\]]*\]/g, ''); }
    const kind = chain.match(/slide|shape/gi)?.at(-1).toLowerCase();
    const name = chain.match(/^[\w$]+/)?.[0];
    if (kind || !name || !hops) return kind || '';
    // Where the name comes from: `name = ...`, `for (name of ...)` or `....forEach((name) => `, also with [i, name] or function (name)
    const n = name.replace(/\$/g, '\\$&');
    const origins = [
      ...[...code.slice(0, end).matchAll(new RegExp(`(?<![\\w$.])${n}\\s*=(?![=>])`, 'g'))].map((m) => {
        const from = m.index + m[0].length;
        return [m.index, from + code.slice(from).match(/^(?:[^;\n]|\n\s*\??\.)*/)[0].trimEnd().length];
      }),
      ...[...code.slice(0, end).matchAll(new RegExp(`(?<![\\w$.])${n}\\s*\\]?\\s+of\\s+`, 'g'))].map((m) => {
        const from = m.index + m[0].length;
        let depth = 0, to = from;
        for (; to < code.length; to++) { if (code[to] === '(') depth++; else if (code[to] === ')' && !depth--) break; }
        return [m.index, to];
      }),
      ...[...code.slice(0, end).matchAll(new RegExp(`\\((?:\\s*async\\b)?\\s*\\(?\\s*${n}\\s*(?:,[^()]*)?\\)?\\s*=>|\\(\\s*(?:async\\s+)?function\\b[^()]*\\(\\s*${n}\\s*[,)]`, 'g'))].map((m) => [m.index, m.index]),
    ].filter(([at]) => at < end).sort((a, b) => b[0] - a[0]);
    return origins.length ? kindOf(code, origins[0][1], hops - 1) : '';
  }

  function deletesSlide(code) {
    return [...code.matchAll(/\??\.\s*delete\s*\(\s*\)/g)].some((m) => {
      const kind = kindOf(code, m.index);
      return kind === 'slide' || (!kind && !/shape/i.test(code));
    });
  }

  /**
   * Returns why the user should be asked, or null.
   * `warning` is what Claude says itself. `undoable` means the deck can be restored or edits are tracked.
   */
  function findRisk({ code, warning }, { host, undoable }) {
    if (warning?.trim()) return warning.trim();
    if (HIDDEN_CALL.test(code.replace(REGEX, ' '))) return 'This step calls something that cannot be checked beforehand.';
    if (WEB.test(code)) return 'This step contacts a web site. Text from this file could be sent there.';
    if (host === 'Word' && SWITCHES_TRACKING.test(code)) return 'This step switches Track Changes, so its edits may not become suggestions.';
    if (undoable && host === 'Word') return NOT_TRACKED.test(code) ? 'This step does something that Track Changes cannot undo.' : null;
    if (undoable && host === 'PowerPoint') return deletesSlide(code) ? 'This step deletes a slide.' : null;
    return DELETES.test(code) || REPLACES_ALL.test(code) ? 'This step deletes or clears something.' : null;
  }

  globalThis.risk = { findRisk };
})();
