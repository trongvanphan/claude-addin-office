// Decides which steps the user is asked about. This saves clicks; it is not a security barrier,
// because code can always be written in a way that a text search does not see.
(() => {
  const DELETES = /\bdelete\b|\.(clear|deleteText|removeDuplicates|replaceAll|acceptAll|rejectAll|acceptAllChanges|rejectAllChanges|convertToRange|close)\(/;
  const HIDDEN_CALL = /\]\s*\(|\beval\b|\bFunction\b|\bconstructor\b/; // x['delete'](), x[name]()
  const DELETES_SLIDE = /\bslides?(\.getItem(At)?\([^)]*\)|\.items\[[^\]]*\]|\w*)?\.delete\(/i;

  /**
   * Returns why the user should be asked, or null.
   * `warning` is what Claude says itself. `undoable` means the deck can be restored or edits are tracked.
   */
  function findRisk({ code, warning }, { host, undoable }) {
    if (warning?.trim()) return warning.trim();
    if (HIDDEN_CALL.test(code)) return 'This step calls something that cannot be checked beforehand.';
    if (undoable && host === 'Word') return null;
    if (undoable && host === 'PowerPoint') return DELETES_SLIDE.test(code) ? 'This step deletes a slide.' : null;
    return DELETES.test(code) ? 'This step deletes or clears something.' : null;
  }

  globalThis.risk = { findRisk };
})();
