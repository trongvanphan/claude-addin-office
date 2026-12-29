// Makes Claude's edits in Word show up as suggestions (Track Changes).
(() => {
  // True from just before the pane turns tracking on until it is off again.
  let ours = false;

  // The same in browser storage, for a pane that is closed in the middle of a step.
  function mark(on) {
    try {
      const { url } = Office.context.document;
      if (!url) return;
      if (on) localStorage.setItem(`tracking-on:${url}`, '1');
      else localStorage.removeItem(`tracking-on:${url}`);
    } catch { /* storage is blocked: only a closed pane is affected */ }
  }
  const marked = () => { try { return Boolean(localStorage.getItem(`tracking-on:${Office.context.document.url}`)); } catch { return false; } };

  // Word may not answer at all, and then the chat must still go on.
  function soon(work) {
    let timer;
    const late = new Promise((_, reject) => { timer = setTimeout(() => reject(new Error('Word does not answer')), 15000); });
    return Promise.race([work, late]).finally(() => clearTimeout(timer));
  }

  /** Turns tracking off if the pane turned it on. */
  async function release(api) {
    if (!ours) return;
    await soon(api.run(async (context) => {
      context.document.changeTrackingMode = 'Off';
      await context.sync();
    }));
    ours = false;
    mark(false);
  }

  /** When the pane opens: cleans up after a pane that was closed during a step. */
  async function recover(api) {
    ours ||= marked();
    await release(api);
  }

  /**
   * For one user request. Call before() and after() around every step that may change the document.
   * An empty document is left alone, because a new text full of insertion marks is hard to read.
   */
  function makeTracker(api) {
    let wanted; // decided at the first step, so one request is tracked completely or not at all

    return {
      before: () => soon(api.run(async (context) => {
        const doc = context.document;
        if (wanted === undefined) {
          const first = doc.body.paragraphs.getFirst();
          const second = first.getNextOrNullObject();
          first.load('text');
          second.load('isNullObject');
          await context.sync();
          wanted = !second.isNullObject || Boolean(first.text.trim());
        }
        if (!wanted) return;
        doc.load('changeTrackingMode');
        await context.sync();
        if (doc.changeTrackingMode !== 'Off') return; // the user already tracks changes, or it is still on from the last step
        ours = true; // before the change, so it is undone even if the answer gets lost
        mark(true);
        doc.changeTrackingMode = 'TrackAll';
        await context.sync();
      })),
      after: () => release(api),
    };
  }

  globalThis.tracking = { makeTracker, release, recover };
})();
