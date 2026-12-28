// Makes Claude's edits in Word show up as suggestions (Track Changes).
(() => {
  /**
   * For one user request. Call before() and after() around every step that may change the document.
   * An empty document is left alone, because a new text full of insertion marks is hard to read.
   */
  function makeTracker(api) {
    let wanted; // decided at the first step, so one request is tracked completely or not at all
    let on = false;

    return {
      before: () => api.run(async (context) => {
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
        if (doc.changeTrackingMode !== 'Off') return; // the user already tracks changes
        doc.changeTrackingMode = 'TrackAll';
        await context.sync();
        on = true;
      }),

      async after() {
        if (!on) return;
        await api.run(async (context) => {
          context.document.changeTrackingMode = 'Off';
          await context.sync();
        });
        on = false;
      },
    };
  }

  globalThis.tracking = { makeTracker };
})();
