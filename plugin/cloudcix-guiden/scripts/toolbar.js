// Keeps the editor's toolbar open. The editor collapses its toolbar when one of its tabs is double-clicked, and two
// quick clicks on a tab are a double-click. Once collapsed, each click on a tab floats the toolbar over the top of
// the page and of the side panels, Guiden's among them, and the editor remembers that in the browser for every
// document. People do it by accident and can't tell what happened.
//
// Guiden's background frame is on the editor's own address, so it can reach the editor's page. It stops a
// double-click on the tabs from reaching the editor, and opens a toolbar that is already collapsed, once: after that
// someone who collapses it from the View tab keeps it that way.
(function (global) {
  "use strict";
  const OPENED = "guiden-toolbar-opened";

  // Returns false while the editor has not drawn its tabs yet, and true once the double-click is stopped.
  function keepToolbarOpen(doc, storage) {
    const tabs = doc.querySelector("#toolbar .tabs");
    // The tab that is open, so that nothing changes but the toolbar. Never the File tab (x-lone), which opens the
    // file menu and collapses nothing
    const tab =
      tabs && (tabs.querySelector(".ribtab.active:not(.x-lone) a") || tabs.querySelector(".ribtab:not(.x-lone) a"));
    if (!tab) return false;
    if (doc.querySelector("#toolbar .toolbar.folded") && !storage.getItem(OPENED)) {
      // The editor's own way to open it again: a click on a tab and then a double-click on the same one. It takes
      // no notice of a double-click that no click came before
      ["click", "dblclick"].forEach(type =>
        tab.dispatchEvent(new doc.defaultView.MouseEvent(type, { bubbles: true, cancelable: true }))
      );
    }
    storage.setItem(OPENED, "1");
    // On the way down to the tab, before the editor's own listener hears it
    tabs.addEventListener(
      "dblclick",
      event => {
        event.stopImmediatePropagation();
        event.preventDefault();
      },
      true
    );
    return true;
  }

  global.Guiden = global.Guiden || {};
  global.Guiden.keepToolbarOpen = keepToolbarOpen;

  // The tabs are drawn a moment after the plugin starts. If the editor's page can't be reached (another address,
  // another version's layout), nothing is done and nothing breaks.
  if (global.parent && global.parent !== global) {
    let tries = 0;
    const timer = setInterval(() => {
      tries += 1;
      let done = true;
      try {
        done = keepToolbarOpen(global.parent.document, global.localStorage);
      } catch (_) {}
      if (done || tries >= 120) clearInterval(timer);
    }, 500);
  }
})(window);
