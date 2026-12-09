// Save for a host that writes the workbook back where it came from (`onSaveFile`): the Save button before the ribbon's
// tabs, where Excel's Quick Access Toolbar has it, and Ctrl+S (Cmd+S) anywhere in the editor. Off without
// `onSaveFile` (`features.save` turns it on or off), and always for a read-only editor; off, Ctrl+S is left to the
// browser, as it was. The save itself, and whether the workbook has unsaved changes: files.js saveFile.
import { el } from './ribbonkit.js';

/** `env`: { root, state, options, files }. Returns { button, on(), show() }. */
export function createSave({ root, state, options, files }) {
  /** Whether Save is offered: `features.save` when the host set it, else when it gave `onSaveFile`; never read-only. */
  const on = () => !state.readOnly && (state.features.save ?? typeof options.onSaveFile === 'function');
  const button = el('button', { type: 'button', class: 'oxe-qat oxe-ico', 'data-icon': '💾', title: 'Save (Ctrl+S)', 'aria-label': 'Save',
    onmousedown: (e) => { e.preventDefault(); if (!state.saving) files.saveFile(); } });
  /** The button shown or not, and disabled with "Saving…" while a save runs. */
  function show() {
    button.hidden = !on();
    button.disabled = !!state.saving;
    button.title = state.saving ? 'Saving…' : 'Save (Ctrl+S)';
    button.setAttribute('aria-label', state.saving ? 'Saving…' : 'Save');
  }
  // (Caught before the sheet, the formula bar and the ribbon see it, so it works from each. While a cell is being
  // edited Excel's Save is greyed out: the key does nothing then, though the browser's own save is still kept away.)
  root.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.key.toLowerCase() !== 's' || !on()) return;
    e.preventDefault();
    e.stopPropagation();
    if (state.saving || state.editing?.editorOpen || !state.workbook) return;
    files.saveFile();
  }, true);
  show();
  return { button, on, show };
}
