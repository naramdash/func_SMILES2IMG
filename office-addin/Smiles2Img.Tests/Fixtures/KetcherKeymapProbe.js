(function() {
    try {
        var res = {};
        res.defaultMode = window.getKeymapMode ? window.getKeymapMode() : '';
        res.defaultLabel = (document.getElementById('keymap-label') || {}).innerText || '';
        // 1. Toggle ChemDraw -> Ketcher -> ChemDraw
        window.toggleKeymapMode();
        res.afterToggleToKetcher = window.getKeymapMode();
        res.ketcherLabel = (document.getElementById('keymap-label') || {}).innerText || '';
        // Ctrl+Shift+K should NOT show our ChemDraw Clean Up toast in Ketcher mode
        var toastEl = document.getElementById('keymap-toast');
        if (toastEl) toastEl.textContent = '';
        window.dispatchEvent(new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }));
        res.ketcherModeDidNotToastCleanup = !(toastEl && (toastEl.textContent || '').indexOf('Clean Up Structure') >= 0);

        // Switch back to ChemDraw mode
        window.toggleKeymapMode();
        res.afterToggleBack = window.getKeymapMode();

        // 2. Spacebar in ChemDraw mode selects all, then deselects
        var ed = window.ketcher && window.ketcher.editor;
        if (ed && ed.selection) ed.selection(null);
        var evSpace1 = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
        window.dispatchEvent(evSpace1);
        var sel1 = ed && ed.selection ? ed.selection() : null;
        res.spaceSelectedCount = sel1 && sel1.atoms ? sel1.atoms.length : 0;
        var evSpace2 = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
        window.dispatchEvent(evSpace2);
        var sel2 = ed && ed.selection ? ed.selection() : null;
        res.spaceAfterDeselectCount = sel2 && sel2.atoms ? sel2.atoms.length : 0;

        // 3. Ctrl+Shift+K in ChemDraw mode triggers Clean Up Structure
        if (toastEl) toastEl.textContent = '';
        var evClean = new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true });
        window.dispatchEvent(evClean);
        res.ctrlShiftKPrevented = !!evClean.defaultPrevented;
        res.ctrlShiftKToast = toastEl ? (toastEl.textContent || '') : '';

        // 4. '?' opens offline shortcuts modal and Esc closes modal without closing editor
        var evHelp = new KeyboardEvent('keydown', { key: '?', shiftKey: true, bubbles: true, cancelable: true });
        window.dispatchEvent(evHelp);
        res.modalOpenedByQuestion = !!window.isShortcutsModalOpen();
        var evEscModal = new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true });
        window.dispatchEvent(evEscModal);
        res.modalClosedByEsc = !window.isShortcutsModalOpen();

        // 5. Typing guard: inside a focused text <input>, Space / ? / Ctrl+Shift+K are NOT intercepted
        var inp = document.createElement('input');
        inp.type = 'text';
        document.body.appendChild(inp);
        inp.focus();
        var evInSpace = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
        inp.dispatchEvent(evInSpace);
        var evInHelp = new KeyboardEvent('keydown', { key: '?', shiftKey: true, bubbles: true, cancelable: true });
        inp.dispatchEvent(evInHelp);
        var evInClean = new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true });
        inp.dispatchEvent(evInClean);
        res.inputGuardProtected = !evInSpace.defaultPrevented && !evInHelp.defaultPrevented && !evInClean.defaultPrevented && !window.isShortcutsModalOpen();
        inp.remove();

        if (window.chrome && window.chrome.webview) {
            window.chrome.webview.postMessage('keymapProbe:' + JSON.stringify(res));
        }
    } catch (err) {
        if (window.chrome && window.chrome.webview) {
            window.chrome.webview.postMessage('keymapProbe:' + JSON.stringify({ error: String(err) }));
        }
    }
})();
