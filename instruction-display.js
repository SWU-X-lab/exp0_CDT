/* Native fullscreen for text instructions. The same-origin JATOS host survives stage changes. */
(function (global) {
    'use strict';

    function displayDocument() {
        try {
            if (global.CDTMerged?.jatosBridge?.()) return global.parent.document;
        } catch (_) { /* standalone or unavailable parent */ }
        return global.document;
    }

    function isFullscreen() {
        const doc = displayDocument();
        return doc.fullscreenElement === doc.documentElement;
    }

    async function enter() {
        if (isFullscreen()) return true;
        const doc = displayDocument();
        if (!doc.documentElement.requestFullscreen) return false;
        try {
            await doc.documentElement.requestFullscreen();
            return isFullscreen();
        } catch (_) { return false; }
    }

    function bind() {
        const doc = displayDocument();
        const local = global.document;
        const gate = local.getElementById('instruction-fullscreen-gate');
        const content = local.getElementById('instruction-content');
        const button = local.getElementById('instruction-fullscreen-button');
        const status = local.getElementById('instruction-fullscreen-status');
        const start = local.getElementById('merged-instructions-start');
        if (!gate || !content || !button || !status) return;

        function sync() {
            const ready = isFullscreen();
            gate.hidden = ready;
            content.hidden = !ready;
            if (ready && local.activeElement === button) start?.focus?.({ preventScroll: true });
        }

        button.addEventListener('click', async event => {
            if (!event.isTrusted || isFullscreen()) return;
            button.disabled = true;
            status.textContent = '';
            try {
                if (!(await enter())) throw new Error('Full screen did not activate');
                sync();
                start?.focus?.({ preventScroll: true });
            } catch (_) {
                status.textContent = '浏览器未进入全屏。请允许全屏后重试，或使用支持全屏的 Chrome / Edge。';
            } finally {
                button.disabled = false;
            }
        });
        doc.addEventListener('fullscreenchange', sync);
        global.addEventListener('pagehide', () => doc.removeEventListener('fullscreenchange', sync), { once: true });
        sync();
    }

    global.CDTInstructionDisplay = { bind, displayDocument, enter, isFullscreen };
})(typeof window !== 'undefined' ? window : globalThis);
