/* Native fullscreen at task start. The same-origin JATOS host survives stage changes. */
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
        const status = global.document.getElementById('instruction-fullscreen-status');
        if (status) status.textContent = '';
        if (isFullscreen()) return true;
        const doc = displayDocument();
        try {
            if (doc.documentElement.requestFullscreen) await doc.documentElement.requestFullscreen();
        } catch (_) { /* Keep the instructions visible so the participant can retry. */ }
        const ready = isFullscreen();
        if (!ready && status) status.textContent = '浏览器未进入全屏。请允许全屏后按 SPACE 重试，或使用支持全屏的 Chrome / Edge。';
        return ready;
    }

    global.CDTInstructionDisplay = { displayDocument, enter, isFullscreen };
})(typeof window !== 'undefined' ? window : globalThis);
