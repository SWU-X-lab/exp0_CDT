/* Keep form submission under the experiment's Space-key controls. */
(function (global) {
    'use strict';
    function init() {
        global.document.getElementById('setup-form')?.addEventListener('submit', event => event.preventDefault());
    }
    if (global.document.readyState === 'loading') global.document.addEventListener('DOMContentLoaded', init);
    else init();
})(typeof window !== 'undefined' ? window : globalThis);
