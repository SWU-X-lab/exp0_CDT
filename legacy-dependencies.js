// The standalone experiment keeps its original optional Supabase backend.
// In the JATOS frame we do not even request that CDN script.
(function (g) {
    const base = new URL(g.document.baseURI || g.location.href);
    const flagged = base.searchParams.get('jatos') === '1' || new URLSearchParams(g.location.search).get('jatos') === '1';
    let bridge;
    try { if (g.parent !== g) bridge = g.parent.Exp0Jatos; } catch (_) { /* cross-origin parent */ }
    if (flagged || bridge) return;
    const fontOnly = g.document.currentScript?.hasAttribute('data-font-only') ?? false;
    const font = g.document.createElement('link');
    font.rel = 'stylesheet';
    font.href = 'https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap';
    g.document.head.appendChild(font);
    if (fontOnly) return;
    const script = g.document.createElement('script');
    script.src = 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2';
    script.async = true;
    // Static children and the consolidated export wait for this only on the legacy path.
    g.exp0LegacySupabaseReady = new Promise(resolve => {
        script.addEventListener('load', resolve, { once: true });
        script.addEventListener('error', resolve, { once: true });
        g.setTimeout(resolve, 10000);
    });
    g.document.head.appendChild(script);
})(window);
