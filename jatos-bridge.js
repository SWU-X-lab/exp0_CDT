(function (root) {
    'use strict';

    const EXPERIMENT = 'exp0_CDT';
    const stages = new Set(['submitted', 'ended']);

    function componentContext(api) {
        const id = value => String(value ?? '');
        const context = { studyResultId: id(api.studyResultId), componentId: id(api.componentId), componentResultId: id(api.componentResultId) };
        if (!Object.values(context).every(value => /^\d+$/.test(value))) {
            throw new Error('JATOS result IDs are unavailable');
        }
        return Object.freeze(context);
    }

    function createBridge(api, storage, navigate) {
        const context = componentContext(api);
        const endApi = typeof api.endStudyWithoutRedirect === 'function' ? api.endStudyWithoutRedirect : api.endStudyAjax;
        if (typeof api.submitResultData !== 'function' || typeof endApi !== 'function') {
            throw new Error('JATOS result/finish APIs are unavailable');
        }
        // Reloadable creates a new component *result* after browser refresh. Study result
        // and component-definition IDs stay stable for this run, unlike the result epoch.
        const key = EXPERIMENT + ':jatos-final:' + context.studyResultId + ':' + context.componentId;
        const encoded = storage.getItem(key);
        let state = encoded ? JSON.parse(encoded) : null;
        if (state && (!state.sessionId || !stages.has(state.stage))) throw new Error('Invalid pending JATOS state');
        // Fail closed before opening the iframe if this browser does not allow scoped storage.
        if (!state) {
            storage.setItem(key, 'null');
            storage.removeItem(key);
        }
        let submitInFlight = null, endInFlight = null;
        let attemptedId = state?.sessionId || null;

        function mark(sessionId, stage) {
            state = { sessionId, stage, acknowledgedResultId: state?.acknowledgedResultId || context.componentResultId };
            storage.setItem(key, JSON.stringify(state));
        }

        function submit(payload) {
            const id = payload?.session?.sessionId;
            const order = payload?.session?.taskOrder;
            const tasks = payload?.tasks;
            const legalOrder = Array.isArray(order) && order.length === 2 && order[0] !== order[1] &&
                order.every(task => task === 'traditional' || task === 'compare');
            if (payload?.schemaVersion !== 1 || payload.experiment !== EXPERIMENT ||
                payload.status !== 'complete' || ![1, 2].includes(payload.session?.group) ||
                !id || !legalOrder || payload.jatos?.studyResultId !== context.studyResultId ||
                payload.jatos?.componentResultId !== context.componentResultId ||
                !Array.isArray(tasks) || tasks.length !== 2 ||
                tasks.some((task, i) => task.task !== order[i] || task.taskOrder !== i + 1 ||
                    task.status !== 'complete' || task.trialCount !== 60 || task.trials?.length !== 60)) {
                return Promise.reject(new Error('Only the validated complete formal payload for this run can be submitted'));
            }
            if (attemptedId && attemptedId !== id) return Promise.reject(new Error('This run is already bound to another session'));
            attemptedId = id;
            if (state?.stage === 'submitted' || state?.stage === 'ended') return Promise.resolve();
            if (!submitInFlight) {
                submitInFlight = Promise.resolve().then(() => api.submitResultData(payload))
                    .then(() => mark(id, 'submitted')).finally(() => { submitInFlight = null; });
            }
            return submitInFlight;
        }

        function end(success, message) {
            if (success !== true || !state) return Promise.reject(new Error('Result must be acknowledged before ending'));
            if (state.stage === 'ended') return Promise.resolve();
            if (!endInFlight) {
                endInFlight = Promise.resolve()
                    .then(() => endApi.call(api, true, message))
                    .then(() => mark(state.sessionId, 'ended')).finally(() => { endInFlight = null; });
            }
            return endInFlight;
        }

        return Object.freeze({ context, submit, end, navigate, get ended() { return state?.stage === 'ended'; } });
    }

    function checkedStage(request, componentUrl) {
        const stages = ['index.html', 'between-rest.html', 'traditional/index.html', 'compare/index.html'];
        const allowed = new Set(stages.map(name => new URL(name, componentUrl).href));
        const target = new URL(request, componentUrl);
        const clean = new URL(target);
        clean.search = '';
        if (target.hash || target.username || target.password || !allowed.has(clean.href)) {
            throw new Error('Stage is not a permitted study asset');
        }
        const seen = new Set();
        for (const [k, v] of target.searchParams) {
            const valid = (k === 'jatos' || k === 'merged') && v === '1'
                || k === 'phase' && v === 'done'
                || k === 'task' && (v === 'traditional' || v === 'compare')
                || k === 'pos' && (v === '1' || v === '2')
                || k === 'sid' && /^[A-Za-z0-9_-]{1,96}$/.test(v);
            if (!valid || seen.has(k)) throw new Error('Stage URL contains an unexpected parameter');
            seen.add(k);
        }
        return target;
    }

    function stageLoader(frame, status, retry) {
        const componentUrl = root.document.baseURI;
        let pending = null;
        let generation = 0;
        async function open(request) {
            let target;
            const current = ++generation;
            try {
                target = checkedStage(request, componentUrl);
                pending = target.href;
                retry.hidden = true;
                const response = await root.fetch(target.href, { credentials: 'same-origin', redirect: 'error', cache: 'no-store' });
                if (!response.ok || !response.headers.get('content-type')?.includes('text/html')) {
                    throw new Error('Stage HTML is unavailable');
                }
                const html = await response.text();
                if (current !== generation) return false;
                // JATOS applies a different generic CSP to raw study-asset HTML responses.
                // Render only known, same-origin repository pages in the trusted component frame.
                // Child documents receive their own deliberately narrow CSP.
                const doc = new root.DOMParser().parseFromString(html, 'text/html');
                for (const base of doc.querySelectorAll('base')) base.remove();
                const base = doc.createElement('base');
                base.href = target.href;
                const policy = doc.createElement('meta');
                policy.httpEquiv = 'Content-Security-Policy';
                policy.content = "default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self'; base-uri 'self'; form-action 'none'; connect-src 'none'; object-src 'none'";
                doc.head.prepend(policy, base);
                frame.addEventListener('load', () => {
                    if (current !== generation || frame.hidden) return;
                    // srcdoc replaces the child document, so restore keyboard focus for SPACE navigation.
                    frame.focus({ preventScroll: true });
                    frame.contentWindow?.focus();
                }, { once: true });
                frame.srcdoc = '<!doctype html>' + doc.documentElement.outerHTML;
                frame.hidden = false;
                status.hidden = true;
                pending = null;
                return true;
            } catch (error) {
                if (current !== generation) return false;
                frame.hidden = true;
                status.textContent = '无法载入当前 JATOS 实验页面。数据暂存不会被覆盖；请重试或联系主试。';
                status.hidden = false;
                retry.hidden = !pending;
                console.warn('[exp0_CDT] JATOS stage load failed:', error);
                return false;
            }
        }
        retry.addEventListener('click', () => { if (pending) void open(pending); });
        return open;
    }

    function boot() {
        const status = root.document.getElementById('jatos-status');
        const frame = root.document.getElementById('jatos-frame');
        const retry = root.document.getElementById('jatos-retry-route');
        const api = root.jatos;
        if (!api || typeof api.onLoad !== 'function') {
            status.textContent = '未加载 JATOS。请从 JATOS 的 Study 运行链接进入；本地版本请打开 index.html。';
            return;
        }
        const timer = root.setTimeout(() => {
            status.textContent = '尚未连接 JATOS。请不要开始实验，联系主试检查服务器。';
        }, 15000);
        try {
            api.onLoad(() => {
                root.clearTimeout(timer);
                try {
                    const navigate = stageLoader(frame, status, retry);
                    const bridge = createBridge(api, root.sessionStorage, navigate);
                    Object.defineProperty(root, 'Exp0Jatos', { value: bridge });
                    if (bridge.ended) {
                        status.textContent = '本次 JATOS 任务已完成。请勿重复开始。';
                        return;
                    }
                    void navigate('index.html?jatos=1');
                } catch (error) {
                    status.textContent = 'JATOS 会话未准备好或本地暂存不可用。请联系主试，不要继续。';
                    console.warn('[exp0_CDT] JATOS startup failed:', error);
                }
            });
        } catch (error) {
            root.clearTimeout(timer);
            status.textContent = '无法注册 JATOS 启动流程。请联系主试。';
            console.warn('[exp0_CDT] JATOS bootstrap failed:', error);
        }
    }

    if (typeof module !== 'undefined' && module.exports) module.exports = { createBridge, checkedStage };
    if (root.document) boot();
})(typeof window !== 'undefined' ? window : globalThis);
