(function (root) {
    'use strict';

    const EXPERIMENT = 'exp0_CDT';
    const stages = new Set(['submitted', 'ended']);

    function componentContext(api) {
        const id = value => String(value ?? '');
        const context = { studyResultId: id(api.studyResultId), componentResultId: id(api.componentResultId) };
        if (!/^\d+$/.test(context.studyResultId) || !/^\d+$/.test(context.componentResultId)) {
            throw new Error('JATOS result IDs are unavailable');
        }
        return Object.freeze(context);
    }

    function createBridge(api, storage) {
        const context = componentContext(api);
        const endApi = typeof api.endStudyWithoutRedirect === 'function' ? api.endStudyWithoutRedirect : api.endStudyAjax;
        if (typeof api.submitResultData !== 'function' || typeof endApi !== 'function') {
            throw new Error('JATOS result/finish APIs are unavailable');
        }
        const key = EXPERIMENT + ':jatos-final:' + context.studyResultId + ':' + context.componentResultId;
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
            state = { sessionId, stage };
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

        return Object.freeze({ context, submit, end, get ended() { return state?.stage === 'ended'; } });
    }

    function boot() {
        const status = root.document.getElementById('jatos-status');
        const frame = root.document.getElementById('jatos-frame');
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
                    const bridge = createBridge(api, root.sessionStorage);
                    Object.defineProperty(root, 'Exp0Jatos', { value: bridge });
                    if (bridge.ended) {
                        status.textContent = '本次 JATOS 任务已完成。请勿重复开始。';
                        return;
                    }
                    frame.src = 'index.html?jatos=1';
                    frame.hidden = false;
                    status.hidden = true;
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

    if (typeof module !== 'undefined' && module.exports) module.exports = { createBridge };
    if (root.document) boot();
})(typeof window !== 'undefined' ? window : globalThis);
