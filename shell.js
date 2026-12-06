/*
 * exp0_CDT · 外壳控制
 * ------------------------------------------------------------------
 * 三种状态：
 *   · 默认：显示填写界面。校验后生成统一匿名编号、写入会话，按组别跳到第一个任务。
 *   · 任务 1 结束 → between-rest.html（30 秒强制休息）→ 任务 2。
 *   · index.html?phase=done：第二个任务已完成，显示结束语界面，并交给
 *     merged-export.js 做合并导出。
 *
 * 填写界面的字段、校验规则与 cdt_compare 保持一致；只把组别含义改为
 * 「1（T 组）= 先做 traditional 版；2（C 组）= 先做 compare 版」。
 */
(function (global) {
    'use strict';

    const M = global.CDTMerged;
    let recoverSession = null;

    function byId(id) { return global.document.getElementById(id); }

    function show(screenId) {
        const ids = ['setup-phase', 'done-phase'];
        for (let i = 0; i < ids.length; i++) {
            const el = byId(ids[i]);
            if (el) el.classList.toggle('hidden', ids[i] !== screenId);
        }
    }

    // 首页只接受 T/C 与 L/R；提交时转换为原程序使用的数字组别和映射值，
    // 这样任务顺序、试次逻辑和数据字段保持不变。
    function formValues() {
        const groupEl = byId('subGroup');
        const typeEl = byId('responseMapping');
        const groupLetter = groupEl ? String(groupEl.value || '').trim().toUpperCase() : '';
        const mappingLetter = typeEl ? String(typeEl.value || '').trim().toUpperCase() : '';
        return {
            groupLetter: groupLetter,
            mappingLetter: mappingLetter,
            group: groupLetter === 'T' ? '1' : groupLetter === 'C' ? '2' : '',
            mapping: mappingLetter === 'L' ? 'change-left' : mappingLetter === 'R' ? 'change-right' : ''
        };
    }

    const previewIds = new Map();

    function refreshHint() {
        const v = formValues(), id = byId('subjectID');
        const debug = M.normalizeDigits(id.value) === '00000';
        if (!debug && v.group && v.mapping) {
            id.readOnly = true;
        } else {
            id.readOnly = false;
        }
        id.value = formalSubjectId(v);
    }

    function formalSubjectId(v) {
        if (!v.group || !v.mapping) return '';
        const key = v.group + '|' + v.mapping;
        if (!previewIds.has(key)) previewIds.set(key, M.generateSubjectID(v.group, v.mapping));
        return previewIds.get(key);
    }

    function navigateToTask(url) {
        M.navigate(url);
    }

    function start() {
        const status = byId('shell-status');
        if (status) status.textContent = '';
        if (M.wantsJatos() && !M.jatosBridge()) {
            if (status) status.textContent = '未连接 JATOS，请从 JATOS 运行链接进入。';
            return;
        }
        const v = formValues();
        const debug = M.normalizeDigits(byId('subjectID').value) === '00000';
        const group = v.group || (Math.random() < 0.5 ? '1' : '2');
        const mapping = v.mapping || (Math.random() < 0.5 ? 'change-left' : 'change-right');
        if (!debug && (!v.group || !v.mapping)) {
            byId('setup-form').reportValidity();
            return;
        }
        const previous = M.readSession();
        if (M.jatosBridge() && previous && !previous.debugMode) return;
        if (previous && !previous.order.every(task => previous.tasks[task].done) &&
            !global.confirm('本浏览器还有未完成的会话。新开会话会覆盖暂存；请先让主试备份，再确认是否继续。')) return;
        const session = M.createSession({
            group: debug ? 0 : group,
            responseMapping: mapping,
            subjectID: debug ? '00000' : formalSubjectId(v),
            debugMode: debug,
            assignedGroup: group
        });
        try {
            M.writeSession(session);
            byId('start-btn').disabled = true;
            void navigateToTask(M.buildTaskUrl(session.order[0], 1, session.sessionId));
        } catch (error) {
            if (status) status.textContent = '无法写入本地会话，请联系主试。';
        }
    }

    function init() {
        if (!M) return;
        if (M.wantsJatos() && !M.jatosBridge()) {
            show('setup-phase');
            byId('shell-status').textContent = '未连接 JATOS，请从 JATOS 运行链接进入。';
            byId('start-btn').disabled = true;
            return;
        }
        const params = new URLSearchParams(M.routeUrl()?.search || '');
        if (params.get('phase') === 'done') {
            // 结束语界面只在第二个任务完成后显示；同时执行合并导出。
            const session = M.readSession();
            if (!session || session.sessionId !== params.get('sid') || !session.order.every(task => session.tasks[task].done)) {
                show('setup-phase');
                const error = byId('shell-status');
                if (error) error.textContent = '两项任务尚未完整完成，不能导出正式结果。';
            } else {
                show('done-phase');
                if (global.CDTMergedExport && typeof global.CDTMergedExport.run === 'function') {
                    global.CDTMergedExport.run();
                } else if (byId('done-local-status')) {
                    byId('done-local-status').textContent = '本地 Excel：合并导出模块未加载，请联系主试。';
                }
                return;
            }
        }

        show('setup-phase');
        const id = byId('subjectID');
        const updatePreview = () => {
            if (M.normalizeDigits(id.value) !== '00000') refreshHint();
        };
        byId('subGroup').addEventListener('change', updatePreview);
        byId('responseMapping').addEventListener('change', updatePreview);
        id.addEventListener('focus', () => id.select());
        id.addEventListener('input', () => {
            const value = M.normalizeDigits(id.value);
            if (/^0{0,5}$/.test(value)) id.value = value;
            else { refreshHint(); id.select(); }
        });
        id.addEventListener('blur', () => {
            if (M.normalizeDigits(id.value) !== '00000') refreshHint();
        });
        byId('setup-form').addEventListener('submit', event => {
            event.preventDefault();
        });
        document.addEventListener('keydown', event => {
            if (event.code !== 'Space' || event.repeat || !event.isTrusted || byId('setup-phase').classList.contains('hidden')) return;
            event.preventDefault();
            if (recoverSession) recoverSession();
            else if (!byId('start-btn').disabled) start();
        });
        const previous = M.jatosBridge() && M.readSession();
        if (previous && !previous.debugMode) {
            byId('start-btn').disabled = true;
            byId('shell-status').textContent = '本次 JATOS 会话已有暂存记录，请按 SPACE 恢复；不会另开被试记录。';
            const recover = byId('recover-btn');
            recover.classList.remove('hidden');
            recoverSession = () => {
                const pos = previous.order.findIndex(task => !previous.tasks[task].done);
                if (pos < 0) M.navigate(M.buildDoneUrl(previous.sessionId));
                else if (pos === 1 && !previous.interTaskRestCompleted) M.navigate(M.buildRestUrl(previous.sessionId));
                else void navigateToTask(M.buildTaskUrl(previous.order[pos], pos + 1, previous.sessionId));
            };
        }
        refreshHint();
    }

    if (typeof document !== 'undefined') {
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', init);
        } else {
            init();
        }
    }
})(typeof window !== 'undefined' ? window : globalThis);
