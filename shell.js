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

    function byId(id) { return global.document.getElementById(id); }

    function show(screenId) {
        const ids = ['setup-phase', 'done-phase'];
        for (let i = 0; i < ids.length; i++) {
            const el = byId(ids[i]);
            if (el) el.classList.toggle('hidden', ids[i] !== screenId);
        }
    }

    // 预览编号缓存：同一组输入只生成一次，开始实验时复用，
    // 保证界面上看到的编号与最终写入会话、导出文件的编号完全一致。
    let previewKey = '';
    let previewSubjectID = '';

    function formValues() {
        const groupEl = byId('subGroup');
        const mapEl = byId('responseMapping');
        const codeEl = byId('participantCode');
        const group = M.normalizeDigits(groupEl ? groupEl.value : '');
        const mapping = mapEl ? String(mapEl.value || '').trim() : '';
        const code = codeEl ? codeEl.value.trim() : '';
        return {
            group: group,
            mapping: mapping,
            code: code,
            key: [group, mapping, code].join('|')
        };
    }

    // 输入变化时预览统一匿名编号（生成规则见 merged-session.js）：
    // 组别字母 T/C + 左右映射字母 L/R + 5 位随机数字。
    function refreshSubjectIDPreview() {
        const idEl = byId('subjectID');
        const hint = byId('shell-order-hint');
        const v = formValues();
        if (v.key !== previewKey) {
            previewKey = v.key;
            previewSubjectID = M.resolveSubjectID(v.group, v.code, v.mapping);
        }
        if (idEl) idEl.value = v.group ? previewSubjectID : '';
        if (!hint) return;

        const ml = M.mappingLetter(v.mapping);
        const mapText = ml ? '，映射 ' + ml + '（' + (v.mapping === 'change-left' ? '左' : '右') + '）' : '';
        if (v.group === '1') {
            hint.textContent = '组别 1（T 组）：先做 traditional 版，再做 compare 版' + mapText +
                '；编号以 T 开头。两任务间强制休息 30 秒，全部完成后出现结束语并合并为一个 Excel 一起导出。';
        } else if (v.group === '2') {
            hint.textContent = '组别 2（C 组）：先做 compare 版，再做 traditional 版' + mapText +
                '；编号以 C 开头。两任务间强制休息 30 秒，全部完成后出现结束语并合并为一个 Excel 一起导出。';
        } else if (v.group === '0') {
            hint.textContent = '组别 0：调试模式；两个任务各 8 试次，按默认顺序进行，数据不上传云端；任务间休息可按 SPACE 跳过。';
        } else {
            hint.textContent = '两个任务将按组别依次进行，全部完成后出现结束语并合并为一个 Excel 一起导出。';
        }
    }

    function start() {
        const form = byId('setup-form');
        if (form && !form.reportValidity()) return;

        const v = formValues();
        const group = v.group;
        if (!M.isValidGroup(group)) {
            alert('组别填写有误，请按主试安排填写：\n' + M.GROUP_LABELS[1] + '\n' + M.GROUP_LABELS[2]);
            byId('subGroup').focus();
            return;
        }

        const debugMode = group === '0';
        // 与 cdt_compare 一致：正式组必须选择反应映射；调试组允许留空。
        if (!debugMode && !['change-left', 'change-right'].includes(v.mapping)) {
            alert('请由主试按分配表为本被试选择反应映射。');
            if (byId('responseMapping')) byId('responseMapping').focus();
            return;
        }

        if (!debugMode && v.code && !M.isValidParticipantCode(v.code)) {
            alert('研究编号须为 6–64 位英文字母、数字、下划线或连字符，且以字母或数字开头；也可以留空。');
            if (byId('participantCode')) byId('participantCode').focus();
            return;
        }

        // 复用预览过的编号；若预览尚未刷新则即时生成一次。
        const subjectID = (v.key === previewKey && previewSubjectID)
            ? previewSubjectID
            : M.resolveSubjectID(group, v.code, v.mapping);

        const session = M.createSession({
            group: group,
            participantCode: v.code,
            responseMapping: v.mapping,
            subjectID: subjectID
        });
        // 新的会话覆盖上一名被试的暂存数据，避免误合并。
        M.clearSession();
        M.writeSession(session);
        byId('subjectID').value = session.subjectID;

        global.location.href = M.buildTaskUrl(session.order[0], 1, session.sessionId);
    }

    function init() {
        if (!M) return;
        const params = new URLSearchParams(global.location.search || '');
        if (params.get('phase') === 'done') {
            // 结束语界面只在第二个任务完成后显示；同时执行合并导出。
            show('done-phase');
            if (global.CDTMergedExport && typeof global.CDTMergedExport.run === 'function') {
                global.CDTMergedExport.run();
            } else if (byId('done-local-status')) {
                byId('done-local-status').textContent = '本地 Excel：合并导出模块未加载，请联系主试。';
            }
            return;
        }

        show('setup-phase');
        const groupEl = byId('subGroup');
        const codeEl = byId('participantCode');
        const mapEl = byId('responseMapping');
        if (groupEl) groupEl.addEventListener('input', refreshSubjectIDPreview);
        if (codeEl) codeEl.addEventListener('input', refreshSubjectIDPreview);
        if (mapEl) {
            mapEl.addEventListener('input', refreshSubjectIDPreview);
            mapEl.addEventListener('change', refreshSubjectIDPreview);
        }
        const btn = byId('start-btn');
        if (btn) btn.addEventListener('click', start);
        refreshSubjectIDPreview();
    }

    if (typeof document !== 'undefined') {
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', init);
        } else {
            init();
        }
    }
})(typeof window !== 'undefined' ? window : globalThis);
