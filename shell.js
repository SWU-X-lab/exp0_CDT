/*
 * CDT 合并版 · 外壳控制
 * ------------------------------------------------------------------
 * 两种状态：
 *   · 默认：显示填写界面。校验后生成统一匿名编号、写入会话，按组别跳到第一个任务。
 *   · index.html?phase=done：两个任务都已完成，交给 merged-export.js 做合并导出。
 *
 * 填写界面的字段、校验规则与 cdt_compare 保持一致；只把组别含义改为
 * 「1 = 先做 traditional 版；2 = 先做 compare 版」。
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

    // 输入变化时预览统一匿名编号（生成规则与两个源版本一致）
    function refreshSubjectIDPreview() {
        const groupEl = byId('subGroup');
        const codeEl = byId('participantCode');
        const idEl = byId('subjectID');
        const hint = byId('shell-order-hint');
        if (!groupEl || !idEl) return;
        const group = M.normalizeDigits(groupEl.value);
        idEl.value = group ? M.resolveSubjectID(group, codeEl ? codeEl.value : '') : '';
        if (hint) {
            if (group === '1') {
                hint.textContent = '组别 1：先做 traditional 版，再做 compare 版；两个任务完成后合并为一个 Excel 一起导出。';
            } else if (group === '2') {
                hint.textContent = '组别 2：先做 compare 版，再做 traditional 版；两个任务完成后合并为一个 Excel 一起导出。';
            } else if (group === '0') {
                hint.textContent = '组别 0：调试模式；两个任务各 8 试次，仍按默认顺序进行，数据不上传云端。';
            } else {
                hint.textContent = '两个任务将按组别依次进行，全部完成后合并为一个 Excel 一起导出。';
            }
        }
    }

    function start() {
        const form = byId('setup-form');
        if (form && !form.reportValidity()) return;

        const group = M.normalizeDigits(byId('subGroup').value);
        if (!M.isValidGroup(group)) {
            alert('组别填写有误，请按主试安排填写：\n' + M.GROUP_LABELS[1] + '\n' + M.GROUP_LABELS[2]);
            byId('subGroup').focus();
            return;
        }

        const debugMode = group === '0';
        const mapping = byId('responseMapping') ? byId('responseMapping').value : '';
        // 与 cdt_compare 一致：正式组必须选择反应映射；调试组允许留空。
        if (!debugMode && !['change-left', 'change-right'].includes(mapping)) {
            alert('请由主试按分配表为本被试选择反应映射。');
            if (byId('responseMapping')) byId('responseMapping').focus();
            return;
        }

        const code = byId('participantCode') ? byId('participantCode').value.trim() : '';
        if (!debugMode && code && !M.isValidParticipantCode(code)) {
            alert('研究编号须为 6–64 位英文字母、数字、下划线或连字符，且以字母或数字开头；也可以留空。');
            if (byId('participantCode')) byId('participantCode').focus();
            return;
        }

        const session = M.createSession({
            group: group,
            participantCode: code,
            responseMapping: mapping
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
        if (groupEl) groupEl.addEventListener('input', refreshSubjectIDPreview);
        if (codeEl) codeEl.addEventListener('input', refreshSubjectIDPreview);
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
