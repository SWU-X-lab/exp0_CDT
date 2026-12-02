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

    function refreshHint() {
        const hint = byId('shell-order-hint');
        const v = formValues();
        const idInput = byId('subjectID');
        if (idInput) {
            if (String(idInput.value || '').trim() === '00000') {
                idInput.value = '00000';
            } else if (v.group && v.mapping && global.document.activeElement !== idInput) {
                if (!idInput.dataset.generatedFor || idInput.dataset.generatedFor !== v.group + '|' + v.mapping) {
                    idInput.value = M.generateSubjectID(v.group, v.mapping);
                    idInput.dataset.generatedFor = v.group + '|' + v.mapping;
                }
            } else if (!v.group || !v.mapping) {
                if (idInput.dataset.generatedFor) {
                    idInput.value = '';
                    delete idInput.dataset.generatedFor;
                }
            } else if (idInput.dataset.generatedFor) {
                idInput.value = '';
                delete idInput.dataset.generatedFor;
            }
            idInput.readOnly = String(idInput.value || '').trim() !== '00000' && !!idInput.dataset.generatedFor;
        }
        if (!hint) return;
        if (v.groupLetter === 'T') {
            hint.textContent = 'T 组：先做 traditional 版，再做 compare 版；类型 L/R 将写入自动生成的 Subject ID。两任务间强制休息 30 秒，全部完成后合并导出一个 Excel。';
        } else if (v.groupLetter === 'C') {
            hint.textContent = 'C 组：先做 compare 版，再做 traditional 版；类型 L/R 将写入自动生成的 Subject ID。两任务间强制休息 30 秒，全部完成后合并导出一个 Excel。';
        } else {
            hint.textContent = '请按主试安排填写组别（T/C）和类型（L/R）。Subject ID 将根据两项选择和随机数自动生成。';
        }
    }

    function updateDebugLock() {
        const debug = String((byId('subjectID') || {}).value || '').trim() === '00000';
        const groupEl = byId('subGroup');
        const mappingEl = byId('responseMapping');
        if (debug) {
            if (groupEl && !Object.prototype.hasOwnProperty.call(groupEl.dataset, 'debugValue')) {
                groupEl.dataset.debugValue = groupEl.value;
                groupEl.value = Math.random() < 0.5 ? 'T' : 'C';
            }
            if (mappingEl && !Object.prototype.hasOwnProperty.call(mappingEl.dataset, 'debugValue')) {
                mappingEl.dataset.debugValue = mappingEl.value;
                mappingEl.value = Math.random() < 0.5 ? 'L' : 'R';
            }
        } else {
            if (groupEl && Object.prototype.hasOwnProperty.call(groupEl.dataset, 'debugValue')) {
                groupEl.value = groupEl.dataset.debugValue;
                delete groupEl.dataset.debugValue;
            }
            if (mappingEl && Object.prototype.hasOwnProperty.call(mappingEl.dataset, 'debugValue')) {
                mappingEl.value = mappingEl.dataset.debugValue;
                delete mappingEl.dataset.debugValue;
            }
        }
        if (groupEl) groupEl.disabled = debug;
        if (mappingEl) mappingEl.disabled = debug;
        const subjectEl = byId('subjectID');
        if (subjectEl) {
            subjectEl.readOnly = !debug && !!subjectEl.dataset.generatedFor;
        }
    }

    function start() {
        updateDebugLock();
        const form = byId('setup-form');
        if (form && !form.reportValidity()) return;

        const v = formValues();
        const enteredID = String((byId('subjectID') || {}).value || '').trim();
        const debug = enteredID === '00000';
        let groupLetter = v.groupLetter;
        let mappingLetter = v.mappingLetter;
        if (debug && !groupLetter) groupLetter = Math.random() < 0.5 ? 'T' : 'C';
        if (debug && !mappingLetter) mappingLetter = Math.random() < 0.5 ? 'L' : 'R';
        if (!debug && (!groupLetter || !mappingLetter)) {
            alert('请先选择组别和类型；如需调试，请在被试编号栏输入 00000。');
            return;
        }
        const group = groupLetter === 'T' ? '1' : '2';
        const mapping = mappingLetter === 'L' ? 'change-left' : 'change-right';
        if (enteredID && !debug && !/^[TC][LR]\d{5}$/.test(enteredID)) {
            alert('被试编号请输入 00000（调试）或留空使用自动生成编号。');
            byId('subjectID').focus();
            return;
        }
        const subjectID = debug ? '00000' : (enteredID || M.generateSubjectID(group, mapping));
        const session = M.createSession({
            group: debug ? 0 : group,
            participantCode: '',
            responseMapping: mapping,
            subjectID: subjectID,
            debugMode: debug,
            assignedGroup: group,
            assignedMapping: mapping
        });
        // 新的会话覆盖上一名被试的暂存数据，避免误合并。
        M.clearSession();
        M.writeSession(session);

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
        const mapEl = byId('responseMapping');
        const subjectEl = byId('subjectID');
        if (subjectEl) {
            subjectEl.addEventListener('focus', function () {
                if (subjectEl.dataset.generatedFor) {
                    subjectEl.value = '';
                    delete subjectEl.dataset.generatedFor;
                }
                subjectEl.readOnly = false;
            });
            subjectEl.addEventListener('input', function () {
                if (String(subjectEl.value || '').trim() === '00000') {
                    delete subjectEl.dataset.generatedFor;
                    updateDebugLock();
                    refreshHint();
                }
            });
            subjectEl.addEventListener('blur', function () {
                if (String(subjectEl.value || '').trim() !== '00000') {
                    subjectEl.value = '';
                    delete subjectEl.dataset.generatedFor;
                    refreshHint();
                    updateDebugLock();
                }
            });
        }
        if (groupEl) groupEl.addEventListener('change', refreshHint);
        if (mapEl) mapEl.addEventListener('change', refreshHint);
        if (subjectEl) subjectEl.addEventListener('input', refreshHint);
        const btn = byId('start-btn');
        if (btn) btn.addEventListener('click', start);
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
