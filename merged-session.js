/*
 * exp0_CDT · 共享会话层
 * ------------------------------------------------------------------
 * 本文件被四处引用：顶层外壳 index.html、任务间休息页 between-rest.html、
 * traditional/index.html、compare/index.html。
 * 职责：
 *   1) 定义「组别 → 两个任务运行顺序」的纯逻辑（可单独测试）；
 *   2) 生成并持久化一个跨页面会话，两个任务共用同一个匿名编号；
 *   3) 在子任务页面里预填外壳选定值，并直接进入任务指导语；
 *   4) 把每个任务生成的 Excel 暂存为 base64，供最后在外壳合并导出；
 *      供最后在外壳合并成一个 Excel 一起导出；
 *   5) 第一个任务结束后跳到 30 秒强制休息页，第二个任务结束后才跳到结束语页。
 *
 * 重要：只有 URL 带 merged=1 且会话存在时本模块才介入。
 * 直接打开 traditional/index.html 或 compare/index.html（不带参数）时，
 * isMerged() 为 false，两个子程序与原始版本逐字节等价地独立运行。
 */
(function (global) {
    'use strict';

    // 新版本不接续旧版本留下的可能不完整的完成记录。
    const SESSION_KEY = 'EXP0_CDT_SESSION_V3';
    // 与两个源版本一致的匿名代码规则：6–64 位，字母或数字开头，可含下划线与连字符。
    const PARTICIPANT_CODE_PATTERN = /^[A-Za-z0-9][A-Za-z0-9_-]{5,63}$/;

    const TASKS = Object.freeze({
        traditional: { dir: 'traditional', label: 'traditional 版', experiment: 'traditional' },
        compare:     { dir: 'compare',     label: 'compare 版',     experiment: 'compare' }
    });

    // 组别含义：1（T 组）= 先做 traditional 版；2（C 组）= 先做 compare 版。
    const GROUP_LABELS = Object.freeze({
        1: '1（T 组）= 先做 traditional 版，再做 compare 版',
        2: '2（C 组）= 先做 compare 版，再做 traditional 版'
    });

    // 两个任务之间的强制休息秒数（界面样式与 block 间休息完全一致）。
    const REST_SECONDS = 30;

    // 全角数字折算为半角，与两个源版本的 normalizeDigits 完全一致。
    function normalizeDigits(v) {
        return String(v == null ? '' : v)
            .trim()
            .replace(/[\uFF10-\uFF19]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFF10 + 0x30));
    }

    function isValidGroup(v) {
        return /^[012]$/.test(normalizeDigits(v));
    }

    // 组别决定两个任务的运行顺序；0 为调试组，沿用默认顺序。
    function orderForGroup(group) {
        const g = Number(normalizeDigits(group));
        return g === 2 ? ['compare', 'traditional'] : ['traditional', 'compare'];
    }

    // 组别字母：先做 traditional 版为 T 组，先做 compare 版为 C 组；调试组无字母。
    function groupLetter(group) {
        const g = normalizeDigits(group);
        if (g === '1') return 'T';
        if (g === '2') return 'C';
        return '';
    }

    // 左右反应映射字母：左（change-left）= L，右（change-right）= R；未选择时为空。
    function mappingLetter(mapping) {
        if (mapping === 'change-left') return 'L';
        if (mapping === 'change-right') return 'R';
        return '';
    }

    function makeId() {
        try {
            if (global.crypto && typeof global.crypto.randomUUID === 'function') {
                return global.crypto.randomUUID();
            }
        } catch (e) { /* 某些浏览器上下文禁用 crypto，走随机串兜底 */ }
        return 'exp0cdt-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10);
    }

    // 匿名编号自动生成规则：组别字母 T/C + 类型字母 L/R + 5 位随机数字，
    // 例如 TL48291 / CR03517。T/C 与 L/R 由首页选择后映射为原有内部值。
    // 调试会话对外使用固定编号 00000；正式编号按组别和映射生成。
    function generateSubjectID(group, responseMapping) {
        const g = normalizeDigits(group);
        if (g === '0') return '00000';
        const gl = groupLetter(g) || 'T';
        const ml = mappingLetter(responseMapping) || 'L';
        let digits = '';
        for (let i = 0; i < 5; i++) digits += String(Math.floor(Math.random() * 10));
        return gl + ml + digits;
    }

    function isValidParticipantCode(code) {
        return PARTICIPANT_CODE_PATTERN.test(String(code || '').trim());
    }

    // 统一编号：填了合法研究编号就用它（便于跨任务配对），否则按「组别+映射+5位数字」自动生成。
    // 该编号会作为 participantCode 传给两个子任务，两版都据此把 subjectID 设为同一个值。
    function resolveSubjectID(group, participantCode, responseMapping) {
        const g = normalizeDigits(group);
        if (g === '0') return '00000';
        const code = String(participantCode || '').trim();
        if (code && isValidParticipantCode(code)) return code;
        return generateSubjectID(g, responseMapping);
    }

    function assignProbeColors(trials, seed) {
        let state = seed >>> 0;
        const shuffle = list => {
            for (let i = list.length - 1; i > 0; i--) {
                state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
                const j = Math.floor(state / 0x100000000 * (i + 1));
                [list[i], list[j]] = [list[j], list[i]];
            }
            return list;
        };
        const changeTrials = trials.filter(t => t.change === 1);
        const palette = shuffle(Array.from({ length: 9 }, (_, color) => color));
        const quota = shuffle(Array.from({ length: changeTrials.length }, (_, i) => palette[i % 9]));
        for (let i = 0; i < changeTrials.length; i++) changeTrials[i].plannedProbeColor = quota[i];
        return trials;
    }

    function memoryColors(shuffledPalette, size, condition) {
        return shuffledPalette.filter(color => color !== condition.plannedProbeColor).slice(0, size);
    }

    function blankTask() {
        return { done: false, status: 'pending', workbookB64: '', trialCount: 0, fileName: '', finishedAt: '' };
    }

    function createSession(opts) {
        const o = opts || {};
        const group = Number(normalizeDigits(o.group));
        const mapping = String(o.responseMapping || '');
        return {
            version: 2,
            sessionId: makeId(),
            group: group,
            debugMode: group === 0,
            assignedGroup: Number(o.assignedGroup || group),
            // 外壳把预览过的编号显式传入，保证界面显示与最终落库的是同一个值。
            subjectID: group === 0 ? '00000' : (typeof o.subjectID === 'string' && o.subjectID)
                        ? o.subjectID
                        : resolveSubjectID(group, o.participantCode, mapping),
            participantCode: String(o.participantCode || '').trim(),
            responseMapping: mapping,
            order: orderForGroup(o.assignedGroup || group),
            tasks: { traditional: blankTask(), compare: blankTask() },
            interTaskRestCompleted: false,
            createdAt: new Date().toISOString()
        };
    }

    function jatosBridge() {
        try {
            if (global.parent && global.parent !== global) return global.parent.Exp0Jatos || null;
        } catch (_) { /* never borrow an unrelated cross-origin context */ }
        return null;
    }

    function wantsJatos() {
        return query().get('jatos') === '1' || !!jatosBridge();
    }

    function sessionStorageBinding() {
        const bridge = jatosBridge();
        if (!bridge) {
            if (wantsJatos()) throw new Error('缺少 JATOS 会话，不能退回独立模式。');
            return { storage: global.localStorage, key: SESSION_KEY };
        }
        return {
            storage: global.sessionStorage,
            // The experiment resumes under the same component definition even if JATOS rotated its result ID.
            key: SESSION_KEY + ':jatos:' + bridge.context.studyResultId + ':' + bridge.context.componentId
        };
    }

    function readSession() {
        try {
            const { storage, key } = sessionStorageBinding();
            const raw = storage && storage.getItem(key);
            if (!raw) return null;
            const s = JSON.parse(raw);
            return (s && s.version === 2 && s.tasks && Array.isArray(s.order)) ? s : null;
        } catch (e) { return null; }
    }

    function writeSession(s) {
        const { storage, key } = sessionStorageBinding();
        if (!storage) throw new Error('浏览器不支持本地暂存，无法合并两个任务的数据');
        storage.setItem(key, JSON.stringify(s));
    }

    function clearSession(expectedId) {
        try {
            if (expectedId && readSession()?.sessionId !== expectedId) return;
            const { storage, key } = sessionStorageBinding();
            if (storage) storage.removeItem(key);
        } catch (_) {}
    }

    function jatosSuffix() { return wantsJatos() ? '&jatos=1' : ''; }

    // ---- URL 构造 ----
    // 顶层页面（外壳 index.html、between-rest.html）在 exp0_CDT 根目录；
    // 两个子任务页面在 traditional/ 或 compare/ 子目录里。跳转必须按当前页面层级
    // 补 '../'，否则从子任务页出发的相对 URL 会被解析进子目录，导致找不到页面。
    function pagePrefix() {
        const pathname = routeUrl()?.pathname || '';
        return /\/(traditional|compare)\/[^/]*$/.test(pathname) ? '../' : '';
    }

    function buildTaskUrl(task, pos, sessionId) {
        const t = TASKS[task];
        if (!t) throw new Error('未知任务：' + task);
        return pagePrefix() + t.dir + '/index.html?merged=1&task=' + encodeURIComponent(task) +
               '&pos=' + pos + '&sid=' + encodeURIComponent(sessionId) + jatosSuffix();
    }

    // 第一个任务结束后进入两个任务之间的 30 秒强制休息页。
    function buildRestUrl(sessionId) {
        return pagePrefix() + 'between-rest.html?sid=' + encodeURIComponent(sessionId) + jatosSuffix();
    }

    // 第二个任务结束后才进入结束语 / 合并导出页。
    function buildDoneUrl(sessionId) {
        return pagePrefix() + 'index.html?phase=done&sid=' + encodeURIComponent(sessionId) + jatosSuffix();
    }

    function routeUrl() {
        if (jatosBridge() && global.document?.baseURI) return new URL(global.document.baseURI);
        return global.location;
    }

    function query() {
        return new URLSearchParams(routeUrl()?.search || '');
    }

    function navigate(path) {
        if (wantsJatos()) {
            const bridge = jatosBridge();
            if (!bridge || typeof bridge.navigate !== 'function') {
                showFatal('JATOS 实验框架不可用，请不要从独立地址继续。');
                return false;
            }
            return bridge.navigate(new URL(path, routeUrl().href).href);
        }
        global.location.href = path;
        return true;
    }

    function reloadCurrent() {
        if (wantsJatos()) return navigate(routeUrl().href);
        global.location.reload();
    }

    function currentTask() {
        const t = query().get('task');
        return TASKS[t] ? t : null;
    }

    function isMerged() {
        const s = readSession();
        const task = currentTask();
        const pos = Number(query().get('pos') || 1);
        return query().get('merged') === '1' && !!s && !!task &&
            s.sessionId === query().get('sid') && s.order[pos - 1] === task;
    }

    function isFirstTask() { return isMerged() && Number(query().get('pos')) === 1; }

    function taskFeedback(trials) {
        const rows = trials.filter(row => row.TrialStatus !== 'interrupted');
        const percent = data => data.length ? Math.round(data.reduce((sum, row) => sum + row.accuracy, 0) / data.length * 100) : null;
        const lastBlock = Math.max(...rows.map(row => row.block));
        return { blockAccuracy: percent(rows.filter(row => row.block === lastBlock)), taskAccuracy: percent(rows) };
    }

    // ---- 子任务结束时：暂存 workbook 与试次行 ----
    // 由两个子程序 saveWorkbookFile() 的合并钩子调用；不触发下载。
    let currentWorkbook = null;
    function saveWorkbook(wb, fileName) {
        if (typeof global.XLSX === 'undefined') throw new Error('Excel 导出库 (xlsx) 未加载');
        const b64 = global.XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
        // 'PK'（zip 魔数）在 base64 中以 'UE' 开头
        if (!b64 || b64.slice(0, 2) !== 'UE') throw new Error('生成的 Excel 内容异常');
        const s = readSession();
        const task = currentTask();
        if (!isMerged() || !s || !task) throw new Error('合并会话或任务标识缺失，无法暂存 Excel');
        currentWorkbook = { b64, fileName, sessionId: s.sessionId, task };
        s.tasks[task].workbookB64 = b64;
        s.tasks[task].fileName = fileName;
        writeSession(s);
        return b64.length;
    }

    function completeTrialPlan(trials, debugMode, plan) {
        const perBlock = debugMode ? 8 : 20;
        const perCell = debugMode ? 6 : 15;
        if (!Array.isArray(trials) || trials.length !== perBlock * 3) return false;
        if (plan && plan.length !== trials.length) return false;
        const seen = new Set(), counts = new Map();
        for (const row of trials) {
            if (!row || !['valid', 'timeout'].includes(row.TrialStatus)) return false;
            const n = row.TrialGlobal;
            if (!Number.isInteger(n) || n < 1 || n > perBlock * 3 || seen.has(n) ||
                row.block !== Math.ceil(n / perBlock) || row.trial !== (n - 1) % perBlock + 1 ||
                ![4, 6].includes(row.setSize) || ![0, 1].includes(row.isChange)) return false;
            if (plan) {
                const expected = plan[n - 1];
                if (expected.setSize !== row.setSize || expected.change !== row.isChange ||
                    (expected.change === 1 && expected.plannedProbeColor !== row.probeColorIdx) ||
                    (expected.plannedChangeSide && expected.plannedChangeSide !== row.changeSide)) return false;
            }
            seen.add(n);
            const key = row.setSize + '|' + row.isChange;
            counts.set(key, (counts.get(key) || 0) + 1);
        }
        return counts.size === 4 && [...counts.values()].every(count => count === perCell);
    }

    // 保存和完成分开：任一异常都不得触发下一页或正式合并/上传。
    function finishTask(trials, completedNormally = true, plan) {
        const s = readSession(), task = currentTask();
        if (!isMerged() || !s || !task) return null;
        const pos = Number(query().get('pos') || 1);
        const state = s.tasks[task];
        if (state.done || (pos === 2 && !s.tasks[s.order[0]].done)) return null;
        const valid = completedNormally && completeTrialPlan(trials, s.debugMode, plan);
        const stagedHere = currentWorkbook?.sessionId === s.sessionId && currentWorkbook.task === task &&
            currentWorkbook.b64 === state.workbookB64;
        state.done = !!(valid && stagedHere);
        state.status = state.done ? 'complete' : 'partial';
        state.trialCount = Array.isArray(trials) ? trials.length : 0;
        state.finishedAt = state.done ? new Date().toISOString() : '';
        state.feedback = state.done ? taskFeedback(trials) : null;
        try {
            writeSession(s);
        } catch (error) {
            showPartial(s, task, pos, '本地会话写入失败，请先下载备份并联系主试。');
            return null;
        }
        if (!state.done) {
            showPartial(s, task, pos, valid ? '数据暂存失败，请联系主试。' : '本任务未完整完成，不会进入下一任务或正式合并。');
            return null;
        }

        const isLast = !s.order[pos];
        const nextUrl = isLast ? buildDoneUrl(s.sessionId) : buildRestUrl(s.sessionId);
        if (!isLast) { navigate(nextUrl); return nextUrl; }
        showTransition(s, task, pos, isLast);
        setTimeout(function () { navigate(nextUrl); }, 900);
        return nextUrl;
    }

    function showPartial(s, task, pos, detail) {
        if (typeof document === 'undefined' || !document.body) return;
        let box = document.getElementById('cdt-partial');
        if (box) return;
        box = document.createElement('section');
        box.id = 'cdt-partial';
        box.setAttribute('style', 'position:fixed;inset:0;z-index:99999;background:#fff;color:#222;display:grid;place-items:center;padding:24px;text-align:center');
        const content = document.createElement('div');
        const heading = document.createElement('h2');
        heading.textContent = '本任务未完成，请联系主试';
        content.appendChild(heading);
        const info = document.createElement('p');
        info.textContent = detail + ' 如需重做，请先保存可用备份；重做将从当前任务开头开始，已完成的另一半不会重做。';
        content.appendChild(info);
        const workbook = (currentWorkbook?.sessionId === s.sessionId && currentWorkbook.task === task ? currentWorkbook : null)
            || (s.tasks[task].workbookB64 && {
            b64: s.tasks[task].workbookB64, fileName: s.tasks[task].fileName
        });
        if (workbook) {
            const link = document.createElement('a');
            const bytes = Uint8Array.from(atob(workbook.b64), ch => ch.charCodeAt(0));
            link.href = global.URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
            link.download = 'PARTIAL_' + workbook.fileName;
            link.id = 'cdt-partial-download';
            link.textContent = '下载本任务备份（未完成）';
            content.appendChild(link);
        }
        const restart = document.createElement('button');
        restart.type = 'button';
        restart.id = 'cdt-partial-restart';
        restart.textContent = '主试确认后重做本任务';
        restart.addEventListener('click', () => {
            if (!global.confirm('确认已处理备份，并从头重做当前任务吗？')) return;
            s.tasks[task] = blankTask();
            try {
                writeSession(s);
                reloadCurrent();
            } catch (_) {
                info.textContent = '无法写入本地会话，请不要关闭页面，联系主试。';
            }
        });
        content.appendChild(restart);
        box.appendChild(content);
        document.body.appendChild(box);
    }

    function showTransition(s, task, pos, isLast) {
        if (typeof document === 'undefined' || !document.body) return;
        let box = document.getElementById('cdt-merged-transition');
        if (!box) {
            box = document.createElement('div');
            box.id = 'cdt-merged-transition';
            box.setAttribute('style', [
                'position:fixed', 'inset:0', 'z-index:99999', 'display:flex',
                'align-items:center', 'justify-content:center', 'flex-direction:column',
                'background:#ffffff', 'color:#222222', 'font-family:Inter,Arial,sans-serif',
                'text-align:center', 'padding:24px', 'box-sizing:border-box'
            ].join(';'));
            document.body.appendChild(box);
        }
        const nextLabel = isLast ? '正在生成结束语并合并两个任务的数据…'
                                 : '即将进入两个任务之间的 ' + REST_SECONDS + ' 秒强制休息…';
        box.innerHTML =
            '<h2 style="margin:0 0 16px;font-size:26px;">' + (pos === 1 ? '第一个任务已完成' : '两个任务已完成') + '</h2>' +
            '<p style="margin:0;font-size:17px;">' + nextLabel + '</p>';
    }

    // ---- 子任务页面：预填表单、隐藏填写项、显示「开始本任务」确认页 ----
    // 在 DOMContentLoaded 时执行；此时实验脚本已完成事件绑定，且 setup 阶段的 DOM 齐全。
    // 保留 #start-btn 不变，因此两个源程序的启动逻辑完全不需要改动。
    function prefillSubPage() {
        // The JATOS frame must follow the consolidated routes, never a standalone child.
        if (query().get('merged') !== '1') {
            if (wantsJatos() && /\/(traditional|compare)\//.test(routeUrl()?.pathname || '')) {
                showFatal('JATOS 模式请从实验首页进入，不能单独启动子任务。');
            }
            return;
        }
        if (!isMerged()) return showFatal('合并会话无效，请从 exp0_CDT 首页重新开始。');
        const s = readSession();
        const task = currentTask();
        const pos = Number(query().get('pos') || 1);
        if (!s || !task) return;

        // 会话一致性校验：防止误用上一次被试的暂存数据
        if (s.sessionId !== query().get('sid')) {
            showFatal('会话标识不匹配，请从 exp0_CDT 首页重新开始。');
            return;
        }
        if (s.order[pos - 1] !== task) {
            showFatal('任务顺序与组别不一致，请从 exp0_CDT 首页重新开始。');
            return;
        }

        if (s.tasks[task].done) {
            showFatal('本任务已完成，请勿重复启动。');
            return;
        }
        if (pos === 2 && (!s.tasks[s.order[0]].done || (wantsJatos() && !s.interTaskRestCompleted))) {
            showFatal('第一个任务尚未完成，不能进入第二个任务。');
            return;
        }
        if (s.tasks[task].status === 'partial') {
            showPartial(s, task, pos, '检测到当前任务的未完成记录。');
            return;
        }
        const doc = global.document;
        const setVal = function (id, value) {
            const el = doc.getElementById(id);
            if (el) el.value = value;
        };
        setVal('subGroup', String(s.group));
        setVal('subjectID', s.subjectID);
        // 关键：把统一编号作为「研究编号」传入，两个源版本都会据此把 subjectID 设为同一值，
        // 这样两个任务的数据才属于同一名被试，最后才能合并到一张表里。
        setVal('participantCode', s.subjectID);
        setVal('responseMapping', s.responseMapping || '');

        // 隐藏填写项。同时移除 required / pattern，避免浏览器对不可见且必填的控件
        // 在 reportValidity() 时抛出 "not focusable" 错误（值本身已合法）。
        const form = doc.getElementById('setup-form');
        if (form) {
            const groups = form.querySelectorAll('.form-group');
            for (let i = 0; i < groups.length; i++) {
                groups[i].style.display = 'none';
                const fields = groups[i].querySelectorAll('input, select, textarea');
                for (let j = 0; j < fields.length; j++) {
                    fields[j].required = false;
                    fields[j].removeAttribute('pattern');
                    fields[j].removeAttribute('maxlength');
                }
            }
        }

        // 自动执行子任务原有的初始化入口：写入共享被试信息、组别/映射、调试标记，
        // 并由子任务自行切换到指导语页。表单已隐藏且 required 已解除，因此不会出现确认界面。
        // 单纯直接显示指导语会跳过实验参数初始化，SPACE 将错误地走正式完整试次数。
        const startButton = doc.getElementById('start-btn');
        if (startButton) startButton.click();
    }

    function showFatal(message) {
        if (typeof document === 'undefined' || !document.body) return;
        const box = document.createElement('div');
        box.setAttribute('style', 'position:fixed;inset:0;z-index:99999;background:#fff;color:#b00;' +
            'display:flex;align-items:center;justify-content:center;font-size:20px;text-align:center;padding:24px;');
        box.textContent = message;
        document.body.appendChild(box);
        const btn = document.getElementById('start-btn');
        if (btn) btn.disabled = true;
    }

    function escapeHtml(v) {
        return String(v).replace(/[&<>"']/g, ch =>
            ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
    }

    const API = {
        SESSION_KEY: SESSION_KEY,
        TASKS: TASKS,
        GROUP_LABELS: GROUP_LABELS,
        REST_SECONDS: REST_SECONDS,
        PARTICIPANT_CODE_PATTERN: PARTICIPANT_CODE_PATTERN,
        normalizeDigits: normalizeDigits,
        isValidGroup: isValidGroup,
        orderForGroup: orderForGroup,
        groupLetter: groupLetter,
        mappingLetter: mappingLetter,
        generateSubjectID: generateSubjectID,
        isValidParticipantCode: isValidParticipantCode,
        resolveSubjectID: resolveSubjectID,
        createSession: createSession,
        readSession: readSession,
        writeSession: writeSession,
        clearSession: clearSession,
        buildTaskUrl: buildTaskUrl,
        routeUrl: routeUrl,
        navigate: navigate,
        buildRestUrl: buildRestUrl,
        buildDoneUrl: buildDoneUrl,
        currentTask: currentTask,
        isMerged: isMerged,
        isFirstTask: isFirstTask,
        saveWorkbook: saveWorkbook,
        finishTask: finishTask,
        jatosBridge: jatosBridge,
        wantsJatos: wantsJatos,
        completeTrialPlan: completeTrialPlan,
        assignProbeColors: assignProbeColors,
        memoryColors: memoryColors,
        prefillSubPage: prefillSubPage
    };

    global.CDTMerged = API;
    if (typeof module !== 'undefined' && module.exports) module.exports = API;

    // 子任务页面加载后自动预填；外壳页与休息页（无 merged=1）不受影响。
    if (typeof document !== 'undefined') {
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', prefillSubPage);
        } else {
            prefillSubPage();
        }
    }
})(typeof window !== 'undefined' ? window : globalThis);
