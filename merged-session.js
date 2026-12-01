/*
 * exp0_CDT · 共享会话层
 * ------------------------------------------------------------------
 * 本文件被四处引用：顶层外壳 index.html、任务间休息页 between-rest.html、
 * traditional/index.html、compare/index.html。
 * 职责：
 *   1) 定义「组别 → 两个任务运行顺序」的纯逻辑（可单独测试）；
 *   2) 生成并持久化一个跨页面会话，两个任务共用同一个匿名编号；
 *   3) 在子任务页面里把填写表单预填为外壳选定的值、改为「开始本任务」确认页；
 *   4) 把每个任务原本要下载的 Excel 暂存为 base64，并把原始试次行暂存，
 *      供最后在外壳合并成一个 Excel 一起导出；
 *   5) 第一个任务结束后跳到 30 秒强制休息页，第二个任务结束后才跳到结束语页。
 *
 * 重要：只有 URL 带 merged=1 且会话存在时本模块才介入。
 * 直接打开 traditional/index.html 或 compare/index.html（不带参数）时，
 * isMerged() 为 false，两个子程序与原始版本逐字节等价地独立运行。
 */
(function (global) {
    'use strict';

    const SESSION_KEY = 'EXP0_CDT_SESSION_V2';
    // 与两个源版本一致的匿名代码规则：6–64 位，字母或数字开头，可含下划线与连字符。
    const PARTICIPANT_CODE_PATTERN = /^[A-Za-z0-9][A-Za-z0-9_-]{5,63}$/;

    const TASKS = Object.freeze({
        traditional: { dir: 'traditional', label: 'traditional 版', experiment: 'exp1_fcdt_traditional' },
        compare:     { dir: 'compare',     label: 'compare 版',     experiment: 'exp1_fcdt_compare' }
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

    // 匿名编号自动生成规则（本次需求变更）：
    //   组别字母 T/C + 左右映射字母 L/R + 5 位随机数字，例如 TL48291 / CR03517。
    //   T 组 = 先做 traditional 版；C 组 = 先做 compare 版。
    //   调试组 0 固定为 1111（沿用两个源版本），不按新规则生成。
    function generateSubjectID(group, responseMapping) {
        const g = normalizeDigits(group);
        if (g === '0') return '1111';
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
        if (g === '0') return '1111';
        const code = String(participantCode || '').trim();
        if (code && isValidParticipantCode(code)) return code;
        return generateSubjectID(g, responseMapping);
    }

    function blankTask() {
        return { done: false, workbookB64: '', trials: [], fileName: '', finishedAt: '' };
    }

    function createSession(opts) {
        const o = opts || {};
        const group = Number(normalizeDigits(o.group));
        const mapping = String(o.responseMapping || '');
        return {
            version: 1,
            sessionId: makeId(),
            group: group,
            // 外壳把预览过的编号显式传入，保证界面显示与最终落库的是同一个值。
            subjectID: (typeof o.subjectID === 'string' && o.subjectID)
                        ? o.subjectID
                        : resolveSubjectID(group, o.participantCode, mapping),
            participantCode: String(o.participantCode || '').trim(),
            responseMapping: mapping,
            order: orderForGroup(group),
            tasks: { traditional: blankTask(), compare: blankTask() },
            createdAt: new Date().toISOString()
        };
    }

    // ---- 会话持久化（同源 localStorage：外壳、休息页与两个子目录共享）----
    function readSession() {
        try {
            const raw = global.localStorage && global.localStorage.getItem(SESSION_KEY);
            if (!raw) return null;
            const s = JSON.parse(raw);
            return (s && s.version === 1 && s.tasks && Array.isArray(s.order)) ? s : null;
        } catch (e) { return null; }
    }

    function writeSession(s) {
        if (!global.localStorage) throw new Error('浏览器不支持本地存储，无法合并两个任务的数据');
        global.localStorage.setItem(SESSION_KEY, JSON.stringify(s));
    }

    function clearSession() {
        try { if (global.localStorage) global.localStorage.removeItem(SESSION_KEY); } catch (e) {}
    }

    // ---- URL 构造 ----
    // 顶层页面（外壳 index.html、between-rest.html）在 exp0_CDT 根目录；
    // 两个子任务页面在 traditional/ 或 compare/ 子目录里。跳转必须按当前页面层级
    // 补 '../'，否则从子任务页出发的相对 URL 会被解析进子目录，导致找不到页面。
    function pagePrefix() {
        const pathname = (global.location && global.location.pathname) || '';
        return /\/(traditional|compare)\/[^/]*$/.test(pathname) ? '../' : '';
    }

    function buildTaskUrl(task, pos, sessionId) {
        const t = TASKS[task];
        if (!t) throw new Error('未知任务：' + task);
        return pagePrefix() + t.dir + '/index.html?merged=1&task=' + encodeURIComponent(task) +
               '&pos=' + pos + '&sid=' + encodeURIComponent(sessionId);
    }

    // 第一个任务结束后进入两个任务之间的 30 秒强制休息页。
    function buildRestUrl(sessionId) {
        return pagePrefix() + 'between-rest.html?sid=' + encodeURIComponent(sessionId);
    }

    // 第二个任务结束后才进入结束语 / 合并导出页。
    function buildDoneUrl(sessionId) {
        return pagePrefix() + 'index.html?phase=done&sid=' + encodeURIComponent(sessionId);
    }

    function query() {
        if (typeof global.location === 'undefined') return new URLSearchParams('');
        return new URLSearchParams(global.location.search || '');
    }

    function currentTask() {
        const t = query().get('task');
        return TASKS[t] ? t : null;
    }

    function isMerged() {
        return query().get('merged') === '1' && !!readSession();
    }

    // ---- 子任务结束时：暂存 workbook 与试次行 ----
    // 由两个子程序 saveWorkbookFile() 的合并钩子调用；不触发下载。
    function saveWorkbook(wb, fileName) {
        if (typeof global.XLSX === 'undefined') throw new Error('Excel 导出库 (xlsx) 未加载');
        const b64 = global.XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
        // 'PK'（zip 魔数）在 base64 中以 'UE' 开头
        if (!b64 || b64.slice(0, 2) !== 'UE') throw new Error('生成的 Excel 内容异常');
        const s = readSession();
        const task = currentTask();
        if (!s || !task) throw new Error('合并会话或任务标识缺失，无法暂存 Excel');
        s.tasks[task].workbookB64 = b64;
        s.tasks[task].fileName = fileName;
        writeSession(s);
        return b64.length;
    }

    // 记录本任务完成：第一个任务 → 30 秒强制休息页；第二个任务 → 结束语 / 合并导出页。
    function finishTask(trials) {
        const s = readSession();
        const task = currentTask();
        if (!s || !task) return;
        const pos = Number(query().get('pos') || 1);
        s.tasks[task].done = true;
        s.tasks[task].trials = Array.isArray(trials) ? trials : [];
        s.tasks[task].finishedAt = new Date().toISOString();
        writeSession(s);

        const isLast = !s.order[pos];
        const nextUrl = isLast ? buildDoneUrl(s.sessionId) : buildRestUrl(s.sessionId);
        showTransition(s, task, pos, isLast);
        setTimeout(function () { global.location.href = nextUrl; }, 900);
        return nextUrl;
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
            '<h2 style="margin:0 0 16px;font-size:26px;">任务 ' + pos + '/2 已完成</h2>' +
            '<p style="margin:0 0 8px;font-size:17px;">' + TASKS[task].label + ' 的数据已暂存，尚未单独导出。</p>' +
            '<p style="margin:0;font-size:17px;">' + nextLabel + '</p>';
    }

    // ---- 子任务页面：预填表单、隐藏填写项、显示「开始本任务」确认页 ----
    // 在 DOMContentLoaded 时执行；此时实验脚本已完成事件绑定，且 setup 阶段的 DOM 齐全。
    // 保留 #start-btn 不变，因此两个源程序的启动逻辑完全不需要改动。
    function prefillSubPage() {
        if (!isMerged()) return;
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

        const btn = doc.getElementById('start-btn');
        if (btn) btn.textContent = '开始本任务（' + pos + '/2）';

        const card = doc.querySelector('#setup-phase .card');
        if (card) {
            const info = doc.createElement('div');
            info.id = 'cdt-merged-task-info';
            info.setAttribute('style', 'margin:0 0 18px;text-align:left;line-height:1.9;font-size:15px;color:#333;');
            const gl = groupLetter(s.group);
            info.innerHTML =
                '<p style="margin:0 0 6px;"><strong>任务 ' + pos + ' / 2：' + TASKS[task].label + '</strong></p>' +
                '<p style="margin:0;">组别：' + s.group + (gl ? '（' + gl + ' 组）' : '（调试组）') +
                    '　匿名被试编号：' + escapeHtml(s.subjectID) + '</p>' +
                (s.responseMapping ? '<p style="margin:0;">反应映射：' +
                    (s.responseMapping === 'change-left' ? '左（L）' : '右（R）') + '</p>' : '') +
                '<p style="margin:8px 0 0;color:#666;font-size:14px;">两个任务全部完成后才会出现结束语，并合并为一个 Excel 一起导出；本任务不会单独下载数据。</p>';
            card.insertBefore(info, form || btn || null);
        }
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
        buildRestUrl: buildRestUrl,
        buildDoneUrl: buildDoneUrl,
        currentTask: currentTask,
        isMerged: isMerged,
        saveWorkbook: saveWorkbook,
        finishTask: finishTask,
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
