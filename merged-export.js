/*
 * exp0_CDT · 合并导出
 * ------------------------------------------------------------------
 * 第二个任务跑完、结束语界面显示后，本模块在外壳页（index.html?phase=done）执行：
 *   1) 读取会话里两个任务暂存的 workbook（base64）与原始试次行；
 *   2) 合成一个 xlsx：
 *        · Session Info   —— 组别、组别含义、统一编号、反应映射、任务顺序、各任务试次数
 *        · All Trials     —— 两个任务合并的长表，Task / TaskOrder 列区分任务，Order 列带组别
 *        · 任务 1 的 4 个原 sheet（Trial Data / K Values / Summary SetSize / Grouped Trials）
 *        · 任务 2 的 4 个原 sheet
 *      两个任务原来的 sheet 内容、列规格、K 值计算全部原样保留，只加序号前缀区分；
 *   3) 一次下载；一次合并上传云端；结束页显示本地/云端状态与手动下载链接。
 *
 * 「两个任务之间不分别导出」：子程序的 saveWorkbookFile 在合并模式下只暂存、不下载，
 * 因此整场实验只会在这一处产生一个 Excel 文件。
 */
(function (global) {
    'use strict';

    const M = global.CDTMerged;
    const SUPABASE_URL = 'https://rnfwxphdzvonoiduidsg.supabase.co';
    const SUPABASE_KEY = 'sb_publishable_kdXRnhVgTwsfgrrzO0ok8A_PZOKfHZK';
    const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    // 服务器上 vwm_data 表已存在的基础字段（与 cdt_traditional 的降级白名单一致）。
    // 完整行上传失败时用它做一次降级重试，并在结束页明确提示，不静默丢弃数据。
    const BASE_COLUMNS = [
        'subjectID', 'sessionID', 'experimentVersion',
        'block', 'trial', 'TrialGlobal', 'setSize', 'studyDuration', 'studyDurationActual',
        'isChange', 'experimentType', 'subGroup', 'Order',
        'rt', 'response', 'responseLabel', 'accuracy', 'correctResponse', 'correctResponseLabel',
        'TrialStatus', 'CountedInK', 'rndSeed', 'resumedFromBlock', 'resumeCount',
        'changeItem', 'origColorIdx', 'probeColorIdx', 'itemLocs', 'itemColors', 'labelMap'
    ];

    function byId(id) { return global.document.getElementById(id); }

    function setStatus(id, text) {
        const el = byId(id);
        if (el) el.textContent = text;
    }

    function stripToBaseColumns(row) {
        const out = {};
        for (let i = 0; i < BASE_COLUMNS.length; i++) {
            const k = BASE_COLUMNS[i];
            if (row[k] !== undefined) out[k] = row[k];
        }
        return out;
    }

    // 合并上传用的行：只补服务器已有的字段，不引入表不存在的新列。
    // 任务区分信息放在本地 Excel 的 Task 列与 sheet 名中。
    function buildUploadRows(s) {
        const rows = [];
        for (let i = 0; i < s.order.length; i++) {
            const task = s.order[i];
            const taskSession = s.tasks[task] || {};
            // 合并会话仅保存 workbook 与 trialCount；从暂存 workbook 的 Trial Data sheet
            // 读取原始长表，避免错误依赖未写入 localStorage 的 tasks[task].trials。
            let trials = [];
            if (taskSession.workbookB64 && global.XLSX) {
                const taskWb = global.XLSX.read(taskSession.workbookB64, { type: 'base64' });
                const trialSheet = taskWb.Sheets['Trial Data'];
                if (trialSheet) trials = global.XLSX.utils.sheet_to_json(trialSheet, { defval: null });
            }
            for (let j = 0; j < trials.length; j++) {
                const r = Object.assign({}, trials[j]);
                r.subjectID = s.subjectID;
                r.subGroup = s.group;
                r.Order = s.group;
                r.experimentType = r.experimentType || M.TASKS[task].experiment;
                rows.push(r);
            }
        }
        return rows;
    }

    function sessionInfoSheet(s) {
        const taskDesc = function (task, pos) {
            const t = s.tasks[task] || {};
            const n = Number.isFinite(Number(t.trialCount)) ? Number(t.trialCount) : 0;
            return pos + '. ' + M.TASKS[task].label + '（' + M.TASKS[task].experiment + '），正式试次 ' + n + ' 行';
        };
        const rows = [
            { '字段': 'SessionID', '值': s.sessionId },
            { '字段': 'Order（组别）', '值': s.group },
            { '字段': '组别含义', '值': s.group === 1 ? M.GROUP_LABELS[1]
                                          : s.group === 2 ? M.GROUP_LABELS[2]
                                          : '0 = 调试组（默认顺序 traditional → compare，不上传云端）' },
            { '字段': '组别字母（T/C）', '值': M.groupLetter(s.group) || '（调试组无 T/C）' },
            { '字段': 'SubjectID（统一匿名编号）', '值': s.subjectID },
            { '字段': 'SubjectID 生成规则', '值': '组别字母 T/C + 左右映射字母 L/R + 5 位随机数字；调试组固定 00000' },
            { '字段': 'ResponseMapping（反应映射）', '值': s.responseMapping || '（调试组未指定）' },
            { '字段': '反应映射字母（L/R）', '值': M.mappingLetter(s.responseMapping) || '（未指定）' },
            { '字段': '任务运行顺序', '值': s.order.map(t => M.TASKS[t].label).join(' → ') },
            { '字段': '任务 1', '值': taskDesc(s.order[0], 1) },
            { '字段': '任务 2', '值': taskDesc(s.order[1], 2) },
            { '字段': '合并导出时间', '值': new Date().toISOString() },
            { '字段': '说明', '值': 'All Trials 为两个任务合并的长表，Task 列区分任务、Order 列为组别；' +
                                  '两个任务各自的 4 个 sheet 保留原版列规格与 K 值结果。' }
        ];
        return global.XLSX.utils.json_to_sheet(rows, { header: ['字段', '值'] });
    }

    // 合并长表：列取两个 Trial Data 的并集，前 4 列固定为任务与组别标识。
    function allTrialsSheet(s, wbs) {
        const fixed = ['Task', 'TaskOrder', 'Order', 'SubjectID'];
        const fixedSet = new Set(fixed);
        const headers = fixed.slice();
        const seen = new Set(fixed);
        const perTask = [];

        for (let i = 0; i < s.order.length; i++) {
            const task = s.order[i];
            const sheet = wbs[task].Sheets['Trial Data'];
            const data = sheet ? global.XLSX.utils.sheet_to_json(sheet, { defval: null }) : [];
            perTask.push({ task: task, pos: i + 1, rows: data });
            for (let j = 0; j < data.length; j++) {
                const keys = Object.keys(data[j]);
                for (let k = 0; k < keys.length; k++) {
                    if (!seen.has(keys[k])) { seen.add(keys[k]); headers.push(keys[k]); }
                }
            }
        }

        const merged = [];
        for (let i = 0; i < perTask.length; i++) {
            const item = perTask[i];
            for (let j = 0; j < item.rows.length; j++) {
                const out = {
                    Task: M.TASKS[item.task].experiment,
                    TaskOrder: item.pos,
                    Order: s.group,
                    SubjectID: s.subjectID
                };
                const src = item.rows[j];
                const keys = Object.keys(src);
                for (let k = 0; k < keys.length; k++) {
                    // 四个标识列以合并会话为准，不能被源 Trial Data 的同名列覆盖，
                    // 否则组别 / 统一编号可能显示成单个任务里的旧值。
                    if (!fixedSet.has(keys[k])) out[keys[k]] = src[keys[k]];
                }
                merged.push(out);
            }
        }
        return global.XLSX.utils.json_to_sheet(merged, { header: headers });
    }

    // 复制子任务原 workbook 的 4 个 sheet，只改 sheet 名（加运行序号与任务名前缀）。
    function appendTaskSheets(outWb, s, wbs) {
        const sourceNames = ['Trial Data', 'K Values', 'Summary SetSize', 'Grouped Trials'];
        const prefixes = { traditional: 'Traditional', compare: 'Compare' };
        for (let i = 0; i < s.order.length; i++) {
            const task = s.order[i];
            const w = wbs[task];
            for (let j = 0; j < sourceNames.length; j++) {
                const src = sourceNames[j];
                if (!w.Sheets[src]) continue;
                // Excel sheet 名上限 31 字符，且不含 : \ / ? * [ ]
                const name = (i + 1) + ' ' + prefixes[task] + ' - ' + src;
                global.XLSX.utils.book_append_sheet(outWb, w.Sheets[src], name.slice(0, 31));
            }
        }
    }

    function downloadWorkbook(wb, fileName) {
        const bytes = global.XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const u8 = (bytes instanceof Uint8Array) ? bytes : new Uint8Array(bytes);
        if (u8[0] !== 0x50 || u8[1] !== 0x4B) throw new Error('生成的 Excel 内容异常');
        const blob = new Blob([u8], { type: XLSX_MIME });
        const url = URL.createObjectURL(blob);

        const box = byId('done-manual-download');
        const link = byId('done-manual-download-link');
        if (box && link) {
            link.href = url;
            link.download = fileName;
            link.textContent = fileName;
            box.classList.remove('hidden');
        }
        const a = global.document.createElement('a');
        a.href = url;
        a.download = fileName;
        a.rel = 'noopener';
        a.style.display = 'none';
        global.document.body.appendChild(a);
        try { a.click(); } catch (e) {
            console.warn('自动下载未触发，可使用页面上的手动链接。', e);
        } finally { a.remove(); }
        return { fileName: fileName, size: u8.length, sheetCount: wb.SheetNames.length };
    }

    async function uploadRows(s, rows) {
        if (s.group === 0) {
            setStatus('done-cloud-status', '云端保存：调试组的数据不上传。');
            return;
        }
        if (!global.supabase || typeof global.supabase.createClient !== 'function') {
            setStatus('done-cloud-status', '云端保存：组件未加载，数据已完整保存在本地 Excel。');
            return;
        }
        if (rows.length === 0) {
            setStatus('done-cloud-status', '云端保存：没有正式试次可上传。');
            return;
        }
        let client;
        try {
            client = global.supabase.createClient(SUPABASE_URL, SUPABASE_KEY,
                { auth: { persistSession: false } });
        } catch (e) {
            setStatus('done-cloud-status', '云端保存：初始化失败（' + e.message + '），完整数据在本地 Excel。');
            return;
        }
        try {
            const res = await client.from('vwm_data').insert(rows);
            if (res.error) throw new Error(res.error.message || String(res.error));
            setStatus('done-cloud-status', '云端保存：两个任务的数据已合并上传。');
        } catch (firstError) {
            // 服务器可能缺少 compare 版新增的列；按基础字段重试一次，并明确告知，不静默丢数据。
            try {
                const res2 = await client.from('vwm_data').insert(rows.map(stripToBaseColumns));
                if (res2.error) throw new Error(res2.error.message || String(res2.error));
                setStatus('done-cloud-status',
                    '云端保存：已按基础字段上传（服务器缺少部分新列）；完整数据请以本地 Excel 为准。');
            } catch (secondError) {
                setStatus('done-cloud-status',
                    '云端保存：失败（' + (secondError.message || firstError.message) +
                    '）；完整数据已保存在本地 Excel。');
            }
        }
    }

    // Server result keeps approved scientific records, not the legacy blank demographic columns.
    const PERSONAL_FIELDS = new Set(['subname', 'subgender', 'subage', 'subidcard', 'subphone', 'name', 'gender', 'age', 'idcard', 'phone', 'email', 'workerid']);

    function resultRows(sheet) {
        return global.XLSX.utils.sheet_to_json(sheet, { defval: null }).map(row =>
            Object.fromEntries(Object.entries(row).filter(([key]) => !PERSONAL_FIELDS.has(key.replace(/[^a-z]/gi, '').toLowerCase()))));
    }

    function buildJatosResult(s, wbs, context) {
        if (![1, 2].includes(s.group) || s.debugMode ||
            !(s.responseMapping === 'change-left' || s.responseMapping === 'change-right') ||
            s.order.length !== 2 || s.order[0] === s.order[1]) {
            throw new Error('JATOS result requires one validated formal session');
        }
        return {
            schemaVersion: 1,
            experiment: 'exp0_CDT',
            status: 'complete',
            jatos: { studyResultId: context.studyResultId, componentResultId: context.componentResultId },
            session: {
                sessionId: s.sessionId, subjectId: s.subjectID, group: s.group,
                assignedGroup: s.assignedGroup, responseMapping: s.responseMapping,
                taskOrder: s.order.slice(), createdAt: s.createdAt
            },
            tasks: s.order.map((task, i) => {
                const staged = s.tasks[task];
                const wb = wbs[task];
                if (!staged.done || staged.trialCount !== 60 || !wb?.Sheets['Trial Data'] || !wb.Sheets['K Values']) {
                    throw new Error('两任务的完整试次及 K 值表尚未集齐。');
                }
                const trials = resultRows(wb.Sheets['Trial Data']);
                const valid = M.completeTrialPlan(trials.map(row => ({
                    TrialGlobal: row.TrialGlobal, TrialStatus: row.TrialStatus,
                    block: row.Block, trial: row.TrialInBlock, setSize: row.SetSize, isChange: row.IsChange
                })), false);
                if (!valid || trials.some(row => row.SubjectID !== s.subjectID || row.Order !== s.group)) {
                    throw new Error('试次或被试编号与本次正式会话不一致。');
                }
                const versions = new Set(trials.map(row => row.ExperimentVersion));
                if (versions.size !== 1 || !trials[0].ExperimentVersion) throw new Error('缺少可核对的实验版本。');
                const kValues = resultRows(wb.Sheets['K Values']);
                if (![4, 6].every(size => kValues.some(row => Number(row.SetSize) === size))) {
                    throw new Error('K 值表缺少 set size 4 或 6。');
                }
                return { task, taskOrder: i + 1, status: 'complete', trialCount: trials.length,
                         experimentVersion: trials[0].ExperimentVersion, trials, kValues };
            })
        };
    }

    async function finalizeJatos(s, wbs) {
        const bridge = M.jatosBridge();
        if (!bridge) {
            setStatus('done-cloud-status', 'JATOS：连接丢失，未提交。请下载 Excel 并联系主试。');
            return;
        }
        if (s.debugMode) {
            setStatus('done-cloud-status', 'JATOS：调试场次只下载 Excel，不提交或结束 Study。');
            M.clearSession(s.sessionId);
            return;
        }
        let result;
        try { result = buildJatosResult(s, wbs, bridge.context); }
        catch (error) {
            setStatus('done-cloud-status', 'JATOS：数据校验未通过，未提交；请留存 Excel 并联系主试。');
            console.warn('[exp0_CDT] JATOS result failed validation:', error);
            return;
        }
        const button = byId('jatos-retry-btn');
        let submitting = false, acknowledged = false;
        const showRetry = visible => {
            if (!button) return;
            button.hidden = !visible;
            button.classList.toggle('hidden', !visible);
        };
        const send = async () => {
            if (submitting) return;
            submitting = true;
            if (button) button.disabled = true;
            setStatus('done-cloud-status', 'JATOS：正在提交或确认结束，请暂勿关闭页面。');
            try {
                await bridge.submit(result);
                acknowledged = true;
                await bridge.end(true, 'exp0_CDT completed');
                setStatus('done-cloud-status', 'JATOS：已保存两个任务，并确认本次研究结束。');
                showRetry(false);
                M.clearSession(s.sessionId);
            } catch (error) {
                console.warn('[exp0_CDT] JATOS submit/end not acknowledged:', error);
                setStatus('done-cloud-status', acknowledged
                    ? 'JATOS：数据已提交，结束尚未确认。可重试确认；请保留 Excel。'
                    : 'JATOS：未确认保存。请保留 Excel，可重试同次提交，或联系主试。');
                showRetry(true);
            } finally {
                submitting = false;
                if (button) button.disabled = false;
            }
        };
        if (button) button.addEventListener('click', send);
        await send();
    }

    async function run() {
        if (!M || !global.XLSX) {
            setStatus('done-local-status', '本地 Excel：导出模块未加载，请联系主试。');
            return;
        }
        const jatosMode = M.wantsJatos();
        const s = M.readSession();
        if (!s) {
            setStatus('done-local-status', '本地 Excel：会话已结束或不存在，请从首页重新开始。');
            setStatus('done-cloud-status', '云端保存：未执行。');
            return;
        }
        const t1 = s.order[0], t2 = s.order[1];
        const a = s.tasks[t1], b = s.tasks[t2];
        if (!a.done || !b.done || !a.workbookB64 || !b.workbookB64) {
            setStatus('done-local-status', '本地 Excel：两个任务的数据未集齐，无法合并，请从首页重新开始。');
            setStatus('done-cloud-status', '云端保存：未执行。');
            return;
        }

        let wbs;
        try {
            wbs = {
                [t1]: global.XLSX.read(a.workbookB64, { type: 'base64' }),
                [t2]: global.XLSX.read(b.workbookB64, { type: 'base64' })
            };
        } catch (e) {
            setStatus('done-local-status', '本地 Excel：暂存数据损坏（' + e.message + '），请从首页重新开始。');
            return;
        }

        try {
            const wb = global.XLSX.utils.book_new();
            global.XLSX.utils.book_append_sheet(wb, sessionInfoSheet(s), 'Session Info');
            global.XLSX.utils.book_append_sheet(wb, allTrialsSheet(s, wbs), 'All Trials');
            appendTaskSheets(wb, s, wbs);

            const fileName = (s.group === 0 ? 'DEBUG_' : '') + 'exp0_CDT_' + s.subjectID + '.xlsx';
            const info = downloadWorkbook(wb, fileName);
            setStatus('done-local-status',
                '本地 Excel：已生成 ' + info.fileName + '（' + info.sheetCount + ' 个 sheet，' +
                info.size + ' 字节）。若未自动下载，请点击下方链接。');
        } catch (e) {
            console.error('[exp0_CDT] Excel export failed:', e);
            setStatus('done-local-status', '本地 Excel：合并导出失败（' + e.message + '），请联系主试。');
            if (!jatosMode) return;
        }

        if (jatosMode) {
            await finalizeJatos(s, wbs);
            return;
        }
        if (global.exp0LegacySupabaseReady && s.group !== 0) await global.exp0LegacySupabaseReady;
        await uploadRows(s, buildUploadRows(s));
        // 导出完成后清除会话，避免下一名被试误用上一场的暂存数据；
        // 页面上的手动下载链接是已生成的 blob URL，清会话不影响它。
        M.clearSession(s.sessionId);
    }

    global.CDTMergedExport = { run: run, buildUploadRows: buildUploadRows, buildJatosResult: buildJatosResult,
                               stripToBaseColumns: stripToBaseColumns,
                               allTrialsSheet: allTrialsSheet,
                               sessionInfoSheet: sessionInfoSheet,
                               appendTaskSheets: appendTaskSheets };
    if (typeof module !== 'undefined' && module.exports) module.exports = global.CDTMergedExport;
})(typeof window !== 'undefined' ? window : globalThis);
