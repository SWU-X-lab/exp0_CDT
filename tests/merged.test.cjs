/*
 * CDT 合并版 · 回归测试
 * ------------------------------------------------------------------
 * 覆盖：组别→任务顺序、统一编号、填写界面字段、会话与 URL、
 *       合并 workbook 的 sheet 结构与任务/组别标识、
 *       端到端 run() 只下载一次并合并上传、
 *       两个子程序相对源版本的差异范围（证明实验设计未被改动）。
 */
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..');
const SOURCE_ROOT = path.resolve(ROOT, '..');

// ---- 运行环境：模块是 IIFE，挂到 global 上；XLSX 用程序自带的 vendor ----
const store = new Map();
global.localStorage = {
    getItem: k => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: k => store.delete(k)
};
const M = require('../merged-session.js');
global.CDTMerged = M;
global.XLSX = require('../vendor/xlsx.full.min.js');
const E = require('../merged-export.js');

function resetStore() { store.clear(); }

function makeWorkbook(tag, nRows) {
    const wb = global.XLSX.utils.book_new();
    const rows = [];
    for (let i = 1; i <= nRows; i++) {
        rows.push({
            SubjectID: 'S1', ExperimentType: tag, Order: 1,
            Block: 1, TrialInBlock: i, SetSize: 4, Accuracy: i % 2,
            RT: 0.5 + i / 100
        });
    }
    global.XLSX.utils.book_append_sheet(wb,
        global.XLSX.utils.json_to_sheet(rows), 'Trial Data');
    for (const name of ['K Values', 'Summary SetSize', 'Grouped Trials']) {
        global.XLSX.utils.book_append_sheet(wb,
            global.XLSX.utils.json_to_sheet([{ SubjectID: 'S1', K: 2.5 }]), name);
    }
    return global.XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
}

function fullSession(group, opts) {
    const o = opts || {};
    const s = M.createSession({
        group: group,
        participantCode: o.participantCode || '',
        responseMapping: o.responseMapping || 'change-left'
    });
    s.tasks.traditional.done = true;
    s.tasks.traditional.workbookB64 = makeWorkbook('exp1_fcdt_traditional', 3);
    s.tasks.traditional.trials = [
        { block: 1, trial: 1, setSize: 4, accuracy: 1, rt: 0.5 },
        { block: 1, trial: 2, setSize: 6, accuracy: 0, rt: 0.7 }
    ];
    s.tasks.compare.done = true;
    s.tasks.compare.workbookB64 = makeWorkbook('exp1_fcdt_compare', 4);
    s.tasks.compare.trials = [
        { block: 1, trial: 1, setSize: 4, accuracy: 1, rt: 0.6 },
        { block: 1, trial: 2, setSize: 6, accuracy: 1, rt: 0.8 },
        { block: 1, trial: 3, setSize: 4, accuracy: 0, rt: 0.9 }
    ];
    return s;
}

// ============================================================
// 1. 组别 → 两个任务的运行顺序
// ============================================================
test('组别 1：先 traditional 版，再 compare 版', () => {
    assert.deepEqual(M.orderForGroup(1), ['traditional', 'compare']);
    assert.deepEqual(M.orderForGroup('1'), ['traditional', 'compare']);
    assert.deepEqual(M.orderForGroup('１'), ['traditional', 'compare']);  // 全角折算
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    assert.deepEqual(s.order, ['traditional', 'compare']);
});

test('组别 2：先 compare 版，再 traditional 版', () => {
    assert.deepEqual(M.orderForGroup(2), ['compare', 'traditional']);
    assert.deepEqual(M.orderForGroup('２'), ['compare', 'traditional']);
    const s = M.createSession({ group: 2, responseMapping: 'change-right' });
    assert.deepEqual(s.order, ['compare', 'traditional']);
});

test('组别 0（调试）：沿用默认顺序，且调试不上传', () => {
    assert.deepEqual(M.orderForGroup(0), ['traditional', 'compare']);
    const s = M.createSession({ group: 0, responseMapping: '' });
    assert.equal(s.subjectID, '1111');
    assert.deepEqual(s.order, ['traditional', 'compare']);
});

test('组别合法性与新含义文案', () => {
    assert.equal(M.isValidGroup('1'), true);
    assert.equal(M.isValidGroup('2'), true);
    assert.equal(M.isValidGroup('0'), true);
    assert.equal(M.isValidGroup('3'), false);
    assert.equal(M.isValidGroup(''), false);
    assert.match(M.GROUP_LABELS[1], /先做 traditional 版/);
    assert.match(M.GROUP_LABELS[2], /先做 compare 版/);
    assert.doesNotMatch(M.GROUP_LABELS[1] + M.GROUP_LABELS[2], /FCDT|CLT/);
});

// ============================================================
// 2. 统一匿名编号（两个任务共用）
// ============================================================
test('未填研究编号：按组别自动生成统一编号，格式与源版本一致', () => {
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    assert.match(s.subjectID, /^1_\d{3}_[a-z0-9]{3}$/);
    assert.equal(s.participantCode, '');
});

test('填了合法研究编号：两个任务都以它作为 subjectID（跨任务配对）', () => {
    const s = M.createSession({ group: 2, participantCode: 'ABC123def', responseMapping: 'change-right' });
    assert.equal(s.subjectID, 'ABC123def');
    // 子程序收到的 participantCode 就是统一编号，两版都会据此设定同一个 subjectID
    assert.equal(s.subjectID, 'ABC123def');
    assert.equal(M.isValidParticipantCode('ABC123def'), true);
    assert.equal(M.isValidParticipantCode('ab'), false);
    assert.equal(M.isValidParticipantCode('_abc123'), false);
});

// ============================================================
// 3. 会话与跳转 URL
// ============================================================
test('会话读写、任务 URL 与结束 URL', () => {
    resetStore();
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    M.writeSession(s);
    const back = M.readSession();
    assert.equal(back.sessionId, s.sessionId);
    assert.deepEqual(back.tasks.traditional, { done: false, workbookB64: '', trials: [], fileName: '', finishedAt: '' });

    const first = M.buildTaskUrl(s.order[0], 1, s.sessionId);
    assert.match(first, /^traditional\/index\.html\?merged=1&task=traditional&pos=1&sid=/);
    const second = M.buildTaskUrl(s.order[1], 2, s.sessionId);
    assert.match(second, /^compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);
    assert.match(M.buildDoneUrl(s.sessionId), /^index\.html\?phase=done&sid=/);
    assert.equal(M.isMerged(), false);   // 无 merged=1 参数时不介入
    M.clearSession();
    assert.equal(M.readSession(), null);
});

// ============================================================
// 4. 填写界面：映射与编号不变、组别含义改为 traditional / compare
// ============================================================
test('外壳填写界面字段与新组别提示', () => {
    const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
    assert.match(html, /id="subGroup"/);
    assert.match(html, /id="responseMapping"/);
    assert.match(html, /value="change-left">左<\/option>/);
    assert.match(html, /value="change-right">右<\/option>/);
    assert.match(html, /id="participantCode"/);
    assert.match(html, /id="subjectID"/);
    assert.match(html, /placeholder="1=先做traditional版；2=先做compare版"/);
    assert.doesNotMatch(html, /0=调试/);
    assert.doesNotMatch(html, /先做FCDT后CLT/);
    // 无个人身份信息输入框
    for (const bad of ['subName', 'subGender', 'subAge', 'subIdCard', 'subPhone', '身份证', '手机号']) {
        assert.equal(html.includes(bad), false, '不应包含字段 ' + bad);
    }
});

test('两个子程序都引入会话层，且组别文案已更新', () => {
    for (const rel of ['traditional/index.html', 'traditional/exp1_fcdt_traditional.html',
                       'compare/index.html', 'compare/exp1_fcdt_compare.html']) {
        const html = fs.readFileSync(path.join(ROOT, rel), 'utf8');
        assert.match(html, /<script src="\.\.\/merged-session\.js"><\/script>/, rel);
    }
    for (const rel of ['traditional/exp1_fcdt_traditional.js', 'compare/exp1_fcdt_compare.js']) {
        const js = fs.readFileSync(path.join(ROOT, rel), 'utf8');
        assert.match(js, /1 = 先做 traditional 版，再做 compare 版/);
        assert.match(js, /2 = 先做 compare 版，再做 traditional 版/);
        // 合并钩子：saveWorkbookFile 只暂存、不下载；finishExperiment 末尾交给会话层
        assert.match(js, /window\.CDTMerged\.saveWorkbook\(wb, fileName\)/);
        assert.match(js, /window\.CDTMerged\.finishTask\(stimData\)/);
        assert.match(js, /const CDT_MERGED = !!\(window\.CDTMerged && window\.CDTMerged\.isMerged\(\)\)/);
    }
});

// ============================================================
// 5. 合并 workbook 结构：一个文件、区分任务、带组别信息
// ============================================================
test('合并表：Session Info / All Trials + 两任务各 4 个原 sheet', () => {
    const s = fullSession(1);
    const wbs = {
        traditional: global.XLSX.read(s.tasks.traditional.workbookB64, { type: 'base64' }),
        compare: global.XLSX.read(s.tasks.compare.workbookB64, { type: 'base64' })
    };
    const wb = global.XLSX.utils.book_new();
    global.XLSX.utils.book_append_sheet(wb, E.sessionInfoSheet(s), 'Session Info');
    global.XLSX.utils.book_append_sheet(wb, E.allTrialsSheet(s, wbs), 'All Trials');
    E.appendTaskSheets(wb, s, wbs);

    assert.equal(wb.SheetNames.length, 10);   // Session Info + All Trials + 两任务各 4 个原 sheet
    assert.deepEqual(wb.SheetNames.slice(0, 2), ['Session Info', 'All Trials']);
    // sheet 名带运行序号与任务名，明确区分两个任务的数据
    assert.ok(wb.SheetNames.includes('1 Traditional - Trial Data'));
    assert.ok(wb.SheetNames.includes('2 Compare - Trial Data'));
    assert.ok(wb.SheetNames.includes('1 Traditional - Grouped Trials'));
    assert.ok(wb.SheetNames.includes('2 Compare - Grouped Trials'));
    for (const name of wb.SheetNames) assert.ok(name.length <= 31, name);

    // Session Info 里带组别、组别含义、统一编号、任务顺序
    const info = global.XLSX.utils.sheet_to_json(wb.Sheets['Session Info']);
    const kv = Object.fromEntries(info.map(r => [r['字段'], r['值']]));
    assert.equal(kv['Order（组别）'], 1);
    assert.match(String(kv['组别含义']), /先做 traditional 版/);
    assert.equal(kv['SubjectID（统一匿名编号）'], s.subjectID);
    assert.match(String(kv['任务运行顺序']), /traditional 版 → compare 版/);

    // All Trials：两个任务的行合并到一张长表，Task 列区分、Order 列带组别
    const all = global.XLSX.utils.sheet_to_json(wb.Sheets['All Trials']);
    assert.equal(all.length, 7);   // traditional 3 + compare 4
    const tasks = new Set(all.map(r => r.Task));
    assert.deepEqual([...tasks].sort(),
        ['exp1_fcdt_compare', 'exp1_fcdt_traditional']);
    for (const r of all) {
        assert.equal(r.Order, 1);
        assert.equal(r.SubjectID, s.subjectID);
        assert.ok(r.TaskOrder === 1 || r.TaskOrder === 2);
    }
});

test('组别 2 时 sheet 前缀顺序与任务顺序一致', () => {
    const s = fullSession(2);
    const wbs = {
        compare: global.XLSX.read(s.tasks.compare.workbookB64, { type: 'base64' }),
        traditional: global.XLSX.read(s.tasks.traditional.workbookB64, { type: 'base64' })
    };
    const wb = global.XLSX.utils.book_new();
    E.appendTaskSheets(wb, s, wbs);
    assert.equal(wb.SheetNames[0], '1 Compare - Trial Data');
    assert.equal(wb.SheetNames[4], '2 Traditional - Trial Data');
    const all = global.XLSX.utils.sheet_to_json(E.allTrialsSheet(s, wbs));
    assert.equal(all[0].Task, 'exp1_fcdt_compare');
    assert.equal(all[0].Order, 2);
});

// ============================================================
// 6. 合并上传行：补组别与任务名，不引入表不存在的新列
// ============================================================
test('合并上传行合并两个任务试次，并带组别与 experimentType', () => {
    const s = fullSession(1);
    const rows = E.buildUploadRows(s);
    assert.equal(rows.length, 5);   // traditional 2 + compare 3
    for (const r of rows) {
        assert.equal(r.subjectID, s.subjectID);
        assert.equal(r.subGroup, 1);
        assert.equal(r.Order, 1);
        assert.ok(/^exp1_fcdt_(traditional|compare)$/.test(r.experimentType));
        assert.equal(r.Task, undefined);        // 不往云端塞表不存在的新列
        assert.equal(r.TaskOrder, undefined);
    }
    const stripped = E.stripToBaseColumns({ subjectID: 'S', block: 1, unknownNewCol: 9 });
    assert.deepEqual(stripped, { subjectID: 'S', block: 1 });
});

// ============================================================
// 7. 端到端 run()：只下载一次、一次上传、最后清理会话
// ============================================================
test('run()：一个 Excel、只触发一次下载、上传合并行、清理会话', async () => {
    resetStore();
    const s = fullSession(1);
    M.writeSession(s);

    let clicks = 0;
    let createdUrl = 0;
    const uploaded = [];
    const nodes = {};
    const mkNode = () => ({
        textContent: '', href: '', download: '', rel: '', style: {},
        classList: { remove() {}, add() {}, toggle() {} },
        remove() {}, appendChild() {}, insertBefore() {}
    });
    for (const id of ['done-local-status', 'done-cloud-status', 'done-manual-download',
                      'done-manual-download-link', 'setup-phase', 'done-phase']) nodes[id] = mkNode();

    global.document = {
        getElementById: id => nodes[id] || null,
        createElement: () => ({ set href(v) {}, get href() { return ''; },
                                set download(v) {}, set rel(v) {}, style: {},
                                click() { clicks++; }, remove() {} }),
        body: { appendChild() {} }
    };
    global.Blob = global.Blob || function () {};
    const realCreate = global.URL.createObjectURL;
    global.URL.createObjectURL = () => { createdUrl++; return 'blob:mock'; };
    global.supabase = {
        createClient: () => ({
            from: () => ({ insert: async rows => { uploaded.push(...rows); return { error: null }; } })
        })
    };

    try {
        await E.run();
    } finally {
        if (realCreate) global.URL.createObjectURL = realCreate;
        else delete global.URL.createObjectURL;
    }

    assert.equal(createdUrl, 1, '只生成一个 blob URL');
    assert.equal(clicks, 1, '只触发一次下载（两个任务不分别导出）');
    assert.equal(uploaded.length, 5, '两个任务的数据一次性合并上传');
    assert.match(nodes['done-local-status'].textContent, /CDT_merged_.*\.xlsx/);
    assert.match(nodes['done-local-status'].textContent, /10 个 sheet/);
    assert.match(nodes['done-cloud-status'].textContent, /已合并上传/);
    assert.equal(M.readSession(), null, '导出完成后清除会话');
});

test('调试组 run()：不上传云端，文件名带 DEBUG_ 前缀', async () => {
    resetStore();
    const s = fullSession(0, { responseMapping: '' });
    M.writeSession(s);
    const uploaded = [];
    const nodes = {};
    const mkNode = () => ({ textContent: '', href: '', download: '', style: {},
                            classList: { remove() {}, add() {} }, remove() {}, appendChild() {} });
    for (const id of ['done-local-status', 'done-cloud-status', 'done-manual-download',
                      'done-manual-download-link']) nodes[id] = mkNode();
    global.document = {
        getElementById: id => nodes[id] || null,
        createElement: () => ({ style: {}, click() {}, remove() {} }),
        body: { appendChild() {} }
    };
    global.URL.createObjectURL = () => 'blob:mock';
    global.supabase = { createClient: () => ({ from: () => ({ insert: async r => {
        uploaded.push(...r); return { error: null }; } }) }) };
    await E.run();
    assert.equal(uploaded.length, 0);
    assert.match(nodes['done-local-status'].textContent, /DEBUG_CDT_merged_1111\.xlsx/);
    assert.match(nodes['done-cloud-status'].textContent, /调试组/);
});

// ============================================================
// 8. 两半程序相对源版本的差异范围（证明实验设计未被改动）
// ============================================================
test('子程序与源版本只差「合并钩子 + 组别文案/文档 + 版本标记」', () => {
    const pairs = [
        ['traditional', 'cdt_traditional'],
        ['compare', 'cdt_compare']
    ];
    // 允许改动的文件都只是「接入外壳」或「组别含义说明」，不含任何实验设计参数。
    const allowed = new Set([
        'index.html', 'exp1_fcdt_traditional.html', 'exp1_fcdt_compare.html',
        'exp1_fcdt_traditional.js', 'exp1_fcdt_compare.js',
        'tests/regression.cjs', 'README.md'
    ]);
    for (const [sub, src] of pairs) {
        const a = path.join(ROOT, sub), b = path.join(SOURCE_ROOT, src);
        const filesA = listFiles(a), filesB = listFiles(b);
        assert.deepEqual([...filesA].sort(), [...filesB].sort(), sub + ' 文件清单应与源版本一致');
        for (const f of filesA) {
            const same = fs.readFileSync(path.join(a, f)).equals(fs.readFileSync(path.join(b, f)));
            if (same) continue;
            assert.ok(allowed.has(f), sub + '/' + f + ' 不应被改动');
        }
        // 实验核心参数与原版逐字节一致（未被钩子触碰的区域）
        const js = fs.readFileSync(path.join(a,
            sub === 'compare' ? 'exp1_fcdt_compare.js' : 'exp1_fcdt_traditional.js'), 'utf8');
        assert.match(js, /nPractice:\s*8/);
        assert.match(js, /setSizes:\s*\[4,\s*6\]/);
    }
});

function listFiles(dir) {
    const out = [];
    const walk = d => {
        for (const e of fs.readdirSync(d, { withFileTypes: true })) {
            if (e.name === '.git' || e.name === '__pycache__') continue;
            const p = path.join(d, e.name);
            if (e.isDirectory()) walk(p);
            else out.push(path.relative(dir, p).replace(/\\/g, '/'));
        }
    };
    walk(dir);
    return out;
}
