/*
 * exp0_CDT · 回归测试
 * ------------------------------------------------------------------
 * 覆盖：组别→任务顺序与 T/C 字母、新匿名编号规则（T/C + L/R + 5 位数字）、
 *       填写界面与结束语界面、会话与 URL（含 30 秒休息页）、
 *       合并 workbook 的 sheet 结构与任务/组别标识、
 *       端到端 run() 只下载一次并合并上传、
 *       任务 1 → 休息页 / 任务 2 → 结束语页的跳转、
 *       休息页样式与 block 间休息一致、调试组跳过、
 *       两个子程序相对源版本的差异范围（证明实验设计未被改动）。
 */
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..');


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
// 必须在 global.document 被任何测试设置之前载入，避免模块底部自动 run()。
const R = require('../merged-rest.js');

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
// 1. 组别 → 两个任务的运行顺序、T/C 字母
// ============================================================
test('组别 1：先 traditional 版，再 compare 版（T 组）', () => {
    assert.deepEqual(M.orderForGroup(1), ['traditional', 'compare']);
    assert.deepEqual(M.orderForGroup('1'), ['traditional', 'compare']);
    assert.deepEqual(M.orderForGroup('１'), ['traditional', 'compare']);  // 全角折算
    assert.equal(M.groupLetter(1), 'T');
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    assert.deepEqual(s.order, ['traditional', 'compare']);
    assert.match(s.subjectID, /^TL\d{5}$/);
});

test('组别 2：先 compare 版，再 traditional 版（C 组）', () => {
    assert.deepEqual(M.orderForGroup(2), ['compare', 'traditional']);
    assert.deepEqual(M.orderForGroup('２'), ['compare', 'traditional']);
    assert.equal(M.groupLetter(2), 'C');
    const s = M.createSession({ group: 2, responseMapping: 'change-right' });
    assert.deepEqual(s.order, ['compare', 'traditional']);
    assert.match(s.subjectID, /^CR\d{5}$/);
});

test('组别 0（调试）：使用 00000 并按 assignedGroup 决定任务顺序', () => {
    assert.deepEqual(M.orderForGroup(0), ['traditional', 'compare']);
    assert.equal(M.groupLetter(0), '');
    for (const assignedGroup of [1, 2]) {
        const s = M.createSession({ group: 0, debugMode: true, assignedGroup, responseMapping: '' });
        assert.equal(s.subjectID, '00000');
        assert.deepEqual(s.order, assignedGroup === 1
            ? ['traditional', 'compare'] : ['compare', 'traditional']);
    }
});

test('组别合法性与新含义文案（含 T/C）', () => {
    assert.equal(M.isValidGroup('1'), true);
    assert.equal(M.isValidGroup('2'), true);
    assert.equal(M.isValidGroup('0'), true);
    assert.equal(M.isValidGroup('3'), false);
    assert.equal(M.isValidGroup(''), false);
    assert.match(M.GROUP_LABELS[1], /先做 traditional 版/);
    assert.match(M.GROUP_LABELS[2], /先做 compare 版/);
    assert.match(M.GROUP_LABELS[1], /T 组/);
    assert.match(M.GROUP_LABELS[2], /C 组/);
    assert.doesNotMatch(M.GROUP_LABELS[1] + M.GROUP_LABELS[2], /FCDT|CLT/);
});

// ============================================================
// 2. 统一匿名编号（两个任务共用）：组别字母 + 映射字母 + 5 位数字
// ============================================================
test('新编号规则：T/C + L/R + 5 位随机数字，四种组合均正确', () => {
    const cases = [
        [1, 'change-left', /^TL\d{5}$/],
        [1, 'change-right', /^TR\d{5}$/],
        [2, 'change-left', /^CL\d{5}$/],
        [2, 'change-right', /^CR\d{5}$/]
    ];
    for (const [group, mapping, re] of cases) {
        const s = M.createSession({ group: group, responseMapping: mapping });
        assert.match(s.subjectID, re);
        assert.equal(s.subjectID.length, 7);
    }
    assert.equal(M.mappingLetter('change-left'), 'L');
    assert.equal(M.mappingLetter('change-right'), 'R');
    assert.equal(M.mappingLetter(''), '');
    assert.equal(M.generateSubjectID(0, 'change-left'), '00000');
    assert.doesNotMatch(M.generateSubjectID(1, 'change-left'), /^1_/);  // 旧格式已废弃
});

test('首页选择映射到原有内部组别和反应映射值', () => {
    const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
    const shell = fs.readFileSync(path.join(ROOT, 'shell.js'), 'utf8');
    assert.match(html, /value="T"/);
    assert.match(html, /value="C"/);
    assert.match(html, /value="L"/);
    assert.match(html, /value="R"/);
    assert.match(shell, /groupLetter === 'T' \? '1' : groupLetter === 'C' \? '2'/);
    assert.match(shell, /mappingLetter === 'L' \? 'change-left' : mappingLetter === 'R' \? 'change-right'/);
    assert.match(shell, /M\.generateSubjectID\(v\.group, v\.mapping\)/);
    assert.doesNotMatch(shell, /resolveSubjectID/);
    assert.match(html, /id="subjectID" inputmode="numeric"/);
    assert.doesNotMatch(html, /debug-code|debug-start-btn|主试调试入口|00000/);
    assert.match(shell, /subjectID: debug \? '00000' : formalSubjectId\(v\)/);
});

test('createSession 可复用外壳预览过的编号，保证显示与落库一致', () => {
    const s = M.createSession({ group: 1, responseMapping: 'change-right', subjectID: 'TR00042' });
    assert.equal(s.subjectID, 'TR00042');
});

// ============================================================
// 3. 会话与跳转 URL（含 30 秒休息页）
// ============================================================
test('会话读写、任务 URL、休息 URL 与结束 URL', () => {
    resetStore();
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    M.writeSession(s);
    const back = M.readSession();
    assert.equal(back.sessionId, s.sessionId);
    assert.deepEqual(back.tasks.traditional, { done: false, status: 'pending', workbookB64: '', trialCount: 0, fileName: '', finishedAt: '' });

    const first = M.buildTaskUrl(s.order[0], 1, s.sessionId);
    assert.match(first, /^traditional\/index\.html\?merged=1&task=traditional&pos=1&sid=/);
    const second = M.buildTaskUrl(s.order[1], 2, s.sessionId);
    assert.match(second, /^compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);
    assert.match(M.buildRestUrl(s.sessionId), /^between-rest\.html\?sid=/);
    assert.match(M.buildDoneUrl(s.sessionId), /^index\.html\?phase=done&sid=/);
    assert.equal(M.REST_SECONDS, 30);
    assert.equal(M.isMerged(), false);   // 无 merged=1 参数时不介入
    M.clearSession();
    assert.equal(M.readSession(), null);
});

test('跳转 URL 按页面层级补前缀：子任务页带 ../，顶层页不带', () => {
    const saved = global.location;
    try {
        global.location = {
            pathname: '/exp0_CDT/traditional/index.html',
            search: '?merged=1&task=traditional&pos=1', href: ''
        };
        assert.match(M.buildRestUrl('s1'), /^\.\.\/between-rest\.html\?sid=/);
        assert.match(M.buildDoneUrl('s1'), /^\.\.\/index\.html\?phase=done&sid=/);
        assert.match(M.buildTaskUrl('compare', 2, 's1'), /^\.\.\/compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);

        global.location = { pathname: '/exp0_CDT/between-rest.html', search: '', href: '' };
        assert.match(M.buildRestUrl('s1'), /^between-rest\.html\?sid=/);
        assert.match(M.buildDoneUrl('s1'), /^index\.html\?phase=done&sid=/);
        assert.match(M.buildTaskUrl('compare', 2, 's1'), /^compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);
    } finally {
        global.location = saved;
    }
});

// ============================================================
// 4. 填写界面与结束语界面
// ============================================================
test('外壳填写界面字段、新组别提示与 exp0_CDT 名称', () => {
    const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
    assert.match(html, /<title>exp0_CDT/);
    assert.match(html, /<h1>exp0_CDT<\/h1>/);
    assert.match(html, /id="subGroup"/);
    assert.match(html, /value="T">T<\/option>/);
    assert.match(html, /value="C">C<\/option>/);
    assert.match(html, /id="responseMapping"/);
    assert.match(html, /value="L">L（左）<\/option>/);
    assert.match(html, /value="R">R（右）<\/option>/);
    // 首页显示自动生成并锁定的被试编号栏；主试可输入 00000 进入调试。
    assert.doesNotMatch(html, /id="participantCode"/);
    assert.match(html, /id="subjectID"/);
    assert.match(html, /组别（T\/C）/);
    assert.match(html, /类型（L\/R）/);
    assert.doesNotMatch(html, /0=调试/);
    assert.doesNotMatch(html, /先做FCDT后CLT/);
    // 无个人身份信息输入框
    for (const bad of ['subName', 'subGender', 'subAge', 'subIdCard', 'subPhone', '身份证', '手机号']) {
        assert.equal(html.includes(bad), false, '不应包含字段 ' + bad);
    }
});

test('结束语界面只在第二个任务后出现：done-phase 采用 match-end 版式', () => {
    const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
    const css = fs.readFileSync(path.join(ROOT, 'style.css'), 'utf8');
    assert.match(html, /id="done-phase" class="screen hidden match-end"/);
    assert.match(html, /class="end-thanks">实验结束！/);
    assert.match(html, /感谢您的参与/);
    assert.match(html, /phase=done/);
    assert.match(css, /#done-phase\.match-end \.end-thanks/);
    assert.match(css, /#done-phase\.match-end \.end-line/);
    // 与 block 间休息使用同一份样式规则
    assert.match(css, /#break-phase\.match-break \.rest-countdown/);
});

test('两个子程序都引入会话层、组别文案已更新、且合并时不显示自己的结束语', () => {
    for (const rel of ['traditional/index.html', 'traditional/exp1_fcdt_traditional.html',
                       'compare/index.html', 'compare/exp1_fcdt_compare.html']) {
        const html = fs.readFileSync(path.join(ROOT, rel), 'utf8');
        assert.match(html, /<script src="\.\.\/merged-session\.js\?v=20261205-combined-rest"><\/script>/, rel);
        assert.match(html, /exp1_fcdt_.*\.js\?v=20261205-after-instructions/, rel);
    }
    for (const rel of ['traditional/exp1_fcdt_traditional.js', 'compare/exp1_fcdt_compare.js']) {
        const js = fs.readFileSync(path.join(ROOT, rel), 'utf8');
        assert.match(js, /1 = 先做 traditional 版，再做 compare 版/);
        assert.match(js, /2 = 先做 compare 版，再做 traditional 版/);
        // 合并钩子：saveWorkbookFile 只暂存、不下载；finishExperiment 末尾交给会话层
        assert.match(js, /window\.CDTMerged\.saveWorkbook\(wb, fileName\)/);
        assert.match(js, /window\.CDTMerged\.finishTask\(stimData, completedNormally, allFormalTrials\)/);
        assert.match(js, /const CDT_MERGED = !!\(window\.CDTMerged && window\.CDTMerged\.isMerged\(\)\)/);
        // 结束语界面的抑制
        if (rel.indexOf('traditional') !== -1) {
            assert.match(js, /if \(!CDT_MERGED\) switchScreen\('finished'\);/);
        } else {
            assert.match(js, /if \(CDT_MERGED\) return;\s*switchScreen\('finished'\);/);
        }
    }
});

// ============================================================
// 5. 任务间 30 秒强制休息页（样式与 block 间休息一致）
// ============================================================
test('休息页：30 秒倒计时、复用 block 间休息的全部样式类', () => {
    const html = fs.readFileSync(path.join(ROOT, 'between-rest.html'), 'utf8');
    const css = fs.readFileSync(path.join(ROOT, 'style.css'), 'utf8');
    const js = fs.readFileSync(path.join(ROOT, 'merged-rest.js'), 'utf8');
    assert.match(html, /id="break-phase" class="screen match-break"/);
    for (const cls of ['rest-stack', 'rest-acc', 'rest-nudge', 'rest-slot', 'rest-countdown', 'rest-hint']) {
        assert.match(html, new RegExp('class="' + cls + '"'), cls);
    }
    assert.match(html, /id="rest-countdown">30</);
    assert.match(html, /<script src="merged-rest\.js\?v=20261205-after-instructions"><\/script>/);
    assert.equal(R.REST_SECONDS, 30);
    assert.match(js, /REST_SECONDS/);
    for (const sel of ['#break-phase.match-break .rest-acc',
                       '#break-phase.match-break .rest-nudge',
                       '#break-phase.match-break .rest-countdown',
                       '#break-phase.match-break .rest-hint']) {
        assert.ok(css.includes(sel), sel);
    }
});

function withRestMocks(session, fn) {
    const saved = {
        location: global.location, document: global.document,
        setInterval: global.setInterval, clearInterval: global.clearInterval
    };
    let keyHandler = null, tick = null;
    const nodes = {};
    for (const id of ['rest-countdown', 'rest-wait', 'rest-acc', 'rest-task-acc', 'rest-nudge', 'rest-hint']) {
        const hidden = new Set(['hidden']);
        nodes[id] = {
            textContent: '', innerHTML: '',
            classList: { add: c => hidden.add(c), remove: c => hidden.delete(c), contains: c => hidden.has(c) },
            _hidden: hidden
        };
    }
    global.location = { search: '?sid=' + session.sessionId, href: '' };
    global.document = {
        getElementById: id => nodes[id] || null,
        addEventListener: (type, cb) => { if (type === 'keydown') keyHandler = cb; }
    };
    global.setInterval = cb => { tick = cb; return 1; };
    global.clearInterval = () => {};
    try {
        return fn(nodes, () => keyHandler, () => tick);
    } finally {
        global.location = saved.location;
        global.document = saved.document;
        global.setInterval = saved.setInterval;
        global.clearInterval = saved.clearInterval;
    }
}

test('正式组：强制 30 秒，倒计时内 SPACE 无效，结束后 SPACE 进入任务 2', () => {
    resetStore();
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    s.tasks.traditional.done = true;
    s.tasks.traditional.feedback = { blockAccuracy: 70, taskAccuracy: 58 };
    M.writeSession(s);
    withRestMocks(s, (nodes, getKey, getTick) => {
        const state = R.run();
        assert.equal(nodes['rest-countdown'].textContent, '30');
        assert.equal(nodes['rest-acc'].textContent, '最后一个区块正确率：70%');
        assert.equal(nodes['rest-task-acc'].textContent, '本任务总正确率：58%');
        assert.equal(nodes['rest-wait']._hidden.has('hidden'), true);
        getKey()({ code: 'Space', preventDefault() {} });
        assert.equal(global.location.href, '', '强制休息期间不能跳过');
        for (let i = 0; i < 30; i++) getTick()();
        assert.equal(state.countdownDone, true);
        assert.equal(nodes['rest-wait']._hidden.has('hidden'), false);
        getKey()({ code: 'Space', repeat: true, preventDefault() {} });
        assert.equal(global.location.href, '', '长按不能自动跳转');
        getKey()({ code: 'Space', preventDefault() {} });
        assert.match(global.location.href, /^compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);
    });
});

test('调试组：任务间休息同样等待 30 秒，再按 SPACE 进入任务 2', () => {
    resetStore();
    const s = M.createSession({ group: 0, debugMode: true, assignedGroup: 1, responseMapping: '' });
    s.tasks.traditional.done = true;
    M.writeSession(s);
    assert.equal(s.subjectID, '00000');
    withRestMocks(s, (nodes, getKey, getTick) => {
        R.run();
        assert.equal(nodes['rest-countdown'].textContent, '30');
        getKey()({ code: 'Space', preventDefault() {} });
        assert.equal(global.location.href, '', '调试场次也不能提前跳过任务间休息');
        for (let i = 0; i < 30; i++) getTick()();
        assert.equal(global.location.href, '', '倒计时结束后不自动跳转');
        getKey()({ code: 'Space', preventDefault() {} });
        assert.match(global.location.href, /^compare\/index\.html\?merged=1&task=compare&pos=2&sid=/);
    });
});

function planRows(debug = false) {
    const perCell = debug ? 6 : 15;
    const perBlock = debug ? 8 : 20;
    let n = 0;
    return [4, 6].flatMap(setSize => [0,1].flatMap(isChange => Array.from({ length: perCell }, () => {
        n++;
        return { TrialGlobal: n, block: Math.ceil(n / perBlock), trial: (n - 1) % perBlock + 1,
                 setSize, isChange, TrialStatus: n % 2 ? 'valid' : 'timeout' };
    })));
}

test('finishTask：任务 1 → 30 秒休息页；任务 2 → 结束语页', () => {
    resetStore();
    const s = M.createSession({ group: 1, responseMapping: 'change-left' });
    M.writeSession(s);
    const saved = { location: global.location, document: global.document, setTimeout: global.setTimeout };
    global.document = {
        body: { appendChild() {} },
        getElementById: () => null,
        createElement: () => ({ id: '', innerHTML: '', setAttribute() {} })
    };
    global.setTimeout = () => 0;   // 不真正跳转，只检查返回的 URL
    try {
        global.location = { search: '?merged=1&task=traditional&pos=1&sid=' + s.sessionId, href: '' };
        M.saveWorkbook(global.XLSX.read(makeWorkbook('traditional', 1), { type: 'base64' }), 'traditional.xlsx');
        assert.equal(M.isFirstTask(), true);
        const u1 = M.finishTask(planRows().map(row => ({ ...row, accuracy: row.TrialGlobal % 3 ? 1 : 0 })));
        assert.match(u1, /^between-rest\.html\?sid=/);
        assert.deepEqual(M.readSession().tasks.traditional.feedback, { blockAccuracy: 65, taskAccuracy: 67 });

        global.location = { search: '?merged=1&task=compare&pos=2&sid=' + s.sessionId, href: '' };
        assert.equal(M.isFirstTask(), false);
        M.saveWorkbook(global.XLSX.read(makeWorkbook('compare', 1), { type: 'base64' }), 'compare.xlsx');
        const u2 = M.finishTask(planRows());
        assert.match(u2, /^index\.html\?phase=done&sid=/);
        const back = M.readSession();
        assert.equal(back.tasks.traditional.done, true);
        assert.equal(back.tasks.compare.done, true);
    } finally {
        global.location = saved.location;
        global.document = saved.document;
        global.setTimeout = saved.setTimeout;
    }
});

// ============================================================
// 6. 合并 workbook 结构：一个文件、区分任务、带组别信息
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
    assert.ok(wb.SheetNames.includes('1 Traditional - Trial Data'));
    assert.ok(wb.SheetNames.includes('2 Compare - Trial Data'));
    assert.ok(wb.SheetNames.includes('1 Traditional - Grouped Trials'));
    assert.ok(wb.SheetNames.includes('2 Compare - Grouped Trials'));
    for (const name of wb.SheetNames) assert.ok(name.length <= 31, name);

    const info = global.XLSX.utils.sheet_to_json(wb.Sheets['Session Info']);
    const kv = Object.fromEntries(info.map(r => [r['字段'], r['值']]));
    assert.equal(kv['Order（组别）'], 1);
    assert.match(String(kv['组别含义']), /先做 traditional 版/);
    assert.equal(kv['组别字母（T/C）'], 'T');
    assert.equal(kv['反应映射字母（L/R）'], 'L');
    assert.equal(kv['SubjectID（统一匿名编号）'], s.subjectID);
    assert.match(String(kv['任务运行顺序']), /traditional 版 → compare 版/);

    const all = global.XLSX.utils.sheet_to_json(wb.Sheets['All Trials']);
    assert.equal(all.length, 7);   // traditional 3 + compare 4
    const tasks = new Set(all.map(r => r.Task));
    assert.deepEqual([...tasks].sort(),
        ['compare', 'traditional']);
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
    assert.equal(all[0].Task, 'compare');
    assert.equal(all[0].Order, 2);
});

// ============================================================
// 7. 合并上传行：补组别与任务名，不引入表不存在的新列
// ============================================================
test('合并上传行合并两个任务试次，并带组别与 experimentType', () => {
    const s = fullSession(1);
    const rows = E.buildUploadRows(s);
    assert.equal(rows.length, 7);   // 两个暂存 workbook 的 Trial Data 行：3 + 4
    for (const r of rows) {
        assert.equal(r.subjectID, s.subjectID);
        assert.equal(r.subGroup, 1);
        assert.equal(r.Order, 1);
        assert.ok(/^(traditional|compare)$/.test(r.experimentType));
        assert.equal(r.Task, undefined);        // 不往云端塞表不存在的新列
        assert.equal(r.TaskOrder, undefined);
    }
    const stripped = E.stripToBaseColumns({ subjectID: 'S', block: 1, unknownNewCol: 9 });
    assert.deepEqual(stripped, { subjectID: 'S', block: 1 });
});

// ============================================================
// 8. 端到端 run()：只下载一次、一次上传、最后清理会话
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
    assert.equal(uploaded.length, 7, '两个任务的 Trial Data 一次性合并上传');
    assert.match(nodes['done-local-status'].textContent, /exp0_CDT_.*\.xlsx/);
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
    assert.match(nodes['done-local-status'].textContent, /DEBUG_exp0_CDT_00000\.xlsx/);
    assert.match(nodes['done-cloud-status'].textContent, /调试组/);
});

// ============================================================
// 9. 完成门槛、颜色配额与本地文件
// ============================================================
test('合并流程拒绝重复、缺失、中断试次及错误条件；真实超时仍是完成的试次', () => {
    for (const debug of [false, true]) {
        const rows = planRows(debug);
        assert.equal(M.completeTrialPlan(rows, debug), true);
        assert.equal(M.completeTrialPlan(rows.slice(1), debug), false);
        assert.equal(M.completeTrialPlan([...rows.slice(1), rows[1]], debug), false);
        assert.equal(M.completeTrialPlan([{ ...rows[0], TrialStatus: 'interrupted' }, ...rows.slice(1)], debug), false);
        assert.equal(M.completeTrialPlan([{ ...rows[0], setSize: 6 }, ...rows.slice(1)], debug), false);
    }
});

test('中断的工作簿可备份，不能进入正片、结束页或上传', () => {
    resetStore();
    const s = M.createSession({ group: 2, responseMapping: 'change-right' });
    M.writeSession(s);
    const saved = { location: global.location, document: global.document, setTimeout: global.setTimeout };
    global.location = { search: '?merged=1&task=compare&pos=1&sid=' + s.sessionId };
    delete global.document;
    global.setTimeout = () => assert.fail('未完成会话不应跳转');
    try {
        M.saveWorkbook(global.XLSX.read(makeWorkbook('compare', 1), { type: 'base64' }), 'partial.xlsx');
        assert.equal(M.finishTask([planRows()[0]], false), null);
        const state = M.readSession().tasks.compare;
        assert.equal(state.done, false);
        assert.equal(state.status, 'partial');
        assert.ok(state.workbookB64);
    } finally {
        global.location = saved.location;
        global.document = saved.document;
        global.setTimeout = saved.setTimeout;
    }
});

test('两种试次数的变化后九色配额精确、可复现，不改变条件或左右顺序', () => {
    for (const debug of [false, true]) {
        const seedChanges = planRows(debug).map(row => ({ ...row, change: row.isChange, plannedChangeSide: row.trial % 2 ? 'left' : 'right' }));
        const patterns = new Set();
        for (let seed = 1; seed <= 100; seed++) {
            const original = structuredClone(seedChanges);
            const plans = M.assignProbeColors(structuredClone(original), seed);
            const colors = plans.filter((t) => t.change).map(t => t.plannedProbeColor);
            patterns.add(colors.join(','));
            assert.deepEqual(plans.map(({plannedProbeColor, ...t}) => t), original);
            assert.deepEqual(M.assignProbeColors(structuredClone(original), seed), plans);
            const counts = Array.from({ length: 9 }, (_, c) => colors.filter(x => c === x).length).sort((a,b) => a - b);
            assert.deepEqual(counts, debug ? [1,1,1,1,1,1,2,2,2] : [3,3,3,3,3,3,4,4,4]);
            for (const t of plans) {
                const memory = M.memoryColors([8,0,3,1,6,2,7,4,5], t.setSize, t);
                assert.equal(memory.length, t.setSize);
                assert.equal(new Set(memory).size, memory.length);
                const probe = [...memory];
                if (t.change) {
                    assert.ok(!memory.includes(t.plannedProbeColor));
                    probe[0] = t.plannedProbeColor;
                }
                assert.equal(probe.filter((v, i) => v !== memory[i]).length, t.change);
            }
        }
        assert.ok(patterns.size > 95);
    }
});

test('两任务的本地文件和关键刺激参数均可通过当前仓库验收', () => {
    for (const type of ['traditional', 'compare']) {
        const html = fs.readFileSync(path.join(ROOT, type, 'index.html'), 'utf8');
        assert.match(html, /id="final-task-acc"/);
        assert.match(html, /id="merged-instructions-start"/);
        const js = fs.readFileSync(path.join(ROOT, type, 'exp1_fcdt_' + type + '.js'), 'utf8');
        for (const pattern of [/nPractice:\s*8/, /setSizes:\s*\[4,\s*6\]/, /numTrials:\s*20/, /numBlocks:\s*3/, /nEachCondition:\s*30/]) {
            assert.match(js, pattern);
        }
        assert.match(js, /window\.CDTMerged\.memoryColors\(colorIndexArr, condition\.setSize, condition\)/);
    }
});

test('普通和旧任务入口都将原四面板 SVG 与可选择的指导语保留在全屏内容里', () => {
    for (const task of ['traditional', 'compare']) {
        for (const file of ['index.html', 'exp1_fcdt_' + task + '.html']) {
            const html = fs.readFileSync(path.join(ROOT, task, file), 'utf8');
            const content = html.slice(html.indexOf('id="instruction-content"'), html.indexOf('id="experiment-phase"'));
            assert.match(content, /<svg viewBox="0 0 620 195"/);
            for (const caption of ['500ms', '4/6个', '250ms', '1000ms', task === 'compare' ? '移动光标点击' : '键盘判断']) {
                assert.ok(content.includes('>' + caption + '</text>'), task + '/' + file + ' missing ' + caption);
            }
            assert.match(content, /instruct-body/);
        }
    }
});
