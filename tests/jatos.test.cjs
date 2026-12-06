'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { createBridge, checkedStage } = require('../jatos-bridge.js');
const M = require('../merged-session.js');
const E = require('../merged-export.js');
const XLSX = require('../vendor/xlsx.full.min.js');

function storage() {
    const data = new Map();
    return { getItem: key => data.get(key) || null, setItem: (key, val) => data.set(key, val),
             removeItem: key => data.delete(key) };
}

function harness(sid = 11, cid = 22, component = 3) {
    const state = storage(), calls = [];
    const api = {
        studyResultId: sid, componentResultId: cid, componentId: component,
        async submitResultData(payload) { calls.push(['submit', payload]); },
        async endStudyWithoutRedirect(success, message) { calls.push(['end', success, message]); }
    };
    return { state, calls, api, bridge: createBridge(api, state) };
}

function workbook(s, task, count = 60) {
    const tests = [];
    for (const setSize of [4, 6]) for (const change of [0, 1]) for (let j = 0; j < 15; j++) {
        const n = tests.length;
        tests.push({
            TrialGlobal: n + 1, Block: 1 + Math.floor(n / 20), TrialInBlock: 1 + n % 20,
            SetSize: setSize, IsChange: change, TrialStatus: n % 11 ? 'valid' : 'timeout',
            SubjectID: s.subjectID, Order: s.group, ExperimentVersion: task + '_fixture',
            Response: n % 11 ? change : null, CorrectResponse: change, RT: n % 11 ? 0.25 : null,
            ChangeColorRGB: change ? '[0,255,0]' : null, SubName: 'SYNTHETIC_TEST_NAME',
            ...(task !== 'compare' ? {} : {
                ChangeItemX: change ? 0 : null, ChangeItemY: change ? 71 : null,
                ClickedChangeTarget: change && n % 11 ? j % 2 : null,
                MouseHitChangeTarget: change ? (n % 11 ? j % 2 : 0) : null
            })
        });
    }
    const wb = XLSX.utils.book_new();
    const add = (name, data) => XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), name);
    add('Trial Data', tests.slice(0, count));
    add('K Values', [{ SetSize: 4, K: 2 }, { SetSize: 6, K: null }]);
    add('Summary SetSize', [{ SetSize: 4, K: 2 }, { SetSize: 6, K: null }]);
    add('Grouped Trials', tests.slice(0, count));
    return wb;
}

function fixture(bridge, group = 1) {
    const debug = group === 0;
    const s = M.createSession({ group, responseMapping: 'change-left', assignedGroup: group || 1, debugMode: debug });
    const wbs = Object.fromEntries(s.order.map(task => [task, workbook(s, task, debug ? 24 : 60)]));
    for (const [task, wb] of Object.entries(wbs)) {
        s.tasks[task].done = true;
        s.tasks[task].status = 'complete';
        s.tasks[task].trialCount = debug ? 24 : 60;
        s.tasks[task].workbookB64 = XLSX.write(wb, { type: 'base64', bookType: 'xlsx' });
    }
    return { s, wbs, result: debug ? null : E.buildJatosResult(s, wbs, bridge.context) };
}
global.XLSX = XLSX;

test('JATOS readiness rejects missing result IDs or denied tab storage', () => {
    assert.throws(() => createBridge({ studyResultId: 1 }, storage()), /result IDs/);
    const { api } = harness();
    const broken = storage();
    broken.setItem = () => { throw Error('disabled'); };
    assert.throws(() => createBridge(api, broken), /disabled/);
});

test('merged formal payload contains 120 rows, both design orders and set-size K; no demographic fields', () => {
    for (const group of [1, 2]) {
        const { bridge } = harness();
        const { s, wbs, result } = fixture(bridge, group);
        assert.equal(result.status, 'complete');
        assert.equal(result.experiment, 'exp0_CDT');
        assert.equal(result.session.responseMapping, 'change-left');
        assert.deepEqual(result.session.taskOrder, group === 1 ? ['traditional', 'compare'] : ['compare', 'traditional']);
        assert.deepEqual(result.tasks.map(t => t.task), result.session.taskOrder);
        const compareTable = XLSX.utils.sheet_to_json(E.allTrialsSheet(s, wbs), { defval: null }).filter(row => row.Task === 'compare');
        assert.equal(compareTable[15].MouseHitChangeTarget, 0);
        assert.equal(compareTable[16].MouseHitChangeTarget, 1);
        assert.equal(compareTable[22].MouseHitChangeTarget, 0);
        assert.equal(result.tasks.reduce((sum, t) => sum + t.trialCount, 0), 120);
        for (const task of result.tasks) {
            assert.equal(task.trials[0].RT, null);
            assert.equal(task.trials[1].RT, 0.25);
            assert.equal(task.kValues[0].K, 2);
            assert.equal(task.kValues[1].K, null);
            if (task.task === 'compare') {
                assert.equal(task.trials[0].ClickedChangeTarget, null);
                assert.equal(task.trials[15].ChangeItemX, 0);
                assert.equal(task.trials[15].ChangeItemY, 71);
                assert.equal(task.trials[15].ClickedChangeTarget, 0);
                assert.equal(task.trials[16].ClickedChangeTarget, 1);
                assert.equal(task.trials[22].ClickedChangeTarget, null);
                assert.equal(task.trials[15].MouseHitChangeTarget, 0);
                assert.equal(task.trials[16].MouseHitChangeTarget, 1);
                assert.equal(task.trials[22].MouseHitChangeTarget, 0);
            }
        }
        assert.doesNotMatch(JSON.stringify(result), /SubName|SYNTHETIC_TEST_NAME|workerId/);
        const bad = { ...wbs, compare: workbook(s, 'compare', 59) };
        assert.throws(() => E.buildJatosResult(s, bad, bridge.context), /试次或被试编号/);
        assert.throws(() => E.buildJatosResult({ ...s, debugMode: true }, wbs, bridge.context), /formal/);
    }
});

test('one JATOS submit before end; failures preserve same result across retry and refresh', async () => {
    const { bridge, api, calls, state } = harness();
    let failures = 1;
    const submit = api.submitResultData;
    api.submitResultData = async result => {
        if (failures-- > 0) throw Error('offline');
        await submit(result);
    };
    const main = createBridge({
        ...api,
        endStudyWithoutRedirect: undefined,
        endStudyAjax: async (...args) => { calls.push(['end-attempt', ...args]); throw Error('end timeout'); }
    }, state);
    const { result } = fixture(bridge, 2);
    await assert.rejects(main.end(true, 'premature'), /acknowledged/);
    await assert.rejects(main.submit({ ...result, status: 'partial' }), /complete formal/);
    await assert.rejects(main.submit(result), /offline/);
    await Promise.all([main.submit(result), main.submit(result)]);
    assert.equal(calls.filter(([type]) => type === 'submit').length, 1);
    await assert.rejects(main.end(true, 'test'), /end timeout/);
    const reopened = createBridge({ ...api, componentResultId: 23 }, state);
    const updated = { ...result, jatos: { ...result.jatos, componentResultId: '23' } };
    await assert.rejects(reopened.submit(result), /this run/); // stale result ID cannot select an epoch
    await reopened.submit(updated);
    await Promise.all([reopened.end(true, 'test'), reopened.end(true, 'test')]);
    assert.equal(calls.filter(([type]) => type === 'submit').length, 1);
    assert.equal(calls.filter(([type]) => type === 'end').length, 1);
    assert.equal(createBridge(api, state).ended, true);
    assert.equal(createBridge({ ...api, studyResultId: 44 }, state).ended, false);
    await assert.rejects(reopened.submit({ ...updated, session: { ...updated.session, sessionId: 'different' } }), /another/);
});

test('JATOS flag refuses the fallback store; current result pair cannot see other runs or static', () => {
    const { bridge } = harness();
    const state = storage(), legacy = storage();
    global.sessionStorage = state;
    global.localStorage = legacy;
    global.location = { pathname: '/index.html', search: '' };
    const local = M.createSession({ group: 1, responseMapping: 'change-right' });
    M.writeSession(local);

    try {
        global.location.search = '?jatos=1';
        assert.equal(M.readSession(), null);
        assert.throws(() => M.writeSession(local), /JATOS/);
        global.parent = { Exp0Jatos: bridge };
        const scoped = M.createSession({ group: 2, responseMapping: 'change-left' });
        M.writeSession(scoped);
        assert.equal(M.readSession().sessionId, scoped.sessionId);
        assert.match(M.buildTaskUrl('compare', 1, scoped.sessionId), /&jatos=1$/);
        global.parent = { Exp0Jatos: harness(11, 65).bridge };
        assert.equal(M.readSession().sessionId, scoped.sessionId); // Same study+component, new result epoch
        global.parent = { Exp0Jatos: harness(11, 65, 99).bridge };
        assert.equal(M.readSession(), null);
        global.parent = { Exp0Jatos: harness(12, 22).bridge };
        assert.equal(M.readSession(), null);
        global.parent = { Exp0Jatos: bridge };
        assert.equal(M.readSession().sessionId, scoped.sessionId);
        global.location.search = '';
        delete global.parent;
        assert.equal(M.readSession().sessionId, local.sessionId);
    } finally {
        delete global.parent;
        delete global.location;
    }
});

test('download comes first, JATOS paths never use Supabase, debug does not submit or end', async () => {
    for (const group of [1, 0]) {
        const h = harness();
        const { s } = fixture(h.bridge, group);
        const nodes = new Map();
        function node() { return { style: {}, hidden: true, disabled: false, classList: { toggle() {}, remove() {} },
                                  addEventListener() {}, click() { h.calls.push(['download', this.download]); }, remove() {} }; }
        global.document = { getElementById: id => { if (!nodes.has(id)) nodes.set(id, node()); return nodes.get(id); },
                            createElement: node, body: { appendChild() {} } };
        global.parent = { Exp0Jatos: h.bridge };
        global.location = { pathname: '/index.html', search: '?phase=done&jatos=1' };
        global.sessionStorage = h.state;
        global.supabase = { createClient: () => assert.fail('JATOS must not call legacy Supabase') };
        M.writeSession(s);
        try {
            await E.run();
            assert.deepEqual(h.calls.map(c => c[0]), group === 0 ? ['download'] : ['download', 'submit', 'end']);
            assert.equal(M.readSession(), null);
            if (group === 1) assert.equal(h.calls[1][1].tasks.reduce((acc, t) => acc + t.trials.length, 0), 120);
        } finally {
            delete global.document;
            delete global.parent;
            delete global.location;
            delete global.supabase;
        }
    }
});

test('an unconfirmed JATOS write keeps the finished local record and offers a safe retry', async () => {
    const h = harness();
    const submit = h.api.submitResultData;
    h.api.submitResultData = async result => { h.calls.push(['attempt', result]); throw Error('network unavailable'); };
    const { s } = fixture(h.bridge);
    const nodes = new Map();
    function node() { return {
        style: {}, hidden: true, disabled: false, listeners: new Map(),
        classList: { toggle() {}, remove() {} },
        addEventListener(event, listener) { this.listeners.set(event, listener); },
        click() { h.calls.push(['download', this.download]); }, remove() {}
    }; }
    const saved = { document: global.document, parent: global.parent, location: global.location,
                    sessionStorage: global.sessionStorage, warn: console.warn };
    global.document = { getElementById: id => { if (!nodes.has(id)) nodes.set(id, node()); return nodes.get(id); },
                        createElement: node, body: { appendChild() {} } };
    global.parent = { Exp0Jatos: h.bridge };
    global.location = { pathname: '/index.html', search: '?phase=done&jatos=1' };
    global.sessionStorage = h.state;
    console.warn = () => {};
    M.writeSession(s);
    try {
        await E.run();
        assert.deepEqual(h.calls.map(t => t[0]), ['download', 'attempt']);
        assert.equal(M.readSession().sessionId, s.sessionId);
        assert.equal(nodes.get('jatos-retry-btn').hidden, false);
        assert.match(nodes.get('done-cloud-status').textContent, /未确认保存/);

        h.api.submitResultData = submit;
        await nodes.get('jatos-retry-btn').listeners.get('click')();
        assert.deepEqual(h.calls.map(t => t[0]), ['download', 'attempt', 'submit', 'end']);
        assert.deepEqual(h.calls[1][1], h.calls[2][1]);
        assert.equal(M.readSession(), null);
        assert.equal(nodes.get('jatos-retry-btn').hidden, true);
    } finally {
        global.document = saved.document;
        global.parent = saved.parent;
        global.location = saved.location;
        global.sessionStorage = saved.sessionStorage;
        console.warn = saved.warn;
    }
});

test('JATOS stage URLs are limited to four same-origin bundle pages and a strict query vocabulary', () => {
    const component = 'https://test.invalid/lab/publix/4/1/start?token=fixture';
    assert.equal(checkedStage('index.html?jatos=1', component).href,
        'https://test.invalid/lab/publix/4/1/index.html?jatos=1');
    assert.equal(checkedStage('compare/index.html?task=compare&pos=1&merged=1&sid=run-12&jatos=1', component).origin,
        'https://test.invalid');
    for (const unsafe of ['https://other.invalid/index.html', '../index.html', '/assets/index.html',
                          'traditional/other.html', 'index.html?redirect=index.html', 'index.html#x',
                          'index.html?jatos=1&jatos=0', 'compare/index.html?sid=%22bad']) {
        assert.throws(() => checkedStage(unsafe, component));
    }
});
