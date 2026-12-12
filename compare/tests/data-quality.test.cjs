'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'exp1_fcdt_compare.js'), 'utf8');
const displaySource = fs.readFileSync(path.join(root, '..', 'instruction-display.js'), 'utf8');
const adapterSource = fs.readFileSync(path.join(root, 'src/storage/supabase-storage.js'), 'utf8');
const entries = ['index.html', 'exp1_fcdt_compare.html'];
const version = 'cdt_compare_spatial_v2';
function savedProgress(completedBlocks, responseMapping = 'change-left') {
    return { completedBlocks, responseMapping, experimentVersion: version };
}

function browser(entry = entries[0], group = '0', code = '', resume = null, options = {}) {
    const html = fs.readFileSync(path.join(root, entry), 'utf8');
    const ids = new Map();
    const calls = [];
    const downloads = [];
    const workbooks = [];
    const timers = new Map();
    let timerId = 0;
    let time = 0;
    const context2D = new Proxy({}, { get: () => () => {} });
    function target() {
        const listeners = new Map();
        return {
            addEventListener(name, fn) {
                const list = listeners.get(name) || [];
                list.push(fn);
                listeners.set(name, list);
            },
            removeEventListener(name, fn) {
                listeners.set(name, (listeners.get(name) || []).filter(x => x !== fn));
            },
            async emit(name, event = {}) {
                for (const fn of (listeners.get(name) || []).slice()) {
                    await fn({ target: this, preventDefault() {}, stopPropagation() {}, ...event });
                }
            }
        };
    }
    for (const match of html.matchAll(/\bid="([^"]+)"/g)) {
        const classes = new Set(match[1].includes('manual-download') ? ['hidden'] : []);
        ids.set(match[1], {
            id: match[1], ...target(), style: {},
            classList: { add(cls) { classes.add(cls); }, remove(cls) { classes.delete(cls); }, contains(cls) { return classes.has(cls); } },
            getContext: () => context2D, reportValidity: () => true, focus() {}
        });
    }
    const document = {
        ...target(), hidden: false, pointerLockElement: null, fullscreenElement: null,
        getElementById: name => ids.get(name) || null,
        createElement: () => ({style: {}, click() { downloads.push([this.href, this.download]); }, remove() {}}),
        body: { appendChild() {} },
        exitPointerLock() { this.pointerLockElement = null; },
        exitFullscreen() { this.fullscreenElement = null; }
    };
    const htmlClasses = new Set();
    document.documentElement = {
        requestFullscreen() { document.fullscreenElement = this; },
        classList: {
            add(cls) { htmlClasses.add(cls); },
            remove(cls) { htmlClasses.delete(cls); },
            contains(cls) { return htmlClasses.has(cls); }
        }
    };
    const canvas = ids.get('expCanvas');
    canvas.requestPointerLock = () => {
        document.pointerLockElement = canvas;
        void document.emit('pointerlockchange');
    };
    canvas.getBoundingClientRect = () => ({ width: canvas.width, height: canvas.height });
    const storage = Object.fromEntries([
        'initializeStorage', 'loadProgress', 'saveTrial', 'saveCheckpoint', 'saveProgress',
        'clearProgress', 'saveFinalResult', 'finishExperiment'
    ].map(name => [name, async (value) => {
        calls.push([name, value]);
        if (name === 'saveFinalResult' && options.cloudSave) return options.cloudSave(value);
        return name === 'saveFinalResult' ? { saved: true } : name === 'loadProgress' ? resume : null;
    }]));
    const window = { ...target(), document, CLTStorage: storage, innerWidth: 1024, innerHeight: 768 };
    const addTimer = (fn, delay, interval = 0) => {
        const id = ++timerId;
        timers.set(id, { at: time + delay, fn, interval });
        return id;
    };
    const scope = vm.createContext({
        window, document, HTMLInputElement: class {}, HTMLTextAreaElement: class {}, HTMLSelectElement: class {}, history: { pushState() {} },
        console: { log() {}, warn() {}, error() {} },
        alert: value => calls.push(['alert', value]),
        performance: { now: () => time },
        setTimeout: addTimer, clearTimeout: id => timers.delete(id),
        setInterval: (fn, delay) => addTimer(fn, delay, delay), clearInterval: id => timers.delete(id),
        requestAnimationFrame: fn => addTimer(() => fn(time), 50),
        Uint8Array, Blob, URL: { createObjectURL: () => 'blob:test-xlsx' },
        XLSX: {
            utils: {
                json_to_sheet: rows => rows,
                book_new: () => ({SheetNames: []}),
                book_append_sheet: (book, sheet, name) => {
                    book.SheetNames.push(name);
                    book[name] = sheet;
                }
            },
            write: (book) => {
                if (options.localFails) throw new Error('模拟 Excel 失败');
                workbooks.push(book);
                return Uint8Array.of(0x50, 0x4B);
            }
        },
        exportsForTest: []
    });
    vm.runInContext(displaySource, scope);
    vm.runInContext(source, scope, { filename: 'exp1_fcdt_compare.js' });
    const evaluate = expression => vm.runInContext(expression, scope);
    if (!options.realExport) evaluate('downloadXLSX = () => exportsForTest.push(JSON.parse(JSON.stringify(stimData)))');
    ids.get('subGroup').value = group;
    ids.get('participantCode').value = code;
    ids.get('responseMapping').value = options.mapping ?? (group === '0' ? '' : 'change-left');
    async function until(expression) {
        for (let i = 0; i < 5000; i++) {
            for (let j = 0; j < 8; j++) await Promise.resolve();
            if (evaluate(expression)) return;
            const pending = [...timers.entries()].sort((a, b) => a[1].at - b[1].at)[0];
            if (!pending) break;
            const [id, t] = pending;
            time = t.at;
            if (t.interval) t.at += t.interval;
            else timers.delete(id);
            t.fn();
            for (let j = 0; j < 5; j++) await Promise.resolve();
        }
        assert.fail('未达到预期流程状态：' + expression + '，当前：' + evaluate('experimentPhase'));
    }
    const space = async () => {
        await window.emit('keydown', { code: 'Space', key: ' ', isTrusted: true });
        for (let i = 0; i < 6; i++) await Promise.resolve();
    };
    return { evaluate, until, space, calls, downloads, workbooks, exportsForTest: scope.exportsForTest,
        start: () => ids.get('start-btn').emit('click'), canvas, document, window };
}

test('条件缺失在 Excel 留空，真实零保留，超时和中断分别计数', () => {
    const { evaluate } = browser();
    const x = evaluate("kSheetFromRows([buildKRow(4,250,[{isChange:1,accuracy:1,CountedInK:1},{isChange:0,timeout:true,CountedInK:0},{isChange:1,TrialStatus:'interrupted',CountedInK:0}])])[0]");
    assert.equal(x.HitRate, 1);
    assert.equal(Object.hasOwn(x, 'FalseAlarmRate'), false);
    assert.equal(Object.hasOwn(x, 'K'), false);
    assert.equal(x.TimeoutTrials, 1);
    assert.equal(x.InterruptedTrials, 1);
    const z = evaluate("kSheetFromRows([buildKRow(4,250,[{isChange:1,accuracy:0},{isChange:0,response:0,accuracy:1}])])[0]");
    assert.equal(z.K, 0);
    assert.equal(z.FalseAlarmRate, 0);
});

test('圆环布局的每个色块都不跨左右中线，两边都可选', () => {
    const { evaluate } = browser();
    const ok = evaluate("(() => { for (const [w,h] of [[320,240],[1024,768],[768,1024],[1920,1080]]) { canvas.width=w;canvas.height=h; for (const size of [4,6]) for (let i=0;i<300;i++) { const locs=getStimLocs(size,w/2,h/2); if (locs.length!==size || !locs.some(p=>p.x<w/2) || !locs.some(p=>p.x>w/2) || locs.some(p=>Math.abs(p.x-w/2)<26.49)) return false; } } return true; })()");
    assert.equal(ok, true);
});

test('SS6 全部 20 个最均匀布局可抽取，左右镜像成对存在', () => {
    const { evaluate } = browser();
    const layouts = JSON.parse(evaluate(`JSON.stringify((() => {
        canvas.width = 1280;
        canvas.height = 768;
        const cx = canvas.width / 2;
        const cy = canvas.height / 2;
        const savedRandom = random;
        const results = [];
        try {
            for (let n = 0; n < 20; n++) {
                lastRingSignature = null;
                let draw = 0;
                // 首次抽选布局，后续固定为 0.5，使圆环旋转为零。
                random = () => draw++ === 0 ? (n + 0.5) / 20 : 0.5;
                const locs = getStimLocs(6, cx, cy);
                results.push(locs.map(({ x, y }) =>
                    (Math.round((Math.atan2(y-cy, x-cx) * 180 / Math.PI - 22.5) / 45) + 8) % 8
                ).sort((a,b) => a-b));
            }
        } finally { random = savedRandom; }
        return results;
    })())`));
    const signatures = new Set(layouts.map(xs => xs.join(',')));
    assert.equal(signatures.size, 20);
    const counts = [0, 0, 0];
    for (const xs of layouts) {
        const mirror = xs.map(x => (3 - x + 8) % 8).sort((a,b) => a-b).join(',');
        assert.ok(signatures.has(mirror), '缺失镜像布局：' + mirror);
        const nLeft = xs.filter(x => x >= 2 && x <= 5).length;
        counts[nLeft - 2]++;
    }
    assert.deepEqual(counts, [3,14,3]);
});

for (const entry of entries) {
    test(entry + '：调试组跳过练习，24 试次分 3 组，休息可 SPACE 跳过，不调用任何远端方法', async () => {
        const b = browser(entry);
        await b.start();
        assert.equal(b.evaluate('experimentPhase'), 'instructions');
        assert.equal(b.evaluate('runtimeNumBlocks'), 3);
        assert.equal(b.evaluate('runtimeNumTrials'), 8);
        await b.space();
        await b.until("experimentPhase === 'break_countdown'");
        await b.space();                       // 调试组倒计时未结束即可跳过
        await b.until("experimentPhase === 'break_countdown'");
        await b.space();                       // 第二个 block 后同样允许跳过
        await b.until("experimentPhase === 'ending_wait'");
        await b.space();
        await b.until("experimentPhase === 'finished'");
        assert.deepEqual(b.calls, []);
        assert.equal(b.exportsForTest[0].length, 24);
        assert.ok(b.exportsForTest[0].every(row => row.TrialStatus === 'timeout'));
    });
}

test('正式组中断：保留一条中断记录，取消超时、不上传，并且不从头编号', async () => {
    const b = browser(entries[0], '1', 'Test_A17', savedProgress(1));
    await b.start();
    assert.equal(b.evaluate('p.subjectID'), 'Test_A17');
    assert.equal(b.evaluate('p.rndSeed'), b.evaluate("seedFromSubjectID('Test_A17')"));
    assert.notEqual(b.evaluate('p.rndSeed'), b.evaluate("seedFromSubjectID('Test_A18')"));
    await b.space();
    await b.until("experimentPhase === 'trial_response'");
    b.document.pointerLockElement = null;
    await b.document.emit('pointerlockchange');
    await b.until("experimentPhase === 'finished'");
    assert.deepEqual(b.calls.map(([name]) => name), ['initializeStorage','loadProgress']);
    assert.equal(b.exportsForTest[0].length, 1);
    const row = b.exportsForTest[0][0];
    assert.equal(row.TrialGlobal, 21);
    assert.equal(row.TrialStatus, 'interrupted');
    assert.equal(row.interruptionReason, 'pointer_lock_lost');
    assert.equal(row.CountedInK, 0);
    assert.equal(row.timeout, false);
});

test('独立窗口失焦：标签页仍可见、鼠标仍锁定时记为中断而非超时', async () => {
    const b = browser(entries[0], '1', 'Test_A17', savedProgress(1));
    await b.start();
    await b.space();
    await b.until("experimentPhase === 'trial_response'");
    assert.equal(b.document.hidden, false);
    assert.equal(b.document.pointerLockElement, b.canvas);
    assert.ok(b.document.fullscreenElement);
    await b.window.emit('blur');
    await b.until("stimData.length > 0");
    const row = b.evaluate('stimData[0]');
    assert.equal(row.TrialGlobal, 21);
    assert.equal(row.TrialStatus, 'interrupted');
    assert.equal(row.interruptionReason, 'window_blur');
    assert.equal(row.timeout, false);
    await b.until("experimentPhase === 'finished'");
    assert.deepEqual(b.calls.map(([name]) => name), ['initializeStorage', 'loadProgress']);
    assert.equal(b.exportsForTest[0].length, 1);
});

test('正式组完成第三组可确认本会话数据上传，鼠标落点字段保留', async () => {
    const b = browser(entries[0], '1', 'Test_A17', savedProgress(2));
    await b.start();
    await b.space();
    await b.until("experimentPhase === 'trial_response'");
    b.evaluate("Object.assign(virtualCursor, probeSnapshot.locs[0]); cursorTravelPx=123;");
    await b.canvas.emit('mousedown', { button: 0 });
    await b.until("experimentPhase === 'ending_wait'");
    await b.space();
    await b.until("experimentPhase === 'finished'");
    const final = b.calls.find(([name]) => name === 'saveFinalResult')[1];
    assert.equal(final.trials.length, 20);
    assert.equal(final.trials[0].TrialGlobal, 41);
    assert.equal(final.trials[0].cursorTravelPx, 123);
    assert.ok(['left','right'].includes(final.trials[0].clickSide));
    assert.equal(b.calls.at(-1)[1].successful, true);
    assert.equal(b.exportsForTest[0][0].TrialGlobal, 41);
});

test('完整 Supabase 写入失败时不删字段重试', async () => {
    const calls = [];
    const window = { supabase: { createClient: () => ({
        from() { return { async insert(rows) { calls.push(rows); return { error: { message: '字段缺失' } }; } }; }
    }) } };
    vm.runInNewContext(adapterSource, { window, console });
    const adapter = window.CLTStorageFactories.supabase();
    await adapter.initialize();
    const rows = [{ clickSide:'left', cursorTravelPx:123 }];
    await assert.rejects(adapter.saveFinalResult({ trials: rows }), /字段缺失/);
    assert.deepEqual(calls, [rows]);
});

for (const entry of entries) {
    test(entry + '：正式写入尚未返回时，Excel 已自动触发且手动链接可用', async () => {
        let rejectCloud;
        const cloud = new Promise((_resolve, reject) => { rejectCloud = reject; });
        const b = browser(entry, '1', 'Test_A17', savedProgress(2),
            { realExport: true, cloudSave: () => cloud });
        await b.start();
        await b.space();
        await b.until("experimentPhase === 'ending_wait'");
        await b.space();
        assert.equal(b.evaluate('experimentPhase'), 'upload');
        assert.deepEqual(b.downloads, [['blob:test-xlsx', 'cdt_compare_Test_A17.xlsx']]);
        const pendingLink = b.document.getElementById('upload-manual-download-link');
        assert.equal(pendingLink.href, 'blob:test-xlsx');
        assert.equal(b.document.getElementById('upload-manual-download').classList.contains('hidden'), false);
        assert.match(b.document.getElementById('upload-status').innerText, /本地 Excel：已生成.*\n服务器：正在保存/);
        assert.equal(b.document.pointerLockElement, null);
        const payload = b.calls.find(([name]) => name === 'saveFinalResult')[1];
        assert.equal(payload.trials.length, 20);
        assert.equal(payload.trials[0].subjectID, 'Test_A17');
        assert.equal(payload.trials[0].TrialGlobal, 41);
        await b.space();
        assert.equal(b.downloads.length, 1);
        assert.equal(b.calls.filter(([name]) => name === 'saveFinalResult').length, 1);
        rejectCloud(new Error('模拟网络错误'));
        await b.until("experimentPhase === 'finished'");
        assert.match(b.document.getElementById('finished-text').innerText, /本地 Excel：已生成.*\n服务器：保存失败/);
        assert.equal(b.document.getElementById('manual-download-link').href, pendingLink.href);
        assert.equal(b.calls.filter(([name]) => name === 'saveFinalResult').length, 1);
    });
}

test('本地 Excel 导出失败仍独立尝试服务器，只有云端显示已保存', async () => {
    const b = browser(entries[0], '2', 'Test_A17', savedProgress(2),
        { realExport: true, localFails: true });
    await b.start();
    await b.space();
    await b.until("experimentPhase === 'ending_wait'");
    await b.space();
    await b.until("experimentPhase === 'finished'");
    assert.deepEqual(b.downloads, []);
    assert.match(b.document.getElementById('finished-text').innerText, /本地 Excel：导出失败.*\n服务器：已保存/);
    assert.equal(b.calls.filter(([name]) => name === 'saveFinalResult').length, 1);
});


test('正式模式必须由主试显式选择映射，不能自动分组', async () => {
    const b = browser(entries[0], '1', 'Test_SpatialA', null, { mapping: '' });
    await b.start();
    assert.equal(b.evaluate('experimentPhase'), 'setup');
    assert.deepEqual(b.calls.map(([name]) => name), ['alert']);
    assert.equal(b.document.pointerLockElement, null);
    b.document.getElementById('responseMapping').value = 'change-right';
    await b.start();
    assert.equal(b.evaluate('experimentPhase'), 'instructions');
});

test('映射或版本不一致的历史进度不被接续', async () => {
    for (const old of [savedProgress(1, 'change-left'), { completedBlocks: 1 }]) {
        const b = browser(entries[0], '2', 'Test_SpatialA', old, { mapping: 'change-right' });
        await b.start();
        assert.equal(b.evaluate('resumeStartBlock'), 1);
        assert.match(b.calls.find(([name]) => name === 'alert')[1], /不能接续/);
        await b.space();
        assert.notEqual(b.evaluate('experimentPhase'), 'trial_response');
    }
});

test('独立的变化侧洗牌不消耗共享随机流；自检拒绝破坏平衡的计划', () => {
    const { evaluate } = browser();
    assert.equal(evaluate(`(() => {
        for (let i = 1; i <= 128; i++) {
            p.rndSeed = seedFromSubjectID('trial_' + i);
            formalPrngBaseSeed = p.rndSeed + 7919;
            const list = buildFormalTrials();
            if (!verifyFormalTrials(list)) return false;
            const baseShape = [];
            seedRandom(formalPrngBaseSeed);
            for (const ss of prefs.setSizes) {
                for (const ch of prefs.change) {
                    for (let j=0; j<15; j++) baseShape.push([ss,ch]);
                }
            }
            shuffleArray(baseShape);
            if (JSON.stringify(list.map(t=>[t.setSize,t.change])) !== JSON.stringify(baseShape)) return false;
            const next = random();
            buildFormalTrials();
            if (random() !== next) return false;
            const target = list.filter(row => row.setSize === 4 && row.plannedChangeSide === 'left').slice(0, 2);
            target.forEach(row => { row.plannedChangeSide = 'right'; });
            if (verifyFormalTrials(list)) return false;
        }
        return true;
    })()`), true);
});

for (const [i, mapping] of ['change-left', 'change-right'].entries()) {
    test(mapping + '：练习和 60 个正式试次使用固定映射，服务器与 Excel 标记一致', async () => {
        const b = browser(entries[i], '2', 'Test_SpatialA', null, { mapping, realExport: true });
        const changeClick = i === 0 ? 'left' : 'right';
        const opposite = i === 0 ? 'right' : 'left';
        const label = side => side === 'left' ? '左侧' : '右侧';
        const read = exp => JSON.parse(b.evaluate('JSON.stringify(' + exp + ')'));
        const click = async (side, button = 0) => {
            b.evaluate(`Object.assign(virtualCursor, probeSnapshot.locs.find(loc => locationSide(loc.x) === '${side}'))`);
            await b.canvas.emit('mousedown', { button });
        };
        await b.start();
        assert.equal(b.document.getElementById('change-response-side').textContent, label(changeClick));
        assert.equal(b.document.getElementById('no-change-response-side').textContent, label(opposite));
        await b.space();
        for (let n=0;n<8;n++) {
            await b.until("experimentPhase === 'practice_response' && practiceTrialIdx === " + n);
            await click(b.evaluate('practiceTrialData.correctClickSide'));
        }
        await b.until("experimentPhase === 'practice_end'");
        const practice = read('practiceData');
        assert.equal(practice.length, 8);
        assert.ok(practice.every(row => row.accuracy === 1 && row.responseMapping === mapping));
        for (const size of [4,6]) for (const side of ['left','right']) {
            assert.equal(practice.filter(row => row.setSize === size && row.changeSide === side).length, 1);
        }
        // 已开始后，即使用户改变隐藏表单或再次触发开始，仍使用初选映射。
        b.document.getElementById('responseMapping').value = 'change-' + opposite;
        await b.start();
        assert.equal(b.evaluate('p.responseMapping'), mapping);
        await b.space();
        let wrong, timed, targetHit, targetMiss;
        for (let n=1;n<=60;n++) {
            if (n>1 && (n-1)%20===0) {
                await b.until("experimentPhase === 'break_wait'");
                await b.space();
            }
            await b.until("experimentPhase === 'trial_response' && trialData.TrialGlobal === " + n);
            const row = read('trialData');
            assert.equal(row.correctClickSide, row.isChange ? changeClick : opposite);
            assert.equal(b.evaluate('cursorStartX === canvas.width / 2 && cursorStartY === canvas.height / 2'), true);
            const diffs = read('probeSnapshot.colorIdx').map((c,j) => c !== JSON.parse(row.itemColors)[j]);
            assert.equal(diffs.filter(Boolean).length, row.isChange);
            if (row.isChange) {
                assert.equal(diffs[row.changeItem], true);
                assert.deepEqual([row.changeItemX, row.changeItemY], JSON.parse(row.itemLocs)[row.changeItem]);
                const side = b.evaluate('locationSide(activeLocs[trialData.changeItem].x)');
                assert.equal(row.changeSide, side);
                assert.equal(row.plannedChangeSide, side);
                assert.equal(row.congruency, side === changeClick ? 'congruent' : 'incongruent');
            } else {
                assert.equal(row.changeSide, null);
                assert.equal(row.plannedChangeSide, null);
                assert.equal(row.congruency, null);
                assert.equal(row.changeItem, null);
            }
            if (row.congruency === 'congruent' && !targetHit) {
                targetHit = n;
                b.evaluate('Object.assign(virtualCursor, probeSnapshot.locs[trialData.changeItem])');
                await b.canvas.emit('mousedown', {button: 0});
            } else if (row.congruency === 'congruent' && !targetMiss &&
                       b.evaluate('probeSnapshot.locs.some((loc, i) => i !== trialData.changeItem && locationSide(loc.x) === trialData.correctClickSide)')) {
                targetMiss = n;
                b.evaluate('Object.assign(virtualCursor, probeSnapshot.locs.find((loc, i) => i !== trialData.changeItem && locationSide(loc.x) === trialData.correctClickSide))');
                await b.canvas.emit('mousedown', {button: 0});
            } else if (!wrong && row.congruency === 'incongruent') {
                wrong = n;
                await click(opposite, 2);  // 物理右键不得记录
                assert.equal(b.evaluate('experimentPhase'), 'trial_response');
                await click(opposite);
            } else if (!timed && row.congruency === 'congruent') {
                timed = n; // 下一轮的等待驱动现有 4s 超时路径
            } else {
                await click(row.correctClickSide);
            }
        }
        await b.until("experimentPhase === 'ending_wait'");
        await b.space();
        await b.until("experimentPhase === 'finished'");
        const { trials } = b.calls.find(([name])=>name==='saveFinalResult')[1];
        assert.equal(trials.length, 60);
        assert.ok(trials.every((r,j)=>r.TrialGlobal===j+1 && r.responseMapping===mapping &&
            r.experimentVersion===version && r.subGroup===2));
        for (const size of [4,6]) {
            for (const side of ['left','right']) {
                assert.ok(Math.abs(trials.filter(r=>r.setSize===size && r.changeSide===side).length - 7.5) <= 0.5);
            }
            assert.equal(trials.filter(r=>r.setSize===size && r.isChange===0).length, 15);
        }
        assert.equal(trials.filter(r=>r.correctClickSide==='left').length, 30);
        assert.equal(trials.filter(r=>r.correctClickSide==='right').length, 30);
        assert.equal(trials[wrong-1].accuracy, 0);
        assert.equal(trials[wrong-1].clickSide, opposite);
        assert.equal(trials[wrong-1].congruency, 'incongruent');
        assert.equal(trials[timed-1].TrialStatus, 'timeout');
        assert.equal(trials[timed-1].clickSide, '');
        assert.equal(trials[timed-1].congruency, 'congruent');
        assert.equal(trials.filter(r=>r.accuracy===1).length, 58);
        assert.ok(b.calls.filter(([name])=>name==='saveProgress').every(([,r])=>
            r.responseMapping===mapping && r.experimentVersion===version));
        const book = b.workbooks[0];
        assert.ok(targetHit && targetMiss);
        assert.equal(book['Trial Data'][targetHit - 1].ClickedChangeTarget, 1);
        assert.equal(book['Trial Data'][targetMiss - 1].ClickedChangeTarget, 0);
        assert.equal(book['Trial Data'][targetHit - 1].MouseHitChangeTarget, 1);
        for (const sheet of ['Trial Data', 'Grouped Trials']) {
            const hit = book[sheet].find(row => row.TrialGlobal === targetHit);
            assert.equal(hit.ResponseColorIdx, hit.ProbeColorIdx);
            assert.equal(hit.ResponseRGB, hit.CorrectRGB);
            assert.equal(hit.ResponseRGB, hit.ChangeColorRGB);
            const miss = book[sheet].find(row => row.TrialGlobal === targetMiss);
            assert.notEqual(miss.ResponseColorIdx, miss.CorrectColorIdx);
            const timeout = book[sheet].find(row => row.TrialGlobal === timed);
            assert.equal(timeout.ResponseColorIdx, undefined);
            assert.equal(timeout.ResponseRGB, undefined);
        }
        assert.equal(book['Trial Data'][targetMiss - 1].MouseHitChangeTarget, 0);
        assert.equal(book['Trial Data'][timed - 1].MouseHitChangeTarget, 0);
        assert.equal(book['Trial Data'][targetMiss - 1].Accuracy, 1); // 非目标但指定侧正确
        assert.equal(book['Trial Data'][wrong - 1].ClickedChangeTarget, undefined);
        assert.equal(book['Trial Data'][timed - 1].ClickedChangeTarget, undefined);
        assert.ok(trials.every(r => !Object.hasOwn(r, 'clickedChangeTarget'))); // 旧独立云表不新增列
        assert.ok(trials.every(r => !Object.hasOwn(r, 'mouseHitChangeTarget')));
        const keys = ['ResponseMapping', 'PlannedChangeSide', 'ChangeSide', 'CorrectClickSide', 'ClickSide', 'Congruency'];
        for (const sheet of ['Trial Data','Grouped Trials']) {
            assert.equal(book[sheet].length,60);
            for (const v of book[sheet]) {
                const row = trials[v.TrialGlobal-1];
                for (const k of keys) assert.equal(v[k], row[k[0].toLowerCase()+k.slice(1)] || undefined);
            }
        }
        assert.equal(book['Trial Data'][timed-1].ClickSide, undefined);
        assert.equal(book['K Values'][0].ExperimentVersion, version);
        const summary = book['Summary SetSize'];
        assert.equal(summary.length, 10); // 2 个 set size ×（整体 + 2 映射 × 2 congruency）
        assert.ok(summary.every(row => Object.hasOwn(row, 'ResponseMapping') && Object.hasOwn(row, 'Congruency')));
        for (const size of [4, 6]) {
            const strata = summary.filter(row => row.SetSize === size && row.Congruency !== '汇总');
            assert.equal(strata.length, 4);
            const stratumKeys = JSON.parse(JSON.stringify(strata.map(row => [row.ResponseMapping, row.Congruency])));
            assert.deepEqual(stratumKeys.sort(), [
                ['change-left', 'congruent'], ['change-left', 'incongruent'],
                ['change-right', 'congruent'], ['change-right', 'incongruent']
            ].sort());
            assert.ok(strata.every(row => row.NNoChange === 0 && row.K === undefined));
        }
    });
}

test('相容 change 试次的点击目标取值区分依据、非目标、超时与中断', () => {
    const { evaluate } = browser();
    const got = JSON.parse(evaluate(`JSON.stringify((() => {
        const row = { isChange: 1, congruency: 'congruent', changeItem: 0, clickedItemIndex: 0, TrialStatus: 'valid' };
        return [row, {...row, clickedItemIndex: 1}, {...row, clickedItemIndex: null},
                {...row, isChange: 0}, {...row, congruency: 'incongruent'},
                {...row, TrialStatus: 'timeout'}, {...row, TrialStatus: 'interrupted'}]
            .map(candidate => clickedChangeTarget(candidate)); })())`));
    assert.deepEqual(got, [1, 0, null, null, null, null, null]);
});


test('通用鼠标目标命中列不受相容性限制，超时记0、不变或中断为空', () => {
    const { evaluate } = browser();
    const got = JSON.parse(evaluate(`JSON.stringify((() => {
        const row = { isChange: 1, congruency: 'congruent', changeItem: 0, clickedItemIndex: 0, TrialStatus: 'valid' };
        return [row, {...row, clickedItemIndex: 1}, {...row, congruency: 'incongruent'},
            {...row, congruency: 'incongruent', clickedItemIndex: 1}, {...row, TrialStatus: 'timeout', clickedItemIndex: null},
            {...row, isChange: 0}, {...row, TrialStatus: 'interrupted'}, {...row, clickedItemIndex: null}]
            .map(candidate => mouseHitChangeTarget(candidate)); })())`));
    assert.deepEqual(got, [1, 0, 1, 0, 0, null, null, null]);
});
