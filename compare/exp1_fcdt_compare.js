// ============================================================
// exp1_fcdt_compare.js
// 全探测变化觉察任务 — compare 条件 + circle 指导语与作答方式（2026-11-23）
// 全探测：记忆阵列 250 ms，4/6 个色块，4 × 20 个正式试次，8 个练习试次。
// 作答：同一个鼠标左键点指定半屏的任意色块，半屏到 change/no-change 的
// 映射由主试按分配表选择，每名被试只用一种。虚拟光标从中央注视点出发。
// 正式 change 试次在各 set size 内左变、右变各 10 次。
// ============================================================

// 超时试次的导出标记（2026-10-20）：
//   4000 ms 内未反应的试次在 Trial Data 中写 TrialStatus = 'timeout'、CountedInK = 0，
//   与正常反应的试次（'valid' / 1）明确区分；这类试次不纳入 K 值计算，
//   K 表另以 TotalTrials / TimeoutTrials / ValidTrials 三列如实报告数量。
//
// 变化颜色规则（保持不变）：
//   change=1：被选方块变为一个 **未在记忆阵列中出现过的** 新颜色
//             （若所有颜色均已使用，则选不同于该方块原色的任意颜色）
//   change=0：所有方块保持原色
// ============================================================

let p = {};
let stimData = [];
let practiceData = [];
let currentBlock = 1;
let currentTrial = 0;
let blockTrials = [];
let experimentPhase = 'setup';

// --- 断点续做：PRNG 基准与续做状态（2026-10-10）---
// buildFormalTrials 每次都先把 PRNG 重置回正式试次基准起点，
// 这样无论是否跳过练习，80 个正式试次的计划顺序都一致。
// formalPrngBaseSeed：练习开始前记录的 seed 值（即"正式试次"应有的 PRNG 起点）。
let formalPrngBaseSeed = 0;
// 本次进入实验时是否从断点恢复；用于导出时给每行试次打续做标记（append-only 字段）
let isResumedSession = false;
let resumedFromBlock = 0;   // 0 = 非续做；N = 从第 N 组（block）续做
let resumeCount = 0;        // 本被试累计续做次数（第 1 次续做 = 1）

// --- 实验参数（对应 FullProbe.m getPreferences；MATLAB 原脚本名仅作历史溯源） ---
const prefs = {
    setSizes: [4, 6],
    studyDurations: [250],                       // ms，compare 版本仅一个呈现时长条件
    change: [0, 1],                              // 0 = no-change，1 = change
    numBlocks: 3,
    numTrials: 20,
    nEachCondition: 30,      // 每个 set size 30 trial（change / no-change 各 15），共 60 次
    nPractice: 8,            // 调试练习 8 trial：2 set size × 2 change × 2
    ITI: 500,                // ms（恒定，不随条件变化）
    retentionInterval: 1000, // ms（恒定，不随条件变化）
    stimSize: 51,
    minDist: 51 * 2.5,
    fixationSize: 8,
    breakLength: 0.25,       // 分钟 = 15 秒
    debugMode: false
};

// --- 圆环布局参数 ---
// 半径、槽位数、最小间距等已统一放在 getStimLocs 顶部
// （RING_SLOTS / RING_MIN_GAP / RING_RADIUS_RATIO 等），此处不再重复定义，
// 以免同一套布局出现两套间距常量。需要按文献调整间距时只改那一处即可。
// 探测阶段隐藏真实光标并使用自绘虚拟光标；开始实验时启用 Pointer Lock，
// 避免真实鼠标到达屏幕边缘后 movementX/movementY 受限。
const TRY_POINTER_LOCK = true;

// 调试模式只缩短实际运行的正式实验；prefs 始终保留完整科研设计参数，便于自检。
let runtimeNumBlocks = prefs.numBlocks;
let runtimeNumTrials = prefs.numTrials;
let runtimeBreakLength = prefs.breakLength;

// 实验名称：与 exp1_clt 同规则，用于
//   1) 导出文件名   exp1_fcdt_<SubjectID>.xlsx
//   2) 数据中的 experimentType / ExperimentType 字段
const EXPERIMENT_NAME = 'compare';
const EXPERIMENT_VERSION = window.CDTMerged?.isMerged() ? 'cdt_compare_spatial_v2_exp0_v3' : 'cdt_compare_spatial_v2';
const SESSION_ID = (globalThis.crypto && typeof globalThis.crypto.randomUUID === 'function')
    ? globalThis.crypto.randomUUID()
    : 'session-' + Date.now() + '-' + Math.random().toString(16).slice(2);

// 反应编码：与「正确反应」使用同一套编码，便于逐行直接比对
//   0 = no-change（完全一致）   1 = change（发生变化）
const RESP_NO_CHANGE = 0;
const RESP_CHANGE = 1;
const RESP_LABEL = { 0: 'no-change', 1: 'change' };
const RESPONSE_MAPPINGS = Object.freeze({ 'change-left': 'left', 'change-right': 'right' });
const SIDE_LABEL = { left: '左', right: '右' };

function responseForClickSide(side) {
    return side === RESPONSE_MAPPINGS[p.responseMapping] ? RESP_CHANGE : RESP_NO_CHANGE;
}
function correctClickSide(change) {
    const changeSide = RESPONSE_MAPPINGS[p.responseMapping];
    return change === 1 ? changeSide : (changeSide === 'left' ? 'right' : 'left');
}
function locationSide(x, centerX = canvas.width / 2) {
    return x < centerX ? 'left' : x > centerX ? 'right' : null;
}
function showResponseMappingInstructions() {
    document.getElementById('change-response-side').textContent = SIDE_LABEL[correctClickSide(1)] + '侧';
    document.getElementById('no-change-response-side').textContent = SIDE_LABEL[correctClickSide(0)] + '侧';
}

const colors_9 = [
    [255, 0, 0], [0, 255, 0], [0, 0, 255], [255, 255, 0],
    [255, 0, 255], [0, 255, 255], [255, 255, 255], [0, 0, 0], [255, 128, 0]
];

// --- PRNG ---
let seed = 1;
function seedRandom(s) { seed = s; }
function random() {
    let x = Math.sin(seed++) * 10000;
    return x - Math.floor(x);
}
function shuffleArray(array) {
    for (let i = array.length - 1; i > 0; i--) {
        const j = Math.floor(random() * (i + 1));
        [array[i], array[j]] = [array[j], array[i]];
    }
}
function randInt(min, max) {
    return Math.floor(random() * (max - min + 1)) + min;
}

// --- 高精度计时器 ---
function wait(ms) {
    return new Promise(resolve => {
        const start = performance.now();
        function check(time) {
            if (time - start >= ms) { resolve(); }
            else { requestAnimationFrame(check); }
        }
        requestAnimationFrame(check);
    });
}

// --- DOM 元素 ---
const screens = {
    setup: document.getElementById('setup-phase'),
    instructions: document.getElementById('instructions-phase'),
    experiment: document.getElementById('experiment-phase'),
    break: document.getElementById('break-phase'),
    'final-accuracy': document.getElementById('final-accuracy-phase'),
    // questionnaire: 阶段已删除（2026-10-10 与 exp1_clt 同步去问卷）
    upload: document.getElementById('upload-phase'),
    finished: document.getElementById('finished-phase')
};
const canvas = document.getElementById('expCanvas');
const ctx = canvas.getContext('2d', { alpha: false });

// --- 匿名被试编号：仅依据组别生成，不收集任何个人信息 ---
const subjectIDInput = document.getElementById('subjectID');
const subGroupInput = document.getElementById('subGroup');
const participantCodeInput = document.getElementById('participantCode');
const responseMappingInput = document.getElementById('responseMapping');
const PARTICIPANT_CODE_PATTERN = /^[A-Za-z0-9][A-Za-z0-9_-]{5,63}$/;

function generateSubjectID(subGroupValue) {
    const group = normalizeDigits(subGroupValue);
    if (group === '0') return '1111';
    const order = String(Math.floor(Math.random() * 1000)).padStart(3, '0');
    const alphabet = 'abcdefghijklmnopqrstuvwxyz0123456789';
    const suffix = Array.from({ length: 3 }, () => alphabet[Math.floor(Math.random() * alphabet.length)]).join('');
    return `${group}_${order}_${suffix}`;
}
// 使用完整匿名编号重现随机种子，不截去字母，也不依赖当前时间。
function seedFromSubjectID(subjectID) {
    let hash = 2166136261;
    for (const ch of String(subjectID)) hash = Math.imul(hash ^ ch.charCodeAt(0), 16777619);
    return (hash >>> 0) || 1;
}

function updateSubjectID() {
    if (!subjectIDInput) return;
    const group = readSubGroup();
    const code = participantCodeInput ? participantCodeInput.value : '';
    subjectIDInput.value = group === '0' ? '1111'
        : (/^[12]$/.test(group) && PARTICIPANT_CODE_PATTERN.test(code) ? code : '');
}
if (subGroupInput) subGroupInput.addEventListener('input', updateSubjectID);
if (participantCodeInput) participantCodeInput.addEventListener('input', updateSubjectID);

function experimentStorage() {
    return p.debugMode || (window.CDTMerged && window.CDTMerged.isMerged()) ? null : (window.CLTStorage || null);
}

// 掩蔽身份证号（用于数据导出，保护隐私）
function maskIdCard(idCard) {
    if (!idCard) return '';   // 空值安全：导出时可能未填写/未初始化
    if (idCard.length > 10) {
        return idCard.substring(0, 4)
            + '*'.repeat(idCard.length - 10)
            + idCard.substring(idCard.length - 6);
    }
    return idCard;
}

// 全角数字 → 半角数字（中文输入法打出的「１」会被折算成「1」）
// 组别校验与调试模式触发判定共用，避免「明明填了却判不中」。
function normalizeDigits(v) {
    return String(v == null ? '' : v)
        .trim()
        .replace(/[\uFF10-\uFF19]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFF10 + 0x30));
}

// 组别（CDT 两个版本的先后顺序，被试间变量）：
//   1 = 先做 traditional 版，再做 compare 版
//   2 = 先做 compare 版，再做 traditional 版
// 合并版 CDT 由外壳 index.html 按此顺序依次启动两个任务；导出列名为 Order。
// 两个任务共用同一个匿名编号，导出列名为 Order；合并两个版本的数据后
// 即可检验「Order × Task」的交互（即顺序效应）。
const GROUP_LABELS = {
    1: '1 = 先做 traditional 版，再做 compare 版',
    2: '2 = 先做 compare 版，再做 traditional 版'
};

function readSubGroup() {
    const input = document.getElementById('subGroup');
    return normalizeDigits(input ? input.value : '');
}

// --- 设置表单 ---
const startButton = document.getElementById('start-btn');
startButton.addEventListener('click', async () => {
    if (startButton.disabled || experimentPhase !== 'setup') return;
    startButton.disabled = true;
    try { await startExperiment(); }
    finally { if (experimentPhase === 'setup') startButton.disabled = false; }
});

async function startExperiment() {
    const form = document.getElementById('setup-form');
    if (!form.reportValidity()) return;

    // 组别：CDT 两个版本的先后顺序（被试间变量），只接受 0 / 1 / 2（0 为调试）。
    // HTML 侧已用 pattern="[12]" + required 做第一层拦截，这里再显式校验一次：
    // 一是兜住全角数字与粘贴带空格的情况，二是把合法取值告诉被试（页面上不写）。
    const mergedSession = window.CDTMerged && window.CDTMerged.isMerged()
        ? window.CDTMerged.readSession() : null;
    const subGroupValue = readSubGroup();
    if (!mergedSession && !/^[012]$/.test(subGroupValue)) {
        alert('组别填写有误，请按主试安排填写：\n' + GROUP_LABELS[1] + '\n' + GROUP_LABELS[2]);
        const subGroupInput = document.getElementById('subGroup');
        if (subGroupInput && subGroupInput.focus) subGroupInput.focus();
        return;
    }
    p.subGroup = Number(subGroupValue);

    p.subName = '';
    p.subGender = '';
    p.subAge = '';
    p.subIdCard = '';
    p.subPhone = '';
    // 留空仍生成匿名编号；需要跨任务配对时，使用主试发放的同一码。
    const code = participantCodeInput ? participantCodeInput.value : '';
    p.debugMode = mergedSession ? !!mergedSession.debugMode : subGroupValue === '0';
    const selectedMapping = mergedSession ? mergedSession.responseMapping : responseMappingInput.value;
    if (!mergedSession && !(p.debugMode && !selectedMapping) &&
        !Object.hasOwn(RESPONSE_MAPPINGS, selectedMapping)) {
        alert('请由主试按分配表为本被试选择反应映射。');
        responseMappingInput.focus();
        return;
    }
    p.responseMapping = selectedMapping || 'change-left'; // 仅调试组允许默认
    showResponseMappingInstructions();
    if (!p.debugMode && code && !PARTICIPANT_CODE_PATTERN.test(code)) {
        alert('研究编号须为 6–64 位英文字母、数字、下划线或连字符，且以字母或数字开头；也可以留空。');
        participantCodeInput.focus();
        return;
    }
    p.subjectID = mergedSession ? mergedSession.subjectID
        : (!p.debugMode && code ? code : generateSubjectID(subGroupValue));
    if (subjectIDInput) subjectIDInput.value = p.subjectID;
    p.rndSeed = seedFromSubjectID(p.subjectID);
    // 正式和调试均保留本地 Excel；调试不访问远端存储。
    p.saveLocal = true;

    if (p.debugMode) {
        // 调试模式不跑练习，24 个正式试次分 3 个 block，每个 block 8 次。
        runtimeNumBlocks = 3;
        runtimeNumTrials = 8;
        runtimeBreakLength = prefs.breakLength;
        if (!mergedSession) {
            p.subjectID = '00000';
            p.rndSeed = seedFromSubjectID(p.subjectID);
            if (subjectIDInput) subjectIDInput.value = '00000';
        }
    }

    seedRandom(p.rndSeed);

    // 正式试次序列使用专属 PRNG 种子，与练习阶段完全解耦：
    //   练习消耗的随机数不进入正式试次序列，
    //   因此无论练习是否执行、是否跳过，buildFormalTrials 输出的 80 个正式试次顺序恒定。
    //   续做时跳过练习直接进入第 N block，重新生成的正式试次序列与首次完全一致，
    //   保证被试在不同时间点续做时看到的是同一条试次序列。
    formalPrngBaseSeed = p.rndSeed + 7919;   // 7919 = 质数偏移，避免与练习流撞车

    const storage = experimentStorage();
    try {
        if (storage && window.exp0LegacySupabaseReady) await window.exp0LegacySupabaseReady;
        if (storage) await storage.initializeStorage({ participant: p, experiment: EXPERIMENT_NAME });
    } catch (err) {
        // 云端不可用时仍继续实验，结束时保留本地 Excel 导出。
        console.warn('[CDT storage] initialization failed; continuing with local Excel fallback.', err);
    }

    // 检查是否有可续做的进度（仅 JATOS Batch Session 后端提供；其它后端返回 null，
    // 等价于"从头开始"，不影响正常流程）。续做从上次完成后的下一组继续，
    // 试次序列因 PRNG 基准固定而与首次完全一致。
    // 归属校验（这条进度是否属于当前被试）已在存储层完成：不属于、或无法校验时返回 null。
    try {
        const saved = storage ? await storage.loadProgress() : null;
        if (saved && saved.completedBlocks > 0 && saved.completedBlocks < runtimeNumBlocks &&
            (saved.experimentVersion !== EXPERIMENT_VERSION || saved.responseMapping !== p.responseMapping)) {
            alert('发现不匹配的续做记录，不能接续旧版本或不同反应映射。请联系主试核对，当前将从头开始。');
        } else if (saved && saved.completedBlocks > 0 && saved.completedBlocks < runtimeNumBlocks) {
            resumeStartBlock = saved.completedBlocks + 1;
            isResumedSession = true;
            resumedFromBlock = resumeStartBlock;
            // 本次续做计入累计次数：进度里记的是"此前续做过几次"，本次 +1 后再随进度
            // 写回；导出时该被试的每一行都带同一数值（一次做完的被试为 0）
            resumeCount = (saved.resumeCount || 0) + 1;
            console.log('[' + EXPERIMENT_NAME + '] 检测到未完成的进度（已完成 ' +
                saved.completedBlocks + ' 组），将从第 ' + resumeStartBlock + ' 组续做。');
        }
    } catch (err) {
        // 读进度失败不影响实验本身，回退为从头开始
        console.warn('[' + EXPERIMENT_NAME + '] 读取续做进度失败，将从头开始：', err);
    }

    // 检测到可续做进度时，显示"继续 / 重新开始"选择条；否则正常隐藏。
    const resumeNotice = document.getElementById('resume-notice');

    switchScreen('instructions');
    experimentPhase = 'instructions';
    setupInstructionStart(!!mergedSession);

    if (resumeNotice) {
        if (resumeStartBlock > 1) {
            resumeNotice.classList.remove('hidden');
        } else {
            resumeNotice.classList.add('hidden');
        }
    }

    // 选择"继续上次进度"：保持 resumeStartBlock 不变，进入练习/正式流程
    const btnResume = document.getElementById('btn-resume');
    if (btnResume) {
        btnResume.addEventListener('click', () => {
            resumeNotice.classList.add('hidden');
            // 让指导语照常读完，SPACE 键会按 resumeStartBlock 分流
        });
    }
    // 选择"从头重新开始"：清掉线上进度，强制从第 1 组开始
    const btnRestart = document.getElementById('btn-restart');
    if (btnRestart) {
        btnRestart.addEventListener('click', () => {
            resumeStartBlock = 1;
            isResumedSession = false;
            resumedFromBlock = 0;
            resumeCount = 0;
            if (storage) void storage.clearProgress();
            resumeNotice.classList.add('hidden');
            console.log('[' + EXPERIMENT_NAME + '] 被试选择从头重新开始，已清除线上进度。');
        });
    }
}

async function requestTaskDisplay() {
    if (p.debugMode) return true;
    if (!canvas.requestPointerLock) {
        alert('当前浏览器不支持鼠标指针锁定，请使用 Chrome 或 Edge。');
        return false;
    }
    try {
        // 仅在被试确认指导语并开始任务后请求 Pointer Lock。
        const lock = canvas.requestPointerLock();
        if (lock && typeof lock.then === 'function') await lock;
        if (document.pointerLockElement !== canvas) {
            const locked = await new Promise(resolve => {
                const finish = value => {
                    document.removeEventListener('pointerlockchange', onChange);
                    document.removeEventListener('pointerlockerror', onError);
                    clearTimeout(timer);
                    resolve(value);
                };
                const onChange = () => finish(document.pointerLockElement === canvas);
                const onError = () => finish(false);
                const timer = setTimeout(onError, 1500);
                document.addEventListener('pointerlockchange', onChange);
                document.addEventListener('pointerlockerror', onError);
            });
            if (!locked) throw new Error('未获得鼠标指针锁定');
        }
        if (document.pointerLockElement !== canvas) throw new Error('鼠标指针锁定已解除');
        return true;
    } catch (error) {
        try {
            if (document.exitPointerLock && document.pointerLockElement) document.exitPointerLock();
        } catch (_) { /* 恢复指导语，允许重试。 */ }
        alert('无法锁定鼠标，任务未开始。请允许锁定后重试。');
        return false;
    }
}

function setupInstructionStart(merged) {
    if (!merged) return;
    const button = document.getElementById('merged-instructions-start');
    const hint = document.getElementById('legacy-start-hint');
    if (hint) hint.classList.add('hidden');
    button.classList.remove('hidden');
}

async function startFromInstructions() {
    if (experimentPhase !== 'instructions') return;
    experimentPhase = 'permission_pending';
    switchScreen('experiment'); // 让要锁定的 canvas 已处于可见页面。
    // Pointer Lock must be requested before fullscreen consumes transient activation.
    const lockRequest = requestTaskDisplay();
    const fullscreenRequest = window.CDTInstructionDisplay.enter();
    const [locked, fullscreen] = await Promise.all([lockRequest, fullscreenRequest]);
    if (!locked || !fullscreen || !window.CDTInstructionDisplay.isFullscreen()) {
        if (document.pointerLockElement === canvas && document.exitPointerLock) document.exitPointerLock();
        switchScreen('instructions');
        experimentPhase = 'instructions';
        return;
    }
    if (p.debugMode || resumeStartBlock > 1) startFormal();
    else startPractice();
}

function switchScreen(screenName) {
    for (let key in screens) screens[key].classList.add('hidden');
    screens[screenName].classList.remove('hidden');
}

// --- 全局键盘监听 ---
// 作答使用鼠标左键点色块，键盘只负责流程推进：
//   指导语 → 练习：SPACE；练习结束 → 正式：SPACE；休息倒计时结束 → 下一组：SPACE
window.addEventListener('keydown', (e) => {
    if (e.repeat) return;

    if (experimentPhase === 'setup' && (e.code === 'Space' || e.key === ' ')) {
        e.preventDefault();
        if (e.isTrusted) document.getElementById('start-btn').click();
        return;
    }
    if (experimentPhase === 'instructions' && (e.code === 'Space' || e.key === ' ')) {
        e.preventDefault();
        if (e.isTrusted) void startFromInstructions();
    } else if (experimentPhase === 'practice_end' && (e.code === 'Space' || e.key === ' ')) {
        e.preventDefault();
        startFormal();
    } else if (experimentPhase === 'break_countdown' || experimentPhase === 'break_wait') {
        // 正式组：强制倒计时期间按 SPACE 无效，结束后按 SPACE 进入下一组；
        // 调试组：倒计时未结束也允许按 SPACE 跳过，便于快速走通完整流程。
        if ((e.code === 'Space' || e.key === ' ') &&
            (experimentPhase === 'break_wait' || p.debugMode)) {
            e.preventDefault();
            nextBlock();
        }
    } else if (experimentPhase === 'ending_wait') {
        if (e.code === 'Space' || e.key === ' ') {
            e.preventDefault();
            finishExperiment();
        }
    }
    // questionnaire 阶段已删除，键盘不再处理 1-5 量表输入
});

// ============================================================
//  防误触层（guard rails）
//  目的：避免被试或浏览器在实验进行中触发以下操作导致实验中断 / 数据丢失：
//   1) 浏览器刷新、关闭、离开（beforeunload）
//   2) 浏览器后退 / 前进（Backspace、Alt+← / Alt+→、popstate）
//   3) 快捷键被劫持（F5 / Ctrl+R / Ctrl+W / Ctrl+T / F12 / DevTools）
//   4) Esc 退出全屏（屏蔽 Esc）
//   5) 鼠标长按 → 系统右键菜单 / 拖拽（mousedown 持续触发、dragstart、selectstart）
//   6) 触屏 / 滚轮 / 缩放（touchstart、wheel、gesturestart）
//   7) 页面失焦 / 切到后台（visibilitychange 给出告警但不清空数据）
//   8) 页面被 resize（仅在 #experiment-phase 锁住尺寸，避免破坏注视点位置）
//  实验进行中：仅按每个阶段规定的"有效键"（SPACE / 鼠标左右键）才生效；
//  其他任何键 / 鼠标 / 触屏 / 系统事件一律被静默 preventDefault，实验流程不受影响。
// ============================================================

// 每个阶段被允许的键盘按键集合（其他键一律屏蔽）
const ALLOWED_KEYS = new Set([' ', 'Space', 'Spacebar']);

// 实验中需要拦截的系统级组合键（不拦截时浏览器会触发默认行为）
const BLOCKED_SHORTCUTS = new Set([
    'F5', 'F12',                                                  // 刷新 / 开发者工具
    'F1', 'F2', 'F3', 'F4', 'F6', 'F7', 'F8', 'F9', 'F10', 'F11' // 其他功能键
]);
function isBlockedShortcut(e) {
    if (BLOCKED_SHORTCUTS.has(e.key)) return true;
    if (e.ctrlKey || e.metaKey) {
        // 拦截 Ctrl/Cmd + R / W / T / N / P / F / S / Shift+Delete 等
        if (/^[rwnpfst]$/i.test(e.key)) return true;
        if (e.key === 'F4' && e.altKey) return true;   // Alt+F4 关窗
    }
    if (e.altKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'Backspace')) {
        return true;                                       // Alt+←/→ 浏览器后退 / 前进
    }
    return false;
}

// (1) 全局 keydown 第二层：仅放行 ALLOWED_KEYS，其余静默屏蔽
window.addEventListener('keydown', (e) => {
    if (e.repeat) return;                                 // 防止长按重复触发

    // 关键例外：焦点落在输入框 / 下拉框里时（setup 阶段填姓名 / 性别 / 年龄 /
    // 身份证 / 手机号），防误触层必须放行普通按键——在 capture 阶段对 keydown
    // 调用 preventDefault() 会阻止字符被插入输入框，被试将一个字都打不进去。
    const inFormField = (e.target instanceof HTMLInputElement)
        || (e.target instanceof HTMLTextAreaElement)
        || (e.target instanceof HTMLSelectElement);

    if (isBlockedShortcut(e)) {
        e.preventDefault();
        e.stopPropagation();
        return;
    }
    if ((experimentPhase === 'upload' || experimentPhase === 'finished') && e.key === 'Enter' &&
        (e.target?.id === 'upload-manual-download-link' || e.target?.id === 'manual-download-link')) return;
    if (e.key === 'Enter' && /^cdt-partial-/.test(e.target?.id || '')) return;
    if (experimentPhase === 'instructions' && e.key === 'Enter' &&
        ['merged-instructions-start', 'instruction-fullscreen-button'].includes(e.target?.id)) return;
    if (inFormField) return;                               // 表单输入：放行所有普通按键
    if (e.key === 'Escape') {                              // 屏蔽 Esc 退出全屏
        e.preventDefault();
        return;
    }
    if (e.key === 'Backspace' && !(e.target instanceof HTMLInputElement)) {
        // Backspace 在非输入框下被浏览器解读为"后退" → 屏蔽
        e.preventDefault();
        return;
    }
    // 其他所有非放行键：静默屏蔽（不 preventDefault，让浏览器继续处理也不影响实验，因为没有绑定）
    if (!ALLOWED_KEYS.has(e.key) && !ALLOWED_KEYS.has(e.code) && e.key !== 'Tab') {
        e.preventDefault();
    }
}, true);                                                  // capture 阶段优先

// (2) 屏蔽所有元素的右键菜单（不仅 canvas）
//     实验阶段禁止右键菜单遮挡刺激，右键不作答；
//     但 setup 阶段表单里的右键菜单保留（便于粘贴身份证号 / 手机号），
//     文本输入框的右键菜单里没有任何导航项，不会导致实验中断。
window.addEventListener('contextmenu', (e) => {
    const t = e.target;
    if (t instanceof HTMLInputElement || t instanceof HTMLTextAreaElement) return;
    e.preventDefault();
});

// (3) 屏蔽拖拽 / 选中 / 复制（避免误选文字拖出浏览器）
window.addEventListener('dragstart', (e) => e.preventDefault());
window.addEventListener('selectstart', (e) => {
    // 允许在 setup 阶段（输入框）选中文字；其他阶段屏蔽
    const phase = experimentPhase;
    if (phase !== 'setup' && phase !== 'instructions') {
        if (!(e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement)) {
            e.preventDefault();
        }
    }
});
window.addEventListener('copy', (e) => {
    if (!(e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement)) {
        e.preventDefault();
    }
});

// (4) 屏蔽滚轮 / 触屏手势（避免页面缩放 / 滚动 / 系统菜单）
window.addEventListener('wheel', (e) => {
    if (e.ctrlKey) e.preventDefault();                    // Ctrl+滚轮 = 缩放
}, { passive: false });
window.addEventListener('touchstart', (e) => {
    if (e.touches.length > 1) e.preventDefault();         // 多指 = 缩放手势
}, { passive: false });
window.addEventListener('gesturestart', (e) => e.preventDefault());

// (5) 屏蔽全屏切换 / 重新加载（beforeunload）：实验进行中给出离开提示
window.addEventListener('beforeunload', (e) => {
    const phase = experimentPhase;
    if (phase === 'setup' || phase === 'finished') return;  // 未开始 / 已结束：允许直接离开
    e.preventDefault();
    e.returnValue = '实验正在进行中，关闭或刷新页面将导致数据丢失。确定要离开吗？';
    return e.returnValue;
});

// 后台计时不可与正常试次混用；保留本地记录并安全结束本次运行。
document.addEventListener('visibilitychange', () => {
    if (document.hidden) endInterruptedSession('page_hidden');
});
window.addEventListener('blur', () => {
    if (experimentPhase === 'trial_running' || experimentPhase === 'trial_response' ||
        experimentPhase === 'practice_running' || experimentPhase === 'practice_response') {
        endInterruptedSession('window_blur');
    }
});

// (7) popstate（浏览器后退 / 前进）：压入 dummy 历史项并屏蔽后退
if (!window.CDTMerged?.wantsJatos?.()) history.pushState({ phase: 'experiment' }, '');
window.addEventListener('popstate', () => {
    if (window.CDTMerged?.wantsJatos?.()) return;
    const phase = experimentPhase;
    if (phase !== 'setup' && phase !== 'finished') {
        // 实验进行中：阻止后退，立即推回一项
        history.pushState({ phase: 'experiment' }, '');
        console.warn('[' + EXPERIMENT_NAME + '] 浏览器后退被屏蔽（实验进行中）。');
    }
});

// (8) 屏蔽浏览器对鼠标的默认处理（防止长按出系统菜单、拖拽光标、指针变化）。
//     mousedown 一次按下只触发一次，浏览器在按住期间不会自动 repeat mousedown；
//     右键菜单已由 (2) contextmenu preventDefault 屏蔽；
//     这里额外阻止 mousedown 的默认光标变化 / 文本选中，并屏蔽 canvas dragstart。
canvas.addEventListener('mousedown', (e) => {
    // 在所有阶段都阻止默认行为（除 setup 阶段输入框，但 canvas 不在输入框里）
    e.preventDefault();
}, true);
canvas.addEventListener('dragstart', (e) => e.preventDefault());
canvas.addEventListener('drag', (e) => e.preventDefault());

// --- 鼠标作答（circle 版）---
// 只用鼠标左键，且必须点在某个色块上；点空白处不记为反应（继续等待）。
// 被点中的色块所在半屏按本被试的固定映射编码；两个半屏都使用物理左键。
// 命中坐标来自自绘虚拟光标，不再读 e.clientX/clientY（真实光标已隐藏）。
canvas.addEventListener('mousedown', (e) => {
    const phase = experimentPhase;
    if (phase !== 'practice_response' && phase !== 'trial_response') return;
    if (e.button !== 0) return;          // 只接受左键
    e.preventDefault();

    const itemIdx = hitTestSquare(virtualCursor.x, virtualCursor.y);
    if (itemIdx < 0) return;             // 没点在色块上：不记反应

    const side = locationSide(probeSnapshot.locs[itemIdx].x);
    if (side === null) return;
    clickedItemIndex = itemIdx;
    clickSide = side;
    const responseType = responseForClickSide(clickSide);

    if (phase === 'practice_response') recordPracticeResponse(responseType);
    else recordResponse(responseType);
});

// ============================================================
// 练习阶段（8 trial：SS4/SS6 × change/no-change，每种条件 2 次）
// ============================================================
let practiceTrials = [];
let practiceTrialIdx = 0;
let practiceAcc = [];

function startPractice() {
    canvas.width = window.innerWidth;
    canvas.height = window.innerHeight;

    const nPerCellPractice = prefs.nPractice / (prefs.setSizes.length * prefs.change.length);
    practiceTrials = [];
    for (let ss of prefs.setSizes) {
        for (let ch of prefs.change) {
            for (let i = 0; i < nPerCellPractice; i++) {
                practiceTrials.push({
                    setSize: ss,
                    change: ch,
                    studyDuration: prefs.studyDurations[randInt(0, prefs.studyDurations.length - 1)]
                });
            }
        }
    }
    shuffleArray(practiceTrials);
    assignBalancedChangeSides(practiceTrials, p.rndSeed ^ 0x4683B5AD);
    practiceTrialIdx = 0;
    practiceAcc = [];
    practiceData = [];

    switchScreen('experiment');
    runPracticeTrial();
}

let activeColors = [];
let activeLocs = [];
let trialData = {};

// --- 自绘虚拟光标状态（circle 版）---
let virtualCursor = { x: 0, y: 0 };
let cursorActive = false;             // 仅探测屏作答期间为 true
let cursorSkipNextMove = false;       // 丢弃跨试次第一个位移，防跳变
let cursorStartX = 0, cursorStartY = 0;
let cursorTravelPx = 0;              // 本试次自绘光标累计移动距离（px）
let lastClientX = null, lastClientY = null;
let pointerLocked = false;
let probeSnapshot = null;            // { locs, colorIdx }：探测屏重绘用
let clickedItemIndex = -1;           // 本试次点中的色块序号（0 起）
let clickSide = '';                  // 'left' | 'right'
let practiceTrialData = {};
let responseStartTime = 0;
let responseTimeoutTimer = null;
let endingEarly = false;
const RESPONSE_LIMIT_MS = 4000;
function responseDesignFields(condition) {
    return {
        responseMapping: p.responseMapping,
        plannedChangeSide: condition.plannedChangeSide,
        changeSide: null,
        correctClickSide: correctClickSide(condition.change),
        congruency: null,
        changeItemX: null, changeItemY: null, clickedChangeTarget: null, mouseHitChangeTarget: null
    };
}

// 使用实际绘制坐标选变化色块；no-change 不记录虚假的变化项目或方位。
function prepareProbeChange(condition, row) {
    // 两次抽样消耗与旧版一致，条件洗牌和公共刺激随机流互不干扰。
    const itemDraw = random();
    const colorDraw = random();
    if (condition.change !== 1) {
        row.changeItem = row.origColorIdx = row.probeColorIdx = null;
        row.changeColorRGB = null;
        return true;
    }
    const candidates = activeLocs
        .map((loc, i) => locationSide(loc.x) === condition.plannedChangeSide ? i : null)
        .filter(i => i !== null);
    if (candidates.length === 0) return false;
    const item = candidates[Math.floor(itemDraw * candidates.length)];
    const origColor = activeColors[item];
    const palette = [0,1,2,3,4,5,6,7,8];
    const unused = palette.filter(c => !activeColors.includes(c));
    const newColorPool = unused.length ? unused : palette.filter(c => c !== origColor);
    row.changeItem = item;
    row.changeItemX = Math.round(activeLocs[item].x);
    row.changeItemY = Math.round(activeLocs[item].y);
    row.origColorIdx = origColor;
    row.probeColorIdx = condition.plannedProbeColor ?? newColorPool[Math.floor(colorDraw * newColorPool.length)];
    row.changeColorRGB = JSON.stringify(colors_9[row.probeColorIdx]);
    row.congruency = row.plannedChangeSide === row.correctClickSide ? 'congruent' : 'incongruent';
    row.changeSide = condition.plannedChangeSide;
    return true;
}

async function runPracticeTrial() {
    if (endingEarly) return;
    if (practiceTrialIdx >= practiceTrials.length) {
        endPractice();
        return;
    }

    experimentPhase = 'practice_running';
    let condition = practiceTrials[practiceTrialIdx];
    practiceTrialData = {
        block: 0, trial: practiceTrialIdx + 1,
        setSize: condition.setSize,
        studyDuration: condition.studyDuration,
        isChange: condition.change,
        ...responseDesignFields(condition)
    };

    // ITI
    drawBackground(); drawFixation();
    await wait(prefs.ITI);
    if (!endingEarly) await showMemoryArrayPractice(condition);
}

async function showMemoryArrayPractice(condition) {
    if (!window.CDTInstructionDisplay.isFullscreen()) { endInterruptedSession('fullscreen_exited'); return; }
    // 色块颜色与位置的选取规则保持不变：
    //   颜色 = 从 9 色调色板中不重复随机取 setSize 个
    //   位置 = getStimLocs 极坐标四象限生成（已支持 3 / 4 / 6）
    let colorIndexArr = [0,1,2,3,4,5,6,7,8];
    shuffleArray(colorIndexArr);
    activeColors = colorIndexArr.slice(0, condition.setSize);
    activeLocs = getStimLocs(condition.setSize, canvas.width / 2, canvas.height / 2);

    drawBackground(); drawFixation();
    for (let i = 0; i < condition.setSize; i++) {
        drawSquare(activeLocs[i].x, activeLocs[i].y, colors_9[activeColors[i]]);
    }

    // 记忆阵列呈现时长：本试次所属条件的时长（50 / 200 / 500 / 1000 ms，2000 ms 条件已删除）
    const studyStartTime = performance.now();
    await wait(condition.studyDuration);
    if (endingEarly) return;
    practiceTrialData.studyDurationActual = (performance.now() - studyStartTime).toFixed(2);

    // 保留间隔：恒定 1000 ms，不随呈现时长变化（本实验只操纵呈现时长）
    // 注视点全程固定显示、不消失（与 exp1_clt 一致）：先铺背景再画注视点，
    // 避免记忆阵列消失后出现「空屏无注视点」的闪烁
    drawBackground(); drawFixation();
    await wait(prefs.retentionInterval);
    if (endingEarly) return;

    if (!prepareProbeChange(condition, practiceTrialData)) {
        endInterruptedSession('stimulus_side_unavailable');
        return;
    }
    showProbePractice();
}

function showProbePractice() {
    if (!window.CDTInstructionDisplay.isFullscreen()) { endInterruptedSession('fullscreen_exited'); return; }
    // 冻结本试次探测屏内容，供 mousemove 整屏重绘时复用
    const colorIdx = activeColors.slice();
    if (practiceTrialData.changeItem !== null) {
        colorIdx[practiceTrialData.changeItem] = practiceTrialData.probeColorIdx;
    }
    probeSnapshot = { locs: activeLocs, colorIdx: colorIdx };
    clickedItemIndex = -1; clickSide = '';
    resetVirtualCursor();          // 自绘光标回到注视点
    redrawProbeScreen();          // 背景 + 注视点 + 色块 + 自绘光标

    experimentPhase = 'practice_response';
    responseStartTime = performance.now();
    clearTimeout(responseTimeoutTimer);
    responseTimeoutTimer = setTimeout(() => {
        if (experimentPhase === 'practice_response') recordPracticeResponse(null);
    }, RESPONSE_LIMIT_MS);
}

function recordPracticeResponse(responseType) {
    // 同正式试次：锁定反应阶段，防止左右键连击重复记录
    if (experimentPhase !== 'practice_response') return;
    experimentPhase = 'practice_locked';
    clearTimeout(responseTimeoutTimer);
    responseTimeoutTimer = null;
    hideVirtualCursor();          // 关掉自绘光标、恢复真实光标

    const timedOut = responseType === null;
    let rt = timedOut ? null : (performance.now() - responseStartTime) / 1000;

    // 反应按「判断结果」记录：0 = no-change（完全一致），1 = change（发生变化）
    // 与 correctResponse 使用同一套编码，逐行可直接比对；不记录按了左键还是右键
    const correctResponse = practiceTrialData.isChange === 1 ? RESP_CHANGE : RESP_NO_CHANGE;

    practiceTrialData.rt = rt;
    practiceTrialData.response = responseType;
    practiceTrialData.responseLabel = timedOut ? null : RESP_LABEL[responseType];
    practiceTrialData.timeout = timedOut;
    practiceTrialData.correctResponse = correctResponse;
    practiceTrialData.correctResponseLabel = RESP_LABEL[correctResponse];
    // circle 版：记录本试次的鼠标动作（练习不导出，仅供内部核对）
    practiceTrialData.clickedItemIndex = clickedItemIndex;
    practiceTrialData.clickSide = clickSide;
    practiceTrialData.cursorTravelPx = cursorTravelPx;
    practiceTrialData.cursorEndX = virtualCursor.x;
    practiceTrialData.cursorEndY = virtualCursor.y;

    let correct = !timedOut && responseType === correctResponse ? 1 : 0;
    practiceTrialData.accuracy = correct;
    practiceAcc.push(correct);
    practiceData.push(Object.assign({}, practiceTrialData));

    drawBackground(); drawFixation();
    practiceTrialIdx++;
    setTimeout(() => runPracticeTrial(), 50);
}

function endPractice() {
    let accPct = Math.round(practiceAcc.reduce((a, b) => a + b, 0) / practiceAcc.length * 100);
    experimentPhase = 'practice_end';
    drawBackground();

    ctx.fillStyle = 'rgb(255,255,255)';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.font = 'bold 36px Inter, sans-serif';
    ctx.fillText('练习结束', canvas.width / 2, canvas.height / 2 - 80);
    ctx.font = '28px Inter, sans-serif';
    ctx.fillText(`正确率：${accPct}%`, canvas.width / 2, canvas.height / 2 - 20);
    ctx.font = '20px Inter, sans-serif';
    ctx.fillText(`点${SIDE_LABEL[correctClickSide(1)]}半边任一色块 = 发生变化　|　点${SIDE_LABEL[correctClickSide(0)]}半边任一色块 = 完全一致`,
        canvas.width / 2, canvas.height / 2 + 24);
    ctx.font = '20px Inter, sans-serif';
    ctx.fillStyle = 'rgb(255,235,59)';
    ctx.fillText('按 空格键(Space) 开始正式实验', canvas.width / 2, canvas.height / 2 + 72);
}

// ============================================================
//  正式实验阶段
// ============================================================
// 在既有试次顺序上用独立随机流贴左/右标签，不改试次顺序、色块数量或 change 标志。
function assignBalancedChangeSides(trials, sideSeed) {
    const pools = new Map();
    let state = sideSeed >>> 0;
    for (const trial of trials) {
        trial.plannedChangeSide = null;
        if (trial.change !== 1) continue;
        const key = trial.setSize + '|' + trial.studyDuration;
        if (!pools.has(key)) pools.set(key, []);
        pools.get(key).push(trial);
    }
    let oddPoolExtraSide = (state & 1) === 0 ? 'left' : 'right';
    for (const cell of pools.values()) {
        // 奇数条件的额外试次在不同 set size 间交替分配，保证全体 change 试次左右平衡。
        for (let i = cell.length - 1; i > 0; i--) {
            state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
            const j = Math.floor((state / 0x100000000) * (i + 1));
            [cell[i], cell[j]] = [cell[j], cell[i]];
        }
        const half = Math.floor(cell.length / 2);
        const leftCount = cell.length % 2 === 0 ? half : half + (oddPoolExtraSide === 'left' ? 1 : 0);
        cell.forEach((trial, i) => { trial.plannedChangeSide = i < leftCount ? 'left' : 'right'; });
        if (cell.length % 2) oddPoolExtraSide = oddPoolExtraSide === 'left' ? 'right' : 'left';
    }
}

function buildFormalTrials() {
    const baseSeed = formalPrngBaseSeed !== 0 ? formalPrngBaseSeed : (p.rndSeed || Date.now());
    seedRandom(baseSeed);
    const trials = [];
    const nPerChange = Math.round(prefs.nEachCondition / prefs.change.length);
    for (let ss of prefs.setSizes) {
        for (let duration of prefs.studyDurations) {
            for (let ch of prefs.change) {
                for (let i = 0; i < nPerChange; i++) {
                    trials.push({ setSize: ss, studyDuration: duration, change: ch });
                }
            }
        }
    }
    shuffleArray(trials);
    assignBalancedChangeSides(trials, baseSeed ^ 0xAFB34F27);
    return trials;
}

// 调试模式共 24 个正式试次：4 种 set size × change 条件各 6 次，随机分为 3 个 block。
// 每个 block 恰好 8 次；生成总数必须与运行时切分一致，避免尾部试次未执行。
function buildDebugTrials() {
    seedRandom(p.rndSeed + 7919);
    const trials = [];
    for (let ss of prefs.setSizes) {
        for (let ch of prefs.change) {
            for (let i = 0; i < 6; i++) {
                trials.push({ setSize: ss, studyDuration: prefs.studyDurations[0], change: ch });
            }
        }
    }
    shuffleArray(trials);
    assignBalancedChangeSides(trials, p.rndSeed ^ 0x5A17C0DE);
    return trials;
}

// 生成后自检：总数、各条件计数、change/no-change 对半、block 结构都必须符合设计。
function verifyFormalTrials(trials) {
    const expectedTotal = prefs.setSizes.length * prefs.studyDurations.length * prefs.nEachCondition;
    const nPerChange = Math.round(prefs.nEachCondition / prefs.change.length);

    const condCounts = new Map();    // "setSize|呈现时长"        → 期望 30
    const cellCounts = new Map();
    const sideCounts = new Map();
    let sidesValid = true;
    for (let t of trials) {
        const ck = t.setSize + '|' + t.studyDuration;
        condCounts.set(ck, (condCounts.get(ck) || 0) + 1);
        const hk = ck + '|' + t.change;
        cellCounts.set(hk, (cellCounts.get(hk) || 0) + 1);
        if (t.change === 1 && ['left', 'right'].includes(t.plannedChangeSide)) {
            const sk = ck + '|' + t.plannedChangeSide;
            sideCounts.set(sk, (sideCounts.get(sk) || 0) + 1);
        } else if (t.change === 1 || t.plannedChangeSide !== null) sidesValid = false;
    }

    let countsValid = true;
    for (let ss of prefs.setSizes) {
        for (let duration of prefs.studyDurations) {
            const ck = ss + '|' + duration;
            if (condCounts.get(ck) !== prefs.nEachCondition) countsValid = false;
            const left = sideCounts.get(ck + '|left') || 0;
            const right = sideCounts.get(ck + '|right') || 0;
            // change 数为奇数时无法完全对半；要求左右总体最多相差 1 次。
            if (left + right !== nPerChange || Math.abs(left - right) > 1) sidesValid = false;
            for (let ch of prefs.change) {
                if (cellCounts.get(ck + '|' + ch) !== nPerChange) countsValid = false;
            }
        }
    }

    const blocks = [];
    for (let start = 0; start < trials.length; start += prefs.numTrials) {
        blocks.push(trials.slice(start, start + prefs.numTrials));
    }
    const blocksValid = blocks.length === prefs.numBlocks &&
        blocks.every(block => block.length === prefs.numTrials);
    const valid = trials.length === expectedTotal && countsValid && sidesValid && blocksValid;

    if (!valid) {
        console.error('[' + EXPERIMENT_NAME + '] 正式试次生成自检未通过（不应发生）：', {
            total: trials.length,
            expectedTotal: expectedTotal,
            conditionCounts: Object.fromEntries(condCounts),
            changeCounts: Object.fromEntries(cellCounts),
            sideCounts: Object.fromEntries(sideCounts),
            blockSizes: blocks.map(block => block.length),
            expectedBlocks: prefs.numBlocks,
            expectedTrialsPerBlock: prefs.numTrials
        });
    } else {
        console.log('[' + EXPERIMENT_NAME + '] 正式试次生成自检通过：' +
            (prefs.setSizes.length * prefs.studyDurations.length) + ' 种条件各 ' + prefs.nEachCondition +
            ' 次（change/no-change 各 ' + nPerChange + '），共 ' + trials.length + ' 次，' +
            prefs.numBlocks + ' 个 block × ' + prefs.numTrials + ' 次');
    }
    return valid;
}

// 续做起点：若检测到上次未完成的进度，从第 N 组（block）继续，而不是从 1 开始。
// 首次（或"重新开始"）时为 1。buildFormalTrials 每次都重置 PRNG 到同一基准，
// 所以无论从哪组开始，整条 80 试次计划都一致，只是被试从中间接上。
let resumeStartBlock = 1;

function startFormal() {
    allFormalTrials = p.debugMode ? buildDebugTrials() : buildFormalTrials();
    if (window.CDTMerged && window.CDTMerged.isMerged()) {
        window.CDTMerged.assignProbeColors(allFormalTrials, p.rndSeed ^ 0xCB51A835);
    }
    // 调试计划为 24 试次；正式计划为 60 试次，均由 prefs 与 block 参数保证完整切分。
    if (!p.debugMode && !verifyFormalTrials(allFormalTrials)) {
        endInterruptedSession('formal_schedule_invalid');
        return;
    }

    // 续做：跳过练习、从上次完成后的下一组开始；否则正常从第 1 组开始。
    currentBlock = Math.min(resumeStartBlock, runtimeNumBlocks);
    if (currentBlock > 1) {
        console.log('[' + EXPERIMENT_NAME + '] 从第 ' + currentBlock + ' 组续做（上次已完成 ' + (currentBlock - 1) + ' 组）');
    }
    startBlock();
}

let allFormalTrials = [];
let formalTrialGlobalIdx = 0;

function startBlock() {
    blockTrials = allFormalTrials.slice(
        (currentBlock - 1) * runtimeNumTrials,
        currentBlock * runtimeNumTrials
    );
    currentTrial = 0;
    formalTrialGlobalIdx = (currentBlock - 1) * runtimeNumTrials;

    canvas.width = window.innerWidth;
    canvas.height = window.innerHeight;
    switchScreen('experiment');
    runTrial();
}

async function runTrial() {
    if (endingEarly) return;
    if (currentTrial >= blockTrials.length) {
        endBlock();
        return;
    }

    experimentPhase = 'trial_running';
    let condition = blockTrials[currentTrial];
    trialData = {
        subjectID: p.subjectID,
        experimentVersion: EXPERIMENT_VERSION,
        sessionID: SESSION_ID,
        subName: p.subName,
        block: currentBlock,
        trial: currentTrial + 1,
        TrialGlobal: formalTrialGlobalIdx + 1,
        setSize: condition.setSize,
        studyDuration: condition.studyDuration,   // 本试次的记忆阵列呈现时长（计划的）
        isChange: condition.change,
        ...responseDesignFields(condition),
        // 与 exp1_clt 一致：实验类型字段直接写实验名称（exp1_fcdt）
        experimentType: EXPERIMENT_NAME
    };

    // ITI
    drawBackground(); drawFixation();
    await wait(prefs.ITI);
    if (!endingEarly) await showMemoryArray(condition);
}

async function showMemoryArray(condition) {
    if (!window.CDTInstructionDisplay.isFullscreen()) { endInterruptedSession('fullscreen_exited'); return; }
    // 色块颜色与位置的选取规则保持不变：
    //   颜色 = 从 9 色调色板中不重复随机取 setSize 个
    //   位置 = getStimLocs 极坐标四象限生成（已支持 3 / 4 / 6）
    let colorIndexArr = [0,1,2,3,4,5,6,7,8];
    shuffleArray(colorIndexArr);
    activeColors = condition.plannedProbeColor === undefined
        ? colorIndexArr.slice(0, condition.setSize)
        : window.CDTMerged.memoryColors(colorIndexArr, condition.setSize, condition);
    activeLocs = getStimLocs(condition.setSize, canvas.width / 2, canvas.height / 2);

    trialData.itemLocs = JSON.stringify(activeLocs.map(l => [Math.round(l.x), Math.round(l.y)]));
    trialData.itemColors = JSON.stringify(activeColors);

    drawBackground(); drawFixation();
    for (let i = 0; i < condition.setSize; i++) {
        drawSquare(activeLocs[i].x, activeLocs[i].y, colors_9[activeColors[i]]);
    }

    // 记忆阵列呈现时长：本试次所属条件的时长（50 / 200 / 500 / 1000 ms，2000 ms 条件已删除）
    const studyStartTime = performance.now();
    await wait(condition.studyDuration);
    if (endingEarly) return;
    trialData.studyDurationActual = (performance.now() - studyStartTime).toFixed(2);

    // 保留间隔：恒定 1000 ms，不随呈现时长变化（本实验只操纵呈现时长）
    // 注视点全程固定显示、不消失（与 exp1_clt 一致）：先铺背景再画注视点，
    // 避免记忆阵列消失后出现「空屏无注视点」的闪烁
    drawBackground(); drawFixation();
    await wait(prefs.retentionInterval);
    if (endingEarly) return;

    if (!prepareProbeChange(condition, trialData)) {
        endInterruptedSession('stimulus_side_unavailable');
        return;
    }
    showProbe();
}

function showProbe() {
    if (!window.CDTInstructionDisplay.isFullscreen()) { endInterruptedSession('fullscreen_exited'); return; }
    // 冻结本试次探测屏内容，供 mousemove 整屏重绘时复用
    const colorIdx = activeColors.slice();
    if (trialData.changeItem !== null) {
        colorIdx[trialData.changeItem] = trialData.probeColorIdx;
    }
    probeSnapshot = { locs: activeLocs, colorIdx: colorIdx };
    clickedItemIndex = -1; clickSide = '';
    resetVirtualCursor();          // 自绘光标回到注视点
    redrawProbeScreen();          // 背景 + 注视点 + 色块 + 自绘光标

    experimentPhase = 'trial_response';
    responseStartTime = performance.now();
    clearTimeout(responseTimeoutTimer);
    responseTimeoutTimer = setTimeout(() => {
        if (experimentPhase === 'trial_response') recordResponse(null);
    }, RESPONSE_LIMIT_MS);
}

// 判据是相容 change 条件，不是被试按了哪一侧；任何有效色块点击均可用于分类。
function clickedChangeTarget(row) {
    if (row.isChange !== 1 || row.congruency !== 'congruent' ||
        row.TrialStatus !== 'valid' || !Number.isInteger(row.clickedItemIndex) ||
        row.clickedItemIndex < 0 || !Number.isInteger(row.changeItem)) return null;
    return Number(row.clickedItemIndex === row.changeItem);
}

function mouseHitChangeTarget(row) {
    if (row.isChange !== 1 || row.TrialStatus === 'interrupted' || !Number.isInteger(row.changeItem)) return null;
    if (row.TrialStatus === 'timeout') return 0;
    if (row.TrialStatus !== 'valid' || !Number.isInteger(row.clickedItemIndex) || row.clickedItemIndex < 0) return null;
    return Number(row.clickedItemIndex === row.changeItem);
}

function recordResponse(responseType) {
    // 立即锁定反应阶段：防止同一次试次内左右键连击触发第二次记录
    if (experimentPhase !== 'trial_response') return;
    const clickedColorIdx = responseType !== null && clickedItemIndex >= 0
        ? probeSnapshot.colorIdx[clickedItemIndex] : null;
    experimentPhase = 'trial_locked';
    clearTimeout(responseTimeoutTimer);
    responseTimeoutTimer = null;
    hideVirtualCursor();          // 关掉自绘光标、恢复真实光标

    const timedOut = responseType === null;
    let rt = timedOut ? null : (performance.now() - responseStartTime) / 1000;

    // 反应按「判断结果」记录：0 = no-change（完全一致），1 = change（发生变化）
    // 与 correctResponse 使用同一套编码，逐行可直接比对；不记录按了左键还是右键
    const correctResponse = trialData.isChange === 1 ? RESP_CHANGE : RESP_NO_CHANGE;

    trialData.rt = rt;
    trialData.response = responseType;
    trialData.responseLabel = timedOut ? null : RESP_LABEL[responseType];
    trialData.timeout = timedOut;
    trialData.correctResponse = correctResponse;
    trialData.correctResponseLabel = RESP_LABEL[correctResponse];
    trialData.accuracy = !timedOut && responseType === correctResponse ? 1 : 0;

    // 超时试次标记（append-only 两列，不改动既有列语义）：
    //   TrialStatus = 'valid'   | 'timeout'  —— 人眼在 Trial Data 里可直接按此列筛出超时行
    //   CountedInK  = 1         | 0          —— 0 表示该行不参与 K 值计算（见 buildKRow）
    // 说明：超时行在 Response / RT 两列本来就是空值，但空单元格在 Excel 里容易被当成
    //       "漏填"而与真正的缺失混淆，因此额外写一个显式状态列做区分标记。
    trialData.TrialStatus = timedOut ? 'timeout' : 'valid';
    trialData.CountedInK = timedOut ? 0 : 1;

    // circle 版：记录鼠标动作，供事后核验「各试次移动距离是否一致」。
    // 超时试次同样留空（不写 0），与项目「缺失留空」约定一致。
    trialData.clickedItemIndex = timedOut ? null : clickedItemIndex;
    trialData.clickedChangeTarget = clickedChangeTarget(trialData);
    trialData.mouseHitChangeTarget = mouseHitChangeTarget(trialData);
    trialData.clickSide = timedOut ? '' : clickSide;
    trialData.cursorStartX = cursorStartX;
    trialData.cursorStartY = cursorStartY;
    trialData.cursorEndX = timedOut ? null : virtualCursor.x;
    trialData.cursorEndY = timedOut ? null : virtualCursor.y;
    trialData.cursorTravelPx = timedOut ? null : Number(cursorTravelPx.toFixed(2));

    // 记录被试点击色块与正确变化色块的颜色索引及 RGB
    const correctColorIdx = trialData.probeColorIdx;
    trialData.responseColorIdx = clickedColorIdx;
    trialData.correctColorIdx = correctColorIdx;
    trialData.responseRGB = clickedColorIdx !== null ? JSON.stringify(colors_9[clickedColorIdx]) : null;
    trialData.correctRGB = correctColorIdx !== null ? JSON.stringify(colors_9[correctColorIdx]) : null;

    const completedRow = prepareStorageRow(trialData);
    stimData.push(completedRow);
    const storage = experimentStorage();
    if (storage) storage.saveTrial(completedRow);

    // ITI
    drawBackground(); drawFixation();

    currentTrial++;
    formalTrialGlobalIdx++;
    setTimeout(() => { runTrial(); }, 50);
}

// ============================================================
//  Block 间休息
// ============================================================
let breakTimer = null;
const BREAK_MIN_SECONDS = 15;   // block 间强制休息 15 秒

// 计算某个 block 的正确率（%）
function blockAccuracyPct(blockNo) {
    const rows = stimData.filter(d => d.block === blockNo && d.TrialStatus !== 'interrupted');
    if (rows.length === 0) return null;
    return Math.round(rows.reduce((s, d) => s + d.accuracy, 0) / rows.length * 100);
}

function taskAccuracyPct() {
    const rows = stimData.filter(d => d.TrialStatus !== 'interrupted');
    if (rows.length === 0) return null;
    return Math.round(rows.reduce((s, d) => s + d.accuracy, 0) / rows.length * 100);
}

function endBlock() {
    const blockAcc = blockAccuracyPct(currentBlock);

    const storage = experimentStorage();
    if (storage) storage.saveCheckpoint({
        block: currentBlock,
        blockAccuracy: blockAcc,
        completedTrials: stimData.length,
        nextBlock: currentBlock < runtimeNumBlocks ? currentBlock + 1 : null
    });

    // 线上暂存：每完成一个 block 就把进度写进 JATOS Batch Session（仅 JATOS 后端实现）。
    // 写入完成区块和设计标记，不传任何个人信息。
    if (storage && currentBlock < runtimeNumBlocks) {
        storage.saveProgress({
            completedBlocks: currentBlock,
            experimentVersion: EXPERIMENT_VERSION,
            responseMapping: p.responseMapping,
            resumeCount: isResumedSession ? resumeCount : 0,
            updatedAt: new Date().toISOString()
        });
    }

    if (currentBlock < runtimeNumBlocks) {
        showBreakScreen(blockAcc);
    } else if (window.CDTMerged?.isFirstTask()) {
        // 合并模式且为本会话第一个任务：与 traditional 一致，最后一个 block 结束后
        // 直接进入 finishExperiment，不显示最终正确率等待页，避免阻断自动跳转。
        void finishExperiment();
    } else {
        // 独立模式或第二个任务：显示最终正确率，等待用户按 SPACE 后再结束。
        showFinalAccuracyScreen(blockAcc);
    }
}

function showFinalAccuracyScreen(blockAcc) {
    switchScreen('final-accuracy');
    experimentPhase = 'ending_wait';
    const taskAcc = taskAccuracyPct();
    document.getElementById('final-acc').innerText = blockAcc === null ? '本组暂无有效试次' : `本组正确率为 ${blockAcc}%`;
    const taskAccuracyEl = document.getElementById('final-task-acc');
    if (taskAccuracyEl) taskAccuracyEl.innerText = taskAcc === null ? '本任务暂无有效试次' : `本任务总正确率为 ${taskAcc}%`;
}

function showBreakScreen(blockAcc) {
    switchScreen('break');
    experimentPhase = 'break_countdown';
    document.getElementById('rest-acc').innerText = blockAcc === null ? '暂无有效试次' : `您的正确率为 ${blockAcc}%`;
    startBreakCountdown();
}

// 强制休息倒计时（结束后显示等待提示，按 SPACE 进入下一组）
function startBreakCountdown() {
    clearInterval(breakTimer);
    breakTimer = null;

    const cdEl = document.getElementById('rest-countdown');
    const waitEl = document.getElementById('rest-wait');
    let timeLeft = Math.max(BREAK_MIN_SECONDS, Math.round(runtimeBreakLength * 60));

    experimentPhase = 'break_countdown';
    cdEl.innerText = timeLeft;
    cdEl.classList.remove('hidden');
    waitEl.classList.add('hidden');

    breakTimer = setInterval(() => {
        timeLeft--;
        if (timeLeft <= 0) {
            clearInterval(breakTimer);
            breakTimer = null;
            cdEl.classList.add('hidden');
            waitEl.classList.remove('hidden');
            experimentPhase = 'break_wait';   // 此时按 SPACE 进入下一组
        } else {
            cdEl.innerText = timeLeft;
        }
    }, 1000);
}

function nextBlock() {
    clearInterval(breakTimer);
    breakTimer = null;
    currentBlock++;
    startBlock();
}

// ============================================================
//  数据保存
// ============================================================
// 问卷阶段已删除：endBlock() 在最后一个 block 跑完后直接调用本函数。
// 仍保留被试人口统计学字段回填（subName / subGender / subAge / subIdCard / subPhone / subjectID / rndSeed），
// 仅去掉 tired / attention 量表字段的回填。
async function finishExperiment(completedNormally = true) {
    if (experimentPhase === 'upload' || experimentPhase === 'finished') return;
    // === exp0_CDT 合并钩子：由外壳启动时，本任务只暂存数据、不单独导出/上传 ===
    const CDT_MERGED = !!(window.CDTMerged && window.CDTMerged.isMerged());
    switchScreen('upload');
    experimentPhase = 'upload';

    // 合并模式下不单独上传云端：两个任务的数据最后在外壳合并上传一次。
    const storage = (completedNormally && !CDT_MERGED) ? experimentStorage() : null;
    const shouldUpload = Boolean(storage && stimData.length > 0);
    let localStatus = '未选择导出。';
    let cloudStatus = CDT_MERGED ? '本任务数据已暂存，两个任务完成后统一导出。'
        : shouldUpload ? '正在保存，请稍候。'
        : p.debugMode ? '调试模式，不上传。'
        : !completedNormally ? '实验中断，不上传。'
        : stimData.length === 0 ? '没有正式试次可上传。'
        : '未配置服务器存储。';
    let storageSucceeded = false;

    function renderSaveStatus() {
        const message = '本地 Excel：' + localStatus + '\n服务器：' + cloudStatus;
        document.getElementById('upload-status').innerText = message;
        document.getElementById('finished-text').innerText = message;
    }

    // 被试人口统计学字段回填到每一行（问卷字段不再回填）
    for (let d of stimData) {
        d.subName = p.subName;
        d.subGender = p.subGender;
        d.subAge = p.subAge;
        d.subIdCard = maskIdCard(p.subIdCard); // 导出掩蔽后的身份证号
        d.subPhone = p.subPhone;
        d.subjectID = p.subjectID;
        d.rndSeed = p.rndSeed;
        // 断点续做标记（append-only，不改现有字段语义）：
        //   resumedFromBlock = 本次是从第几组续做的（0 表示非续做，即从头开始）
        //   resumeCount      = 该被试历史上第几次续做（未续做 = 0，第 1 次续做 = 1）
        // 便于事后分析时区分"一次做完"与"分多次做完"的被试。
        d.resumedFromBlock = isResumedSession ? resumedFromBlock : 0;
        d.resumeCount = isResumedSession ? resumeCount : 0;
    }

    // 先在确认结束的键盘事件内生成 Excel，保留自动下载和手动下载入口，
    // 不等待网络；两条保存结果分别显示。
    if (p.saveLocal && stimData.length > 0) {
        try {
            downloadXLSX();
            localStatus = '已生成；若未自动下载，可点击下方链接。';
        } catch (error) {
            console.error('Excel export failed:', error);
            localStatus = '导出失败，请联系主试。';
        }
    } else if (stimData.length === 0) {
        localStatus = '没有正式试次可导出。';
    }
    renderSaveStatus();

    // 保存界面需要能直接点击下载链接；无需等到网络返回才解锁鼠标。
    try { if (document.exitPointerLock && document.pointerLockElement) document.exitPointerLock(); } catch (e) {}
    try {
        if (document.exitFullscreen && document.fullscreenElement) {
            Promise.resolve(document.exitFullscreen()).catch(error => console.warn('Fullscreen exit failed:', error));
        }
    } catch (error) { console.warn('Fullscreen exit failed:', error); }

    if (shouldUpload) {
        try {
            // 独立旧入口的外部表保持原字段；新增字段随本地工作簿和合并版 JATOS 导出。
            const legacyRows = stimData.map(({ changeItemX, changeItemY, clickedChangeTarget, mouseHitChangeTarget, ...row }) => row);
            const result = await storage.saveFinalResult({ trials: legacyRows });
            storageSucceeded = Boolean(result && result.saved === true);
            cloudStatus = result && result.message ? result.message
                : storageSucceeded ? '已保存。' : '未确认保存。';
        } catch (error) {
            console.error('Storage Error:', error);
            cloudStatus = '保存失败：' + error.message + '。';
        }
        renderSaveStatus();
        if (storageSucceeded) {
            try { await storage.clearProgress(); }
            catch (error) { console.warn('Failed to clear completed progress:', error); }
        }
    }

    // 合并模式：子程序自己的「实验结束」界面不显示。结束语只在第二个任务完成后
    // 由外壳 index.html?phase=done 统一显示。
    setTimeout(() => {
        if (CDT_MERGED) return;
        switchScreen('finished');
        experimentPhase = 'finished';
    }, 2000);

    if (storage) {
        try {
            await storage.finishExperiment({
                successful: storageSucceeded,
                message: storageSucceeded ? (EXPERIMENT_NAME + ' completed') : (EXPERIMENT_NAME + ' cloud save unconfirmed')
            });
        } catch (error) {
            console.error('Study finish failed:', error);
        }
    }

    // === exp0_CDT 合并钩子：记录本任务完成，进入下一个任务（或回到外壳合并导出）===
    if (CDT_MERGED) {
        experimentPhase = 'finished'; // 程序主动跳转，不触发 beforeunload 警告。
        window.CDTMerged.finishTask(stimData, completedNormally, allFormalTrials);
        return;
    }
}

function prepareStorageRow(row) {
    return {
        ...row,
        subGroup: p.subGroup,          // 组别（1/2）：CDT 两个版本的先后顺序，导出列名为 Order
        subName: p.subName,
        subGender: p.subGender,
        subAge: p.subAge,
        subIdCard: maskIdCard(p.subIdCard),
        subPhone: p.subPhone,
        subjectID: p.subjectID,
        rndSeed: p.rndSeed
    };
}

// ============================================================
//  统计一组试次的结果行：总数 / 击中率 / 虚报率 / 正确试次平均反应时 / 容量 K
//  durationLabel：该组对应的呈现时长（ms）；传「汇总」表示跨全部时长
//  K 值公式（2026-10-27 修正）：本任务是「全探测 / 整屏探测」变化觉察 ——
//  测试阵列重新呈现全部 N 个色块，被试判断 一致 / 变化。
//  该范式对应 Pashler (1988) 的 whole-display 公式，而不是 Cowan (2001) 的单探测公式：
//
//    主口径   K        = N × (H − F) / (1 − F)     ← Pashler (1988)，全探测专用
//
//  依据：Rouder, Morey, Cowan & Peiral (2011, Psychonomic Bulletin & Review)
//  《How to measure working memory capacity in the change detection paradigm》
//  明确区分两者：k_p = N((h−f)/(1−f)) 用于 whole-display，k_c = N(h−f) 用于 single-probe。
//  注：Pashler 式也可写成 N × (H + CR − 1) / (1 − F)，其中 CR = 正确拒绝率 = 1 − F。
//
//    Hit = change 试次中正确判断"变化"的比例
//    FA  = no-change 试次中错误判断"变化"的比例
//
//  超时试次只从 CDT 的 Hit、False Alarm 与 K 计算中剔除；同时报告剔除率。
//  False Alarm = no-change 试次中误报“变化”的比例，不是所有错误的比例。
// ============================================================
const EXCLUDE_TIMEOUT_FROM_K = true;   // false = 恢复旧口径（超时按错误计入 K）

function isCountedTrial(d) {
    // 缺列的历史数据（老版本导出的行）按"计入"处理，保证兼容
    if (d.TrialStatus === 'interrupted') return false;
    if (EXCLUDE_TIMEOUT_FROM_K && (d.CountedInK === 0 || d.timeout === true)) return false;
    return true;
}

function buildKRow(ss, durationLabel, rows) {
    const validRows = rows.filter(isCountedTrial);

    const changeTrials = validRows.filter(d => Number(d.isChange) === 1);
    const noChangeTrials = validRows.filter(d => Number(d.isChange) === 0);

    const nHit = changeTrials.filter(d => d.accuracy === 1).length;
    const nFA = noChangeTrials.filter(d => d.response === 1).length;
    const hitRate = changeTrials.length > 0 ? nHit / changeTrials.length : null;
    const faRate = noChangeTrials.length > 0 ? nFA / noChangeTrials.length : null;
    // Pashler (1988) 全探测容量估计：K = N × (H − F) / (1 − F)
    // 当 F = 1（no-change 试次全部虚报）时 (1 − F) = 0，K 无定义 → 留空
    //   （导出为空单元格 / NA，绝不写 0，避免污染 GLM）
    const kPashler = hitRate !== null && faRate !== null && faRate < 1
        ? ss * (hitRate - faRate) / (1 - faRate) : '';

    const correctRTs = validRows.filter(d => d.accuracy === 1 && typeof d.rt === 'number').map(d => d.rt);
    const rtMean = correctRTs.length > 0
        ? correctRTs.reduce((s, v) => s + v, 0) / correctRTs.length
        : '';

    const nCorrect = validRows.filter(d => d.accuracy === 1).length;
    const accExclude = validRows.length > 0 ? nCorrect / validRows.length : null;
    const timeoutRows = rows.filter(d => d.TrialStatus === 'timeout' || d.timeout === true);
    const interruptedRows = rows.filter(d => d.TrialStatus === 'interrupted');

    return {
        SubjectID: p.subjectID,
        SessionID: SESSION_ID,
        ExperimentVersion: EXPERIMENT_VERSION,                 // 文本：保留前导 0
        // 与 exp1_clt 一致：ExperimentType 直接写实验名称（exp1_fcdt），便于跨范式统计
        ExperimentType: EXPERIMENT_NAME,
        Order: exportNum(p.subGroup),           // 组别 1 / 2（被试间变量，导出列名 Order）
        SetSize: ss,
        // 汇总行的 StudyDuration 记为 '汇总'（非数值），导出时会被自动留空，
        // 以保证 K Values 的 StudyDuration 列是纯数值自变量（见「导出列规范」）
        StudyDuration: durationLabel,
        Condition: String(durationLabel) === '汇总' ? ('SS' + ss + '-汇总') : conditionLabel(durationLabel, ss),
        TotalTrials: rows.length,
        ValidTrials: validRows.length,            // 剔除超时后真正参与统计的试次
        TimeoutTrials: timeoutRows.length,
        TimeoutExclusionRate: rows.length > 0 ? (timeoutRows.length / rows.length).toFixed(4) : '',
        CorrectTrials: nCorrect,                 // 与 exp1_clt 同名同义，便于跨范式合并
        Accuracy_Exclude: accExclude === null ? '' : accExclude.toFixed(4),  // 整体正确率（超时剔除口径）
        NChange: changeTrials.length,             // 有效 change 试次数（Hit 的分母）
        NNoChange: noChangeTrials.length,         // 有效 no-change 试次数（FA 的分母）
        HitCount: nHit,
        FalseAlarmCount: nFA,
        HitRate: hitRate === null ? '' : hitRate.toFixed(4),
        FalseAlarmRate: faRate === null ? '' : faRate.toFixed(4),
        // 主口径：Pashler (1988) 全探测公式 K = N × (H − F) / (1 − F)，超时剔除
        // 分母为 0 时留空（''），导出即空单元格
        K: typeof kPashler === 'number' ? kPashler.toFixed(4) : '',
        MeanRT: rtMean === '' ? '' : rtMean.toFixed(4),  // 只取有效且正确的试次
        InterruptedTrials: interruptedRows.length
    };
}

// ============================================================
//  按「呈现时长 → set size」分组重排试次
//  分组顺序：呈现时长升序 → set size 升序；组内保持原始实验顺序（不再排序）
//  行首附加 GroupIndex（分组序号，1 起）与 GroupLabel（如 50ms-SS3）两列
//  末尾兜底追加无法归类的行，确保不丢数据
// ============================================================
function groupTrialsByCondition(rows) {
    const durations = prefs.studyDurations.slice().sort((a, b) => a - b);
    const setSizes = prefs.setSizes.slice().sort((a, b) => a - b);

    const grouped = [];
    const placed = new Set();
    let groupIndex = 0;

    for (const duration of durations) {
        for (const ss of setSizes) {
            groupIndex++;
            const groupLabel = duration + 'ms-SS' + ss;
            for (const d of rows) {
                // 用 Number() 比较：字段恒为数字，但避免个别行被写成字符串时漏掉
                if (Number(d.studyDuration) === duration && Number(d.setSize) === ss) {
                    grouped.push(Object.assign({ GroupIndex: groupIndex, GroupLabel: groupLabel }, d));
                    placed.add(d);
                }
            }
        }
    }

    // 兜底：条件无法归类的行（正常不应发生）追加在末尾，避免静默丢数据
    for (const d of rows) {
        if (!placed.has(d)) {
            grouped.push(Object.assign({ GroupIndex: 0, GroupLabel: '未归类' }, d));
        }
    }
    return grouped;
}

// ============================================================
//  导出列规范（2026-10-22，为 R / SPSS 的 GLM / 混合模型而设）
//  与 exp1_clt 完全同一套约定，改列时两边必须同步：
//   ① 长格式（long format）：试次表一行一试次、条件表一行一条件。
//      R 的 lmer/aov、SPSS 的 MIXED 直接吃；不要再手工转宽表。
//   ② 自变量纯数值：SetSize / StudyDuration / IsChange / Accuracy 一律写数字；
//      文本只保留在 SubjectID / Condition / TrialStatus 这类标签列。
//   ③ 缺失留空而不是写 0：超时试次的 RT / Response 写成空单元格，
//      R 读入为 NA、SPSS 读入为缺失值，不会被当成 0 秒 / 「no-change」反应。
//   ④ 列名纯 ASCII、无空格与中文：避免 R 的 make.names() 自动改名。
// ============================================================

// 转成数值；非数值（空值 / '汇总' / 非数字字符串）一律返回 null → 导出为空单元格
function exportNum(v) {
    if (v === null || v === undefined || v === '') return null;
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
}

// 条件标签：50ms-SS3 这类人眼可读的分组名（SPSS 里可直接当因子用）
function conditionLabel(duration, setSize) {
    return duration + 'ms-SS' + setSize;
}

// 按固定列规格生成 sheet：列顺序完全由 columns 决定，与对象键顺序无关
function sheetFromColumns(rows, columns) {
    const headers = columns.map(col => col.header);
    const data = rows.map((row, i) => {
        const out = {};
        for (const col of columns) {
            const v = col.get(row, i);
            if (v === null || v === undefined || v === '') continue;  // 空单元格 → NA
            out[col.header] = col.text ? String(v) : v;
        }
        return out;
    });
    // 显式传 header：即使首行某列缺值，列也不会被挤到后面或消失
    return XLSX.utils.json_to_sheet(data, { header: headers });
}

// --- Sheet 1 / Sheet 4（Trial Data、Grouped Trials）共用 ---
const TRIAL_EXPORT_COLUMNS = [
    { header: 'SubjectID',          text: true, get: (d) => d.subjectID },
    { header: 'SessionID',          text: true, get: (d) => d.sessionID || SESSION_ID },
    { header: 'ExperimentVersion',  text: true, get: (d) => d.experimentVersion || EXPERIMENT_VERSION },
    { header: 'ExperimentType',    text: true, get: (d) => d.experimentType || EXPERIMENT_NAME },
    // Order：组别（1 / 2），CDT 两个版本的先后顺序，被试间变量。
    // 1 = 先做 traditional 版；2 = 先做 compare 版（含义见 GROUP_LABELS）
    { header: 'Order',                         get: (d) => exportNum(d.subGroup !== undefined ? d.subGroup : p.subGroup) },
    { header: 'Block',                         get: (d) => exportNum(d.block) },
    { header: 'TrialInBlock',                  get: (d) => exportNum(d.trial) },
    { header: 'TrialGlobal',                   get: (d) => exportNum(d.TrialGlobal) },
    { header: 'SetSize',                       get: (d) => exportNum(d.setSize) },
    { header: 'StudyDuration',                 get: (d) => exportNum(d.studyDuration) },
    { header: 'Condition',         text: true, get: (d) => conditionLabel(d.studyDuration, d.setSize) },
    { header: 'IsChange',                      get: (d) => exportNum(d.isChange) },
    { header: 'Accuracy',                      get: (d) => exportNum(d.accuracy) },
    { header: 'RT',                            get: (d) => (typeof d.rt === 'number' ? Number(d.rt.toFixed(4)) : null) },
    { header: 'Response',                      get: (d) => exportNum(d.response) },
    { header: 'ResponseLabel',     text: true, get: (d) => d.responseLabel },
    { header: 'CorrectResponse',               get: (d) => exportNum(d.correctResponse) },
    { header: 'CorrectResponseLabel', text: true, get: (d) => d.correctResponseLabel },
    { header: 'TrialStatus',        text: true, get: (d) => d.TrialStatus || (d.timeout ? 'timeout' : 'valid') },
    { header: 'CountedInK',                   get: (d) => exportNum(d.CountedInK) },
    { header: 'StudyDurationActual',           get: (d) => exportNum(d.studyDurationActual) },
    { header: 'SubName',           text: true, get: (d) => d.subName || p.subName },
    { header: 'SubGender',         text: true, get: (d) => d.subGender || p.subGender },
    { header: 'SubAge',                        get: (d) => exportNum(d.subAge !== undefined ? d.subAge : p.subAge) },
    { header: 'SubIdCard',         text: true, get: (d) => d.subIdCard || maskIdCard(p.subIdCard) },
    { header: 'SubPhone',          text: true, get: (d) => d.subPhone || p.subPhone },
    { header: 'RandomSeed',        text: true, get: (d) => d.rndSeed !== undefined ? d.rndSeed : p.rndSeed },
    { header: 'ResumedFromBlock',              get: (d) => exportNum(d.resumedFromBlock) },
    { header: 'ResumeCount',                   get: (d) => exportNum(d.resumeCount) },
    { header: 'ChangeItem',                    get: (d) => exportNum(d.changeItem) },
    { header: 'OrigColorIdx',                  get: (d) => exportNum(d.origColorIdx) },
    { header: 'ProbeColorIdx',                 get: (d) => exportNum(d.probeColorIdx) },
    { header: 'ChangeColorRGB',    text: true, get: (d) => d.changeColorRGB },
    { header: 'ItemLocs',          text: true, get: (d) => d.itemLocs },
    { header: 'ItemColors',        text: true, get: (d) => d.itemColors },
    // --- circle 版追加列（append-only，不改动上方既有列顺序）---
    { header: 'ClickSide',        text: true, get: (d) => d.clickSide },
    { header: 'ClickedItemIndex',            get: (d) => exportNum(d.clickedItemIndex) },
    { header: 'CursorStartX',                get: (d) => exportNum(d.cursorStartX) },
    { header: 'CursorStartY',                get: (d) => exportNum(d.cursorStartY) },
    { header: 'CursorEndX',                  get: (d) => exportNum(d.cursorEndX) },
    { header: 'CursorEndY',                  get: (d) => exportNum(d.cursorEndY) },
    { header: 'CursorTravelPx',              get: (d) => exportNum(d.cursorTravelPx) },
    { header: 'InterruptionReason', text: true, get: (d) => d.interruptionReason },
    { header: 'ResponseMapping',    text: true, get: (d) => d.responseMapping },
    { header: 'PlannedChangeSide',  text: true, get: (d) => d.plannedChangeSide },
    { header: 'ChangeSide',         text: true, get: (d) => d.changeSide },
    { header: 'CorrectClickSide',   text: true, get: (d) => d.correctClickSide },
    { header: 'Congruency',         text: true, get: (d) => d.congruency },
    { header: 'ChangeItemX',                   get: (d) => exportNum(d.changeItemX) },
    { header: 'ChangeItemY',                   get: (d) => exportNum(d.changeItemY) },
    { header: 'ClickedChangeTarget',           get: (d) => exportNum(d.clickedChangeTarget) },
    { header: 'MouseHitChangeTarget',          get: (d) => exportNum(d.mouseHitChangeTarget) },
    { header: 'ResponseColorIdx',              get: (d) => exportNum(d.responseColorIdx) },
    { header: 'CorrectColorIdx',               get: (d) => exportNum(d.correctColorIdx) },
    { header: 'ResponseRGB',        text: true, get: (d) => d.responseRGB },
    { header: 'CorrectRGB',         text: true, get: (d) => d.correctRGB }
];

// --- Sheet 2（K Values）/ Sheet 3（Summary SetSize）共用 ---
// 列名即 buildKRow 返回的字段名，此处只负责「固定顺序 + 统一类型」
const K_EXPORT_COLUMNS = [
    'SubjectID', 'SessionID', 'ExperimentVersion', 'ExperimentType', 'Order', 'SetSize', 'StudyDuration', 'Condition',
    'ResponseMapping', 'Congruency',
    'TotalTrials', 'ValidTrials', 'TimeoutTrials', 'TimeoutExclusionRate',
    'CorrectTrials', 'Accuracy_Exclude',
    'NChange', 'NNoChange', 'HitCount', 'FalseAlarmCount',
    'HitRate', 'FalseAlarmRate', 'K', 'MeanRT', 'InterruptedTrials'
];
const K_TEXT_COLUMNS = new Set(['SubjectID', 'SessionID', 'ExperimentVersion', 'ExperimentType', 'Condition', 'ResponseMapping', 'Congruency']);

function kSheetFromRows(rows) {
    const data = rows.map(r => {
        const out = {};
        for (const header of K_EXPORT_COLUMNS) {
            const v = r[header];
            if (v === null || v === undefined || v === '') continue;
            if (K_TEXT_COLUMNS.has(header)) { out[header] = String(v); continue; }
            const n = Number(v);
            // 非数值（如汇总行的 StudyDuration='汇总'）自动留空，
            // 保证 StudyDuration 在 K Values 里恒为数值自变量
            if (Number.isFinite(n)) out[header] = n;
        }
        return out;
    });
    return XLSX.utils.json_to_sheet(data, { header: K_EXPORT_COLUMNS });
}

function downloadXLSX() {
    if (stimData.length === 0) return;

    // 全局试次序号（1..80）：长格式里用来查顺序效应 / 疲劳效应，
    // 先按原始实验顺序写好，Grouped Trials 重排后仍指向同一试次
    stimData.forEach((d, i) => { if (d.TrialGlobal == null) d.TrialGlobal = i + 1; });

    // ============================================================
    //  Sheet 1: Trial Data
    //  长格式，一行一试次，完整正式会话共 80 行；列顺序与含义见上方「导出列规范」
    //  反应字段：Response / ResponseLabel 记录「no-change / change」，
    //            CorrectResponse / CorrectResponseLabel 记录「本试次的正确判断」，
    //            不再记录按了左键还是右键（具体物理按键在导出版本中已脱敏）。
    // ============================================================
    const trialSheet = sheetFromColumns(stimData, TRIAL_EXPORT_COLUMNS);

    // ============================================================
    //  Sheet 2: K Values（条件级，12 行 = 4 呈现时长 × 3 set size）
    //  exp1_fcdt 公式（全探测 / whole-display）:
    //    主口径  K       = N × (Hit − FA) / (1 − FA)   ← Pashler (1988)
    //  只使用剔除 timeout 后的 change / no-change 子集计算 Hit、False Alarm 与 K；
    //  TimeoutExclusionRate 报告每个条件被剔除的超时比例。
    //  StudyDuration 在本表恒为数值；跨时长的汇总行单独放 Sheet 3。
    // ============================================================
    const kData = [];
    const sortedDurations = prefs.studyDurations.slice().sort((a, b) => a - b);
    const sortedSetSizes = prefs.setSizes.slice().sort((a, b) => a - b);

    // 逐条件输出：每个呈现时长 × 每个 set size 各占一行，共 4 × 3 = 12 行。
    // 呈现时长为第一层、set size 为第二层，便于按实验自变量阅读和统计。
    for (const duration of sortedDurations) {
        for (const ss of sortedSetSizes) {
            const rows = stimData.filter(d =>
                Number(d.setSize) === ss && Number(d.studyDuration) === duration
            );
            kData.push(buildKRow(ss, duration, rows));
        }
    }
    const kSheet = kSheetFromRows(kData);

    // ============================================================
    //  Sheet 3: Summary SetSize（跨呈现时长汇总，并列出映射 × congruency 分层）
    //  先保留每个 set size 的全体汇总行；再按 set size × response mapping ×
    //  congruency 输出分层行。分层行以有效 change 试次计算正确率和正确反应时，
    //  K / Hit / False Alarm 等需要 change 与 no-change 两类试次的指标留空。
    //  单独成表以避免 StudyDuration 混合数值和文本，影响后续统计建模。
    // ============================================================
    const summaryData = [];
    for (const ss of sortedSetSizes) {
        const rows = stimData.filter(d => Number(d.setSize) === ss);
        summaryData.push({ ...buildKRow(ss, '汇总', rows), ResponseMapping: '汇总', Congruency: '汇总' });
        for (const mapping of ['change-left', 'change-right']) {
            for (const congruency of ['congruent', 'incongruent']) {
                const stratum = rows.filter(d => d.responseMapping === mapping &&
                    d.congruency === congruency && Number(d.isChange) === 1);
                const summary = buildKRow(ss, '汇总', stratum);
                summary.ResponseMapping = mapping;
                summary.Congruency = congruency;
                summary.NChange = summary.ValidTrials;
                summary.NNoChange = 0;
                summary.HitCount = stratum.filter(d => isCountedTrial(d) && d.accuracy === 1).length;
                summary.HitRate = summary.ValidTrials > 0
                    ? (summary.HitCount / summary.ValidTrials).toFixed(4) : '';
                summary.FalseAlarmCount = '';
                summary.FalseAlarmRate = '';
                summary.K = '';
                summaryData.push(summary);
            }
        }
    }
    const summarySheet = kSheetFromRows(summaryData);

    // ============================================================
    //  Sheet 4: Grouped Trials（对齐 exp1_clt）
    //  列与 Sheet1 完全相同（前面多 GroupIndex / GroupLabel 两列标识分组），
    //  但按「呈现时长 → set size」分组重排：同一条件的试次在表中连续排列，
    //  组内仍保持原始实验顺序，不做二次排序。
    // ============================================================
    const groupedColumns = [
        { header: 'GroupIndex', get: (d) => exportNum(d.GroupIndex) },
        { header: 'GroupLabel', text: true, get: (d) => d.GroupLabel }
    ].concat(TRIAL_EXPORT_COLUMNS);
    const groupedSheet = sheetFromColumns(groupTrialsByCondition(stimData), groupedColumns);

    // === 生成 Excel 文件 ===
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, trialSheet, 'Trial Data');
    XLSX.utils.book_append_sheet(wb, kSheet, 'K Values');
    XLSX.utils.book_append_sheet(wb, summarySheet, 'Summary SetSize');
    XLSX.utils.book_append_sheet(wb, groupedSheet, 'Grouped Trials');

    // 文件名规则与 exp1_clt 完全一致：实验名称_被试编号（如 exp1_fcdt_0701231234.xlsx）
    // SubjectID 为字符串（身份证后 6 位 + 手机后 4 位），保留前导 0
    const fileName = (p.debugMode ? 'DEBUG_' : '') + 'cdt_' + EXPERIMENT_NAME + '_' + p.subjectID + '.xlsx';
    console.log('[' + EXPERIMENT_NAME + '] 导出模式=' + (p.debugMode ? '调试' : '正式') +
        ' 被试编号=' + p.subjectID + ' 文件名=' + fileName);
    saveWorkbookFile(wb, fileName);
}

// ============================================================
//  写出 Excel 文件
//  与 exp1_clt 的 saveWorkbookFile 完全一致：
//   1) 用正确的 xlsx MIME + 明确的文件名触发下载；
//   2) 校验 zip 魔数 'PK'，确保写出的是合法 xlsx（防止空表 / 异常格式）；
//   3) 在结束界面保留一个手动下载链接，避免某些浏览器 / 内嵌预览不遵循
//      download 属性导致文件被存成随机名或没有扩展名。
// ============================================================
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
let lastExport = null;   // { url, fileName, size }

function saveWorkbookFile(wb, fileName) {
    // === exp0_CDT 合并钩子：本任务不单独下载 Excel，只暂存到会话 ===
    // 直接打开本目录页面时 isMerged() 为 false，下面这段不会执行，行为与源版本一致。
    if (window.CDTMerged && window.CDTMerged.isMerged()) {
        window.CDTMerged.saveWorkbook(wb, fileName);
        return;
    }
    if (typeof XLSX === 'undefined') {
        throw new Error('Excel 导出库 (xlsx) 未加载');
    }
    const bytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const u8 = (bytes instanceof Uint8Array) ? bytes : new Uint8Array(bytes);
    // 校验 zip 魔数 'PK'，确保写出的是合法 xlsx（而不是被当成其它格式）
    if (u8[0] !== 0x50 || u8[1] !== 0x4B) {
        throw new Error('生成的 Excel 内容异常');
    }

    const blob = new Blob([u8], { type: XLSX_MIME });
    const url = URL.createObjectURL(blob);
    lastExport = { url: url, fileName: fileName, size: u8.length };

    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.rel = 'noopener';
    a.style.display = 'none';
    showManualDownload(fileName, url);
    try {
        document.body.appendChild(a);
        a.click();
    } catch (error) {
        console.warn('Automatic Excel download failed; use the manual link.', error);
    } finally {
        a.remove();
    }

    console.log('[' + EXPERIMENT_NAME + '] 已生成 ' + fileName + '（' + u8.length + ' 字节，' +
        wb.SheetNames.length + ' 个 sheet）');
}

// 保存等待与结束阶段的手动下载用同一个已生成文件，不重新导出。
function showManualDownload(fileName, url) {
    for (const id of ['upload-manual-download', 'manual-download']) {
        const box = document.getElementById(id);
        const link = document.getElementById(id + '-link');
        if (!box || !link) continue;
        link.href = url;
        link.download = fileName;
        link.innerText = fileName;
        box.classList.remove('hidden');
    }
}

// ============================================================
//  Canvas 绘图工具
// ============================================================
function drawBackground() {
    ctx.fillStyle = 'rgb(128,128,128)';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
}

function drawFixation() {
    ctx.fillStyle = 'rgb(0,0,0)';
    ctx.beginPath();
    ctx.arc(canvas.width / 2, canvas.height / 2, prefs.fixationSize, 0, Math.PI * 2);
    ctx.fill();
}

function drawSquare(x, y, colorArr) {
    ctx.fillStyle = `rgb(${colorArr[0]},${colorArr[1]},${colorArr[2]})`;
    const half = prefs.stimSize / 2;
    ctx.fillRect(x - half, y - half, prefs.stimSize, prefs.stimSize);
}

// ============================================================
//  自绘虚拟光标（circle 版，2026-11-19）
//
//  目的：浏览器不允许网页把「系统光标」放到指定坐标，所以改为
//    1) 探测屏出现时把自绘光标重置到注视点 (canvas 中心)；
//    2) 隐藏真实光标（canvas 上 cursor:none），被试只看得到自绘光标；
//    3) 用 mousemove 的相对位移 movementX/movementY 驱动自绘光标；
//    4) 命中判定一律用自绘光标坐标，不再读 e.clientX/clientY。
//  配合「所有色块中心到注视点距离恒为 R」的圆形布局，
//  无论被试点哪个色块，需要移动的直线距离都相同（= R），
//  从而消除「移动鼠标距离不同」对反应的干扰。
//
//  Pointer Lock 在开始实验时启用，真实光标到达屏幕边缘不会让相对位移归零，
//  因此虚拟光标可以覆盖整个画布。
// ============================================================
function drawVirtualCursor() {
    if (!cursorActive) return;
    // 虚拟坐标不设边界；仅将可见标记限制在画布内缘，防止越界后被 Canvas 裁切。
    // 命中判定仍使用未裁切的 virtualCursor 坐标，反向移动回画布后会继续同步。
    const r = 9;
    const pad = r + 2;
    const x = Math.max(pad, Math.min(canvas.width - pad, virtualCursor.x));
    const y = Math.max(pad, Math.min(canvas.height - pad, virtualCursor.y));
    ctx.save();
    // 双色描边：白外圈 + 黑内圈，保证在灰底 (128) 与任意彩色色块上都可见
    ctx.beginPath();
    ctx.arc(x, y, r, 0, Math.PI * 2);
    ctx.lineWidth = 3.5;
    ctx.strokeStyle = 'rgb(255,255,255)';
    ctx.stroke();
    ctx.beginPath();
    ctx.arc(x, y, r, 0, Math.PI * 2);
    ctx.lineWidth = 1.5;
    ctx.strokeStyle = 'rgb(0,0,0)';
    ctx.stroke();
    // 不再绘制十字/短刻度，避免向上移动时出现类似“可关闭叉号”的视觉干扰。
    // 仅保留圆环，中心注视点保持清晰可见。
    ctx.restore();
}

// 重绘探测屏：每次 mousemove 都整屏重画，擦掉上一帧的自绘光标，避免拖影。
// 注视点仍然全程连续显示（每帧先 drawBackground 再 drawFixation）。
function redrawProbeScreen() {
    if (!probeSnapshot) return;
    drawBackground();
    drawFixation();
    for (let i = 0; i < probeSnapshot.locs.length; i++) {
        drawSquare(probeSnapshot.locs[i].x, probeSnapshot.locs[i].y,
                   colors_9[probeSnapshot.colorIdx[i]]);
    }
    drawVirtualCursor();
}

// 每个试次的探测屏开始时调用：自绘光标回到注视点，本试次轨迹归零。
function resetVirtualCursor() {
    virtualCursor.x = canvas.width / 2;
    virtualCursor.y = canvas.height / 2;
    cursorStartX = virtualCursor.x;
    cursorStartY = virtualCursor.y;
    cursorTravelPx = 0;
    lastClientX = null;
    lastClientY = null;
    cursorSkipNextMove = false;  // 每次探测屏重置起点，不丢弃被试的首次真实移动
    cursorActive = true;
    canvas.style.cursor = 'none';   // 隐藏真实光标
}

// 反应之后调用：关掉自绘光标，恢复真实光标（休息 / 结束页需要操作界面）。
function hideVirtualCursor() {
    cursorActive = false;
    probeSnapshot = null;
    canvas.style.cursor = 'default';
}

// 命中判定：返回 (x, y) 落在哪个色块上；未命中返回 -1。
// 与旧版唯一区别是坐标来源改为自绘虚拟光标，而非浏览器事件的 clientX/Y。
function hitTestSquare(x, y) {
    if (!probeSnapshot) return -1;
    const half = prefs.stimSize / 2;
    for (let i = 0; i < probeSnapshot.locs.length; i++) {
        const loc = probeSnapshot.locs[i];
        if (Math.abs(x - loc.x) <= half && Math.abs(y - loc.y) <= half) return i;
    }
    return -1;
}

window.addEventListener('mousemove', (e) => {
    if (!cursorActive) return;
    let dx = 0, dy = 0;
    if (pointerLocked && typeof e.movementX === 'number' && typeof e.movementY === 'number') {
        // 只有确认已锁定指针时才使用 movementX/Y；否则部分浏览器会返回不完整位移。
        dx = e.movementX; dy = e.movementY;
    } else if (lastClientX !== null && Number.isFinite(e.clientX) && Number.isFinite(e.clientY)) {
        // 未锁定时必须使用绝对 clientX/Y 增量，保证上下左右都能移动。
        dx = e.clientX - lastClientX; dy = e.clientY - lastClientY;
    }
    lastClientX = e.clientX;
    lastClientY = e.clientY;
    if (cursorSkipNextMove) { cursorSkipNextMove = false; return; }
    if (dx === 0 && dy === 0) return;

    // 若 canvas 被 CSS 缩放过，把屏幕位移换算回画布坐标
    const rect = canvas.getBoundingClientRect();
    const sx = rect.width ? canvas.width / rect.width : 1;
    const sy = rect.height ? canvas.height / rect.height : 1;
    const mx = dx * sx, my = dy * sy;

    // 探测阶段不对虚拟光标做画布边界 clamp；只有每次探测屏开始时
    // 才在 resetVirtualCursor() 中把它重置到注视点。这样光标可先移出
    // 画布再返回，不会在下方或边缘被人为卡住。
    virtualCursor.x += mx;
    virtualCursor.y += my;
    cursorTravelPx += Math.hypot(mx, my);
    redrawProbeScreen();
});

// 指针锁定状态：探测阶段使用锁定后的相对位移驱动虚拟光标。
function endInterruptedSession(reason) {
    const phase = experimentPhase;
    if (endingEarly || phase === 'setup' || phase === 'instructions' || phase === 'permission_pending' || phase === 'ending_wait' || phase === 'upload' || phase === 'finished') return;
    endingEarly = true;
    clearTimeout(responseTimeoutTimer);
    responseTimeoutTimer = null;
    clearInterval(breakTimer);
    breakTimer = null;
    hideVirtualCursor();
    if (phase === 'trial_running' || phase === 'trial_response') {
        // 正式试次保留序号；异常中断不视作超时或答错。
        stimData.push(prepareStorageRow({
            ...trialData,
            TrialStatus: 'interrupted', CountedInK: 0, interruptionReason: reason,
            timeout: false, rt: null, response: null, accuracy: null
        }));
    }
    void finishExperiment(false);
}

document.addEventListener('pointerlockchange', () => {
    const wasLocked = pointerLocked;
    pointerLocked = (document.pointerLockElement === canvas);
    lastClientX = null;
    lastClientY = null;
    if (wasLocked && !pointerLocked) endInterruptedSession('pointer_lock_lost');
});

const fullscreenDocument = window.CDTInstructionDisplay?.displayDocument() ?? document;
function onTaskFullscreenChange() {
    if (window.CDTInstructionDisplay && !window.CDTInstructionDisplay.isFullscreen()) endInterruptedSession('fullscreen_exited');
}
fullscreenDocument.addEventListener('fullscreenchange', onTaskFullscreenChange);
window.addEventListener('pagehide', () => fullscreenDocument.removeEventListener('fullscreenchange', onTaskFullscreenChange), { once: true });

// ============================================================
//  getStimLocs — 圆环随机位置（compare 版 CDT / CLT 统一布局）
//
//  参考 Luck & Vogel (1997) 与 2021 AP&P 圆形阵列：所有刺激中心落在
//  同一个以注视点为圆心的圆周上，位置等角间隔、逐试次随机旋转。
//
//  ① 圆环（"位置都必须在圆环上"）：
//     半径 R 对所有色块恒定，每个色块到注视点距离完全相同，
//     不会出现某个色块离注视点"过远"，也不会被挤到画布外"过近"。
//     名义半径按画布短边缩放（768px 参考系下 200px ≈ 1.95° 视角），
//     再内缩 半个色块 + 留白，保证 51px 色块完整可见。
//
//  ② 最小间距（"间距按文献设置 / 没有过近"）：
//     圆周等分为 RING_SLOTS 个候选槽位，相邻槽位中心距
//     = 2R·sin(π / RING_SLOTS)。把相邻色块最小中心距设为
//     MIN_CENTER_DIST = 色块边长 + RING_MIN_GAP，反推所需最小半径
//     R_min = MIN_CENTER_DIST / (2·sin(π / RING_SLOTS))，
//     取 R = max(R_名义, R_min)，从几何上保证任意相邻色块不重叠、不贴边。
//     ※ 需按具体文献调整间距时，只改 RING_SLOTS / RING_MIN_GAP 两个参数。
//
//  ③ 位置随机 + 分布均匀（"位置选择随机 / 没有过近或过远"）：
//     整圈随机旋转的上限为半槽距减去中线净空所需角度。
//     这样即使是最靠近中线的槽位，整个色块也留在同一判定半区；选 setSize 个位时，
//     用"环形相邻间隔的均衡度"给组合评分，只从最均匀的一批里选，
//     避免色块全挤在半圈（一侧留大片空白"过远"）或扎堆（"过近"）。
//
//  ④ 降低重复（"相同位置选择的试次较少"）：
//     记录上一次使用的槽位组合签名，随机抽样时尽量避开重复组合；
//     叠加连续随机旋转角，使连续试次几乎不会呈现完全相同的布局。
// ============================================================
const RING_SLOTS = 8;                    // 圆周等分候选位置数（文献常用 8）
const RING_SLOT_STEP = 360 / RING_SLOTS; // 槽位角间隔 = 45°
const RING_MIN_GAP = 12;                 // 相邻色块最小额外留白 px
const RING_EDGE_MARGIN = 8;              // 色块中心到画布边缘的最小留白 px
const RING_RADIUS_RATIO = 200 / 768;     // 名义半径 / 画布短边（≈1.95° 视角）
let lastRingSignature = null;            // 上一次使用的槽位组合，用于降低重复

function getStimLocs(nItems, cx, cy) {
    const S = prefs.stimSize;
    const shortSide = Math.min(canvas.width, canvas.height);
    const nominalR = Math.min(
        shortSide * RING_RADIUS_RATIO,
        shortSide / 2 - S / 2 - RING_EDGE_MARGIN
    );
    const minCenterDist = S + RING_MIN_GAP;
    const minR = minCenterDist / (2 * Math.sin(Math.PI / RING_SLOTS));
    const radius = Math.max(nominalR, minR);

    // 枚举从 RING_SLOTS 个槽位中选 nItems 个的所有组合。
    // 用标称角（不含旋转）判断左右半区；要求左右各至少一个色块，
    // 保证变化觉察 / 变化定位任务左右半区都有可点色块。
    const baseDeg = RING_SLOT_STEP / 2;   // 22.5°，避开水平/垂直坐标轴
    const combos = [];
    const collect = (start, picked) => {
        if (picked.length === nItems) {
            let left = 0;
            for (const i of picked) {
                const nominalA = (baseDeg + i * RING_SLOT_STEP) * Math.PI / 180;
                if (Math.cos(nominalA) < 0) left++;
            }
            if (left < 1 || nItems - left < 1) return;
            const gaps = [];
            for (let k = 0; k < nItems; k++) {
                const a = picked[k];
                const b = k + 1 < nItems ? picked[k + 1] : picked[0] + RING_SLOTS;
                gaps.push(b - a);
            }
            // 同一 set size 中间隔数和间隔总和固定；比较间隔平方和
            // 等价于比较到均值的平方离差，但整数评分不会拆散镜像并列项。
            const uneven = gaps.reduce((s, g) => s + g * g, 0);
            combos.push({ indices: picked.slice(), uneven, sig: picked.join(',') });
            return;
        }
        for (let i = start; i < RING_SLOTS; i++) {
            picked.push(i); collect(i + 1, picked); picked.pop();
        }
    };
    collect(0, []);

    // 只保留最均匀的一批组合，再随机挑选，且尽量避开上一次的组合。
    const bestUneven = Math.min(...combos.map(c => c.uneven));
    let pool = combos.filter(c => c.uneven === bestUneven);
    if (pool.length > 1 && lastRingSignature !== null) {
        const fresh = pool.filter(c => c.sig !== lastRingSignature);
        if (fresh.length) pool = fresh;
    }
    const chosen = pool[randInt(0, pool.length - 1)];
    lastRingSignature = chosen.sig;

    // 按半个色块宽度加 1px 净空限制整圈旋转；色块像素边缘不跨左右判定线。
    const halfSlotRadians = Math.PI / RING_SLOTS;
    const minAxisAngle = Math.asin(Math.min(1, (S / 2 + 1) / radius));
    const rotationLimit = Math.max(0, halfSlotRadians - minAxisAngle);
    const rotation = (random() * 2 - 1) * rotationLimit;

    const picked = chosen.indices.slice();
    shuffleArray(picked);
    return picked.map(idx => {
        const a = (baseDeg + idx * RING_SLOT_STEP) * Math.PI / 180 + rotation;
        return { x: cx + radius * Math.cos(a), y: cy + radius * Math.sin(a) };
    });
}

