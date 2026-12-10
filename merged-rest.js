/*
 * exp0_CDT · 两个任务之间的 30 秒强制休息
 * ------------------------------------------------------------------
 * 第一个任务完成后由 merged-session.js 的 finishTask() 跳到本页。
 * 界面直接使用 between-rest.html 里与 block 间休息完全相同的 DOM/class，
 * 因此倒计时字体、休息指导语字号、颜色都由 style.css 的
 * #break-phase.match-break 规则决定，与 block 间休息逐项一致。
 *
 * 流程：30 秒强制倒计时（SPACE 无效）→ 显示等待提示 → SPACE 进入第二个任务。
 * 正式与调试会话都完成 30 秒倒计时，再由一次新的 SPACE 按键进入下一任务。
 */
(function (global) {
    'use strict';

    const M = global.CDTMerged;
    const REST_SECONDS = (M && M.REST_SECONDS) || 30;

    function byId(id) { return global.document.getElementById(id); }

    function showFatal(message) {
        if (typeof document === 'undefined' || !document.body) return;
        const box = document.createElement('div');
        box.setAttribute('style', 'position:fixed;inset:0;z-index:99999;background:#fff;color:#b00;' +
            'display:flex;align-items:center;justify-content:center;font-size:20px;text-align:center;padding:24px;');
        box.textContent = message;
        document.body.appendChild(box);
    }

    let currentRest = null;

    function reset() {
        if (!currentRest) return;
        currentRest.clearTimer();
        currentRest.timeLeft = REST_SECONDS;
        currentRest.countdownDone = false;
        const cdEl = byId("rest-countdown");
        const waitEl = byId("rest-wait");
        if (cdEl) { cdEl.textContent = String(REST_SECONDS); cdEl.classList.remove("hidden"); }
        if (waitEl) waitEl.classList.add("hidden");
    }

    function fastForward(seconds) {
        if (!currentRest) return;
        for (let i = 0; i < seconds && currentRest.timeLeft > 0; i++) {
            currentRest.timeLeft -= 1;
            if (currentRest.timeLeft <= 0) {
                currentRest.endCountdown();
                break;
            }
        }
        if (!currentRest.countdownDone) {
            const cdEl = byId('rest-countdown');
            if (cdEl) cdEl.textContent = String(currentRest.timeLeft);
        }
    }

    function run() {
        const s = M && M.readSession ? M.readSession() : null;
        if (!s) {
            showFatal('会话不存在，请从 exp0_CDT 首页重新开始。');
            return;
        }
        const params = new URLSearchParams(M.routeUrl()?.search || '');
        if (params.get('sid') && params.get('sid') !== s.sessionId) {
            showFatal('会话标识不匹配，请从 exp0_CDT 首页重新开始。');
            return;
        }
        if (!s.tasks[s.order[0]].done) {
            showFatal('第一个任务尚未完成，请联系主试。');
            return;
        }
        const nextTask = s.order[1];
        if (!nextTask) { M.navigate(M.buildDoneUrl(s.sessionId)); return; }
        const nextUrl = M.buildTaskUrl(nextTask, 2, s.sessionId);

        const cdEl = byId('rest-countdown');
        const waitEl = byId('rest-wait');
        const accEl = byId('rest-acc');
        const taskAccEl = byId('rest-task-acc');
        const feedback = s.tasks[s.order[0]].feedback;
        const displayAccuracy = (value, label) => Number.isFinite(value) ? label + '：' + value + '%' : label + '：暂无可统计试次';
        const nudgeEl = byId('rest-nudge');
        const hintEl = byId('rest-hint');
        if (accEl) accEl.textContent = displayAccuracy(feedback?.blockAccuracy, '最后一个区块正确率');
        if (taskAccEl) taskAccEl.textContent = displayAccuracy(feedback?.taskAccuracy, '本任务总正确率');
        if (nudgeEl) nudgeEl.textContent = '请休息 ' + REST_SECONDS + ' 秒';
        if (hintEl) hintEl.textContent = '按 SPACE 键结束休息，进入下一任务';

        let timeLeft = REST_SECONDS;
        let countdownDone = false;
        let navigated = false;
        let timer = null;

        if (cdEl) { cdEl.textContent = String(timeLeft); cdEl.classList.remove('hidden'); }
        if (waitEl) waitEl.classList.add('hidden');

        function endCountdown() {
            if (countdownDone) return;
            countdownDone = true;
            if (timer) { clearInterval(timer); timer = null; }
            if (cdEl) cdEl.classList.add('hidden');
            if (waitEl) waitEl.classList.remove('hidden');
        }

        function goNext() {
            if (navigated) return;
            if (M.wantsJatos && M.wantsJatos()) {
                try {
                    s.interTaskRestCompleted = true;
                    M.writeSession(s);
                } catch (_) {
                    showFatal('无法记录休息完成，请联系主试。');
                    return;
                }
            }
            navigated = true;
            M.navigate(nextUrl);
        }

        // 倒计时期间 SPACE 无效；结束后必须重新按 SPACE，不自动跳转。
        function onKeyDown(e) {
            const isSpace = e.code === 'Space' || e.key === ' ' || e.keyCode === 32;
            if (!isSpace || e.repeat) return;
            if (e.preventDefault) e.preventDefault();
            if (countdownDone) goNext();
        }
        global.document.addEventListener('keydown', onKeyDown);

        timer = global.setInterval(function () {
            timeLeft -= 1;
            if (timeLeft <= 0) {
                endCountdown();
            } else if (cdEl) {
                cdEl.textContent = String(timeLeft);
            }
        }, 1000);

        currentRest = { get timeLeft() { return timeLeft; },
                        set timeLeft(v) { timeLeft = v; },
                        get countdownDone() { return countdownDone; },
                        set countdownDone(v) { countdownDone = v; },
                        endCountdown: endCountdown,
                        clearTimer: () => { if (timer) { clearInterval(timer); timer = null; } } };

        // 供测试或异常恢复使用：不对外暴露自动跳转，避免破坏强制休息。
        return { get timeLeft() { return timeLeft; },
                 get countdownDone() { return countdownDone; },
                 endCountdown: endCountdown };
    }

    global.CDTMergedRest = { run: run, REST_SECONDS: REST_SECONDS, get currentRest() { return currentRest; }, reset: reset, fastForward: fastForward };
    if (typeof module !== 'undefined' && module.exports) module.exports = global.CDTMergedRest;

    if (typeof document !== 'undefined') {
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', run);
        } else {
            run();
        }
    }
})(typeof window !== 'undefined' ? window : globalThis);
