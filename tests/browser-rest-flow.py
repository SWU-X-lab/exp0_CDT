#!/usr/bin/env python3
"""Synthetic Chromium check of the first-task feedback/rest transition in both orders."""
import functools
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread
from urllib.parse import urlsplit
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent

class Handler(SimpleHTTPRequestHandler):
    def log_message(self, *args):
        pass

def run(browser, base, group, debug):
    context = browser.new_context(viewport={'width':1280,'height':900}, accept_downloads=True)
    context.route('**/*', lambda r: r.continue_() if urlsplit(r.request.url).netloc == urlsplit(base).netloc else r.abort())
    page = context.new_page()
    errors, downloads = [], []
    page.on('pageerror', lambda error: errors.append(str(error)))
    page.on('download', lambda download: downloads.append(download))
    page.goto(base + '/index.html')
    page.evaluate('localStorage.clear()')
    if debug:
        page.locator('#subjectID').fill('00000')
    else:
        page.select_option('#subGroup', group)
        page.select_option('#responseMapping', 'L')
        assert page.input_value('#subjectID').startswith(group)
        assert page.evaluate("document.getElementById('subjectID').readOnly")
    page.keyboard.press('Space')
    page.wait_for_function("window.CDTInstructionDisplay && typeof experimentPhase !== 'undefined' && experimentPhase === 'instructions'")
    session = page.evaluate('window.CDTMerged.readSession()')
    order = session['order']
    first, second = order[0], order[1]
    print(f'group={group} debug={debug} first={first} url={page.url}')
    assert f'/{first}/' in page.url
    page.clock.install()
    page.evaluate('wait = async () => {}')
    page.keyboard.press('Space')
    if not debug:
        for _ in range(8):
            page.wait_for_function("experimentPhase === 'practice_response'")
            page.evaluate('recordPracticeResponse(practiceTrialData.isChange)')
            page.clock.run_for(60)
        page.wait_for_function("experimentPhase === 'practice_end'")
        page.keyboard.press('Space')
    size = 8 if debug else 20
    for block in range(3):
        for _ in range(size):
            page.wait_for_function("experimentPhase === 'trial_response'")
            if first == 'compare':
                page.evaluate('''() => {
                    const index = activeLocs.findIndex(loc =>
                        (loc.x < canvas.width / 2 ? 'left' : 'right') === trialData.correctClickSide);
                    Object.assign(virtualCursor, activeLocs[index]);
                    canvas.dispatchEvent(new MouseEvent('mousedown', {bubbles:true,button:0}));
                }''')
            else:
                page.keyboard.press('/' if page.evaluate('trialData.isChange') else 'z')
            page.clock.run_for(60)
        if block < 2:
            page.wait_for_function("experimentPhase === 'break_countdown'")
            if not debug:
                page.clock.run_for(15050)
            page.keyboard.press('Space')
    # No Space is pressed after the final response: completion enters the combined screen.
    page.wait_for_timeout(1000)
    session = page.evaluate('window.CDTMerged.readSession()')
    print('DEBUG sessionAfterTrials order=', session.get('order') if session else None)
    print('DEBUG sessionAfterTrials tasks=', session.get('tasks') if session else None)
    print('DEBUG CDT_MERGED=', page.evaluate('!!(window.CDTMerged && window.CDTMerged.isMerged())'))
    print('DEBUG currentWorkbook=', page.evaluate('window.CDTMerged.currentWorkbook'))
    print(f'after last trial url={page.url}')
    page.wait_for_url('**/between-rest.html?*')
    page.wait_for_function("(() => { const a = document.getElementById('rest-acc'); const b = document.getElementById('rest-task-acc'); return a && b && a.textContent.trim() && b.textContent.trim(); })()")
    assert page.inner_text('#rest-acc') == '最后一个区块正确率：100%'
    assert page.inner_text('#rest-task-acc') == '本任务总正确率：100%'
    session = page.evaluate('window.CDTMerged.readSession()')
    assert session['tasks'][first]['done']
    assert session['tasks'][first]['trialCount'] == size * 3
    assert session['tasks'][first]['workbookB64'].startswith('UE')
    assert not downloads
    before = page.url
    page.keyboard.press('Space')
    assert page.url == before
    page.evaluate('CDTMergedRest.reset()')
    page.evaluate('CDTMergedRest.fastForward(29)')
    page.keyboard.press('Space')
    assert page.url == before, 'early Space must not skip the final countdown second'
    page.evaluate('CDTMergedRest.fastForward(1)')
    page.wait_for_selector('#rest-wait')
    assert page.url == before, 'countdown completion must not navigate automatically'
    assert page.inner_text('#rest-hint') == '按 SPACE 键结束休息，进入下一任务'
    page.evaluate("document.dispatchEvent(new KeyboardEvent('keydown',{code:'Space',key:' ',repeat:true,bubbles:true}))")
    assert page.url == before, 'holding Space must not trigger navigation'
    page.keyboard.press('Space')
    page.wait_for_url(f'**/{second}/index.html?*')
    page.wait_for_selector('#instructions-phase')
    assert page.locator('#instruction-content svg').is_visible()
    assert not errors, errors
    print(f'PASS CDT {group}, {"debug" if debug else "formal"}: {size*3} trials staged; combined accuracy/rest; 30 seconds then fresh Space', flush=True)
    context.close()

if __name__ == '__main__':
    server = ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Handler,directory=ROOT))
    Thread(target=server.serve_forever,daemon=True).start()
    base = f'http://127.0.0.1:{server.server_port}'
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(executable_path=r'C:\Users\31796\AppData\Local\Google\Chrome\Application\chrome.exe')
            for group in ('T','C'):
                for debug in (False,True):
                    run(browser,base,group,debug)
            browser.close()
    finally:
        server.shutdown()
