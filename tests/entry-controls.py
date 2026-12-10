#!/usr/bin/env python3
"""Local Chromium entry controls; JATOS runs against a synthetic API fixture."""
import functools
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parent.parent
class Handler(SimpleHTTPRequestHandler):
    def log_message(self, *args): pass
FIXTURE = "window.jatos={studyResultId:781,componentId:5,componentResultId:981,onLoad:cb=>setTimeout(cb,0),submitResultData:async()=>{},endStudyWithoutRedirect:async()=>{}};"
def check(browser, base, jatos):
    context = browser.new_context(viewport={'width':1280,'height':900})
    context.add_init_script("""{
        window.__fullscreenRequests=[];
        const native=Element.prototype.requestFullscreen;
        Element.prototype.requestFullscreen=function(...args) {
            window.__fullscreenRequests.push({active:navigator.userActivation.isActive});
            return native.apply(this,args);
        };
    }""")
    def route(r):
        if r.request.url.split('?')[0].endswith('/jatos.js'):
            r.fulfill(status=200,content_type='application/javascript',body=FIXTURE)
        elif r.request.url.startswith(base+'/'): r.continue_()
        else: r.abort()
    context.route('**/*', route)
    page = context.new_page()
    errors = []
    page.on('pageerror', lambda error: errors.append(str(error)))
    page.goto(base + ('/jatos.html' if jatos else '/index.html'))
    surface = page.frame_locator('iframe') if jatos else page
    surface.locator('#setup-start-hint').wait_for()
    assert page.evaluate('window.__fullscreenRequests') == [], 'entry must not request fullscreen'
    assert not surface.locator('#start-btn').is_visible()
    surface.locator('#setup-start-hint').click()
    assert surface.locator('#setup-phase').is_visible(), 'mouse click must not start the task'
    assert page.evaluate('document.fullscreenElement === null')
    # Secret debug entry: type 00000 before choosing group/type.
    surface.locator('#subjectID').fill('00000')
    page.keyboard.press('Space')
    surface.locator('#instructions-phase').wait_for()
    assert page.evaluate('window.__fullscreenRequests') == [], 'setup and instructions must not request fullscreen'
    prompt = '#merged-instructions-start' if ROOT.name == 'exp0_CDT' else '#task-start'
    surface.locator(prompt).click()
    assert surface.locator('#instructions-phase').is_visible()
    page.evaluate('''() => {
        const root=document.documentElement, native=root.requestFullscreen.bind(root);
        root.requestFullscreen=()=>{root.requestFullscreen=native;return Promise.reject(Error('injected denial'));};
    }''')
    page.keyboard.press('Space')
    error = '#instruction-fullscreen-status' if ROOT.name == 'exp0_CDT' else '#task-start-error'
    surface.locator(error).filter(has_text='未进入全屏').wait_for()
    assert surface.locator('#instructions-phase').is_visible()
    assert page.evaluate('document.fullscreenElement === null')
    page.keyboard.press('Space')
    surface.locator('#experiment-phase').wait_for()
    page.wait_for_function('document.fullscreenElement === document.documentElement')
    assert all(request['active'] for request in page.evaluate('window.__fullscreenRequests'))
    assert not errors, errors
    print(f'PASS {ROOT.name} {"JATOS fixture" if jatos else "HTTP"}: no early fullscreen; Space after instructions gates start and retries denial', flush=True)
    context.close()
if __name__ == '__main__':
    server = ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Handler,directory=ROOT))
    Thread(target=server.serve_forever,daemon=True).start()
    try:
        with sync_playwright() as p:
            browser=p.chromium.launch(executable_path=r'C:\Users\31796\AppData\Local\Google\Chrome\Application\chrome.exe')
            for jatos in (False,True): check(browser,f'http://127.0.0.1:{server.server_port}',jatos)
            browser.close()
    finally: server.shutdown()
