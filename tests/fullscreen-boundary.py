#!/usr/bin/env python3
"""Synthetic stage setup with real Chromium fullscreen denial, restore and exit events."""
import functools
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parent.parent
class Handler(SimpleHTTPRequestHandler):
    def log_message(self,*args): pass

def prepare(browser, base, group, debug):
    ctx=browser.new_context(viewport={'width':1280,'height':900})
    ctx.route('**/*',lambda r:r.continue_() if r.request.url.startswith(base+'/') else r.abort())
    page=ctx.new_page()
    page.goto(base+'/index.html')
    if debug:page.locator('#subjectID').fill('00000')
    page.select_option('#subGroup',group)
    if ROOT.name=='exp0_CDT':page.select_option('#responseMapping','L')
    page.locator('#subjectID').focus()
    page.keyboard.press('Space')
    page.wait_for_selector('#instructions-phase')
    assert page.evaluate('document.fullscreenElement === null')
    page.clock.install()
    page.evaluate('wait=async()=>{}')
    page.keyboard.press('Space')
    page.wait_for_function("['practice_response','trial_response'].includes(experimentPhase)")
    assert page.evaluate('document.fullscreenElement === document.documentElement')
    return ctx,page

def exit_trial(page):
    page.evaluate('document.exitFullscreen()')
    page.wait_for_function('!document.fullscreenElement')
    page.wait_for_function("experimentPhase !== 'trial_response' && experimentPhase !== 'trial_running'", timeout=3000)
    page.clock.run_for(200)
    count=page.evaluate('stimData.length')
    page.clock.run_for(1000)
    assert page.evaluate('stimData.length')==count
    assert page.evaluate("stimData.some(row=>row.TrialStatus==='interrupted')")

def check(browser,base):
    ctx,page=prepare(browser,base,'T',False)
    # Exercise the practice-to-formal boundary without spending the practice responses again.
    page.evaluate("""() => {
        if(typeof responseTimeoutTimer!=='undefined') clearTimeout(responseTimeoutTimer);
        if(typeof responseTimer!=='undefined') clearTimeout(responseTimer);
        endPractice();
        const root=document.documentElement,native=root.requestFullscreen.bind(root);
        root.requestFullscreen=()=>{root.requestFullscreen=native;return Promise.reject(Error('injected denial'));};
    }""")
    page.evaluate('document.exitFullscreen()')
    page.wait_for_function('!document.fullscreenElement')
    page.keyboard.press('Space')
    assert page.evaluate("experimentPhase==='practice_end' && stimData.length===0 && !document.fullscreenElement")
    page.keyboard.press('Space')
    page.wait_for_function('Boolean(document.fullscreenElement)')
    assert page.evaluate("experimentPhase==='practice_end' && stimData.length===0")
    page.keyboard.press('Space')
    page.wait_for_function("experimentPhase==='trial_response'")
    exit_trial(page)
    print(f'PASS {ROOT.name} traditional: denied fullscreen blocks formal start; restore and trial exit are guarded',flush=True)
    ctx.close()
    ctx,page=prepare(browser,base,'C',True)
    exit_trial(page)
    print(f'PASS {ROOT.name} compare: exiting fullscreen stops formal trials',flush=True)
    ctx.close()

if __name__=='__main__':
    server=ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Handler,directory=ROOT))
    Thread(target=server.serve_forever,daemon=True).start()
    try:
        with sync_playwright() as p:
            browser=p.chromium.launch()
            check(browser,f'http://127.0.0.1:{server.server_port}')
            browser.close()
    finally:server.shutdown()
