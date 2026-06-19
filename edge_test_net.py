import subprocess, time, json, tempfile
from playwright.sync_api import sync_playwright

CDP_PORT = 9226
edge = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
profile = tempfile.mkdtemp(prefix="edge_test_")

proc = subprocess.Popen([
    edge, "--headless=old", "--disable-gpu", "--no-sandbox",
    f"--remote-debugging-port={CDP_PORT}",
    f"--user-data-dir={profile}",
    "about:blank"
], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(4)

with sync_playwright() as p:
    b = p.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}")
    pg = b.contexts[0].pages[0]

    # Test navigation to a known site
    try:
        r = pg.goto("https://httpbin.org/get", timeout=15000)
        print("httpbin.org:", r.status if r else "nil")
    except Exception as e:
        print("httpbin.org: ERROR", str(e)[:100])

    try:
        r = pg.goto("https://github.com", timeout=15000)
        print("github.com:", r.status if r else "nil")
    except Exception as e:
        print("github.com: ERROR", str(e)[:100])

    try:
        r = pg.goto("https://www.baidu.com", timeout=15000)
        print("baidu.com:", r.status if r else "nil")
    except Exception as e:
        print("baidu.com: ERROR", str(e)[:100])

    b.close()

proc.kill()
import shutil
shutil.rmtree(profile, ignore_errors=True)
