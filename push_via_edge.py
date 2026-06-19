import subprocess, time, json, base64 as b64mod, os, tempfile
from playwright.sync_api import sync_playwright

GH_TOKEN = os.environ.get("GH_TOKEN", "")
OWNER = "zhanghx916"
REPO = "Commodity_MID_HTSAudit"
WORK_DIR = "X:/Commodity_MID_"
CDP_PORT = 9225

# Start Edge headless with CDP
edge = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
profile = tempfile.mkdtemp(prefix="edge_push_")
proc = subprocess.Popen([
    edge, "--headless=old", "--disable-gpu", "--no-sandbox",
    "--disable-software-rasterizer",
    f"--remote-debugging-port={CDP_PORT}",
    f"--user-data-dir={profile}",
    "about:blank"
], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(4)

if proc.poll() is not None:
    print("ERROR: Edge failed to start!")
    exit(1)
print(f"Edge started (pid={proc.pid})")

SKIP_DIRS = {".git", "__pycache__", ".claude", ".codex"}
SKIP_FILES = {".hts_cache.json", "skill_fixed.md", "fix_skill.py",
              "Commodity_MID_202605161845_6240_GMT+08_00.xlsx",
              "push_via_edge.py"}
SKIP_EXTS = {".pyc", ".pyo"}

ft_push = []
for r, d, fs in os.walk(WORK_DIR):
    d[:] = [x for x in d if not x.startswith(".") and x not in SKIP_DIRS]
    for f in fs:
        if f in SKIP_FILES: continue
        if os.path.splitext(f)[1] in SKIP_EXTS: continue
        if "_audited" in f: continue
        fp = os.path.join(r, f)
        rl = os.path.relpath(fp, WORK_DIR).replace("\\", "/")
        ft_push.append((rl, fp))
print(f"Files to push: {len(ft_push)}")

any_error = False
with sync_playwright() as p:
    b = p.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}")
    pg = b.contexts[0].pages[0]

    def gha(method, endpoint, data=None):
        opts = {"method": method, "headers": {
            "Authorization": "Bearer " + GH_TOKEN,
            "Accept": "application/vnd.github.v3+json",
            "Content-Type": "application/json",
            "User-Agent": "Commodity-MID-Push"
        }}
        if data:
            opts["body"] = json.dumps(data)
        js = r"""
        async ([ep, opts]) => {
            try {
                const r = await fetch("https://api.github.com" + ep, opts);
                const bd = await r.text();
                let p = null;
                try { p = JSON.parse(bd); } catch(e) {}
                return {status: r.status, body: p || bd};
            } catch(e) {
                return {status: 0, body: e.toString()};
            }
        }
        """
        return pg.evaluate(js, [endpoint, opts])

    r = gha("GET", "/user")
    print(f"Auth: {r['status']}")
    if r["status"] != 200:
        print(f"FAILED: {json.dumps(r)[:200]}")
        any_error = True
    else:
        print("User:", r["body"].get("login", "?"))
        items = []
        for i, (rp, fp) in enumerate(ft_push):
            with open(fp, "rb") as fh:
                b64 = b64mod.b64encode(fh.read()).decode("ascii")
            res = gha("POST", f"/repos/{OWNER}/{REPO}/git/blobs",
                       {"content": b64, "encoding": "base64"})
            if res["status"] not in (200, 201):
                print(f"ERROR {rp}: {json.dumps(res)[:100]}")
                any_error = True
                continue
            items.append({"path": rp, "mode": "100644", "type": "blob",
                           "sha": res["body"]["sha"]})
            if (i+1) % 20 == 0:
                print(f"  Blob {i+1}/{len(ft_push)}")
        print(f"Blobs: {len(items)} created")

        print("Creating tree...")
        tr = gha("POST", f"/repos/{OWNER}/{REPO}/git/trees", {"tree": items})
        ts = tr["body"].get("sha", "")
        print(f"Tree SHA: {ts}")

        print("Creating commit...")
        cr = gha("POST", f"/repos/{OWNER}/{REPO}/git/commits",
                 {"message": "Initial commit: batch HTSUS compliance audit tool", "tree": ts})
        cs = cr["body"].get("sha", "")
        print(f"Commit SHA: {cs}")

        print("Creating main branch...")
        rr = gha("POST", f"/repos/{OWNER}/{REPO}/git/refs",
                 {"ref": "refs/heads/main", "sha": cs})
        if rr["status"] in (200, 201):
            print("SUCCESS: main branch created!")
        elif rr["status"] == 422:
            print("Branch exists, force updating...")
            rr = gha("PATCH", f"/repos/{OWNER}/{REPO}/git/refs/heads/main",
                     {"sha": cs, "force": True})
            if rr["status"] in (200, 201):
                print("SUCCESS: branch updated!")
            else:
                print(f"Branch update failed: {json.dumps(rr)[:200]}")
                any_error = True
        else:
            print(f"Branch result: {json.dumps(rr)[:200]}")
            any_error = True
    b.close()

proc.kill()
proc.wait(timeout=5)
try:
    import shutil
    shutil.rmtree(profile, ignore_errors=True)
except: pass
print("Done!" if not any_error else "Done with errors!")
