"""Temporary diagnostic (not for main): press Cancel while KRONOS Offline's Python starts, many times, and log every
request the page and its worker make after Cancel. When a fresh start never says 'ready', print what never finished."""
import os, subprocess, sys, time, random, tempfile
from playwright.sync_api import sync_playwright

root, server, runs = sys.argv[1], sys.argv[2], int(sys.argv[3])
if server == "py11":   # the same server, but HTTP/1.1 with keep-alive: the browser reuses connections
    src = open(os.path.join(root, "server", "serve.py"), encoding="utf-8").read()
    marker = "class Handler(http.server.SimpleHTTPRequestHandler):\n"
    assert marker in src
    src = src.replace(marker, marker + "    protocol_version = 'HTTP/1.1'\n    timeout = 30\n")
    open(os.path.join(root, "server", "serve_keepalive.py"), "w", encoding="utf-8").write(src)
cmd = {"py": [sys.executable, os.path.join("server", "serve.py")],
       "py11": [sys.executable, os.path.join("server", "serve_keepalive.py")],
       "mjs": ["node", os.path.join("server", "serve.mjs")]}[server]
log = tempfile.TemporaryFile()
proc = subprocess.Popen(cmd, cwd=root, stdout=log, stderr=subprocess.STDOUT,
                        env=dict(os.environ, BROWSER="true", PYTHONUNBUFFERED="1"))
import socket
for _ in range(300):   # wait until the server answers (node can take a few seconds the first time)
    try:
        socket.create_connection(("127.0.0.1", 5181), timeout=1).close(); break
    except OSError:
        if proc.poll() is not None: break
        time.sleep(0.1)
else:
    raise SystemExit("the server did not start")
print("server:", cmd, flush=True)
delays = [0, 0.02, 0.05, 0.1, 0.15, 0.2, 0.3, 0.4, 0.6, 0.9, 1.3, 1.8]
stuck = 0
times = []
all_events = []
try:
    with sync_playwright() as p:
        kw = {"executable_path": os.environ["CHROME"]} if os.environ.get("CHROME") else {}
        b = p.chromium.launch(**kw)
        for i in range(runs):
            ctx = b.new_context(); page = ctx.new_page()
            events, pending, mark = [], {}, [None]
            def now(): return time.monotonic() - mark[0] if mark[0] else -1
            def on_req(r):
                pending[id(r)] = (r.url.split("5181/")[-1], now())
            def on_done(r, how):
                start = pending.pop(id(r), (r.url, -1))
                events.append(f"  {how:8s} {start[0]} start={start[1]:.2f} end={now():.2f}")
            page.on("request", on_req)
            page.on("requestfinished", lambda r: on_done(r, "finished"))
            page.on("requestfailed", lambda r: on_done(r, "FAILED:" + str(r.failure)))
            page.on("console", lambda m: events.append(f"  console {m.type}: {m.text}"))
            page.goto("http://localhost:5181/?today=2026-12-06")
            page.click("#load-example")
            page.wait_for_selector("#working", state="visible", timeout=30000)
            d = delays[i % len(delays)] + random.random() * 0.05
            time.sleep(d)
            before = page.text_content("#python")
            if not page.is_visible("#cancel"):
                print(f"{i:3d} delay={d:.2f} finished before Cancel", flush=True); ctx.close(); continue
            pending.clear(); events.clear(); mark[0] = time.monotonic()
            page.click("#cancel", timeout=5000)
            try:
                page.wait_for_function("document.getElementById('python').textContent.indexOf('ready') >= 0", timeout=90000)
                times.append(now())
                print(f"{i:3d} delay={d:.2f} before={before!r} ready_after={now():.1f}s requests={len(events)}", flush=True)
                if os.environ.get("SHOW"): print("\n".join(events), flush=True)
            except Exception:
                stuck += 1
                print(f"{i:3d} delay={d:.2f} before={before!r} STUCK after {now():.0f}s, python={page.text_content('#python')!r}", flush=True)
                print("  requests after Cancel that never finished:", flush=True)
                for url, t in pending.values():
                    print(f"    {url} (asked at {t:.2f}s)", flush=True)
                print("  what happened after Cancel:\n" + "\n".join(events), flush=True)
            all_events.extend(events)
            ctx.close()
        b.close()
finally:
    proc.terminate(); proc.wait()
    log.seek(0); out = log.read().decode("utf-8", "replace")
    if times:
        times.sort(); print(f"fresh starts: {len(times)}, median {times[len(times)//2]:.1f}s, slowest {times[-1]:.1f}s")
    print(f"STUCK {stuck} of {runs} ({server})"); print("ERR_NO_BUFFER_SPACE seen:", sum("NO_BUFFER" in e for e in all_events))
    print("--- server said (last 3000 chars):"); print(out[-3000:])
sys.exit(1 if stuck else 0)
