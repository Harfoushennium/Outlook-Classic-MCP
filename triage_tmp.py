import json, subprocess, sys, threading

PY = r"D:/NMDC/OneDrive - NMDC Group/Desktop/NPCC/AI PROJECTS/0 HERMES/outlook-classic-mcp/.venv/Scripts/python.exe"

def call(name, args):
    reqs = [
        {"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"t","version":"1"}}},
        {"jsonrpc":"2.0","method":"notifications/initialized"},
        {"jsonrpc":"2.0","id":2,"method":"tools/call","params":{"name":name,"arguments":args}},
    ]
    payload = "".join(json.dumps(r)+"\n" for r in reqs)
    p = subprocess.Popen([PY,"-X","utf8","-m","outlook_mcp"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    out_lines = []
    def reader():
        for raw in p.stdout:
            out_lines.append(raw.decode(errors="replace"))
    t = threading.Thread(target=reader); t.start()
    p.stdin.write(payload.encode()); p.stdin.flush()
    import time
    time.sleep(20)  # allow tool call (cold COM start) to finish
    try: p.kill()
    except Exception: pass
    t.join(timeout=5)
    matches = [l for l in out_lines if l.startswith('{"jsonrpc":"2.0","id":2')]
    if not matches:
        print("ERR", "".join(out_lines)[-800:]); sys.exit(1)
    return json.loads(matches[-1])["result"]["content"][0]["text"]

print(call("outlook_list_mails", {"folder":"inbox","limit":25}))
