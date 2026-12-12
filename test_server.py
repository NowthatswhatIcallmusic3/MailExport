import http.client
import subprocess
import sys
import time

p = subprocess.Popen([sys.executable, "serve.py"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
def req(path, host="localhost:8765", method="GET"):
    c = http.client.HTTPConnection("127.0.0.1", 8765, timeout=3)
    try:
        c.request(method, path, headers={"Host": host})
        r = c.getresponse()
        return r.status, dict(r.getheaders()), r.read()
    finally:
        c.close()
try:
    for i in range(30):
        try:
            status, headers, body = req("/")
            break
        except OSError:
            time.sleep(.1)
    else:
        raise RuntimeError("Server did not start")
    assert status == 200 and b"MailExport" in body
    assert headers["Cache-Control"] == "no-store" and headers["Referrer-Policy"] == "no-referrer"
    assert "frame-ancestors 'none'" in headers["Content-Security-Policy"]
    for f in ("/app.js", "/auth.js", "/core.js", "/demo.js", "/style.css"):
        assert req(f)[0] == 200, f
    assert req("/?code=SYNTHETIC_CODE_TEST&state=SYNTHETIC_STATE_TEST")[0] == 200
    assert req("/?code=SYNTHETIC_CODE_TEST")[2].find(b"SYNTHETIC_CODE_TEST") == -1
    assert req("/", "attacker.example")[0] == 403
    assert req("/../serve.py")[0] == 404
    assert req("/app.js?code=SYNTHETIC_CODE_TEST")[0] == 400
    assert req("/", method="POST")[0] == 405
    assert req("/", method="HEAD")[2] == b""
finally:
    p.terminate()
    out, err = p.communicate(timeout=5)
    assert "SYNTHETIC_CODE_TEST" not in out+err and "SYNTHETIC_STATE_TEST" not in out+err
    assert not err, err
print("PASS: localhost routing, security headers, asset allowlist, synthetic callback, no query logging, host rejection, traversal rejection, method rejection, HEAD.")
