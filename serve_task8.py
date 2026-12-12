"""Synthetic-only browser test harness; independent of live development server."""
import serve
serve.PORT=8766
serve.ROOT=serve.ROOT.parent
serve.FILES={
    "/":("tests/harness.html","text/html; charset=utf-8"),
    "/harness.js":("tests/harness.js","text/javascript; charset=utf-8"),
    "/core.js":("app/core.js","text/javascript; charset=utf-8"),
    "/style.css":("app/style.css","text/css; charset=utf-8"),
}
serve.CSP=("default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'none'; "
           "base-uri 'none'; form-action 'none'; object-src 'none'; frame-ancestors 'none'")
with serve.Server(("127.0.0.1",serve.PORT),serve.Handler) as server:
    print("Synthetic test harness only: http://localhost:8766/ — no network access; Ctrl+C to stop.",flush=True)
    try: server.serve_forever()
    except KeyboardInterrupt: pass
