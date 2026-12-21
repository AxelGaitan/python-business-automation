"""Local-only browser interface for the existing consolidation engine."""
import json
import secrets
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from studio_core import LIMIT, handle

ROOT = Path(__file__).resolve().parent
TOKEN = secrets.token_hex(24)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def send_bytes(self, status, body, mime):
        self.send_response(status)
        self.send_header('Content-Type', mime)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'DENY')
        self.end_headers(); self.wfile.write(body)

    def json(self, status, value):
        self.send_bytes(status, json.dumps(value, default=str).encode(), 'application/json')

    def local(self):
        return self.headers.get('Host') == f'127.0.0.1:{self.server.server_port}'

    def do_GET(self):
        if not self.local():
            return self.json(403, {'error':'Local host required.'})
        if self.path == '/':
            return self.send_bytes(200, (ROOT/'ui/index.html').read_text(encoding='utf-8').replace('__LOCAL_TOKEN__', TOKEN).encode(), 'text/html; charset=utf-8')
        self.json(404, {'error':'Not found.'})

    def do_POST(self):
        origin = self.headers.get('Origin')
        if not self.local() or origin != f'http://127.0.0.1:{self.server.server_port}' or self.headers.get('X-Local-Token') != TOKEN:
            return self.json(403, {'error':'Local session required.'})
        try:
            n = int(self.headers.get('Content-Length','0'))
            if not 0 < n <= LIMIT:
                return self.json(413, {'error':'Combined request exceeds 24 MB.'})
            action = self.path.removeprefix('/api/')
            if action not in ('demo','inspect','merge','edit'):
                return self.json(404, {'error':'Not found.'})
            self.json(200, handle(action, json.loads(self.rfile.read(n))))
        except Exception as exc:
            self.json(400, {'error': f'{type(exc).__name__}: {exc}'})


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--port', type=int, default=8765)
    args = parser.parse_args()
    server = ThreadingHTTPServer(('127.0.0.1', args.port), Handler)
    print(f'Workbook Studio: http://127.0.0.1:{server.server_port}', flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        server.server_close()
