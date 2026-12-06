# KRONOS offline: the same tiny server, for computers with Python instead of Node.js.
import functools, http.server, os, socketserver, sys, threading, webbrowser

PORT = 5181
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'app')

class Handler(http.server.SimpleHTTPRequestHandler):
    # Keep a connection open for the next request, as Node.js and Windows' own server do. With HTTP/1.0 every one of
    # the page's 60 or so files takes a new connection, and on Windows a burst of them now and then fails
    # (net::ERR_NO_BUFFER_SPACE): Python then can't start in the page until it is reloaded (D148).
    protocol_version = 'HTTP/1.1'
    disable_nagle_algorithm = True   # send each piece at once: otherwise a small answer on an open connection waits 40 ms
    timeout = 60                     # a connection that asks for nothing for a minute is closed, and its thread ends
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      '.js': 'text/javascript', '.mjs': 'text/javascript', '.wasm': 'application/wasm',
                      '.woff2': 'font/woff2', '.woff': 'font/woff', '.svg': 'image/svg+xml'}
    def log_message(self, *args):
        pass
    def end_headers(self):
        self.send_header('Cache-Control', 'no-cache')
        super().end_headers()

# One thread for each connection (they end with the program). A browser keeps spare connections
# open without asking for anything, and a server that reads one connection at a time waits on
# such a connection for ever, so the page stops loading.
socketserver.ThreadingTCPServer.daemon_threads = True
# Mac and Linux keep a just-closed port reserved for a while, so allow re-using it. Not on Windows,
# where that would let two copies share the port without noticing.
socketserver.TCPServer.allow_reuse_address = os.name != 'nt'
try:
    server = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
except OSError:
    print(f'\nPort {PORT} is busy. KRONOS may already be running: open http://localhost:{PORT}/ in your browser.\n')
    sys.exit(1)
url = f'http://localhost:{PORT}/'
print(f'\nKRONOS Offline, version dev\nKRONOS is running at {url}\nKeep this window open while you use it. Close it (or press Ctrl+C) to stop.\n')
threading.Timer(0.5, lambda: webbrowser.open(url)).start()
try:
    server.serve_forever()
except KeyboardInterrupt:
    pass
