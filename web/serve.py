# Usage: python3 serve.py <seconds>   Serves this folder on 127.0.0.1:8779 and prints the results the page posts.
import http.server, os, sys, threading
os.chdir(os.path.dirname(os.path.abspath(__file__)))
class H(http.server.SimpleHTTPRequestHandler):
    def do_POST(self):
        print("RESULT", self.rfile.read(int(self.headers["Content-Length"])).decode(), flush=True); self.send_response(204); self.end_headers(); threading.Timer(3, os._exit, [0]).start()
    def log_message(self, *a): pass
s = http.server.ThreadingHTTPServer(("127.0.0.1", 8779), H); threading.Timer(float(sys.argv[1]), os._exit, [0]).start(); s.serve_forever()
