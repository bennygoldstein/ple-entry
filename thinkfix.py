# Copyright 2026 Benny Labs
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.
"""A local pass-through for Gemini API calls that swaps a thinking budget for a level.

agy runs a model outside its own catalog as a custom model and sends it a
`thinkingBudget`. Gemini 4 models refuse a budget (HTTP 400) and take a
`thinkingLevel` instead. This forwarder sits between agy and the gateway in
`GOOGLE_GEMINI_BASE_URL`, rewrites only that field, and streams every response
back unchanged.
"""

import http.client
import http.server
import json
import threading
import urllib.parse
import urllib.request

DROP = {"host", "content-length", "connection", "accept-encoding", "transfer-encoding"}


def fix(body: bytes, level: str) -> bytes:
  """Returns `body` with any thinking budget replaced by `thinkingLevel`."""
  try:
    data = json.loads(body)
  except ValueError:
    return body
  if not isinstance(data, dict):
    return body
  for gkey in ("generationConfig", "generation_config"):
    gc = data.get(gkey)
    if not isinstance(gc, dict):
      continue
    for tkey in ("thinkingConfig", "thinking_config"):
      tc = gc.get(tkey)
      if not isinstance(tc, dict):
        continue
      had = tc.pop("thinkingBudget", None) is not None
      had = tc.pop("thinking_budget", None) is not None or had
      if had and not (tc.get("thinkingLevel") or tc.get("thinking_level")):
        tc["thinkingLevel"] = level
  return json.dumps(data).encode()


def start(upstream: str, level: str) -> str:
  """Starts the forwarder on a free local port and returns its base URL."""
  up = urllib.parse.urlsplit(upstream.rstrip("/"))
  https = up.scheme == "https"
  proxy = None
  if not urllib.request.proxy_bypass(up.hostname or ""):
    proxy = urllib.request.getproxies().get(up.scheme)
  px = urllib.parse.urlsplit(proxy) if proxy else None

  def connect():
    """Opens a connection to the gateway, through the egress proxy if one is set."""
    if px is None:
      cls = http.client.HTTPSConnection if https else http.client.HTTPConnection
      return cls(up.netloc, timeout=900), up.path
    if https:
      conn = http.client.HTTPSConnection(px.netloc, timeout=900)
      conn.set_tunnel(up.netloc)
      return conn, up.path
    return http.client.HTTPConnection(px.netloc, timeout=900), f"http://{up.netloc}{up.path}"

  class Handler(http.server.BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.0"  # the body ends when the connection closes

    def log_message(self, *args):
      pass

    def _go(self):
      if "chunked" in (self.headers.get("Transfer-Encoding") or "").lower():
        parts = []
        while True:
          size = int(self.rfile.readline().split(b";")[0].strip() or b"0", 16)
          if not size:
            self.rfile.readline()
            break
          parts.append(self.rfile.read(size))
          self.rfile.readline()
        body = b"".join(parts)
      else:
        n = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(n) if n else b""
      if body and "gemini-4" in self.path:
        body = fix(body, level)
      headers = {k: v for k, v in self.headers.items() if k.lower() not in DROP}
      headers["Content-Length"] = str(len(body))
      conn, base = connect()
      try:
        conn.request(self.command, base + self.path, body=body, headers=headers)
        r = conn.getresponse()
        self.send_response(r.status)
        for k, v in r.getheaders():
          if k.lower() not in DROP and k.lower() != "content-encoding":
            self.send_header(k, v)
        self.end_headers()
        while True:
          chunk = r.read1(65536)
          if not chunk:
            break
          self.wfile.write(chunk)
          self.wfile.flush()
      except Exception as exc:  # report a lost upstream as a gateway error
        try:
          msg = json.dumps({"error": {"code": 502, "message": f"thinkfix: {exc}"}}).encode()
          self.send_response(502)
          self.send_header("Content-Type", "application/json")
          self.end_headers()
          self.wfile.write(msg)
        except Exception:
          pass
      finally:
        conn.close()

    do_GET = do_POST = do_PUT = do_DELETE = _go

  server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
  server.daemon_threads = True
  threading.Thread(target=server.serve_forever, daemon=True).start()
  return f"http://127.0.0.1:{server.server_address[1]}"
