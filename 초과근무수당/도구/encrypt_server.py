# -*- coding: utf-8 -*-
"""서명 페이지용 암호화 도구 (이 컴퓨터 안에서만 동작)
브라우저의 WebCrypto(서명 페이지와 같은 코드)로 '6_서명페이지 올리기' 자료를 암호화해
'7_암호화 결과' 폴더에 문서별 JSON으로 저장합니다.
사용: python encrypt_server.py [포트=8765]   → http://localhost:8765 열기
"""
import os, sys, json, glob
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import unquote

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)


def newest_upload_dir():
    c = glob.glob(os.path.join(ROOT, "결과", "*", "6_서명페이지 올리기", "자료.json"))
    return os.path.dirname(max(c, key=os.path.getmtime)) if c else None


SRC = newest_upload_dir()
PREVIEW_DIR = sys.argv[2] if len(sys.argv) > 2 else os.environ.get("OT_PREVIEW_DIR")
OUT = os.path.join(os.path.dirname(SRC), "7_암호화 결과") if SRC else None


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="text/plain; charset=utf-8"):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        p = unquote(self.path.split("?")[0])
        if p == "/":
            return self._send(200, open(os.path.join(HERE, "encrypt_tool.html"), "rb").read(), "text/html; charset=utf-8")
        # ---- 미리보기: 실제 페이지 + 암호화 결과 파일을 저장소처럼 흉내
        if p == "/preview":
            page = open(os.path.join(ROOT, "서명페이지", "초과근무 확인서명.html"), encoding="utf-8").read()
            mock = open(os.path.join(HERE, "preview_mock.js"), encoding="utf-8").read()
            html = "<!doctype html><meta charset=utf-8><meta name=viewport content='width=device-width,initial-scale=1'><script>" + mock + "</script>" + page
            return self._send(200, html.encode("utf-8"), "text/html; charset=utf-8")
        if p.startswith("/db/list/") and (PREVIEW_DIR or OUT):
            col = os.path.basename(p[9:])
            docs = []
            if PREVIEW_DIR:
                cd = os.path.join(PREVIEW_DIR, col)
                for f in sorted(os.listdir(cd)) if os.path.isdir(cd) else []:
                    docs.append({"id": f[:-5], "data": json.load(open(os.path.join(cd, f), encoding="utf-8"))})
            else:
                for f in sorted(os.listdir(OUT)):
                    if f.startswith(col + "__") and f.endswith(".json"):
                        docs.append({"id": f[len(col) + 2:-5], "data": json.load(open(os.path.join(OUT, f), encoding="utf-8"))})
            return self._send(200, json.dumps(docs, ensure_ascii=False).encode("utf-8"), "application/json")
        if p.startswith("/db/doc/") and (PREVIEW_DIR or OUT):
            col, _, did = p[8:].partition("/")
            fp = (os.path.join(PREVIEW_DIR, os.path.basename(col), os.path.basename(did) + ".json") if PREVIEW_DIR
                  else os.path.join(OUT, f"{os.path.basename(col)}__{os.path.basename(did)}.json"))
            if os.path.isfile(fp):
                return self._send(200, open(fp, "rb").read(), "application/json")
            return self._send(404, b"{}")
        if p.startswith("/f/") and SRC:
            fn = os.path.basename(p[3:])
            fp = os.path.join(SRC, fn)
            if os.path.isfile(fp):
                return self._send(200, open(fp, "rb").read(), "application/octet-stream")
        return self._send(404, b"not found")

    def do_POST(self):
        p = unquote(self.path.split("?")[0])
        if not (p.startswith("/out/") and OUT):
            return self._send(404, b"not found")
        fn = os.path.basename(p[5:])
        if not fn.endswith(".json"):
            return self._send(400, b"bad name")
        body = self.rfile.read(int(self.headers.get("Content-Length", 0)))
        json.loads(body)          # 형식 확인
        os.makedirs(OUT, exist_ok=True)
        open(os.path.join(OUT, fn), "wb").write(body)
        return self._send(200, b"ok")


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8765
    print("source:", SRC, flush=True)
    ThreadingHTTPServer(("127.0.0.1", port), H).serve_forever()
