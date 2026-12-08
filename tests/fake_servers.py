"""테스트용 가짜 NETSCOUT(Config + Data API)와 가짜 사내 Hostname 조회 사이트.

- 현재 Inventory: HTTPS, TCP_OTHER(기본 제공) + MYAPP(사람이 직접 등록한 앱)
- Device: DEV1(if1, if2), DEV2(if1)
- Top 응답: HTTPS 500, MYAPP 300, TCP_OTHER 200
- Hostname 사이트: 192.0.2.10, 192.0.2.20만 등록되어 있음
"""

from __future__ import annotations

import json
import re
import threading
from collections import Counter
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

APPS = [
    {"applicationTypeCode": "HTTPS", "applicationShortName": "HTTPS", "applicationType": "Well Known Apps"},
    {"applicationTypeCode": "TCP_OTHER", "applicationShortName": "TCP_OTHER", "applicationType": "Well Known Apps"},
    {"applicationTypeCode": "MYAPP", "applicationShortName": "MYAPP", "applicationType": "Server-based Apps"},
]
DEVICES = {"DEV1": ("10.0.0.1", ["1", "2"]), "DEV2": ("10.0.0.2", ["1"])}
HOSTNAMES = {"192.0.2.10": "web-01.example.local", "192.0.2.20": "app-01.example.local"}
TOP_ROWS = [("HTTPS", 500), ("MYAPP", 300), ("TCP_OTHER", 200)]
DETAIL_PORTS = {"HTTPS": 443, "TCP_OTHER": 9000, "MYAPP": 7000}


class FakeServers:
    def __init__(self) -> None:
        self.counts: Counter[str] = Counter()
        self.detail_apps: Counter[str] = Counter()
        self._servers: list[ThreadingHTTPServer] = []

    def start(self) -> FakeServers:
        self.netscout_url = self._serve(self._netscout_handler())
        self.hostname_url = self._serve(self._hostname_handler()) + "/search"
        return self

    def stop(self) -> None:
        for server in self._servers:
            server.shutdown()
            server.server_close()

    def _serve(self, handler: type[BaseHTTPRequestHandler]) -> str:
        server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self._servers.append(server)
        return f"http://127.0.0.1:{server.server_address[1]}"

    def _netscout_handler(self) -> type[BaseHTTPRequestHandler]:
        fake = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):  # noqa: D401 - 테스트 출력 정리
                pass

            def send_json(self, payload, code=200):
                body = json.dumps(payload).encode()
                self.send_response(code)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(self):
                fake.counts["config_get"] += 1
                path = self.path
                if path.endswith("/applications"):
                    return self.send_json({"applicationConfigurations": APPS})
                if path.endswith("/devices"):
                    return self.send_json(
                        {"deviceConfigurations": [{"deviceName": n, "deviceIPAddress": ip} for n, (ip, _) in DEVICES.items()]}
                    )
                if path.endswith("/interfaces"):
                    device = path.split("/")[-2]
                    ip, interfaces = DEVICES[device]
                    return self.send_json(
                        {
                            "interfaceConfigurations": [
                                {"deviceName": device, "deviceIPAddress": ip, "interfaceName": f"if{i}", "interfaceNumber": i}
                                for i in interfaces
                            ]
                        }
                    )
                return self.send_json({}, 404)

            def do_POST(self):
                xml = self.rfile.read(int(self.headers.get("Content-Length", 0))).decode()
                ifn = re.search(r"<Ifn>(.*?)</Ifn>", xml).group(1)
                if "<name>TopN</name>" in xml:
                    fake.counts["top_post"] += 1
                    rows = [
                        {"appId": index, "appId_String": app, "bitRate": rate, "octets": rate * 10, "packets": rate}
                        for index, (app, rate) in enumerate(TOP_ROWS, 1)
                    ]
                    return self.send_json({"response": rows})
                fake.counts["detail_post"] += 1
                app = re.search(r"<appId>(.*?)</appId>", xml).group(1)
                fake.detail_apps[app] += 1
                server_ip = "192.0.2.10" if app == "HTTPS" else ("192.0.2.20" if ifn == "1" else "192.0.2.99")
                rows = [
                    {
                        "appId_String": app,
                        "srcAddress": f"198.51.100.{n}",
                        "srcPort": 50000 + n,
                        "destAddress": server_ip,
                        "destPort": DETAIL_PORTS[app],
                        "bitRate": 100 - n,
                        "srcToDestOctets": 10,
                        "destToSrcOctets": 10,
                    }
                    for n in range(1, 4)
                ]
                return self.send_json({"response": rows})

        return Handler

    def _hostname_handler(self) -> type[BaseHTTPRequestHandler]:
        fake = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):
                pass

            def do_GET(self):
                fake.counts["hostname_get"] += 1
                ip = parse_qs(urlparse(self.path).query).get("search", [""])[0]
                row = f"<tr><td>{HOSTNAMES[ip]}</td><td>{ip}</td></tr>" if ip in HOSTNAMES else ""
                body = f"<html><table><tr><th>host</th><th>ip</th></tr>{row}</table></html>".encode()
                self.send_response(200)
                self.send_header("Content-Type", "text/html")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

        return Handler
