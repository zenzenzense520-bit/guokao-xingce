# -*- coding: utf-8 -*-
"""
本地一键启动服务：自动检测可用端口（默认 8630），启动 Web 静态服务并自动打开浏览器。
"""
import http.server
import os
import socket
import socketserver
import sys
import threading
import time
import webbrowser

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEB_DIR = os.path.join(ROOT_DIR, "web")


def find_free_port(start_port=8630):
    for port in range(start_port, start_port + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return 8630


class QuietHandler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=WEB_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        super().end_headers()


def main():
    port = find_free_port(8630)
    url = f"http://127.0.0.1:{port}/index.html"
    print("=" * 66)
    print("  国考行测真题与智能错题本（2022—2026）· 数据底库 v1")
    print(f"  本地刷题服务已启动，浏览器访问地址: {url}")
    print("  (也可随时直接用浏览器打开 web/index.html 离线使用)")
    print("  按 Ctrl+C 可停止本地服务")
    print("=" * 66)

    threading.Timer(0.6, lambda: webbrowser.open(url)).start()

    socketserver.TCPServer.allow_reuse_address = True
    with socketserver.TCPServer(("127.0.0.1", port), QuietHandler) as httpd:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\n服务已停止。")


if __name__ == "__main__":
    main()
