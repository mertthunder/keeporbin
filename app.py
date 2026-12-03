"""Dosya Temizleyici - masaüstü uygulaması (tarayıcı gerekmez)."""
import threading
from http.server import ThreadingHTTPServer

import webview

import server


def main():
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.H)  # boş bir port
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()

    window = webview.create_window("🧹 Dosya Temizleyici", f"http://127.0.0.1:{port}",
                                   width=1200, height=800, min_size=(800, 600),
                                   background_color="#0b0b14")

    def pick():
        r = window.create_file_dialog(webview.FOLDER_DIALOG)
        return r[0] if r else ""

    server.PICKER["fn"] = pick
    webview.start()


if __name__ == "__main__":
    main()
