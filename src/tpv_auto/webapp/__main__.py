from __future__ import annotations

import argparse
import threading
import time
import webbrowser
import uvicorn

from tpv_auto.webapp.app import create_app


def main() -> None:
    parser = argparse.ArgumentParser(description="Chạy ứng dụng Web làm chứng từ PIONEER TPV")
    parser.add_argument("--host", default="127.0.0.1", help="Host lắng nghe (mặc định: 127.0.0.1)")
    parser.add_argument("--port", default=8765, type=int, help="Cổng lắng nghe (mặc định: 8765)")
    parser.add_argument("--open-browser", action="store_true", help="Tự động mở trình duyệt khi khởi động")
    args = parser.parse_args()

    url = f"http://{args.host}:{args.port}"
    if args.open_browser:
        def _launch_browser() -> None:
            time.sleep(1.2)
            webbrowser.open(url)

        threading.Thread(target=_launch_browser, daemon=True).start()

    print(f"=== PIONEER TPV Chung Tu App dang chay tai: {url} ===")
    uvicorn.run(create_app(), host=args.host, port=args.port, log_level="info")


if __name__ == "__main__":
    main()
