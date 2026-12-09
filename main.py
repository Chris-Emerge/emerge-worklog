"""Emerge Worklog desktop app. Double-click the built .exe, or run:  python main.py"""
import os
import sys
from pathlib import Path

import webview

from worklog.api import Api


def resource(*parts) -> str:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return str(base.joinpath(*parts))


def main():
    api = Api()
    window = webview.create_window(
        "Emerge Worklog", resource("ui", "index.html"), js_api=api,
        width=1440, height=920, min_size=(960, 600), background_color="#f4f6fa",
        maximized=True,
    )
    api._bind(window)
    webview.start(debug=bool(os.environ.get("WORKLOG_DEBUG")), private_mode=False,
                  storage_path=str(Path(os.environ.get("APPDATA", Path.home())) / "Emerge Worklog" / "webview"))


if __name__ == "__main__":
    main()
