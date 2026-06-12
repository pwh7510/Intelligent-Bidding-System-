# -*- coding: utf-8 -*-
"""
AI 投标文书助手 — 程序入口。

用法：
    python main.py
"""

from __future__ import annotations

from bid_app.config import enable_windows_dpi_awareness
from bid_app.gui.app import App


def main() -> None:
    enable_windows_dpi_awareness()
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
