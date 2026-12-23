#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
田问 · 小芒抢票工具 (TIANWEN) - 黑客帝国风格纯字符终端界面
零额外依赖，支持 Windows 终端 ANSI 荧光绿配色与字符雨开场动画。
"""

from __future__ import annotations

import ctypes
import os
import random
import subprocess
import sys
import time
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
MAIN_PY = APP_DIR / "main.py"

# ANSI 配色（黑客帝国荧光绿系）
RESET = "\033[0m"
BOLD = "\033[1m"
DIM = "\033[2m"
BRIGHT_GREEN = "\033[92m"
GREEN = "\033[32m"
WHITE = "\033[97m"
GRAY = "\033[90m"
CYAN = "\033[96m"
YELLOW = "\033[93m"
RED = "\033[91m"


def enable_windows_ansi() -> None:
    """在 Windows 控制台启用 ANSI 转义序列与 UTF-8 输出。"""
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8")
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
        mode = ctypes.c_uint32()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            kernel32.SetConsoleMode(handle, mode.value | 0x0004)  # ENABLE_VIRTUAL_TERMINAL_PROCESSING
    except Exception:
        pass


def clear_screen() -> None:
    os.system("cls" if os.name == "nt" else "clear")


def play_matrix_rain(frames: int = 14, width: int = 74, height: int = 12) -> None:
    """简短流畅的黑客帝国数字雨开场动画（约 0.9 秒，不耽误正事）。"""
    glyphs = "0101010101ABCDEF田问TIANWEN#$%@*+<>"
    drops = [random.randint(0, height - 1) for _ in range(width)]

    sys.stdout.write("\033[?25l")  # 隐藏光标
    try:
        for _ in range(frames):
            lines = []
            for row in range(height):
                buf = []
                for col in range(width):
                    d = drops[col]
                    if row == d:
                        buf.append(f"{WHITE}{BOLD}{random.choice(glyphs)}{RESET}")
                    elif 0 < (d - row) <= 3:
                        buf.append(f"{BRIGHT_GREEN}{random.choice(glyphs)}{RESET}")
                    elif 3 < (d - row) <= 6:
                        buf.append(f"{GREEN}{DIM}{random.choice(glyphs)}{RESET}")
                    else:
                        buf.append(" ")
                lines.append("".join(buf))
            sys.stdout.write("\033[H" + "\n".join(lines))
            sys.stdout.flush()
            drops = [(d + 1) % height if random.random() > 0.15 else d for d in drops]
            time.sleep(0.055)
    finally:
        sys.stdout.write("\033[?25h")  # 恢复光标


def print_matrix_banner(animate: bool = False) -> None:
    enable_windows_ansi()
    if animate:
        clear_screen()
        play_matrix_rain()
        clear_screen()

    art = f"""{BRIGHT_GREEN}{BOLD}
  ████████╗██╗ █████╗ ███╗   ██╗██╗    ██╗███████╗███╗   ██╗
  ╚══██╔══╝██║██╔══██╗████╗  ██║██║    ██║██╔════╝████╗  ██║
     ██║   ██║███████║██╔██╗ ██║██║ █╗ ██║█████╗  ██╔██╗ ██║
     ██║   ██║██╔══██║██║╚██╗██║██║███╗██║██╔══╝  ██║╚██╗██║
     ██║   ██║██║  ██║██║ ╚████║╚███╔███╔╝███████╗██║ ╚████║
     ╚═╝   ╚═╝╚═╝  ╚═╝╚═╝  ╚═══╝ ╚══╝╚══╝ ╚══════╝╚═╝  ╚═══╝
{RESET}{GREEN}  +======================================================================+
  |  {WHITE}{BOLD}>>>  田  问  ·  小 芒 抢 票 工 具  <<<{RESET}{GREEN}                                |
  |  {BRIGHT_GREEN}[SYSTEM]{GREEN} FOREGROUND UI AUTOMATION  |  {BRIGHT_GREEN}[SAFETY]{GREEN} STOP AT PAYMENT PAGE   |
  |  {BRIGHT_GREEN}[HOTKEY]{GREEN} PRESS F12 TO ABORT        |  {BRIGHT_GREEN}[AUTH]{GREEN}   NO PASSWORD / NO PAY   |
  +======================================================================+{RESET}
"""
    print(art)


def run_menu() -> int:
    print_matrix_banner(animate=True)

    while True:
        print(f"{BRIGHT_GREEN}{BOLD}  [ COMMAND MATRIX / 主控终端 ]{RESET}")
        print(f"{GREEN}  ----------------------------------------------------------------------{RESET}")
        print(f"  {BRIGHT_GREEN}[1]{RESET} {WHITE}配置新活动{RESET}       {GRAY}:: 填写活动名、北京时间开售时间、场次关键词、观演人{RESET}")
        print(f"  {BRIGHT_GREEN}[2]{RESET} {WHITE}窗口与OCR校准{RESET}    {GRAY}:: 扫描小芒窗口并输出识别坐标与标注截图 (--calibrate){RESET}")
        print(f"  {BRIGHT_GREEN}[3]{RESET} {WHITE}安全模拟自检{RESET}     {GRAY}:: 完整检查窗口/时间/页面，绝不点击不下单 (--dry-run){RESET}")
        print(f"  {BRIGHT_GREEN}[4]{RESET} {BRIGHT_GREEN}{BOLD}启动挂机抢票{RESET}     {GRAY}:: 倒计时待命，到点自动锁单至待支付停手 (--arm){RESET}")
        print(f"  {BRIGHT_GREEN}[5]{RESET} {WHITE}清空防重记录{RESET}     {GRAY}:: 重置本地订单状态文件 (--reset-state){RESET}")
        print(f"  {BRIGHT_GREEN}[0]{RESET} {GRAY}退出终端{RESET}")
        print(f"{GREEN}  ----------------------------------------------------------------------{RESET}")

        try:
            choice = input(f"\n{BRIGHT_GREEN}  TIANWEN@LOCAL > {RESET}").strip()
        except (EOFError, KeyboardInterrupt):
            print(f"\n{GREEN}  [EXIT] 已退出田问终端。{RESET}")
            return 0

        if choice == "0":
            print(f"{GREEN}  [EXIT] 已退出田问终端。{RESET}")
            return 0

        flag_map = {
            "1": "--setup",
            "2": "--calibrate",
            "3": "--dry-run",
            "4": "--arm",
            "5": "--reset-state",
        }
        flag = flag_map.get(choice)
        if not flag:
            print(f"{YELLOW}  [WARN] 请输入 0~5 之间的数字。{RESET}\n")
            continue

        print(f"\n{GREEN}  >>> EXEC: main.py {flag} ...{RESET}\n")
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        env["TIANWEN_SKIP_BANNER"] = "1"
        try:
            subprocess.run([sys.executable, str(MAIN_PY), flag], cwd=str(APP_DIR), env=env)
        except KeyboardInterrupt:
            print(f"\n{YELLOW}  [STOP] 任务已中断。{RESET}")

        input(f"\n{GRAY}  按回车键返回【田问】主控终端...{RESET}")
        print_matrix_banner(animate=False)


if __name__ == "__main__":
    sys.exit(run_menu())
