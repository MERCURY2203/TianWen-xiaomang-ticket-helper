#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
田问 · 小芒抢票工具 (TianWen - Xiaomang Ticket Helper)
Windows 微信桌面端个人购票 UI 自动化助手

仅做前台 UI 自动化（Windows 原生 UIA 优先 + mss/OpenCV/OCR 回退）：
- 不抓包、不逆向、不请求后台接口、不 Hook 进程
- 不自动支付、不自动跳过验证码、不自动填写未知实名信息
- 严格使用带时区绝对时间（Asia/Shanghai UTC+8），不受电脑本地时区影响
"""

from __future__ import annotations

import argparse
import ctypes
import ctypes.wintypes as wintypes
import json
import logging
import os
import re
import signal
import smtplib
import sys
import threading
import time
import winsound
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import mss
import numpy as np
import yaml

try:
    from zoneinfo import ZoneInfo
except ImportError:
    ZoneInfo = None  # type: ignore

try:
    import win32api
    import win32con
    import win32gui
    import win32process
except ImportError as exc:
    raise RuntimeError(
        "缺少 pywin32 依赖，请先运行: pip install -r requirements.txt"
    ) from exc


# =============================================================================
# 常量与异常定义
# =============================================================================

APP_DIR = Path(__file__).resolve().parent

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
ES_DISPLAY_REQUIRED = 0x00000002

TH32CS_SNAPPROCESS = 0x00000002
DESKTOP_SWITCHDESKTOP = 0x0100

VK_MAP = {
    "F12": 0x7B,
    "F11": 0x7A,
    "ESC": 0x1B,
    "CTRL": 0x11,
    "SHIFT": 0x10,
    "ALT": 0x12,
}


class AutomationError(Exception):
    """自动化基础异常。"""


class EmergencyStopError(AutomationError):
    """用户触发一键紧急停止。"""


class SafetyStopError(AutomationError):
    """检测到安全/异常状态，主动停止。"""


class UnpaidLimitError(AutomationError):
    """平台限制同一账号存在多笔待支付订单。"""


# =============================================================================
# DPI 感知初始化（确保截图坐标与鼠标点击坐标一致）
# =============================================================================

def enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # Per-Monitor DPI Aware
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# =============================================================================
# 时区与时间工具
# =============================================================================

def get_beijing_tz() -> timezone:
    if ZoneInfo is not None:
        try:
            return ZoneInfo("Asia/Shanghai")  # type: ignore[return-value]
        except Exception:
            pass
    return timezone(timedelta(hours=8))


BJ_TZ = get_beijing_tz()


def now_bj() -> datetime:
    return datetime.now(tz=BJ_TZ)


def now_local() -> datetime:
    return datetime.now().astimezone()


def parse_sale_time(iso_str: str) -> datetime:
    dt = datetime.fromisoformat(iso_str)
    if dt.tzinfo is None:
        raise ValueError(
            f"sale_start_time 必须包含明确时区偏移（例如 +08:00），当前值: {iso_str}"
        )
    return dt.astimezone(BJ_TZ)


def format_dual_time(dt: Optional[datetime] = None) -> str:
    base = dt or now_bj()
    bj = base.astimezone(BJ_TZ).strftime("%Y-%m-%d %H:%M:%S.%f")[:-3] + " CST(+08)"
    loc = base.astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")
    return f"{bj} | Local: {loc}"


# =============================================================================
# 日志脱敏与配置
# =============================================================================

RE_ID_CARD = re.compile(
    r"(?<!\d)\d{6}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)"
)
RE_ID_CARD_15 = re.compile(r"(?<!\d)\d{6}\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}(?!\d)")
RE_PHONE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
RE_NAME_LABEL = re.compile(
    r"(观演人|购票人|实名信息|姓名|联系人|持票人)(\s*[:：]?\s*)([\u4e00-\u9fa5]{2,4})"
)


def redact_sensitive_text(text: str) -> str:
    if not text:
        return text
    masked = RE_ID_CARD.sub(lambda m: m.group(0)[:3] + "***********" + m.group(0)[-2:], text)
    masked = RE_ID_CARD_15.sub("******[ID]***", masked)
    masked = RE_PHONE.sub(lambda m: m.group(0)[:3] + "****" + m.group(0)[-4:], masked)
    masked = RE_NAME_LABEL.sub(r"\1\2[NAME_REDACTED]", masked)
    return masked


class RedactingFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        raw = super().format(record)
        return redact_sensitive_text(raw)


def setup_logging(log_dir: Path, level_name: str = "INFO") -> Tuple[logging.Logger, Path]:
    log_dir.mkdir(parents=True, exist_ok=True)
    ts = now_bj().strftime("%Y%m%d_%H%M%S")
    log_file = log_dir / f"ticket_helper_{ts}.log"

    logger = logging.getLogger("xiaomang_helper")
    logger.setLevel(getattr(logging, level_name.upper(), logging.INFO))
    logger.handlers.clear()

    fmt = RedactingFormatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(sh)

    return logger, log_file


# =============================================================================
# 系统唤醒、锁屏检测、进程与窗口工具
# =============================================================================

class KeepAwakeManager:
    """调用 Windows API 保持系统唤醒（不负责解锁屏幕）。"""

    def __init__(self, enabled: bool, logger: logging.Logger) -> None:
        self.enabled = enabled
        self.logger = logger

    def __enter__(self) -> "KeepAwakeManager":
        if self.enabled:
            res = ctypes.windll.kernel32.SetThreadExecutionState(
                ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED
            )
            if res:
                self.logger.info("已启用防休眠唤醒保持 (SetThreadExecutionState)。")
            else:
                self.logger.warning("防休眠 API 调用失败，请手动检查电源计划。")
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        if self.enabled:
            ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS)
            self.logger.info("已恢复系统默认电源策略。")


def is_screen_locked() -> bool:
    """检测当前交互桌面是否处于锁屏状态。"""
    user32 = ctypes.windll.user32
    hdesk = user32.OpenInputDesktop(0, False, DESKTOP_SWITCHDESKTOP)
    if not hdesk:
        return True
    try:
        switched = user32.SwitchDesktop(hdesk)
        if not switched:
            return True
    finally:
        user32.CloseDesktop(hdesk)
    return False


class PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


def list_running_process_names() -> List[str]:
    names: List[str] = []
    kernel32 = ctypes.windll.kernel32
    snapshot = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    if snapshot == wintypes.HANDLE(-1).value:
        return names
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        if kernel32.Process32FirstW(snapshot, ctypes.byref(entry)):
            while True:
                names.append(entry.szExeFile)
                if not kernel32.Process32NextW(snapshot, ctypes.byref(entry)):
                    break
    finally:
        kernel32.CloseHandle(snapshot)
    return names


def is_wechat_running(process_names: List[str]) -> Tuple[bool, List[str]]:
    running = {p.lower(): p for p in list_running_process_names()}
    matched = [running[name.lower()] for name in process_names if name.lower() in running]
    return bool(matched), matched


@dataclass
class WindowInfo:
    hwnd: int
    title: str
    class_name: str
    rect: Tuple[int, int, int, int]  # left, top, right, bottom
    is_minimized: bool
    pid: int

    @property
    def width(self) -> int:
        return max(0, self.rect[2] - self.rect[0])

    @property
    def height(self) -> int:
        return max(0, self.rect[3] - self.rect[1])


def enumerate_visible_windows() -> List[WindowInfo]:
    windows: List[WindowInfo] = []

    def _callback(hwnd: int, _: Any) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        title = win32gui.GetWindowText(hwnd).strip()
        if not title:
            return True
        try:
            rect = win32gui.GetWindowRect(hwnd)
            class_name = win32gui.GetClassName(hwnd)
            is_min = bool(win32gui.IsIconic(hwnd))
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            windows.append(
                WindowInfo(
                    hwnd=hwnd,
                    title=title,
                    class_name=class_name,
                    rect=rect,
                    is_minimized=is_min,
                    pid=pid,
                )
            )
        except Exception:
            pass
        return True

    win32gui.EnumWindows(_callback, None)
    return windows


def find_target_window(
    title_keywords: List[str], class_name_filter: str = ""
) -> Optional[WindowInfo]:
    candidates: List[WindowInfo] = []
    for win in enumerate_visible_windows():
        if class_name_filter and class_name_filter.lower() not in win.class_name.lower():
            continue
        for kw in title_keywords:
            if not kw:
                continue
            if kw.lower() in win.title.lower() or re.search(kw, win.title, re.IGNORECASE):
                candidates.append(win)
                break

    if not candidates:
        return None
    # 优先选择未最小化且面积最大的匹配窗口
    candidates.sort(key=lambda w: (not w.is_minimized, w.width * w.height), reverse=True)
    return candidates[0]


def set_window_topmost(win: WindowInfo, topmost: bool, logger: logging.Logger) -> None:
    """临时将目标窗口置顶（或恢复普通层级），防止挂机期间被其他软件弹窗遮挡。"""
    if not win or not win32gui.IsWindow(win.hwnd):
        return
    try:
        flag = win32con.HWND_TOPMOST if topmost else win32con.HWND_NOTOPMOST
        win32gui.SetWindowPos(
            win.hwnd,
            flag,
            0,
            0,
            0,
            0,
            win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW,
        )
    except Exception as exc:
        logger.warning("设置窗口置顶状态(%s)失败: %s", topmost, exc)


def bring_window_to_front(win: WindowInfo, logger: logging.Logger) -> bool:
    """将目标窗口置于前台（绝不关闭或调整大小）。"""
    if not win32gui.IsWindow(win.hwnd):
        return False
    if win32gui.IsIconic(win.hwnd):
        logger.warning("目标窗口处于最小化状态，尝试还原显示: %s", win.title)
        win32gui.ShowWindow(win.hwnd, win32con.SW_RESTORE)
        time.sleep(0.25)
    try:
        win32gui.SetForegroundWindow(win.hwnd)
        return True
    except Exception:
        # Windows 前台焦点保护兜底：轻按一次 Alt 再置前
        try:
            win32api.keybd_event(0x12, 0, 0, 0)
            win32api.keybd_event(0x12, 0, win32con.KEYEVENTF_KEYUP, 0)
            win32gui.SetForegroundWindow(win.hwnd)
            return True
        except Exception as exc:
            logger.warning("窗口置前失败（将继续检测）: %s", exc)
            return False


# =============================================================================
# 告警通知（蜂鸣、非阻塞弹窗、Webhook、邮件）
# =============================================================================

class Notifier:
    def __init__(self, cfg: Dict[str, Any], logger: logging.Logger) -> None:
        self.cfg = cfg.get("notifications", {})
        self.logger = logger

    def alert(self, title: str, message: str, critical: bool = False) -> None:
        safe_msg = redact_sensitive_text(message)
        self.logger.warning("[ALERT] %s - %s", title, safe_msg)

        if self.cfg.get("beep_enabled", True):
            threading.Thread(
                target=self._beep, args=(critical,), daemon=True
            ).start()

        if self.cfg.get("popup_enabled", True):
            threading.Thread(
                target=self._show_popup, args=(title, safe_msg), daemon=True
            ).start()

        webhook_cfg = self.cfg.get("webhook", {})
        if webhook_cfg.get("enabled") and webhook_cfg.get("url"):
            threading.Thread(
                target=self._send_webhook,
                args=(webhook_cfg["url"], title, safe_msg, webhook_cfg.get("timeout_seconds", 5)),
                daemon=True,
            ).start()

        email_cfg = self.cfg.get("email", {})
        if email_cfg.get("enabled"):
            threading.Thread(
                target=self._send_email, args=(email_cfg, title, safe_msg), daemon=True
            ).start()

    def _beep(self, critical: bool) -> None:
        try:
            pattern = [(1200, 220), (900, 220), (1200, 350)] if critical else [(1000, 200), (1400, 250)]
            for freq, dur in pattern:
                winsound.Beep(freq, dur)
                time.sleep(0.06)
        except Exception:
            pass

    @staticmethod
    def _show_popup(title: str, message: str) -> None:
        try:
            # MB_OK | MB_ICONINFORMATION | MB_SYSTEMMODAL | MB_SETFOREGROUND
            ctypes.windll.user32.MessageBoxW(0, message, title, 0x00040040)
        except Exception:
            pass

    def _send_webhook(self, url: str, title: str, message: str, timeout: int) -> None:
        try:
            import requests

            payload = {
                "msgtype": "text",
                "title": title,
                "text": {"content": f"[{title}]\n{message}\n时间: {format_dual_time()}"},
                "content": f"[{title}] {message}",
            }
            requests.post(url, json=payload, timeout=timeout)
        except Exception as exc:
            self.logger.error("Webhook 通知发送失败: %s", exc)

    def _send_email(self, email_cfg: Dict[str, Any], title: str, message: str) -> None:
        try:
            password = os.environ.get(email_cfg.get("password_env", "XIAOMANG_SMTP_PASS"), "")
            if not password:
                self.logger.warning("未设置邮件密码环境变量 %s，跳过邮件发送。", email_cfg.get("password_env"))
                return
            msg = EmailMessage()
            msg["Subject"] = title
            msg["From"] = email_cfg.get("from_addr") or email_cfg.get("username", "")
            msg["To"] = ", ".join(email_cfg.get("to_addrs", []))
            msg.set_content(f"{message}\n\n时间: {format_dual_time()}")

            host = email_cfg["smtp_host"]
            port = int(email_cfg.get("smtp_port", 465))
            if email_cfg.get("use_ssl", True):
                with smtplib.SMTP_SSL(host, port, timeout=10) as server:
                    server.login(email_cfg["username"], password)
                    server.send_message(msg)
            else:
                with smtplib.SMTP(host, port, timeout=10) as server:
                    server.starttls()
                    server.login(email_cfg["username"], password)
                    server.send_message(msg)
        except Exception as exc:
            self.logger.error("邮件通知发送失败: %s", exc)


# =============================================================================
# 一键紧急停止监控（全局热键 + STOP 文件 + 鼠标左上角 Failsafe）
# =============================================================================

class EmergencyStopMonitor:
    def __init__(self, safety_cfg: Dict[str, Any], logger: logging.Logger) -> None:
        self.hotkey = str(safety_cfg.get("emergency_stop_hotkey", "F12")).upper()
        self.stop_file = APP_DIR / str(safety_cfg.get("emergency_stop_file", "STOP"))
        self.corner_failsafe = bool(safety_cfg.get("mouse_corner_failsafe", True))
        self.logger = logger
        self._stop_event = threading.Event()
        self._reason = ""
        self._thread: Optional[threading.Thread] = None

    def start(self) -> None:
        signal.signal(signal.SIGINT, self._handle_sigint)
        self._thread = threading.Thread(target=self._watch_loop, daemon=True)
        self._thread.start()

    def _handle_sigint(self, signum: int, frame: Any) -> None:
        self.trigger("收到 Ctrl+C (SIGINT) 中断信号")

    def trigger(self, reason: str) -> None:
        if not self._stop_event.is_set():
            self._reason = reason
            self._stop_event.set()
            self.logger.error("!!! 触发紧急停止: %s !!!", reason)

    @property
    def is_triggered(self) -> bool:
        return self._stop_event.is_set()

    def check(self) -> None:
        if self._stop_event.is_set():
            raise EmergencyStopError(self._reason or "紧急停止已触发")

    def _is_hotkey_pressed(self) -> bool:
        user32 = ctypes.windll.user32
        parts = [p.strip() for p in self.hotkey.split("+") if p.strip()]
        if not parts:
            return False
        for part in parts:
            vk = VK_MAP.get(part)
            if vk is None and len(part) == 1:
                vk = ord(part.upper())
            if vk is None:
                return False
            if not (user32.GetAsyncKeyState(vk) & 0x8000):
                return False
        return True

    def _watch_loop(self) -> None:
        while not self._stop_event.is_set():
            if self._is_hotkey_pressed():
                self.trigger(f"按下紧急停止热键 {self.hotkey}")
                return
            if self.stop_file.exists():
                self.trigger(f"检测到停止文件 {self.stop_file}")
                return
            if self.corner_failsafe:
                try:
                    x, y = win32api.GetCursorPos()
                    if x <= 5 and y <= 5:
                        self.trigger("鼠标移至屏幕左上角安全保护区 (<=5, <=5)")
                        return
                except Exception:
                    pass
            time.sleep(0.05)


# =============================================================================
# 订单状态持久化（幂等防重）
# =============================================================================

class OrderStateStore:
    def __init__(self, state_path: Path, logger: logging.Logger) -> None:
        self.path = state_path
        self.logger = logger
        self.data: Dict[str, Any] = {"orders": {}}
        self._load()

    def _load(self) -> None:
        if self.path.exists():
            try:
                self.data = json.loads(self.path.read_text(encoding="utf-8"))
            except Exception as exc:
                self.logger.warning("读取状态文件失败，将重新初始化: %s", exc)
                self.data = {"orders": {}}

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(
            json.dumps(self.data, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    def reset(self) -> None:
        self.data = {"orders": {}}
        self.save()
        self.logger.info("已重置本地订单状态文件: %s", self.path)

    def is_date_done(self, date_str: str) -> bool:
        rec = self.data.get("orders", {}).get(date_str)
        return bool(rec and rec.get("status") in {"SUBMITTED", "PENDING_PAYMENT"})

    def mark_date(
        self,
        date_str: str,
        status: str,
        order_id: Optional[str] = None,
        screenshot: Optional[str] = None,
        note: str = "",
    ) -> None:
        self.data.setdefault("orders", {})[date_str] = {
            "status": status,
            "order_id": order_id or "",
            "screenshot": screenshot or "",
            "note": note,
            "updated_at": format_dual_time(),
        }
        self.save()


# =============================================================================
# 页面元素识别（UIA 优先 + mss/OpenCV/OCR 回退）
# =============================================================================

@dataclass
class DetectedElement:
    text: str
    confidence: float
    screen_x: int
    screen_y: int
    rel_x: float  # 相对裁剪图 [0..1]
    rel_y: float  # 相对裁剪图 [0..1]
    bbox_crop: Tuple[int, int, int, int]  # x1, y1, x2, y2 (裁剪图像素)
    source: str  # "uia" or "ocr"


@dataclass
class ScreenSnapshot:
    window: WindowInfo
    crop_origin: Tuple[int, int]  # 裁剪图左上角屏幕坐标
    crop_image: np.ndarray  # BGR
    elements: List[DetectedElement] = field(default_factory=list)
    used_backend: str = "ocr"

    @property
    def full_text(self) -> str:
        return " | ".join(e.text for e in self.elements)


class OcrEngineWrapper:
    def __init__(self, ocr_cfg: Dict[str, Any], logger: logging.Logger) -> None:
        self.engine_name = str(ocr_cfg.get("engine", "rapidocr")).lower()
        self.min_confidence = float(ocr_cfg.get("min_confidence", 0.65))
        self.upscale_factor = float(ocr_cfg.get("upscale_factor", 1.5))
        self.logger = logger
        self._engine: Any = None

    def _ensure_loaded(self) -> None:
        if self._engine is not None:
            return
        if self.engine_name == "rapidocr":
            try:
                from rapidocr import RapidOCR

                self._engine = RapidOCR()
                self.logger.info("OCR 引擎已加载: RapidOCR (rapidocr + onnxruntime)")
            except ImportError:
                try:
                    from rapidocr_onnxruntime import RapidOCR

                    self._engine = RapidOCR()
                    self.logger.info("OCR 引擎已加载: RapidOCR (rapidocr-onnxruntime)")
                except ImportError as exc:
                    raise RuntimeError(
                        "未安装 rapidocr / onnxruntime，请执行: .\\.venv\\Scripts\\python.exe -m pip install -r requirements.txt"
                    ) from exc
        elif self.engine_name == "paddleocr":
            try:
                from paddleocr import PaddleOCR

                self._engine = PaddleOCR(use_angle_cls=False, lang="ch", show_log=False)
                self.logger.info("OCR 引擎已加载: PaddleOCR")
            except ImportError as exc:
                raise RuntimeError(
                    "未安装 paddleocr，请执行: pip install paddlepaddle paddleocr，或将 config.yaml 中 ocr.engine 改为 rapidocr"
                ) from exc
        else:
            raise ValueError(f"不支持的 OCR 引擎: {self.engine_name}")

    def recognize(
        self, bgr_img: np.ndarray, crop_origin: Tuple[int, int]
    ) -> List[DetectedElement]:
        self._ensure_loaded()
        h, w = bgr_img.shape[:2]
        scale = max(1.0, self.upscale_factor)
        if scale > 1.01:
            proc_img = cv2.resize(
                bgr_img,
                (int(w * scale), int(h * scale)),
                interpolation=cv2.INTER_CUBIC,
            )
        else:
            proc_img = bgr_img

        raw_items: List[Tuple[List[List[float]], str, float]] = []
        if self.engine_name == "rapidocr":
            res = self._engine(proc_img)
            result = res[0] if isinstance(res, tuple) else res
            if result is not None:
                if hasattr(result, "boxes") and hasattr(result, "txts") and hasattr(result, "scores"):
                    if result.boxes is not None and result.txts is not None and result.scores is not None:
                        for box, text, score in zip(result.boxes, result.txts, result.scores):
                            raw_items.append((box, str(text), float(score)))
                elif isinstance(result, list):
                    for item in result:
                        box, text, score = item[0], str(item[1]), float(item[2])
                        raw_items.append((box, text, score))
        else:
            result = self._engine.ocr(proc_img, cls=False)
            if result and result[0]:
                for item in result[0]:
                    box = item[0]
                    text, score = str(item[1][0]), float(item[1][1])
                    raw_items.append((box, text, score))

        elements: List[DetectedElement] = []
        ox, oy = crop_origin
        for box, text, score in raw_items:
            text_clean = text.strip()
            if not text_clean:
                continue
            xs = [pt[0] / scale for pt in box]
            ys = [pt[1] / scale for pt in box]
            x1, y1 = int(max(0, min(xs))), int(max(0, min(ys)))
            x2, y2 = int(min(w, max(xs))), int(min(h, max(ys)))
            cx = (x1 + x2) // 2
            cy = (y1 + y2) // 2
            elements.append(
                DetectedElement(
                    text=text_clean,
                    confidence=score,
                    screen_x=ox + cx,
                    screen_y=oy + cy,
                    rel_x=cx / max(1, w),
                    rel_y=cy / max(1, h),
                    bbox_crop=(x1, y1, x2, y2),
                    source="ocr",
                )
            )
        return elements


class ScreenInspector:
    def __init__(self, cfg: Dict[str, Any], logger: logging.Logger) -> None:
        self.cfg = cfg
        self.logger = logger
        self.prefer_uia = bool(cfg.get("window", {}).get("prefer_uia", True))
        self.crop_ratio = cfg.get("window", {}).get("crop_ratio", [0.0, 0.05, 1.0, 1.0])
        self.ocr = OcrEngineWrapper(cfg.get("ocr", {}), logger)
        self._sct = getattr(mss, "MSS", mss.mss)()

    def _compute_crop_box(self, win: WindowInfo) -> Tuple[int, int, int, int]:
        wl, wt, wr, wb = win.rect
        w = max(1, wr - wl)
        h = max(1, wb - wt)
        r_l, r_t, r_r, r_b = self.crop_ratio
        cl = int(wl + w * r_l)
        ct = int(wt + h * r_t)
        cr = int(wl + w * r_r)
        cb = int(wt + h * r_b)
        return cl, ct, max(cl + 10, cr), max(ct + 10, cb)

    def capture_region(self, rect: Tuple[int, int, int, int]) -> np.ndarray:
        left, top, right, bottom = rect
        monitor = {
            "left": int(left),
            "top": int(top),
            "width": max(1, int(right - left)),
            "height": max(1, int(bottom - top)),
        }
        shot = self._sct.grab(monitor)
        img = np.array(shot)
        return cv2.cvtColor(img, cv2.COLOR_BGRA2BGR)

    def _try_uia_elements(
        self, win: WindowInfo, crop_rect: Tuple[int, int, int, int]
    ) -> List[DetectedElement]:
        cl, ct, cr, cb = crop_rect
        cw = max(1, cr - cl)
        ch = max(1, cb - ct)
        elements: List[DetectedElement] = []

        # 优先使用 UIA CacheRequest 单次批量拉取 Name + BoundingRectangle（比 descendants() 快 3~5 倍）
        try:
            from pywinauto.uia_defines import IUIA

            iu = IUIA().iuia
            root = iu.ElementFromHandle(win.hwnd)
            cache_req = iu.CreateCacheRequest()
            cache_req.AddProperty(30005)  # UIA_NamePropertyId
            cache_req.AddProperty(30001)  # UIA_BoundingRectanglePropertyId
            cond = iu.CreateTrueCondition()
            arr = root.FindAllBuildCache(4, cond, cache_req)  # TreeScope_Descendants = 4
            for i in range(arr.Length):
                item = arr.GetElement(i)
                txt = (item.CachedName or "").strip()
                if not txt:
                    continue
                r = item.CachedBoundingRectangle
                rw = r.right - r.left
                rh = r.bottom - r.top
                if rw <= 2 or rh <= 2:
                    continue
                cx = int((r.left + r.right) // 2)
                cy = int((r.top + r.bottom) // 2)
                if not (cl <= cx <= cr and ct <= cy <= cb):
                    continue
                x1 = int(max(0, r.left - cl))
                y1 = int(max(0, r.top - ct))
                x2 = int(min(cw, r.right - cl))
                y2 = int(min(ch, r.bottom - ct))
                elements.append(
                    DetectedElement(
                        text=txt,
                        confidence=1.0,
                        screen_x=cx,
                        screen_y=cy,
                        rel_x=(cx - cl) / cw,
                        rel_y=(cy - ct) / ch,
                        bbox_crop=(x1, y1, x2, y2),
                        source="uia",
                    )
                )
            return elements
        except Exception:
            pass

        try:
            from pywinauto import Desktop
        except ImportError:
            return []

        try:
            uia_win = Desktop(backend="uia").window(handle=win.hwnd)
            for ctrl in uia_win.descendants():
                txt = (ctrl.window_text() or "").strip()
                if not txt:
                    continue
                r = ctrl.rectangle()
                if r.width() <= 2 or r.height() <= 2:
                    continue
                cx = (r.left + r.right) // 2
                cy = (r.top + r.bottom) // 2
                if not (cl <= cx <= cr and ct <= cy <= cb):
                    continue
                x1 = max(0, r.left - cl)
                y1 = max(0, r.top - ct)
                x2 = min(cw, r.right - cl)
                y2 = min(ch, r.bottom - ct)
                elements.append(
                    DetectedElement(
                        text=txt,
                        confidence=1.0,
                        screen_x=cx,
                        screen_y=cy,
                        rel_x=(cx - cl) / cw,
                        rel_y=(cy - ct) / ch,
                        bbox_crop=(x1, y1, x2, y2),
                        source="uia",
                    )
                )
        except Exception:
            return []
        return elements

    def inspect(self, win: WindowInfo, force_ocr: bool = False) -> ScreenSnapshot:
        crop_rect = self._compute_crop_box(win)
        bgr = self.capture_region(crop_rect)
        crop_origin = (crop_rect[0], crop_rect[1])

        if self.prefer_uia and not force_ocr:
            uia_elems = self._try_uia_elements(win, crop_rect)
            # 微信小程序往往只暴露标题栏 1~2 个按钮，若有效元素 >= 4 个才优先使用 UIA
            if len(uia_elems) >= 4:
                return ScreenSnapshot(
                    window=win,
                    crop_origin=crop_origin,
                    crop_image=bgr,
                    elements=uia_elems,
                    used_backend="uia",
                )

        ocr_elems = self.ocr.recognize(bgr, crop_origin)
        return ScreenSnapshot(
            window=win,
            crop_origin=crop_origin,
            crop_image=bgr,
            elements=ocr_elems,
            used_backend="ocr",
        )


def save_annotated_screenshot(
    snapshot: ScreenSnapshot,
    screenshot_dir: Path,
    prefix: str,
    highlight_point: Optional[Tuple[int, int]] = None,
    highlight_label: str = "",
) -> Path:
    screenshot_dir.mkdir(parents=True, exist_ok=True)
    img = snapshot.crop_image.copy()
    ox, oy = snapshot.crop_origin

    for idx, el in enumerate(snapshot.elements):
        x1, y1, x2, y2 = el.bbox_crop
        color = (0, 180, 0) if el.confidence >= 0.65 else (0, 140, 255)
        cv2.rectangle(img, (x1, y1), (x2, y2), color, 1)
        cv2.putText(
            img,
            f"#{idx} ({el.confidence:.2f})",
            (x1, max(12, y1 - 3)),
            cv2.FONT_HERSHEY_SIMPLEX,
            0.42,
            color,
            1,
            cv2.LINE_AA,
        )

    if highlight_point is not None:
        hx = highlight_point[0] - ox
        hy = highlight_point[1] - oy
        cv2.circle(img, (hx, hy), 10, (0, 0, 255), 2)
        cv2.drawMarker(img, (hx, hy), (0, 0, 255), cv2.MARKER_CROSS, 24, 2)
        if highlight_label:
            cv2.putText(
                img,
                highlight_label,
                (max(5, hx - 40), max(20, hy - 14)),
                cv2.FONT_HERSHEY_SIMPLEX,
                0.55,
                (0, 0, 255),
                2,
                cv2.LINE_AA,
            )

    ts = now_bj().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    out_path = screenshot_dir / f"{prefix}_{ts}.png"
    cv2.imwrite(str(out_path), img)
    return out_path


# =============================================================================
# 安全点击执行器（支持 --dry-run 与全量审计日志）
# =============================================================================

class SafeClicker:
    def __init__(
        self,
        cfg: Dict[str, Any],
        dry_run: bool,
        stop_monitor: EmergencyStopMonitor,
        screenshot_dir: Path,
        logger: logging.Logger,
    ) -> None:
        self.cfg = cfg
        self.dry_run = dry_run
        self.stop_monitor = stop_monitor
        self.screenshot_dir = screenshot_dir
        self.logger = logger
        self.min_interval = float(cfg.get("safety", {}).get("min_click_interval_seconds", 0.45))
        self.bring_to_front = bool(cfg.get("window", {}).get("bring_to_front", True))
        self._last_click_ts = 0.0

    def click_element(
        self,
        snapshot: ScreenSnapshot,
        element: DetectedElement,
        action: str,
        offset_x: int = 0,
        offset_y: int = 0,
    ) -> Tuple[int, int]:
        self.stop_monitor.check()
        if is_screen_locked():
            raise SafetyStopError("执行点击前检测到系统锁屏，已立即停止。")

        tx = int(element.screen_x + offset_x)
        ty = int(element.screen_y + offset_y)

        now_mono = time.monotonic()
        wait = self.min_interval - (now_mono - self._last_click_ts)
        if wait > 0:
            time.sleep(wait)

        log_msg = (
            f"action={action} | text='{element.text}' | conf={element.confidence:.2f} | "
            f"source={element.source} | screen=({tx},{ty}) | rel=({element.rel_x:.3f},{element.rel_y:.3f}) | "
            f"offset=({offset_x},{offset_y}) | time={format_dual_time()}"
        )

        if self.dry_run:
            self.logger.info("[DRY-RUN][WOULD CLICK] %s", log_msg)
            shot = save_annotated_screenshot(
                snapshot,
                self.screenshot_dir,
                f"dryrun_{action}",
                highlight_point=(tx, ty),
                highlight_label=f"DRYRUN:{action}",
            )
            self.logger.info("[DRY-RUN] 标注截图已保存: %s", shot)
            self._last_click_ts = time.monotonic()
            return tx, ty

        if self.bring_to_front and win32gui.GetForegroundWindow() != snapshot.window.hwnd:
            bring_window_to_front(snapshot.window, self.logger)

        win32api.SetCursorPos((tx, ty))
        time.sleep(0.01)
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, tx, ty, 0, 0)
        time.sleep(0.01)
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, tx, ty, 0, 0)
        self._last_click_ts = time.monotonic()

        self.logger.info("[CLICK] %s", log_msg)
        if self.cfg.get("logging", {}).get("save_step_screenshots", True):
            # 异步保存步骤截图，不阻塞下一次页面检测与点击
            threading.Thread(
                target=save_annotated_screenshot,
                args=(snapshot, self.screenshot_dir, f"click_{action}", (tx, ty), action),
                daemon=True,
            ).start()
        return tx, ty

    def click_relative(
        self,
        snapshot: ScreenSnapshot,
        rel_pos: Tuple[float, float],
        action: str,
        offset_x: int = 0,
        offset_y: int = 0,
    ) -> Tuple[int, int]:
        h, w = snapshot.crop_image.shape[:2]
        ox, oy = snapshot.crop_origin
        el = DetectedElement(
            text=f"REL({rel_pos[0]:.2f},{rel_pos[1]:.2f})",
            confidence=1.0,
            screen_x=ox + int(w * rel_pos[0]),
            screen_y=oy + int(h * rel_pos[1]),
            rel_x=rel_pos[0],
            rel_y=rel_pos[1],
            bbox_crop=(0, 0, 0, 0),
            source="config_rel",
        )
        return self.click_element(snapshot, el, action, offset_x=offset_x, offset_y=offset_y)


# =============================================================================
# 文本匹配与页面判定工具
# =============================================================================

def normalize_text(s: str) -> str:
    return re.sub(r"\s+", "", s).lower()


def is_element_yellow_selected(snapshot: ScreenSnapshot, element: DetectedElement) -> bool:
    """检测小芒弹窗选项是否已处于黄色选中状态（避免再次点击把默认已选项取消）。"""
    img = snapshot.crop_image
    h, w = img.shape[:2]
    x1, y1, x2, y2 = element.bbox_crop
    if x2 <= x1 or y2 <= y1:
        return False
    pad_x = max(14, int((x2 - x1) * 0.28))
    pad_y = max(12, int((y2 - y1) * 0.7))
    rx1, ry1 = max(0, x1 - pad_x), max(0, y1 - pad_y)
    rx2, ry2 = min(w, x2 + pad_x), min(h, y2 + pad_y)
    roi = img[ry1:ry2, rx1:rx2]
    if roi.size == 0:
        return False
    # 小芒选中边框为细亮黄框：R 高、G 高、B 明显偏低
    b = roi[:, :, 0].astype(np.int16)
    g = roi[:, :, 1].astype(np.int16)
    r = roi[:, :, 2].astype(np.int16)
    yellow_mask = (r > 200) & (g > 170) & ((r - b) > 35) & ((g - b) > 25)
    yellow_pixels = int(np.sum(yellow_mask))
    return yellow_pixels >= 25


def find_matching_element(
    snapshot: ScreenSnapshot,
    keywords: List[str],
    min_confidence: float,
    exclude_keywords: Optional[List[str]] = None,
    region_ratio: Optional[List[float]] = None,
) -> Optional[DetectedElement]:
    excludes = [normalize_text(k) for k in (exclude_keywords or []) if k]
    kws = [normalize_text(k) for k in keywords if k]
    matches: List[Tuple[int, float, DetectedElement]] = []

    for el in snapshot.elements:
        if el.confidence < min_confidence:
            continue
        if region_ratio and len(region_ratio) == 4:
            rl, rt, rr, rb = region_ratio
            if not (rl <= el.rel_x <= rr and rt <= el.rel_y <= rb):
                continue
        norm = normalize_text(el.text)
        if any(ex in norm for ex in excludes):
            continue
        for priority, kw in enumerate(kws):
            if kw == norm:
                matches.append((priority, -el.confidence, el))
                break
            if kw in norm:
                matches.append((priority + 100, -el.confidence, el))
                break

    if not matches:
        return None
    matches.sort(key=lambda x: (x[0], x[1]))
    return matches[0][2]


def find_any_keyword_in_snapshot(
    snapshot: ScreenSnapshot, keywords: List[str], min_confidence: float = 0.5
) -> Optional[DetectedElement]:
    kws = [normalize_text(k) for k in keywords if k]
    for el in snapshot.elements:
        if el.confidence < min_confidence:
            continue
        norm = normalize_text(el.text)
        for kw in kws:
            if kw in norm:
                return el
    return None


def extract_order_id(snapshot: ScreenSnapshot) -> Optional[str]:
    joined = "\n".join(el.text for el in snapshot.elements)
    patterns = [
        r"(?:订单号|订单编号|单号)[:：\s]*([A-Za-z0-9\-]{8,32})",
        r"\b(XM[A-Za-z0-9]{8,28})\b",
        r"\b(\d{16,24})\b",
    ]
    for pat in patterns:
        m = re.search(pat, joined, re.IGNORECASE)
        if m:
            return m.group(1)
    return None


# =============================================================================
# 主自动化控制器
# =============================================================================

SPEED_PROFILES: Dict[str, Dict[str, float]] = {
    "conservative": {
        "poll_interval_seconds": 0.10,
        "min_click_interval_seconds": 0.25,
        "after_buy_click_wait": 0.35,
        "after_date_click_wait": 0.15,
        "after_sku_confirm_wait": 0.30,
        "after_attendee_open_wait": 0.25,
        "after_attendee_pick_wait": 0.15,
        "after_back_click_wait": 0.45,
    },
    "balanced": {
        "poll_interval_seconds": 0.03,
        "min_click_interval_seconds": 0.06,
        "after_buy_click_wait": 0.18,
        "after_date_click_wait": 0.05,
        "after_sku_confirm_wait": 0.15,
        "after_attendee_open_wait": 0.08,
        "after_attendee_pick_wait": 0.05,
        "after_back_click_wait": 0.22,
    },
    "turbo": {
        "poll_interval_seconds": 0.015,
        "min_click_interval_seconds": 0.03,
        "after_buy_click_wait": 0.10,
        "after_date_click_wait": 0.02,
        "after_sku_confirm_wait": 0.08,
        "after_attendee_open_wait": 0.05,
        "after_attendee_pick_wait": 0.02,
        "after_back_click_wait": 0.12,
    },
}


def resolve_speed_settings(cfg: Dict[str, Any]) -> Tuple[str, Dict[str, float]]:
    """解析 speed.profile 档位与 speed.custom 自定义覆盖值（兼容旧版配置字段）。"""
    speed_cfg = cfg.get("speed", {}) or {}
    profile = str(speed_cfg.get("profile", "balanced")).strip().lower()
    if profile not in SPEED_PROFILES:
        profile = "balanced"
    resolved = dict(SPEED_PROFILES[profile])

    # 兼容旧版顶层配置项（若用户未在 speed.custom 中指定）
    if "poll_interval_seconds" in cfg.get("event", {}):
        resolved["poll_interval_seconds"] = float(cfg["event"]["poll_interval_seconds"])
    if "min_click_interval_seconds" in cfg.get("safety", {}):
        resolved["min_click_interval_seconds"] = float(cfg["safety"]["min_click_interval_seconds"])

    custom = speed_cfg.get("custom", {}) or {}
    for key in list(resolved.keys()):
        val = custom.get(key)
        if val is not None:
            resolved[key] = max(0.0, float(val))

    return profile, resolved


class XiaomangTicketBot:
    def __init__(self, cfg: Dict[str, Any], dry_run: bool, logger: logging.Logger) -> None:
        self.cfg = cfg
        self.dry_run = dry_run
        self.logger = logger
        self.screenshot_dir = APP_DIR / cfg.get("logging", {}).get("screenshot_dir", "screenshots")
        self.min_conf = float(cfg.get("ocr", {}).get("min_confidence", 0.65))
        self.sale_time = parse_sale_time(cfg["event"]["sale_start_time"])
        self.pre_poll_seconds = float(cfg["event"].get("pre_poll_seconds", 5))
        self.speed_profile, self.timings = resolve_speed_settings(cfg)
        self.poll_interval = self.timings["poll_interval_seconds"]
        self.step_timeout = float(cfg["event"].get("step_timeout_seconds", 12.0))

        self.notifier = Notifier(cfg, logger)
        self.stop_monitor = EmergencyStopMonitor(cfg.get("safety", {}), logger)
        self.inspector = ScreenInspector(cfg, logger)
        self.clicker = SafeClicker(cfg, dry_run, self.stop_monitor, self.screenshot_dir, logger)
        self.clicker.min_interval = self.timings["min_click_interval_seconds"]
        state_path = APP_DIR / cfg.get("safety", {}).get("state_file", "state/order_state.json")
        self.state_store = OrderStateStore(state_path, logger)
        self._last_wx_check_ts = 0.0
        self._cached_win: Optional[WindowInfo] = None
        self.logger.info(
            "速度档位: %s (poll=%.3fs, min_click=%.3fs, buy_wait=%.2fs)",
            self.speed_profile,
            self.timings["poll_interval_seconds"],
            self.timings["min_click_interval_seconds"],
            self.timings["after_buy_click_wait"],
        )

    # -------------------------------------------------------------------------
    # 时钟检查
    # -------------------------------------------------------------------------
    def _check_system_clock(self) -> Tuple[bool, str]:
        pre_cfg = self.cfg.get("pre_checks", {})
        if not pre_cfg.get("ntp_check_enabled", True):
            return True, f"本地时钟可用（已跳过 NTP 检查）: {format_dual_time()}"
        try:
            import ntplib
        except ImportError:
            return True, f"本地时钟可用（未安装 ntplib，跳过网络校时）: {format_dual_time()}"

        max_drift = float(pre_cfg.get("max_clock_drift_seconds", 3.0))
        servers = pre_cfg.get("ntp_servers", ["ntp.aliyun.com", "time.windows.com"])
        client = ntplib.NTPClient()
        last_err = ""
        for srv in servers:
            try:
                resp = client.request(srv, version=3, timeout=3)
                drift = abs(resp.offset)
                if drift > max_drift:
                    return False, f"系统时钟偏差过大: {drift:.2f}s (阈值 {max_drift:.1f}s, NTP={srv})"
                return True, f"系统时钟正常: 偏差 {resp.offset:+.3f}s (NTP={srv})"
            except Exception as exc:
                last_err = f"{srv}: {exc}"
        # 网络受限时仅记录警告，不因为离线误杀本地已校准时钟
        return True, f"NTP 暂不可达（使用本地系统时钟，请人工确认时间准确）: {last_err}"

    # -------------------------------------------------------------------------
    # 开售前自检
    # -------------------------------------------------------------------------
    def run_pre_sale_check(self, stage_label: str) -> Tuple[bool, Optional[WindowInfo]]:
        self.stop_monitor.check()
        self.logger.info("========== 开始自检 [%s] ==========", stage_label)
        self.logger.info("当前时间: %s", format_dual_time())
        self.logger.info("目标开售: %s", format_dual_time(self.sale_time))

        errors: List[str] = []

        # 1. 锁屏检查
        if is_screen_locked():
            errors.append("屏幕处于锁定状态，前台 UI 自动化无法运行（本程序不解锁屏幕）。")
        else:
            self.logger.info("[PASS] 屏幕未锁定")

        # 2. 微信进程检查
        wx_procs = self.cfg.get("window", {}).get("wechat_process_names", ["WeChat.exe", "Weixin.exe", "WeChatAppEx.exe"])
        wx_ok, matched_procs = is_wechat_running(wx_procs)
        if not wx_ok:
            errors.append(f"未检测到微信进程 ({', '.join(wx_procs)})")
        else:
            self.logger.info("[PASS] 微信进程在线: %s", ", ".join(matched_procs))

        # 3. 目标小程序窗口检查
        win_cfg = self.cfg.get("window", {})
        win = find_target_window(
            win_cfg.get("title_keywords", ["小芒"]),
            win_cfg.get("class_name_filter", ""),
        )
        if win is None:
            errors.append(f"未找到目标小程序窗口（关键词: {win_cfg.get('title_keywords')}）")
        elif win.is_minimized:
            errors.append(f"目标小程序窗口已最小化: '{win.title}'，请保持窗口在前台可见")
        else:
            self.logger.info(
                "[PASS] 目标窗口已找到: '%s' | class=%s | rect=%s",
                win.title,
                win.class_name,
                win.rect,
            )

        # 4. 系统时钟检查
        clock_ok, clock_msg = self._check_system_clock()
        if not clock_ok:
            errors.append(clock_msg)
        else:
            self.logger.info("[PASS] %s", clock_msg)

        # 5. 活动标题和页面元素匹配检查
        if win is not None and not win.is_minimized and not is_screen_locked():
            snap = self.inspector.inspect(win)
            self.logger.info(
                "页面识别方式: %s | 识别元素数量: %d",
                snap.used_backend,
                len(snap.elements),
            )
            id_cfg = self.cfg.get("ui_elements", {}).get("page_identity", {})
            id_kws = id_cfg.get("keywords", [])
            min_match = int(id_cfg.get("min_match_count", 2))
            matched_kws = [
                kw for kw in id_kws if find_any_keyword_in_snapshot(snap, [kw], min_confidence=0.5)
            ]
            if len(matched_kws) < min_match:
                shot = save_annotated_screenshot(snap, self.screenshot_dir, f"check_fail_{stage_label}")
                errors.append(
                    f"页面元素匹配不足 ({len(matched_kws)}/{min_match})，匹配项={matched_kws}，截图: {shot}"
                )
            else:
                self.logger.info(
                    "[PASS] 页面身份匹配 (%d/%d): %s",
                    len(matched_kws),
                    min_match,
                    matched_kws,
                )
                # 同时检查当前是否已出现异常页（如登录失效）
                anomaly = self._detect_anomaly(snap)
                if anomaly:
                    errors.append(f"自检发现异常状态: {anomaly}")

        if errors:
            summary = "\n".join(f"- {e}" for e in errors)
            self.logger.error("自检失败 [%s]:\n%s", stage_label, summary)
            self.notifier.alert(
                f"小芒购票自检失败 ({stage_label})",
                f"以下检查未通过，程序不会执行购买：\n{summary}",
                critical=True,
            )
            return False, win

        self.logger.info("========== 自检全部通过 [%s] ==========", stage_label)
        return True, win

    # -------------------------------------------------------------------------
    # 实时环境与异常检测
    # -------------------------------------------------------------------------
    def _refresh_window_and_snapshot(self) -> ScreenSnapshot:
        self.stop_monitor.check()
        if is_screen_locked():
            raise SafetyStopError("检测到系统已锁屏，停止操作。")

        now_mono = time.monotonic()
        if now_mono - self._last_wx_check_ts >= 1.5:
            wx_procs = self.cfg.get("window", {}).get("wechat_process_names", ["WeChat.exe", "Weixin.exe", "WeChatAppEx.exe"])
            wx_ok, _ = is_wechat_running(wx_procs)
            if not wx_ok:
                raise SafetyStopError("微信进程已退出或掉线，停止操作。")
            self._last_wx_check_ts = now_mono

        win = self._cached_win
        if win is not None and win32gui.IsWindow(win.hwnd) and win32gui.IsWindowVisible(win.hwnd):
            if win32gui.IsIconic(win.hwnd):
                raise SafetyStopError(f"目标小程序窗口被最小化 ({win.title})，停止操作。")
            win = WindowInfo(
                hwnd=win.hwnd,
                title=win.title,
                class_name=win.class_name,
                rect=win32gui.GetWindowRect(win.hwnd),
                is_minimized=False,
                pid=win.pid,
            )
            self._cached_win = win
        else:
            win_cfg = self.cfg.get("window", {})
            win = find_target_window(
                win_cfg.get("title_keywords", ["小芒"]),
                win_cfg.get("class_name_filter", ""),
            )
            if win is None:
                raise SafetyStopError("目标小程序窗口已关闭或丢失，停止操作。")
            if win.is_minimized:
                raise SafetyStopError(f"目标小程序窗口被最小化 ({win.title})，停止操作。")
            self._cached_win = win

        return self.inspector.inspect(win)

    def _detect_anomaly(self, snap: ScreenSnapshot) -> Optional[str]:
        anomalies = self.cfg.get("ui_elements", {}).get("anomaly_keywords", {})
        for category, kws in anomalies.items():
            hit = find_any_keyword_in_snapshot(snap, kws, min_confidence=0.55)
            if hit:
                return f"{category} (识别文字='{hit.text}', conf={hit.confidence:.2f})"
        return None

    def _is_payment_page(self, snap: ScreenSnapshot) -> Optional[DetectedElement]:
        kws = self.cfg.get("ui_elements", {}).get("payment_page_keywords", [])
        return find_any_keyword_in_snapshot(snap, kws, min_confidence=0.60)

    def _is_unpaid_limit_page(self, snap: ScreenSnapshot) -> Optional[DetectedElement]:
        kws = self.cfg.get("ui_elements", {}).get("unpaid_limit_keywords", [])
        return find_any_keyword_in_snapshot(snap, kws, min_confidence=0.60)

    def _guard_snapshot(self, snap: ScreenSnapshot, stage: str) -> None:
        anomaly = self._detect_anomaly(snap)
        if anomaly:
            shot = save_annotated_screenshot(snap, self.screenshot_dir, f"anomaly_{stage}")
            raise SafetyStopError(f"阶段 [{stage}] 检测到异常: {anomaly} | 截图: {shot}")

        unpaid_hit = self._is_unpaid_limit_page(snap)
        if unpaid_hit:
            shot = save_annotated_screenshot(snap, self.screenshot_dir, f"unpaid_limit_{stage}")
            raise UnpaidLimitError(
                f"检测到平台未支付订单限制 ('{unpaid_hit.text}')，停止第二笔提交 | 截图: {shot}"
            )

    # -------------------------------------------------------------------------
    # 单笔订单状态机
    # -------------------------------------------------------------------------
    def _execute_single_order(self, target: Dict[str, Any]) -> bool:
        date_str = str(target["date"])
        date_kws = list(target.get("date_keywords", [date_str]))
        price_kws = list(target.get("price_keywords", ["¥108", "108"]))
        expected_qty = int(target.get("quantity", 1))

        if self.state_store.is_date_done(date_str):
            self.logger.info("[幂等保护] 日期 %s 已有已提交/待支付记录，跳过防重复提交。", date_str)
            return True

        self.logger.info("---------- 开始处理场次: %s (票档=%s, 数量=%d) ----------", date_str, price_kws[0], expected_qty)
        ui = self.cfg["ui_elements"]

        # 阶段 1: 高频检测“立即购买/购买/抢票”按钮
        buy_cfg = ui["buy_button"]
        deadline = time.monotonic() + max(self.step_timeout, self.pre_poll_seconds + 20.0)
        auto_refresh_delay = float(self.cfg["event"].get("auto_refresh_after_sale_seconds", 1.2))
        refresh_count = 0
        last_refresh_ts = 0.0
        clicked_buy = False
        last_snap: Optional[ScreenSnapshot] = None

        while time.monotonic() < deadline:
            snap = self._refresh_window_and_snapshot()
            last_snap = snap
            self._guard_snapshot(snap, f"wait_buy_{date_str}")

            pay_hit = self._is_payment_page(snap)
            if pay_hit:
                self._handle_payment_reached(snap, date_str, pay_hit.text)
                return True

            buy_el = find_matching_element(
                snap,
                keywords=buy_cfg["keywords"],
                min_confidence=self.min_conf,
                exclude_keywords=buy_cfg.get("exclude_keywords", []),
                region_ratio=buy_cfg.get("region_ratio"),
            )
            if buy_el:
                self.clicker.click_element(
                    snap,
                    buy_el,
                    action=f"click_buy_{date_str}",
                    offset_x=int(buy_cfg.get("offset_x", 0)),
                    offset_y=int(buy_cfg.get("offset_y", 0)),
                )
                clicked_buy = True
                break

            # 若已过开售时间超过 auto_refresh_delay 且仍未出现可买按钮，尝试轻下拉刷新（最多 2 次）
            now_epoch = time.time()
            if (
                not self.dry_run
                and auto_refresh_delay > 0
                and refresh_count < 2
                and (now_epoch - self.sale_time.timestamp()) >= auto_refresh_delay
                and (time.monotonic() - last_refresh_ts) >= 2.0
            ):
                refresh_count += 1
                last_refresh_ts = time.monotonic()
                self._pull_down_refresh(snap.window, refresh_count)

            time.sleep(self.poll_interval)

        if not clicked_buy:
            if self.dry_run:
                self.logger.info(
                    "[DRY-RUN] 当前页面尚未出现可点击的购买按钮（当前可能仍在预约抢票阶段），模拟结束。"
                )
                return False
            extra = ""
            if last_snap is not None:
                shot = save_annotated_screenshot(last_snap, self.screenshot_dir, f"timeout_wait_buy_{date_str}")
                bottom_texts = [e.text for e in last_snap.elements if e.rel_y >= 0.70]
                extra = f" | 底部实际识别文字={bottom_texts[:12]} | 截图: {shot}"
            raise SafetyStopError(f"等待购买按钮超时 ({date_str})，未检测到可点击的购买入口{extra}")

        if self.dry_run:
            self.logger.info("[DRY-RUN] 已模拟点击购买按钮，因未真实跳转页面，后续选座/提交步骤将在真实页面校验。")
            return False

        # 阶段 2: 选择日期（若 ignore_price_tier=true 则不校验价格档位，直接点立即购买/确定）
        ignore_price = bool(self.cfg.get("orders", {}).get("ignore_price_tier", False))
        allow_fallback_session = bool(
            self.cfg.get("orders", {}).get("allow_fallback_default_session", ignore_price)
        )
        # 等待选票弹窗滑出动画到位（由 speed.profile / custom.after_buy_click_wait 控制）
        time.sleep(self.timings["after_buy_click_wait"])
        sku_start = time.monotonic()
        sku_deadline = sku_start + self.step_timeout
        date_selected = False
        price_selected = ignore_price
        confirm_clicks = 0

        while time.monotonic() < sku_deadline:
            snap = self._refresh_window_and_snapshot()
            self._guard_snapshot(snap, f"select_sku_{date_str}")

            pay_hit = self._is_payment_page(snap)
            if pay_hit:
                self._handle_payment_reached(snap, date_str, pay_hit.text)
                return True

            # 如果已经进入确认订单页，跳出 SKU 选择阶段
            submit_cfg = ui["submit_order_button"]
            submit_preview = find_matching_element(
                snap,
                keywords=submit_cfg["keywords"],
                min_confidence=self.min_conf,
                exclude_keywords=submit_cfg.get("exclude_keywords", []),
                region_ratio=submit_cfg.get("region_ratio"),
            )
            if submit_preview:
                date_selected = True
                price_selected = True
                break

            if not date_selected:
                date_el = find_matching_element(
                    snap,
                    date_kws,
                    min_confidence=self.min_conf,
                    exclude_keywords=["~", "～", "至"],
                    region_ratio=ui.get("sku_panel_region_ratio", [0.0, 0.30, 1.0, 0.92]),
                )
                if date_el:
                    if is_element_yellow_selected(snap, date_el):
                        self.logger.info(
                            "场次 '%s' 已处于黄色默认选中状态，跳过点击防止取消选中。",
                            date_el.text,
                        )
                    else:
                        self.clicker.click_element(snap, date_el, action=f"select_date_{date_str}")
                        time.sleep(self.timings["after_date_click_wait"])
                    date_selected = True
                    continue
                # 兜底：若 1.2 秒内未匹配到日期词条，直接按弹窗当前默认场次抢票，避免错过机会
                if allow_fallback_session and (time.monotonic() - sku_start) >= 1.2:
                    self.logger.warning(
                        "1.2s 内未匹配到具体日期词条 (%s)，启用兜底模式：直接按弹窗默认场次继续抢票！",
                        date_str,
                    )
                    date_selected = True
                    continue

            if not price_selected:
                # 优先在“票档”按钮区域 (0.55~0.90) 查找带 108 的按钮并点击
                tier_el = find_matching_element(
                    snap,
                    price_kws,
                    min_confidence=self.min_conf,
                    region_ratio=[0.0, 0.55, 1.0, 0.90],
                )
                if tier_el:
                    self.clicker.click_element(snap, tier_el, action=f"select_price_{date_str}")
                    price_selected = True
                    time.sleep(0.35)
                    continue
                # 若票档按钮不写价格（例如单票档已默认选中），则核对弹窗顶部显示价格是否为 ¥108
                header_price_el = find_matching_element(
                    snap,
                    price_kws,
                    min_confidence=self.min_conf,
                    region_ratio=[0.0, 0.30, 1.0, 0.55],
                )
                if header_price_el:
                    self.logger.info(
                        "弹窗顶部已确认当前选中票价为 '%s' (单票档默认选中)，无需重复点击票档。",
                        header_price_el.text,
                    )
                    price_selected = True
                    continue

            if date_selected and price_selected:
                confirm_cfg = ui["confirm_sku_button"]
                confirm_el = find_matching_element(
                    snap,
                    keywords=confirm_cfg["keywords"],
                    min_confidence=self.min_conf,
                    region_ratio=confirm_cfg.get("region_ratio"),
                )
                if not confirm_el:
                    confirm_el = find_matching_element(
                        snap,
                        keywords=confirm_cfg["keywords"],
                        min_confidence=self.min_conf,
                        region_ratio=[0.0, 0.75, 1.0, 1.0],
                    )
                if confirm_el:
                    self.clicker.click_element(
                        snap,
                        confirm_el,
                        action=f"confirm_sku_{date_str}",
                        offset_x=int(confirm_cfg.get("offset_x", 0)),
                        offset_y=int(confirm_cfg.get("offset_y", 0)),
                    )
                    confirm_clicks += 1
                    time.sleep(self.timings["after_sku_confirm_wait"])
                    # 闭环检查：如果点完“立即购买”后弹窗仍在且目标日期未高亮，自动补点一次日期防漏选
                    after_snap = self._refresh_window_and_snapshot()
                    if find_any_keyword_in_snapshot(after_snap, ["演出场次", "购买数量"], min_confidence=0.6):
                        retry_date = find_matching_element(
                            after_snap,
                            date_kws,
                            min_confidence=self.min_conf,
                            exclude_keywords=["~", "～", "至"],
                            region_ratio=ui.get("sku_panel_region_ratio", [0.0, 0.30, 1.0, 0.92]),
                        )
                        if retry_date and not is_element_yellow_selected(after_snap, retry_date) and confirm_clicks < 3:
                            self.logger.warning("检测到弹窗未关闭且场次未选中，自动补选场次并重试点击立即购买！")
                            date_selected = False
                            continue
                    break

            time.sleep(self.poll_interval)

        if not (date_selected and price_selected):
            snap = self._refresh_window_and_snapshot()
            shot = save_annotated_screenshot(snap, self.screenshot_dir, f"sku_incomplete_{date_str}")
            raise SafetyStopError(
                f"选票阶段未完整确认日期/票档 (date={date_selected}, price={price_selected})，已停止防误点 | 截图: {shot}"
            )

        # 阶段 3: 提交前二次核对（实名信息、日期、¥108、数量 1）
        submit_deadline = time.monotonic() + self.step_timeout
        submitted = False
        submit_cfg = ui["submit_order_button"]

        while time.monotonic() < submit_deadline:
            snap = self._refresh_window_and_snapshot()
            self._guard_snapshot(snap, f"verify_submit_{date_str}")

            pay_hit = self._is_payment_page(snap)
            if pay_hit:
                self._handle_payment_reached(snap, date_str, pay_hit.text)
                return True

            # 实名信息检查：若尚未挂载观演人，自动点击“添加观演人” -> 勾选已保存的观演人 -> 点“确认”
            attendee_name = str(self.cfg.get("orders", {}).get("attendee_name", "")).strip()
            has_attendee = (
                (attendee_name and find_any_keyword_in_snapshot(snap, [attendee_name], min_confidence=0.55) is not None)
                or find_any_keyword_in_snapshot(snap, ["身份证", "护照", "证件号"], min_confidence=0.55) is not None
            )

            if not has_attendee:
                add_btn = find_matching_element(
                    snap,
                    keywords=["添加观演人"],
                    min_confidence=self.min_conf,
                    region_ratio=[0.45, 0.35, 1.0, 0.78],
                )
                if add_btn and attendee_name:
                    self.logger.info("确认订单页尚未勾选观演人，自动点击“添加观演人”选择 '%s'...", attendee_name)
                    self.clicker.click_element(snap, add_btn, action=f"open_attendee_picker_{date_str}")
                    time.sleep(self.timings["after_attendee_open_wait"])
                    if self._select_saved_attendee(attendee_name, date_str):
                        time.sleep(self.timings["after_attendee_open_wait"])
                        continue
                    raise SafetyStopError(
                        f"在常用观演人页面未能选中 '{attendee_name}' 并确认，请人工处理。"
                    )

                rn_missing = find_any_keyword_in_snapshot(
                    snap, ui.get("realname_missing_keywords", []), min_confidence=0.6
                )
                if rn_missing:
                    shot = save_annotated_screenshot(snap, self.screenshot_dir, f"realname_missing_{date_str}")
                    raise SafetyStopError(
                        f"检测到缺少实名观演人信息 ('{rn_missing.text}')，请人工处理 | 截图: {shot}"
                    )

            submit_el = find_matching_element(
                snap,
                keywords=submit_cfg["keywords"],
                min_confidence=self.min_conf,
                exclude_keywords=submit_cfg.get("exclude_keywords", []),
                region_ratio=submit_cfg.get("region_ratio"),
            )
            if not submit_el:
                time.sleep(self.poll_interval)
                continue

            if not has_attendee:
                shot = save_annotated_screenshot(snap, self.screenshot_dir, f"attendee_not_selected_{date_str}")
                raise SafetyStopError(
                    f"确认订单页仍未检测到已选观演人，拒绝提交订单 | 截图: {shot}"
                )

            # 提交前核对日期（若 ignore_price_tier=true 则不阻断票档价格）
            has_date = find_any_keyword_in_snapshot(snap, date_kws, min_confidence=0.55) is not None
            has_price = ignore_price or (find_any_keyword_in_snapshot(snap, price_kws, min_confidence=0.55) is not None)
            qty_patterns = ui.get("quantity_one_patterns", ["x1", "×1", "1张"])
            has_qty = (
                expected_qty == 1
                and find_any_keyword_in_snapshot(snap, qty_patterns, min_confidence=0.55) is not None
            )

            self.logger.info(
                "提交前二次核对 (%s): date_ok=%s | price_ok=%s(ignore=%s) | attendee_ok=%s | qty1_ok=%s",
                date_str,
                has_date,
                has_price,
                ignore_price,
                has_attendee,
                has_qty,
            )

            if not (has_date and has_price):
                if allow_fallback_session and has_price:
                    self.logger.warning(
                        "提交页场次文字与预期词条不完全一致 (date_ok=%s)，已启用兜底策略继续提交订单！",
                        has_date,
                    )
                else:
                    shot = save_annotated_screenshot(snap, self.screenshot_dir, f"verify_mismatch_{date_str}")
                    raise SafetyStopError(
                        f"提交前核对未通过 (date_ok={has_date}, price_ok={has_price}, qty1_ok={has_qty})，拒绝提交 | 截图: {shot}"
                    )
            if not has_qty:
                self.logger.warning(
                    "提交页未直接识别到数量1标记（部分页面仅显示总价 ¥108），已结合票价核对继续。"
                )

            self.clicker.click_element(
                snap,
                submit_el,
                action=f"submit_order_{date_str}",
                offset_x=int(submit_cfg.get("offset_x", 0)),
                offset_y=int(submit_cfg.get("offset_y", 0)),
            )
            self.state_store.mark_date(date_str, "SUBMITTED", note="已点击提交订单")
            submitted = True
            break

        if not submitted:
            raise SafetyStopError(f"等待提交订单按钮超时 ({date_str})。")

        # 阶段 4: 等待进入待支付/支付页面，到达后立刻停止点击
        pay_deadline = time.monotonic() + self.step_timeout
        while time.monotonic() < pay_deadline:
            snap = self._refresh_window_and_snapshot()
            self._guard_snapshot(snap, f"wait_payment_{date_str}")
            pay_hit = self._is_payment_page(snap)
            if pay_hit:
                self._handle_payment_reached(snap, date_str, pay_hit.text)
                return True
            time.sleep(self.poll_interval)

        snap = self._refresh_window_and_snapshot()
        shot = save_annotated_screenshot(snap, self.screenshot_dir, f"after_submit_unknown_{date_str}")
        raise SafetyStopError(
            f"点击提交订单后未在 {self.step_timeout}s 内识别到待支付页面，请人工核查 | 截图: {shot}"
        )

    def _pull_down_refresh(self, win: WindowInfo, attempt: int) -> None:
        """在小程序窗口中执行一次温和下拉刷新，防止开售瞬间页面未自动刷新状态。"""
        self.stop_monitor.check()
        bring_window_to_front(win, self.logger)
        wl, wt, wr, wb = win.rect
        cx = (wl + wr) // 2
        y_start = int(wt + (wb - wt) * 0.28)
        y_end = int(wt + (wb - wt) * 0.62)
        self.logger.info("开售后未检测到可买按钮，执行第 %d 次下拉刷新: (%d,%d)->(%d,%d)", attempt, cx, y_start, cx, y_end)
        win32api.SetCursorPos((cx, y_start))
        time.sleep(0.02)
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, cx, y_start, 0, 0)
        for step in range(1, 7):
            ny = int(y_start + (y_end - y_start) * (step / 6.0))
            win32api.SetCursorPos((cx, ny))
            time.sleep(0.025)
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, cx, y_end, 0, 0)
        time.sleep(0.25)

    def _select_saved_attendee(self, attendee_name: str, date_str: str) -> bool:
        """在“常用观演人”页面勾选已保存的预设观演人并点击右下角“确认”。"""
        deadline = time.monotonic() + 8.0
        picked = False
        while time.monotonic() < deadline:
            snap = self._refresh_window_and_snapshot()
            self._guard_snapshot(snap, f"pick_attendee_{date_str}")

            if not picked:
                person_el = find_matching_element(
                    snap,
                    keywords=[attendee_name],
                    min_confidence=0.55,
                    region_ratio=[0.0, 0.08, 0.90, 0.78],
                )
                if person_el:
                    self.clicker.click_element(snap, person_el, action=f"pick_attendee_{date_str}")
                    picked = True
                    time.sleep(self.timings["after_attendee_pick_wait"])
                    continue
            else:
                confirm_el = find_matching_element(
                    snap,
                    keywords=["确认", "确定"],
                    min_confidence=0.55,
                    region_ratio=[0.45, 0.80, 1.0, 1.0],
                )
                if confirm_el:
                    self.clicker.click_element(snap, confirm_el, action=f"confirm_attendee_{date_str}")
                    return True
            time.sleep(self.poll_interval)
        return False

    def _handle_payment_reached(
        self, snap: ScreenSnapshot, date_str: str, trigger_text: str
    ) -> None:
        order_id = extract_order_id(snap)
        shot = save_annotated_screenshot(snap, self.screenshot_dir, f"PENDING_PAYMENT_{date_str}")
        self.state_store.mark_date(
            date_str,
            "PENDING_PAYMENT",
            order_id=order_id,
            screenshot=str(shot),
            note=f"已到达待支付页面 (触发词: {trigger_text})",
        )
        msg = (
            f"场次 {date_str} 已到达待支付页面！程序绝不点击支付，也不关闭小程序。\n"
            f"识别订单号: {order_id or '未在当前画面直接识别到（请看截图/页面）'}\n"
            f"截图路径: {shot}\n"
            f"状态: 等待付款（可通知朋友接管付款）"
        )
        self.logger.info("==========================================")
        self.logger.info(msg)
        self.logger.info("==========================================")
        self.notifier.alert(f"抢票成功 - 等待付款 ({date_str})", msg, critical=False)

    def _try_navigate_back_for_next_order(self) -> bool:
        back_cfg = self.cfg.get("ui_elements", {}).get("back_button", {})
        buy_cfg = self.cfg.get("ui_elements", {}).get("buy_button", {})

        for attempt in range(1, 3):
            snap = self._refresh_window_and_snapshot()
            # 如果已经回到活动详情页（看到“立即购买”按钮且不在支付页），直接返回 True
            if not self._is_payment_page(snap):
                buy_el = find_matching_element(
                    snap,
                    keywords=buy_cfg["keywords"],
                    min_confidence=self.min_conf,
                    exclude_keywords=buy_cfg.get("exclude_keywords", []),
                    region_ratio=buy_cfg.get("region_ratio"),
                )
                if buy_el:
                    self.logger.info("已成功返回活动页，准备继续购买第二笔订单。")
                    return True

            back_el = find_matching_element(
                snap,
                keywords=back_cfg.get("keywords", ["<", "返回"]),
                min_confidence=0.55,
                region_ratio=[0.0, 0.0, 0.25, 0.15],
            )
            if back_el:
                self.clicker.click_element(
                    snap,
                    back_el,
                    action=f"navigate_back_{attempt}",
                    offset_x=int(back_cfg.get("offset_x", 0)),
                    offset_y=int(back_cfg.get("offset_y", 0)),
                )
            else:
                rel = back_cfg.get("fallback_relative_pos")
                if rel and isinstance(rel, list) and len(rel) == 2:
                    self.clicker.click_relative(
                        snap,
                        (float(rel[0]), float(rel[1])),
                        action=f"navigate_back_rel_{attempt}",
                        offset_x=int(back_cfg.get("offset_x", 0)),
                        offset_y=int(back_cfg.get("offset_y", 0)),
                    )
                else:
                    self.logger.warning("未识别到左上角返回按钮，停止继续尝试第二笔。")
                    return False

            time.sleep(self.timings["after_back_click_wait"])

        # 点击返回后再做一次确认
        snap = self._refresh_window_and_snapshot()
        return not bool(self._is_payment_page(snap))

    # -------------------------------------------------------------------------
    # 主调度入口（--arm / --dry-run）
    # -------------------------------------------------------------------------
    def run(self, armed: bool) -> int:
        self.stop_monitor.start()
        keep_awake = bool(self.cfg.get("safety", {}).get("keep_awake", True))

        with KeepAwakeManager(keep_awake, self.logger):
            try:
                self.logger.info("程序启动 | 模式: %s", "DRY-RUN" if self.dry_run else ("ARMED" if armed else "IMMEDIATE"))
                self.logger.info(
                    "一键紧急停止方式: 按下 [%s] / 创建文件 [%s] / 鼠标移至左上角",
                    self.stop_monitor.hotkey,
                    self.stop_monitor.stop_file.name,
                )

                # 启动时自检
                ok, _ = self.run_pre_sale_check("startup")
                if not ok:
                    return 2

                # 如果是 --dry-run 且未 --arm，直接做一次当前页面 Dry-Run 模拟
                if self.dry_run and not armed:
                    return self._run_dry_run_inspection()

                # 等待至开售前，并在 T-10m、T-1m 各做一次自检
                check_mins = sorted(
                    [int(m) for m in self.cfg.get("pre_checks", {}).get("check_minutes_before", [10, 1])],
                    reverse=True,
                )
                done_checks: set[int] = set()
                poll_start_ts = self.sale_time.timestamp() - self.pre_poll_seconds
                last_heartbeat = 0.0

                while True:
                    self.stop_monitor.check()
                    now_ts = time.time()
                    remain_sale = self.sale_time.timestamp() - now_ts
                    remain_poll = poll_start_ts - now_ts

                    if remain_poll <= 0:
                        self.logger.info(
                            "已到达高频检测时间点 (%s)，开始状态机轮询！",
                            format_dual_time(),
                        )
                        # 开售前立刻将目标小程序置顶并置于最前台，防止挂机期间其他弹窗遮挡
                        win_cfg = self.cfg.get("window", {})
                        pre_win = find_target_window(
                            win_cfg.get("title_keywords", ["小芒"]),
                            win_cfg.get("class_name_filter", ""),
                        )
                        if pre_win and not pre_win.is_minimized:
                            self._cached_win = pre_win
                            if win_cfg.get("topmost_during_poll", True) and not self.dry_run:
                                set_window_topmost(pre_win, True, self.logger)
                            bring_window_to_front(pre_win, self.logger)
                        break

                    for m in check_mins:
                        if m not in done_checks and remain_sale <= m * 60:
                            done_checks.add(m)
                            chk_ok, _ = self.run_pre_sale_check(f"T-{m}min")
                            if not chk_ok:
                                return 2

                    if time.monotonic() - last_heartbeat >= 30:
                        self.logger.info(
                            "等待开售中... 距离 18:00(北京时间) 还有 %.1f 秒 | %s",
                            remain_sale,
                            format_dual_time(),
                        )
                        last_heartbeat = time.monotonic()

                    time.sleep(min(0.5, max(0.05, remain_poll)))

                # 到点后执行两笔订单状态机
                orders_cfg = self.cfg.get("orders", {})
                order_mode = str(orders_cfg.get("order_mode", "serial")).lower()
                continue_second = bool(orders_cfg.get("continue_second_order_if_allowed", True))
                targets = orders_cfg.get("targets", [])
                self.logger.info("订单模式: %s | 计划场次数: %d", order_mode, len(targets))

                completed_count = 0
                for idx, target in enumerate(targets):
                    try:
                        success = self._execute_single_order(target)
                        if success:
                            completed_count += 1
                    except UnpaidLimitError as exc:
                        self.logger.warning("平台限制多笔待支付: %s", exc)
                        self.notifier.alert(
                            "等待付款 - 平台限制第二笔待支付",
                            f"第一笔已进入待支付，第二笔 ({target['date']}) 触发平台限制，已停止且不会重复提交。\n详情: {exc}",
                            critical=False,
                        )
                        return 0

                    # 判断是否继续第二笔
                    has_next = idx + 1 < len(targets)
                    if not has_next:
                        if bool(orders_cfg.get("exit_to_event_after_last_order", False)) and not self.dry_run:
                            self.logger.info("演练模式：测试点击左上角退出锁单界面返回活动页...")
                            back_ok = self._try_navigate_back_for_next_order()
                            self.logger.info("退出锁单界面结果: %s", "成功回到活动页" if back_ok else "未能回到活动页")
                        break
                    if self.dry_run:
                        break
                    if not continue_second and order_mode == "serial":
                        self.logger.info(
                            "已完成第 1 笔待支付，配置 continue_second_order_if_allowed=false，停留在当前待支付页等待付款。"
                        )
                        break
                    self.logger.info("准备继续尝试下一笔订单 (%s)...", targets[idx + 1]["date"])
                    if not self._try_navigate_back_for_next_order():
                        break

                self.logger.info("流程结束（已完成待支付订单数: %d）。程序不会关闭微信或小程序窗口。", completed_count)
                return 0

            except EmergencyStopError as exc:
                self.logger.error("程序已被紧急停止: %s", exc)
                self.notifier.alert("小芒购票程序已紧急停止", str(exc), critical=False)
                return 130
            except SafetyStopError as exc:
                self.logger.error("安全保护触发，程序停止: %s", exc)
                self.notifier.alert("小芒购票程序安全停止", str(exc), critical=True)
                return 1
            except Exception as exc:
                self.logger.exception("未预期错误，程序安全停止: %s", exc)
                self.notifier.alert("小芒购票程序异常停止", str(exc), critical=True)
                return 1
            finally:
                if self._cached_win and self.cfg.get("window", {}).get("topmost_during_poll", True):
                    set_window_topmost(self._cached_win, False, self.logger)

    def _run_dry_run_inspection(self) -> int:
        self.logger.info("========== 开始 DRY-RUN 页面模拟（不执行任何真实点击/提交） ==========")
        snap = self._refresh_window_and_snapshot()
        ui = self.cfg["ui_elements"]
        shot = save_annotated_screenshot(snap, self.screenshot_dir, "dryrun_overview")
        self.logger.info("当前页面截图已保存: %s | 识别方式: %s | 元素数: %d", shot, snap.used_backend, len(snap.elements))

        buy_cfg = ui["buy_button"]
        buy_el = find_matching_element(
            snap,
            keywords=buy_cfg["keywords"],
            min_confidence=self.min_conf,
            exclude_keywords=buy_cfg.get("exclude_keywords", []),
            region_ratio=buy_cfg.get("region_ratio"),
        )
        if buy_el:
            self.clicker.click_element(
                snap,
                buy_el,
                action="dryrun_buy_button",
                offset_x=int(buy_cfg.get("offset_x", 0)),
                offset_y=int(buy_cfg.get("offset_y", 0)),
            )
        else:
            self.logger.info(
                "[DRY-RUN] 当前未检测到可购买按钮（开售前显示“预约抢票/去设置”属正常现象，程序已正确忽略排除词）。"
            )

        sku_region = ui.get("sku_panel_region_ratio", [0.0, 0.30, 1.0, 0.92])
        for target in self.cfg.get("orders", {}).get("targets", []):
            d_el = find_matching_element(
                snap,
                target["date_keywords"],
                min_confidence=self.min_conf,
                exclude_keywords=["~", "～", "至"],
                region_ratio=sku_region,
            )
            p_el = find_matching_element(
                snap,
                target["price_keywords"],
                min_confidence=self.min_conf,
                region_ratio=sku_region,
            )
            self.logger.info(
                "[DRY-RUN] 目标 %s 预检: 日期元素=%s | 票档元素=%s",
                target["date"],
                f"'{d_el.text}' @ ({d_el.screen_x},{d_el.screen_y})" if d_el else "当前页未显示（通常点击购买后出现）",
                f"'{p_el.text}' @ ({p_el.screen_x},{p_el.screen_y})" if p_el else "当前页未显示",
            )

        self.logger.info("========== DRY-RUN 完成，未产生任何点击或下单 ==========")
        return 0


# =============================================================================
# 校准模式 (--calibrate)
# =============================================================================

def run_calibrate(cfg: Dict[str, Any], logger: logging.Logger) -> int:
    logger.info("========== 进入校准模式 (--calibrate) ==========")
    logger.info("当前时间: %s", format_dual_time())

    wx_procs = cfg.get("window", {}).get("wechat_process_names", ["WeChat.exe", "Weixin.exe", "WeChatAppEx.exe"])
    wx_ok, matched_procs = is_wechat_running(wx_procs)
    logger.info("微信进程状态: %s (%s)", "在线" if wx_ok else "未找到", ", ".join(matched_procs))

    all_wins = enumerate_visible_windows()
    logger.info("当前可见窗口列表（含微信/小程序相关优先）:")
    for w in all_wins:
        if any(k in w.title for k in ["微信", "小芒", "WeChat", "Weixin"]) or "Chrome_WidgetWin" in w.class_name:
            logger.info(
                "  [候选窗口] hwnd=%s | title='%s' | class='%s' | rect=%s | min=%s",
                w.hwnd,
                w.title,
                w.class_name,
                w.rect,
                w.is_minimized,
            )

    win_cfg = cfg.get("window", {})
    win = find_target_window(
        win_cfg.get("title_keywords", ["小芒"]),
        win_cfg.get("class_name_filter", ""),
    )

    inspector = ScreenInspector(cfg, logger)
    screenshot_dir = APP_DIR / cfg.get("logging", {}).get("screenshot_dir", "screenshots")
    log_dir = APP_DIR / cfg.get("logging", {}).get("log_dir", "logs")

    if win is None or win.is_minimized:
        logger.warning("未匹配到未最小化的目标小程序窗口，将改为截取主显示器全屏供参考。")
        mon = inspector._sct.monitors[1]
        win = WindowInfo(
            hwnd=0,
            title="PRIMARY_MONITOR_FALLBACK",
            class_name="MONITOR",
            rect=(mon["left"], mon["top"], mon["left"] + mon["width"], mon["top"] + mon["height"]),
            is_minimized=False,
            pid=0,
        )

    # 强制运行一次 OCR 以输出完整文字与坐标
    snap = inspector.inspect(win, force_ocr=True)
    shot = save_annotated_screenshot(snap, screenshot_dir, "calibrate")

    logger.info("校准目标窗口: '%s' | class='%s' | rect=%s", win.title, win.class_name, win.rect)
    logger.info("校准标注截图: %s", shot)
    logger.info("共识别到 %d 个 OCR 文本块:", len(snap.elements))

    report_items = []
    for idx, el in enumerate(snap.elements):
        safe_txt = redact_sensitive_text(el.text)
        logger.info(
            "  #%02d | text='%s' | conf=%.2f | screen=(%d,%d) | rel=(%.3f,%.3f)",
            idx,
            safe_txt,
            el.confidence,
            el.screen_x,
            el.screen_y,
            el.rel_x,
            el.rel_y,
        )
        report_items.append(
            {
                "index": idx,
                "text": safe_txt,
                "confidence": round(el.confidence, 4),
                "screen_center": [el.screen_x, el.screen_y],
                "relative_pos": [round(el.rel_x, 4), round(el.rel_y, 4)],
                "bbox_crop": list(el.bbox_crop),
            }
        )

    report = {
        "timestamp": format_dual_time(),
        "window": {
            "hwnd": win.hwnd,
            "title": win.title,
            "class_name": win.class_name,
            "rect": list(win.rect),
        },
        "screenshot": str(shot),
        "elements": report_items,
    }
    ts = now_bj().strftime("%Y%m%d_%H%M%S")
    report_path = log_dir / f"calibrate_{ts}.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    logger.info("校准 JSON 报告已保存: %s", report_path)
    logger.info("========== 校准完成，请对照截图和上方坐标微调 config.yaml ==========")
    return 0


# =============================================================================
# 交互式配置向导 (--setup) 与快捷参数覆盖
# =============================================================================

def normalize_sale_time_input(raw: str) -> str:
    s = raw.strip().replace("/", "-")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}", s):
        s = s.replace(" ", "T") + ":00+08:00"
    elif re.fullmatch(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}", s):
        s = s.replace(" ", "T") + "+08:00"
    elif re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}", s):
        s = s + "+08:00"
    parse_sale_time(s)  # 校验格式合法
    return s


def build_session_target(raw_session: str, price_kws: List[str]) -> Dict[str, Any]:
    label = raw_session.strip()
    kws: List[str] = []

    def _add(k: str) -> None:
        k = k.strip()
        if k and k not in kws:
            kws.append(k)

    _add(label)
    for token in re.split(r"[\s/|｜]+", label):
        if len(token) >= 2:
            _add(token)

    # 自动补充常见日期写法变体（如 2026-12-26 -> 2026.12.26 / 12月26日 / 12.26 / 26日）
    m_ymd = re.search(r"(\d{4})[.\-/年](\d{1,2})[.\-/月](\d{1,2})", label)
    if m_ymd:
        y, mo, d = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        date_id = f"{y:04d}-{mo:02d}-{d:02d}"
        _add(f"{y:04d}.{mo:02d}.{d:02d}")
        _add(f"{y:04d}-{mo:02d}-{d:02d}")
        _add(f"{mo}月{d}日")
        _add(f"{mo:02d}.{d:02d}")
        _add(f"{mo:02d}-{d:02d}")
        _add(f"{d}日")
    else:
        m_md = re.search(r"(\d{1,2})[.\-/月](\d{1,2})", label)
        if m_md:
            mo, d = int(m_md.group(1)), int(m_md.group(2))
            date_id = f"{mo:02d}-{d:02d}"
            _add(f"{mo}月{d}日")
            _add(f"{mo:02d}.{d:02d}")
            _add(f"{mo:02d}-{d:02d}")
            _add(f"{d}日")
        else:
            date_id = re.sub(r"[^\w\u4e00-\u9fa5\-]+", "_", label)[:24] or "session"

    return {
        "date": date_id,
        "date_keywords": kws,
        "price_keywords": price_kws or ["¥108", "108"],
        "quantity": 1,
    }


def apply_cli_overrides(cfg: Dict[str, Any], args: argparse.Namespace, logger: logging.Logger) -> None:
    if getattr(args, "event", None):
        ev_name = args.event.strip()
        cfg["event"]["name"] = ev_name
        id_kws = cfg.setdefault("ui_elements", {}).setdefault("page_identity", {}).setdefault("keywords", [])
        if ev_name not in id_kws:
            id_kws.insert(0, ev_name)
        logger.info("[参数覆盖] 活动名称: %s", ev_name)

    if getattr(args, "sale_time", None):
        iso = normalize_sale_time_input(args.sale_time)
        cfg["event"]["sale_start_time"] = iso
        logger.info("[参数覆盖] 开售时间: %s", iso)

    if getattr(args, "sessions", None):
        parts = [p.strip() for p in re.split(r"[,，;；]+", args.sessions) if p.strip()]
        if parts:
            cfg["orders"]["targets"] = [build_session_target(p, []) for p in parts]
            cfg["orders"]["continue_second_order_if_allowed"] = len(parts) > 1
            logger.info("[参数覆盖] 抢票场次 (%d 笔): %s", len(parts), parts)

    if getattr(args, "attendee", None):
        cfg["orders"]["attendee_name"] = args.attendee.strip()
        logger.info("[参数覆盖] 观演人姓名: %s", cfg["orders"]["attendee_name"])


def run_setup_wizard(config_path: Path, cfg: Dict[str, Any], logger: logging.Logger) -> int:
    print("\n================ 田问 · 小芒抢票工具 - 新活动配置向导 ================")
    print("直接回车可保留 [方括号] 里的当前值。\n")

    cur_name = cfg.get("event", {}).get("name", "")
    new_name = input(f"1. 活动名称（用于页面校验） [{cur_name}]: ").strip() or cur_name

    cur_time = cfg.get("event", {}).get("sale_start_time", "2027-01-01T18:00:00+08:00")
    while True:
        raw_time = input(
            f"2. 开售时间（北京时间 YYYY-MM-DD HH:MM:SS，自动按 +08:00 换算） [{cur_time}]: "
        ).strip()
        try:
            new_time = normalize_sale_time_input(raw_time) if raw_time else cur_time
            dt = parse_sale_time(new_time)
            print(f"   -> 已换算: {format_dual_time(dt)}")
            break
        except Exception as exc:
            print(f"   [格式有误] {exc}，请按例如 2027-01-10 18:00:00 输入。")

    cur_sessions = ", ".join(t.get("date_keywords", [t.get("date", "")])[0] for t in cfg.get("orders", {}).get("targets", []))
    raw_sessions = input(
        f"3. 场次关键词（多场次用逗号分隔，例如 12月26日 day1, 12月27日 day2） [{cur_sessions}]: "
    ).strip()

    raw_price = input(
        "4. 票档/价格关键词（留空=不限票档，能抢到就行；多个用逗号分隔） [留空=不限]: "
    ).strip()
    if raw_price:
        price_kws = [p.strip() for p in re.split(r"[,，]+", raw_price) if p.strip()]
        ignore_price = False
    else:
        price_kws = ["¥108", "108"]
        ignore_price = True

    cur_attendee = cfg.get("orders", {}).get("attendee_name", "")
    new_attendee = input(f"5. 常用观演人姓名（需提前在小芒里保存好，留空则不自动勾选） [{cur_attendee}]: ").strip()
    if not new_attendee:
        new_attendee = cur_attendee

    if raw_sessions:
        session_list = [p.strip() for p in re.split(r"[,，;；]+", raw_sessions) if p.strip()]
        targets = [build_session_target(s, price_kws) for s in session_list]
    else:
        targets = cfg.get("orders", {}).get("targets", [])
        if raw_price:
            for t in targets:
                t["price_keywords"] = price_kws

    cur_profile = cfg.get("speed", {}).get("profile", "balanced")
    print("6. 速度档位选择：")
    print("   - conservative (稳健): 适合网络偏慢/首次测试，留足页面加载时间")
    print("   - balanced     (标准): 默认推荐，速度与稳定性兼顾（约 2~3 秒）")
    print("   - turbo        (极速): 极限压缩等待（约 1.2~1.8 秒）；务必先在小芒“抢票攻略”里预选好观演人且使用稳定高速网络！")
    raw_profile = input(f"   请选择速度档位 (conservative / balanced / turbo) [{cur_profile}]: ").strip().lower()
    new_profile = raw_profile if raw_profile in SPEED_PROFILES else cur_profile

    if len(targets) > 1:
        multi_ans = input("7. 第一张锁单后，是否自动点左上角 < 返回继续抢下一张？(Y/n) [Y]: ").strip().lower()
        continue_multi = multi_ans != "n"
    else:
        continue_multi = False

    cfg["event"]["name"] = new_name
    cfg["event"]["sale_start_time"] = new_time
    cfg.setdefault("speed", {})["profile"] = new_profile
    cfg["orders"]["targets"] = targets
    cfg["orders"]["ignore_price_tier"] = ignore_price
    cfg["orders"]["allow_fallback_default_session"] = True
    cfg["orders"]["attendee_name"] = new_attendee
    cfg["orders"]["continue_second_order_if_allowed"] = continue_multi

    # 更新页面身份校验词：保留通用词 + 新活动名关键词
    identity_kws = [new_name]
    for tok in re.split(r"[\s\-_/|（）()]+", new_name):
        if len(tok) >= 2 and tok not in identity_kws:
            identity_kws.append(tok)
    for common_kw in ["预约抢票", "去设置", "立即购买", "立即抢票", "抢票攻略", "实名制购票"]:
        if common_kw not in identity_kws:
            identity_kws.append(common_kw)
    cfg["ui_elements"]["page_identity"]["keywords"] = identity_kws
    cfg["ui_elements"]["page_identity"]["min_match_count"] = 2

    config_path.write_text(
        yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8"
    )
    logger.info("新活动配置已保存到: %s", config_path)

    reset_ans = input("7. 是否清空旧的订单防重记录 (state/order_state.json)？(Y/n) [Y]: ").strip().lower()
    if reset_ans != "n":
        state_path = APP_DIR / cfg.get("safety", {}).get("state_file", "state/order_state.json")
        OrderStateStore(state_path, logger).reset()

    print("\n[OK] 配置完成！下一步建议：")
    print("  1) 打开微信小芒的目标活动页，运行模拟自检: .\\.venv\\Scripts\\python.exe main.py --dry-run")
    print("  2) 自检通过后运行正式挂机:                 .\\.venv\\Scripts\\python.exe main.py --arm")
    print("  3) 如需定时自动拉起，运行计划任务脚本:     .\\register_task.ps1\n")
    return 0


# =============================================================================
# CLI 参数解析与入口
# =============================================================================

def load_config(config_path: Path) -> Dict[str, Any]:
    if not config_path.exists():
        raise FileNotFoundError(f"配置文件不存在: {config_path}")
    with config_path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="小芒电商 Windows 微信桌面端个人购票 UI 自动化工具（通用可复用版）"
    )
    parser.add_argument(
        "--config",
        type=str,
        default=str(APP_DIR / "config.yaml"),
        help="配置文件路径（默认: config.yaml）",
    )
    parser.add_argument(
        "--setup",
        action="store_true",
        help="交互式配置向导：一步步填写新活动名称、开售时间、场次关键词和观演人",
    )
    parser.add_argument(
        "--arm",
        action="store_true",
        help="立即启动，完成开售前自检并等待至预设开售时间",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="干跑模式：只识别页面并输出将要点击的位置，绝不真实点击或提交订单",
    )
    parser.add_argument(
        "--calibrate",
        action="store_true",
        help="校准模式：截取当前窗口，输出窗口信息、OCR 文字和坐标，并生成标注图",
    )
    parser.add_argument(
        "--reset-state",
        action="store_true",
        help="重置本地幂等订单状态文件（更换新活动或重新测试时使用）",
    )
    parser.add_argument(
        "--event",
        type=str,
        default="",
        help="临时覆盖活动名称（不改写 config.yaml）",
    )
    parser.add_argument(
        "--sale-time",
        type=str,
        default="",
        help="临时覆盖开售时间（北京时间，例如 '2027-01-10 18:00:00'）",
    )
    parser.add_argument(
        "--sessions",
        type=str,
        default="",
        help="临时覆盖场次关键词，多场次用逗号分隔（例如 '12月26日 day1, 12月27日 day2'）",
    )
    parser.add_argument(
        "--attendee",
        type=str,
        default="",
        help="临时覆盖常用观演人姓名",
    )
    return parser.parse_args()


def print_banner() -> None:
    if os.environ.get("TIANWEN_SKIP_BANNER") == "1":
        return
    try:
        from matrix_ui import print_matrix_banner

        print_matrix_banner(animate=False)
    except Exception:
        print("=== TIANWEN | 田问 · 小芒抢票工具 ===")


def main() -> int:
    enable_dpi_awareness()
    print_banner()
    args = parse_args()
    config_path = Path(args.config)
    cfg = load_config(config_path)

    log_dir = APP_DIR / cfg.get("logging", {}).get("log_dir", "logs")
    level = cfg.get("logging", {}).get("level", "INFO")
    logger, log_file = setup_logging(log_dir, level)
    logger.info("日志文件: %s", log_file)

    if args.setup:
        return run_setup_wizard(config_path, cfg, logger)

    apply_cli_overrides(cfg, args, logger)

    if args.reset_state:
        state_path = APP_DIR / cfg.get("safety", {}).get("state_file", "state/order_state.json")
        OrderStateStore(state_path, logger).reset()
        if not (args.arm or args.dry_run or args.calibrate):
            return 0

    if args.calibrate:
        return run_calibrate(cfg, logger)

    if not args.arm and not args.dry_run:
        logger.info("未指定模式，默认以 --dry-run 安全模式运行。如需配置新活动请用 --setup，正式挂机请用 --arm。")
        args.dry_run = True

    bot = XiaomangTicketBot(cfg, dry_run=args.dry_run, logger=logger)
    return bot.run(armed=args.arm)


if __name__ == "__main__":
    sys.exit(main())
