#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
桌面提醒工具（v1.7.0 · Windows 免安装版）

功能：
- 一条条录入提醒内容，不限条数（无上限）、不限字数；每条自动记录输入日期，导出时单列保存
- 所有运行文件集中在同一文件夹，整个文件夹可复制到其他位置直接使用
- 三种状态：待办中 / 办理中 / 已完成，不同颜色标注
- 工作日工作时段（默认周一至周五 8:30—17:00，可在“工作时段”里自主设置工作日和起止时间）
  每 10 分钟只闪烁提醒一条内容（全系统同一时段只闪一条，且两次闪烁至少间隔 3 分钟，
  多副本/重启/时钟校准/休眠补查/旧进程残留都不会连弹），按录入顺序逐条轮流，每条按序号使用不同颜色；未完成才提醒
- 一轮内每条未完成提醒只闪一次：该条 60 秒内没被处理就自动停止闪烁并退出，到下一个 10 分钟时段闪下一条；
  没处理的内容留在清单里，等这一轮全部走完后的下一轮再提醒，本轮内不插队重复；轮次进度写入数据文件，
  退出重开/重启电脑也接着走，不会把上一轮没处理的过程从头再演一遍
- 提醒内容和编辑内容默认全部保存：停止输入约 1.2 秒自动写回并落盘，编辑框失焦、隐藏主窗、退出前也会保存；
  取消编辑回滚到原文
- 已完成提醒满 1 天后弹窗提示：可【导出已完成】（进入导出窗，默认只勾选满 1 天的已完成条目，
  可选范围 / 字段明细 / 导出后是否删除 / 保存文件夹）、【在应用内删除】（确认后仅删这些满 1 天的已完成条目）、
  【稍后再说】（24 小时后再提示）
- 内容里写了时间要求（如“今天下午3点前”“18:00”“周五前”“下班前”）时，
  离截止时间越近闪烁颜色越亮；截止前最后一次提醒会播放系统提示音
- 闪烁条点击后只显示这一条提醒内容，点“更多”再展开全部提醒列表
- 平时隐藏到后台；配色跟随系统深浅色（自动识别 Windows / macOS / Linux 桌面主题）
- 字体、缩放、深浅色、提示音、打开文件夹均自动适应当前系统，复制到别的电脑即可使用
- 闪烁条与单条提醒窗正文较长时，可用鼠标滚轮上下滑动查看全部（按钮始终可见）
- 数据保存位置可自定义：运行期间可在“数据位置”里随时更改文件夹，选择文件夹时路径后可直接“新建文件夹”，立即迁移并记住
- 提醒内容支持一键清除全部（点清单上方“一键清除”，确认后清空并保存）
- 支持导入提醒：可使用本应用导出的 Markdown/CSV/TXT 文件（自动识别），也可用纯文本一行一条；导入后全部默认“待办中”，
  导入窗内置“生成模板”，一键在桌面生成纯文本与导出格式两份模板；点底栏“导入”“导出”都会先弹出统一的路径选择对话框
- 导入文件、导出文件夹、数据位置与新建文件夹共用同一套路径选择对话框，可在整个电脑范围内自由选择：
  路径框直接输入任意文件/文件夹路径（根目录、其它分区、U 盘、隐藏文件夹），下拉菜单列出所有磁盘/挂载点，
  可切换显示隐藏文件夹，新建文件夹在当前所在目录创建
- 导出仅限「已完成」事项：主界面底栏「导出」与「已完成提醒已满 1 天」弹窗共用同一导出窗，
  可选导出范围（全部已完成 / 仅满 1 天 / 手动勾选）、导出后是否在应用内删除、导出字段明细，
  并通过统一路径选择窗自选保存文件夹；主窗标题栏显示当前版本号

运行：在 Windows 7 SP1 / 8 / 10 / 11 下直接双击 "桌面提醒工具.exe"（免安装，无需先装 Python）
数据文件：默认同 exe 目录 reminders_data.json，可在程序内改到任意文件夹（含全部条数与编辑内容）
Windows 说明：exe 放在只读目录（如 Program Files）时，配置与数据自动改存到 %APPDATA%\桌面提醒工具
"""

import csv
import datetime
import hashlib
import io
import json
import math
import os
import re
import shutil
import signal
import socket
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import tkinter.font as tkfont
from collections import deque
from tkinter import messagebox, ttk
from uuid import uuid4

APP_VERSION = "1.7.0"      # 当前应用版本号，显示在标题栏与启动日志中


def _app_base_dir():
    """确定程序所在文件夹：源码运行时取脚本目录；PyInstaller 冻结后取 exe 所在目录。"""
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.realpath(sys.executable))
        try:
            probe = os.path.join(exe_dir, ".reminder_probe_%d" % os.getpid())
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(probe)
            return exe_dir
        except OSError:
            # exe 放在只读目录（如 Program Files）时，配置与数据改存到用户目录
            fallback = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"),
                                    "桌面提醒工具")
            os.makedirs(fallback, exist_ok=True)
            return fallback
    return os.path.dirname(os.path.realpath(__file__))


def _system_desktop_dir():
    """当前系统的“桌面”文件夹：Windows 取注册表中的真实桌面（兼容 OneDrive 重定向）。"""
    if sys.platform.startswith("win"):
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            # CSIDL_DESKTOPDIRECTORY = 0x10
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:
                if os.path.isdir(buf.value):
                    return buf.value
        except Exception:
            pass
    home = os.path.expanduser("~")
    for name in ("桌面", "Desktop"):
        q = os.path.join(home, name)
        if os.path.isdir(q):
            return q
    return home


BASE_DIR = _app_base_dir()   # 整个文件夹可随意复制到别处使用
LIB_DIR = os.path.join(BASE_DIR, "libs")   # 随程序附带的纯 Python D-Bus 库（jeepney）
DATA_LOCATION_FILE = os.path.join(BASE_DIR, "data_location.json")   # 记录自定义数据文件夹（默认位置时不存在）


def _resolve_data_dir():
    """确定数据文件夹：环境变量 > 自定义位置指针 > 应用文件夹。"""
    env = os.environ.get("REMINDER_DATA_DIR", "").strip()
    if env:
        return os.path.abspath(os.path.expanduser(env))
    try:
        with open(DATA_LOCATION_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        p = str(cfg.get("data_dir") or "").strip()
        if p:
            p = os.path.abspath(os.path.expanduser(p))
            if os.path.isdir(p):
                return p
            try:
                os.makedirs(p, exist_ok=True)
                return p
            except OSError:
                pass
    except Exception:
        pass
    return BASE_DIR


DATA_DIR = _resolve_data_dir()
DATA_FILE = os.path.join(DATA_DIR, "reminders_data.json")
RUNTIME_LOG_FILE = os.path.join(DATA_DIR, "提醒运行日志.log")


def runtime_log(msg):
    """把关键调度动作写进数据文件夹的“提醒运行日志.log”（最多保留约 300 行），方便核对每次弹没弹、为什么弹。"""
    if os.environ.get("REMINDER_NO_LOG"):
        return
    try:
        os.makedirs(os.path.dirname(RUNTIME_LOG_FILE) or ".", exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(RUNTIME_LOG_FILE, "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (ts, msg))
        if os.path.getsize(RUNTIME_LOG_FILE) > 200 * 1024:
            with open(RUNTIME_LOG_FILE, "r", encoding="utf-8", errors="ignore") as f:
                lines = f.readlines()[-300:]
            with open(RUNTIME_LOG_FILE, "w", encoding="utf-8") as f:
                f.writelines(lines)
    except Exception:
        pass


def _default_export_dir():
    env = os.environ.get("REMINDER_EXPORT_DIR")
    if env:
        return env
    desk = _system_desktop_dir()
    if desk and os.path.isdir(desk):
        return os.path.join(desk, "提醒导出")
    return os.path.join(BASE_DIR, "提醒导出")


DEFAULT_EXPORT_DIR = _default_export_dir()
# 单实例套接字按程序所在文件夹区分：复制出去的副本可独立运行、互不干扰
_APP_TAG = hashlib.md5(BASE_DIR.encode("utf-8")).hexdigest()[:8]
SOCK_PATH = os.path.join(tempfile.gettempdir(), f"desktop_reminder_v1_{_APP_TAG}.sock")
IPC_PORT_PATH = os.path.join(tempfile.gettempdir(), f"desktop_reminder_v1_{_APP_TAG}.port")
INSTANCE_LOCK_PATH = os.path.join(tempfile.gettempdir(), f"desktop_reminder_v1_{_APP_TAG}.pid")
_instance_lock_fd = None


def _win_query_process(pid):
    """Windows 下查询进程是否存活及其可执行文件名；返回 (alive, image_basename)。

    注意：Windows 的 os.kill(pid, 0) 不是“探测”，会真的去结束进程，绝对不能用。
    """
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.windll.kernel32
    k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    k32.OpenProcess.restype = wintypes.HANDLE
    k32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    k32.GetExitCodeProcess.restype = wintypes.BOOL
    k32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD,
                                               wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
    k32.QueryFullProcessImageNameW.restype = wintypes.BOOL
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.CloseHandle.restype = wintypes.BOOL
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    STILL_ACTIVE = 259
    h = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not h:
        # 拒绝访问（错误码 5）说明进程存在，只是权限不够读详情
        return (k32.GetLastError() == 5, "")
    try:
        code = wintypes.DWORD(0)
        if not k32.GetExitCodeProcess(h, ctypes.byref(code)) or code.value != STILL_ACTIVE:
            return (False, "")
        buf = ctypes.create_unicode_buffer(1024)
        n = wintypes.DWORD(1024)
        image = ""
        if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)):
            image = os.path.basename(buf.value)
        return (True, image)
    finally:
        k32.CloseHandle(h)


def _pid_is_alive(pid):
    """判断 pid 对应的进程是否还在（跨平台安全实现）。"""
    if not pid or pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if IS_WIN:
        try:
            return _win_query_process(pid)[0]
        except Exception:
            return False
    # Linux：僵尸进程（已退出待回收）不算活着
    try:
        with open("/proc/%d/stat" % pid, "rb") as f:
            st = f.read().decode("utf-8", "ignore")
        rp = st.rfind(")")
        if rp != -1 and st[rp + 1:].strip().startswith("Z"):
            return False
    except OSError:
        pass
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def acquire_instance_lock():
    """本文件夹的实例锁：防止同时双击/开机自启抢跑，同时跑出多个副本各自弹提醒。"""
    global _instance_lock_fd
    for _ in range(3):
        try:
            fd = os.open(INSTANCE_LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_RDWR, 0o600)
        except FileExistsError:
            pid = None
            try:
                with open(INSTANCE_LOCK_PATH, "r", encoding="utf-8") as f:
                    pid = int((f.read() or "0").strip() or 0)
            except (OSError, ValueError):
                pid = None
            alive = _pid_is_alive(pid)
            if alive and IS_WIN and pid != os.getpid():
                # 核对可执行文件名，避免 pid 被别的程序复用时误判为本程序在运行
                try:
                    image = _win_query_process(pid)[1].lower()
                    if image and not any(k in image for k in (
                            "desktop_reminder", "desktopreminder", "python", "桌面提醒工具")):
                        alive = False
                except Exception:
                    pass
            # Linux 下再核对一下命令行，避免 pid 被别的程序复用时误判
            if alive and not IS_WIN and pid != os.getpid():
                try:
                    with open(f"/proc/{pid}/cmdline", "rb") as f:
                        cmd = f.read().decode("utf-8", "ignore")
                    if cmd and os.path.basename(os.path.realpath(__file__)) not in cmd \
                            and "桌面提醒工具" not in cmd:
                        alive = False
                except OSError:
                    pass
            if alive:
                return False
            try:
                os.unlink(INSTANCE_LOCK_PATH)
            except OSError:
                time.sleep(0.1)
                continue
            continue
        except OSError:
            return True   # 实在建不了锁文件也不阻塞启动（全局闪烁互斥/时段认领仍在）
        try:
            os.write(fd, str(os.getpid()).encode("utf-8"))
        except OSError:
            pass
        _instance_lock_fd = fd
        return True
    return False


def release_instance_lock():
    global _instance_lock_fd
    fd = _instance_lock_fd
    _instance_lock_fd = None
    if fd is not None:
        try:
            os.close(fd)
        except OSError:
            pass
    try:
        with open(INSTANCE_LOCK_PATH, "r", encoding="utf-8") as f:
            pid = int((f.read() or "0").strip() or 0)
        if pid == os.getpid():
            os.unlink(INSTANCE_LOCK_PATH)
    except (OSError, ValueError):
        pass

# ---- 跨平台与显示适配 ----
IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"
IS_LINUX = not IS_WIN and not IS_MAC
UI_SCALE = 1.0            # 按当前系统的显示缩放比例自动换算（见 apply_ui_scale）

WIN_W_BASE, WIN_H_BASE = 430, 520
FLASH_W_BASE, FLASH_H_BASE = 440, 78
WHEEL_STEP_BASE = 72     # 滚轮每格滚动的像素（约一张卡片高度）
WIN_W, WIN_H = WIN_W_BASE, WIN_H_BASE
FLASH_W, FLASH_H = FLASH_W_BASE, FLASH_H_BASE
WHEEL_STEP = WHEEL_STEP_BASE

PH_TEXT = "记一条提醒，回车添加；Shift+回车换行"


def S(px):
    """按当前系统显示缩放把设计像素换算成实际像素。"""
    try:
        return max(1, int(round(float(px) * UI_SCALE)))
    except Exception:
        return int(px)


def _enable_dpi_awareness():
    """Windows 高分屏下先声明 DPI 感知，Tk 才能拿到真实缩放比例。"""
    if not IS_WIN:
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def compute_ui_scale(root):
    """根据当前系统/显示器的 DPI 计算界面缩放比例（96 DPI 为 1.0）。"""
    if IS_MAC:
        return 1.0       # macOS 由系统按 Retina 处理，保持 1:1 布局
    try:
        dpi = float(root.winfo_fpixels("1i"))
    except Exception:
        dpi = 96.0
    if not (60.0 <= dpi <= 400.0):
        dpi = 96.0
    s = dpi / 96.0
    s = max(0.9, min(2.5, s))
    # Linux 上再叠加系统文字缩放因子（GNOME text-scaling-factor）
    s *= system_text_scale()
    s = max(0.9, min(2.5, s))
    return round(s * 20) / 20.0


def apply_ui_scale(scale):
    """应用缩放比例，并同步所有按设计尺寸定义的全局像素常量。"""
    global UI_SCALE, WIN_W, WIN_H, FLASH_W, FLASH_H, WHEEL_STEP
    UI_SCALE = float(scale)
    WIN_W, WIN_H = S(WIN_W_BASE), S(WIN_H_BASE)
    FLASH_W, FLASH_H = S(FLASH_W_BASE), S(FLASH_H_BASE)
    WHEEL_STEP = S(WHEEL_STEP_BASE)

# ---- 定时提醒规则 ----
REMIND_EVERY_MIN = 10          # 每 10 分钟提醒一次
WEEKDAY_NAMES = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]   # 0=周一 … 6=周日
DEFAULT_WORK_DAYS = [0, 1, 2, 3, 4]
DEFAULT_WORK_START_MIN = 8 * 60 + 30   # 默认 8:30 开始
DEFAULT_WORK_END_MIN = 17 * 60         # 默认 17:00 结束
WORK_DAYS = list(DEFAULT_WORK_DAYS)    # 当前生效的工作日（可在程序里自主设置）
WORK_START_MIN = DEFAULT_WORK_START_MIN
WORK_END_MIN = DEFAULT_WORK_END_MIN
DUE_SOUND_WINDOW_SEC = 10 * 60  # 截止前最后一次提醒（10 分钟内到期）响系统提示音
URGENCY_WINDOW_SEC = 4 * 3600   # 距截止 4 小时开始逐渐变亮，到期/超时最亮
FLASH_AUTO_STOP_MS = 60000      # 一次闪烁最长持续 60 秒（点击或关闭会提前结束），到点自动收起，不影响下一条
CLEANUP_AFTER_SEC = 24 * 3600      # 已完成提醒满 1 天后提示导出备份并可在应用内删除
CLEANUP_SNOOZE_SEC = 24 * 3600     # 点“稍后再说”后隔 24 小时再提示
CLEANUP_RECHECK_SEC = 30           # 清理检查的节流间隔（秒）

# 每条提醒的专属颜色（按录入序号轮流分配，互不相同）
TASK_PALETTE = [
    "#2563EB",  # 蓝
    "#D97706",  # 琥珀
    "#16A34A",  # 绿
    "#DC2626",  # 红
    "#7C3AED",  # 紫
    "#0891B2",  # 青
    "#DB2777",  # 玫红
    "#65A30D",  # 黄绿
    "#EA580C",  # 橙
    "#4F46E5",  # 靛蓝
]

SYSTEM_SOUNDS = [
    "/usr/share/sounds/freedesktop/stereo/alarm-clock-elapsed.oga",
    "/usr/share/sounds/freedesktop/stereo/complete.oga",
    "/usr/share/sounds/freedesktop/stereo/bell.oga",
]

STATUS_ORDER = ["todo", "doing", "done"]
STATUS_LABEL = {"todo": "待办中", "doing": "办理中", "done": "已完成"}

THEMES = {
    "light": {
        "bg": "#F2F3F5", "panel": "#FFFFFF", "text": "#1D2129", "sub": "#86909C",
        "border": "#E5E6EB", "hover": "#EDF0F3",
        "todo": "#D97706", "todo_bg": "#FDF0DC",
        "doing": "#2563EB", "doing_bg": "#E6F0FF",
        "done": "#16A34A", "done_bg": "#E3F6EC",
        "done_text": "#8A929E",
        "flash_a": "#FFC53D", "flash_b": "#D97706",
        "flash_fg_a": "#1D2129", "flash_fg_b": "#FFFFFF",
        "flash_sub_a": "#4E3A12", "flash_sub_b": "#FDEBD0",
    },
    "dark": {
        "bg": "#17181B", "panel": "#232529", "text": "#E8EAED", "sub": "#9AA0AA",
        "border": "#33363C", "hover": "#2C2F35",
        "todo": "#FBBF24", "todo_bg": "#3A2F16",
        "doing": "#7DB3FF", "doing_bg": "#1B2A45",
        "done": "#4ADE80", "done_bg": "#14301F",
        "done_text": "#8F96A3",
        "flash_a": "#FBBF24", "flash_b": "#B45309",
        "flash_fg_a": "#17181B", "flash_fg_b": "#FFFFFF",
        "flash_sub_a": "#4A3608", "flash_sub_b": "#FDEBD0",
    },
}


def _cmd_out(args, timeout=2):
    try:
        r = subprocess.run(args, capture_output=True, text=True, timeout=timeout)
        if r.returncode == 0:
            return (r.stdout or "").strip()
    except Exception:
        pass
    return ""


def _linux_dark():
    """Linux 桌面（UKUI / GNOME / KDE / GTK）深色判断，返回 (是否深色, 是否读到了设置)。"""
    if shutil.which("gsettings"):
        # 银河麒麟 UKUI
        vals = []
        for key in ("style-name", "widget-theme-name"):
            s = _cmd_out(["gsettings", "get", "org.ukui.style", key])
            if s:
                vals.append(s.lower())
        if vals:
            return (any(("dark" in v or "black" in v) for v in vals), True)
        # GNOME 及其它遵循 gsettings 的桌面
        cs = _cmd_out(["gsettings", "get", "org.gnome.desktop.interface", "color-scheme"])
        if cs:
            return ("prefer-dark" in cs.lower(), True)
        gt = _cmd_out(["gsettings", "get", "org.gnome.desktop.interface", "gtk-theme"])
        if gt:
            return ("dark" in gt.lower(), True)
    # KDE
    try:
        for ver in ("kreadconfig6", "kreadconfig5"):
            if shutil.which(ver):
                cs = _cmd_out([ver, "--group", "General", "--key", "ColorScheme"])
                if cs:
                    return ("dark" in cs.lower(), True)
        kp = os.path.join(os.path.expanduser("~"), ".config", "kdeglobals")
        if os.path.isfile(kp):
            with open(kp, "r", encoding="utf-8", errors="ignore") as f:
                txt = f.read().lower()
            if "colorscheme=" in txt:
                line = txt.split("colorscheme=", 1)[1].splitlines()[0]
                return ("dark" in line, True)
    except Exception:
        pass
    gt = (os.environ.get("GTK_THEME") or "").lower()
    if gt:
        return ("dark" in gt, True)
    return (False, False)


def detect_dark():
    """判断当前系统是否处于深色模式（自动兼容 Windows / macOS / 国产 Linux 桌面）。"""
    try:
        if IS_WIN:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
                v, _ = winreg.QueryValueEx(k, "AppsUseLightTheme")
                return int(v) == 0
        if IS_MAC:
            out = _cmd_out(["defaults", "read", "-g", "AppleInterfaceStyle"], timeout=1.5)
            return "dark" in out.lower()
        dark, ok = _linux_dark()
        return bool(dark and ok)
    except Exception:
        return False


FONT_PREFERENCES = {
    "win32": ["Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "DengXian", "SimHei", "SimSun", "Segoe UI"],
    "darwin": ["PingFang SC", "Hiragino Sans GB", "Heiti SC", "STHeiti", "Songti SC", "Helvetica Neue"],
    "linux": ["Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "Source Han Sans CN",
              "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Droid Sans Fallback", "Noto Sans",
              "DejaVu Sans", "WenQuanYi Bitmap Song", "FangSong Ti", "Song Ti"],
}


def pick_font(root):
    """挑选当前系统自带、适合中文显示的界面字体；换到别的电脑会自动适配。"""
    try:
        fams = list(tkfont.families(root))
    except Exception:
        fams = []
    low = {str(f).lower(): str(f) for f in fams}
    key = "win32" if IS_WIN else ("darwin" if IS_MAC else "linux")
    for cand in FONT_PREFERENCES[key]:
        if cand.lower() in low:
            return low[cand.lower()]
    # 其它常见中文字体兜底
    for kw in ("microsoft yahei", "pingfang", "noto sans cjk", "source han", "wenquanyi",
               "droid sans fallback", "hei", "song", "kai", "fang", "cjk", "han"):
        for lname, real in low.items():
            if kw in lname:
                return real
    # 最后退回系统默认界面字体
    try:
        return tkfont.nametofont("TkDefaultFont").actual("family")
    except Exception:
        return "TkDefaultFont"


def open_folder(path):
    """用当前系统的文件管理器打开文件夹。"""
    path = os.path.abspath(os.path.expanduser(str(path)))
    os.makedirs(path, exist_ok=True)
    if IS_WIN:
        os.startfile(path)  # noqa: S606
        return
    if IS_MAC:
        subprocess.Popen(["open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return
    opener = shutil.which("xdg-open")
    if opener:
        subprocess.Popen([opener, path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return
    gio = shutil.which("gio")
    if gio:
        subprocess.Popen([gio, "open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return
    raise RuntimeError("系统中没有找到可用的文件管理器")


# ---- 系统原生外观探测（主题 / 强调色 / 字号 / 图标主题）----
def system_ttk_theme(root):
    """选当前系统可用的最接近原生的 ttk 主题。"""
    try:
        themes = set(root.tk.call("ttk::themes"))
    except Exception:
        themes = set()
    if IS_WIN:
        for name in ("vista", "xpnative", "winnative", "default", "clam"):
            if name in themes:
                return name
    elif IS_MAC:
        for name in ("aqua", "default", "clam"):
            if name in themes:
                return name
    # Linux 上 Tk 没有 GTK 原生主题引擎，clam 可塑性最好，配色由系统 GTK 主题驱动
    for name in ("clam", "alt", "default", "classic"):
        if name in themes:
            return name
    return "default"


def system_accent_color():
    """读系统强调色，返回 #RRGGBB；取不到返回 None。"""
    if IS_WIN:
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\DWM") as k:
                for val in ("AccentColor", "ColorizationColor"):
                    try:
                        v, _ = winreg.QueryValueEx(k, val)
                        r = v & 0xFF
                        g = (v >> 8) & 0xFF
                        b = (v >> 16) & 0xFF
                        if r or g or b:
                            return "#%02X%02X%02X" % (r, g, b)
                    except OSError:
                        pass
        except Exception:
            pass
        return None
    if IS_MAC:
        s = _cmd_out(["defaults", "read", "-g", "AppleHighlightColor"], timeout=1.5)
        try:
            parts = s.split()
            r, g, b = (int(round(float(x) * 255)) for x in parts[:3])
            return "#%02X%02X%02X" % (r, g, b)
        except Exception:
            pass
        return None
    # Linux：从当前 GTK 主题的 css 里取 @define-color 强调色
    gtk_theme = _cmd_out(["gsettings", "get", "org.gnome.desktop.interface", "gtk-theme"]).strip("'\"")
    ukui_theme = _cmd_out(["gsettings", "get", "org.ukui.style", "widget-theme-name"]).strip("'\"")
    ukui_style = _cmd_out(["gsettings", "get", "org.ukui.style", "style-name"]).strip("'\"")
    ukui_css = "ukui-black" if ("dark" in ukui_style.lower() or detect_dark()) else "ukui-white"
    themes = [t for t in (ukui_css, gtk_theme, ukui_theme, "Adwaita", "Default") if t]
    import re
    pat = re.compile(
        r"@define-color\s+("
        r"(?:theme_)?selected_bg_color\w*|active_bg_color\w*|"
        r"bt_selected_bg_color_ukui|success_color_ukui"
        r")\s*[: ]\s*(#[0-9A-Fa-f]{6})"
    )
    for t in themes:
        for sub in ("gtk-3.0/gtk.css", "gtk-4.0/gtk.css", "gtk-3.0/gtk-dark.css"):
            p = os.path.join("/usr/share/themes", t, sub)
            if not os.path.isfile(p):
                continue
            try:
                with open(p, "r", encoding="utf-8", errors="ignore") as f:
                    txt = f.read()
                for m in pat.finditer(txt):
                    c = m.group(2).upper()
                    if luminance(c) < 0.9:   # 排除近白色
                        return c
            except Exception:
                pass
    return None


def system_text_scale():
    """系统文字大小缩放（Linux text-scaling-factor），其它平台由 DPI 统一处理。"""
    if not IS_LINUX:
        return 1.0
    s = _cmd_out(["gsettings", "get", "org.gnome.desktop.interface", "text-scaling-factor"])
    try:
        v = float(s)
        return max(0.8, min(2.0, v))
    except Exception:
        return 1.0


def system_icon_theme():
    """读系统图标主题名（freedesktop 规范）。"""
    if not IS_LINUX:
        return ""
    for schema, key in (("org.ukui.style", "icon-theme-name"),
                        ("org.gnome.desktop.interface", "icon-theme")):
        v = _cmd_out(["gsettings", "get", schema, key]).strip("'\"")
        if v:
            return v
    return "Adwaita"


class SystemIcons:
    """按 freedesktop 图标主题查找系统 PNG/SVG 图标并缓存 PhotoImage；取不到返回 None。"""

    _cache = {}
    _tmpdir = None

    @classmethod
    def _icon_roots(cls):
        home = os.path.expanduser("~")
        return [os.path.join(home, ".local", "share", "icons"),
                os.path.join(home, ".icons"), "/usr/share/icons", "/usr/share/pixmaps"]

    @classmethod
    def _svg_to_png(cls, svg_path, px):
        if not shutil.which("convert"):
            return None
        if cls._tmpdir is None:
            cls._tmpdir = os.path.join(tempfile.gettempdir(), "desktop_reminder_icons")
            os.makedirs(cls._tmpdir, exist_ok=True)
        out = os.path.join(cls._tmpdir,
                           hashlib.md5((svg_path + str(px)).encode("utf-8")).hexdigest() + ".png")
        if not os.path.isfile(out):
            try:
                r = subprocess.run(
                    ["convert", "-background", "none", "-density", "96", svg_path,
                     "-resize", f"{px}x{px}", out],
                    capture_output=True, timeout=8,
                )
                if r.returncode != 0 or not os.path.isfile(out):
                    return None
            except Exception:
                return None
        return out

    @classmethod
    def find_path(cls, names, px=32, theme=None):
        """按主题继承链找最接近 px 的图标文件；names 为候选图标名列表。"""
        if not IS_LINUX:
            return None
        theme = theme or system_icon_theme()
        themes = []
        for t in (theme, "hicolor", "Adwaita", "gnome"):
            if t and t not in themes:
                themes.append(t)
        # 读取 index.theme 的 Inherits 补全继承链
        try:
            idx = os.path.join("/usr/share/icons", theme, "index.theme")
            if os.path.isfile(idx):
                with open(idx, "r", encoding="utf-8", errors="ignore") as f:
                    for line in f:
                        if line.startswith("Inherits="):
                            for p in line.split("=", 1)[1].split(","):
                                p = p.strip()
                                if p and p not in themes:
                                    themes.append(p)
                            break
        except Exception:
            pass
        roots = cls._icon_roots()
        sizes = sorted({16, 22, 24, 32, 48, 64, 128}, key=lambda x: abs(x - px))
        cats = ("places", "status", "actions", "apps", "mimetypes", "emblems", "categories")
        for t in themes:
            for sz in sizes:
                for suffix in (f"{sz}x{sz}", f"{sz}x{sz}@2x", "scalable"):
                    for root in roots:
                        base = os.path.join(root, t, suffix)
                        if not os.path.isdir(base):
                            continue
                        for cat in cats:
                            d = os.path.join(base, cat)
                            if not os.path.isdir(d):
                                continue
                            for name in names:
                                for ext in ("png", "symbolic.png", "svg"):
                                    p = os.path.join(d, name + "." + ext)
                                    if os.path.isfile(p):
                                        return p
            # pixmaps 兜底
            for name in names:
                for ext in ("png", "symbolic.png", "svg"):
                    p = os.path.join(root, name + "." + ext)
                    if os.path.isfile(p):
                        return p
        return None

    @classmethod
    def photo(cls, root, names, px=32, theme=None, dark=False):
        """返回对应系统图标的 PhotoImage（近目标尺寸），找不到返回 None。"""
        key = (tuple(names), px, theme, dark)
        if key in cls._cache:
            return cls._cache[key]
        path = cls.find_path(names, px, theme)
        if not path:
            cls._cache[key] = None
            return None
        # symbolic 单色图标在深色主题下多为纯黑，Tk 读入后取不到 alpha 无法反色，
        # 调用方会在深色模式退回自绘浅色图形；这里直接不返回以免出现黑块。
        if dark and "symbolic" in path.lower():
            cls._cache[key] = None
            return None
        try:
            if path.lower().endswith(".svg"):
                path = cls._svg_to_png(path, px)
                if not path:
                    cls._cache[key] = None
                    return None
            img = tk.PhotoImage(file=path, master=root)
            w, h = img.width(), img.height()
            if w > px * 2 and w % px == 0:
                img = img.subsample(w // px, max(1, h // px))
            cls._cache[key] = img
            return img
        except Exception:
            cls._cache[key] = None
            return None


def build_palette(dark, accent=None):
    """以内置深浅色为底，融入系统强调色；取不到或对比不合适时回退内置配色。"""
    p = dict(THEMES["dark" if dark else "light"])
    p["accent"] = p["doing"]
    if accent:
        try:
            lum = luminance(accent)
            # 太浅或太深都不适合直接当白字按钮底色，回退内置主色
            if 0.22 <= lum <= 0.78:
                p["accent"] = accent
                p["doing"] = accent
                p["doing_bg"] = mix_color(accent, p["bg"], 0.86 if dark else 0.88)
        except Exception:
            pass
    return p


# ---- 全局闪烁互斥：多个副本同时运行时，同一时刻屏幕上只保留一条闪烁条 ----
FLASH_LOCK_PATH = os.path.join(tempfile.gettempdir(), "desktop_reminder_flash_global.lock")
FLASH_SLOT_MARK_PATH = os.path.join(tempfile.gettempdir(), "desktop_reminder_flash_slot.json")
FLASH_MIN_GAP_SEC = 180   # 硬间隔：两次闪烁至少隔 3 分钟，任何情况下都不连弹
_flash_lock_fd = None


def _byte_lock_acquire(lock_path, blocking=True):
    """跨平台文件字节锁：Linux 用 flock，Windows 用 msvcrt.locking（进程退出系统自动释放）。"""
    fd = os.open(lock_path, os.O_CREAT | os.O_RDWR, 0o666)
    try:
        if os.fstat(fd).st_size == 0:
            os.write(fd, b" ")
        os.lseek(fd, 0, os.SEEK_SET)
        if IS_WIN:
            import msvcrt
            msvcrt.locking(fd, msvcrt.LK_LOCK if blocking else msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            flags = fcntl.LOCK_EX if blocking else (fcntl.LOCK_EX | fcntl.LOCK_NB)
            fcntl.flock(fd, flags)
    except Exception:
        try:
            os.close(fd)
        except OSError:
            pass
        raise
    return fd


def _byte_lock_release(fd):
    if fd is None:
        return
    try:
        if IS_WIN:
            import msvcrt
            os.lseek(fd, 0, os.SEEK_SET)
            try:
                msvcrt.locking(fd, msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        else:
            import fcntl
            try:
                fcntl.flock(fd, fcntl.LOCK_UN)
            except OSError:
                pass
        os.close(fd)
    except Exception:
        pass


def _read_flash_slot_state():
    try:
        with open(FLASH_SLOT_MARK_PATH, "r", encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def claim_flash_slot(key, now_ts=None, gap_sec=None):
    """全局“每个 10 分钟时段只闪一条”认领：本时段已被任一实例闪过则返回 False。

    认领记录写在系统临时目录 FLASH_SLOT_MARK_PATH 里（JSON：最近 400 个已闪时段 key +
    最近一次闪烁的时间戳 last_ts）。三重判定：
      1. 同一时段 key 已记录（跨进程、重启补查、时钟回拨）→ 拒绝；
      2. 距最近一次闪烁不足 gap_sec（默认 3 分钟，时钟不准/休眠补查/旧进程残留）→ 拒绝；
      3. 都通过才写入本次记录并返回 True。
    """
    if now_ts is None:
        now_ts = time.time()
    if gap_sec is None:
        gap_sec = FLASH_MIN_GAP_SEC
    lock_fd = None
    try:
        lock_fd = _byte_lock_acquire(FLASH_SLOT_MARK_PATH + ".lock")
    except Exception:
        return True   # 锁都建不了时不卡提醒（进程内 _slot_flash_key / _last_flash_ts 仍在）
    try:
        st = _read_flash_slot_state()
        keys = [str(x) for x in st.get("keys", []) if str(x).strip()]
        try:
            last_ts = float(st.get("last_ts", 0) or 0)
        except (TypeError, ValueError):
            last_ts = 0.0
        if key in keys:
            return False
        if last_ts and 0 <= now_ts - last_ts < gap_sec:
            return False
        keys.append(str(key))
        keys = keys[-400:]
        st = {"keys": keys, "last_ts": float(now_ts), "last_key": str(key), "pid": os.getpid()}
        tmp = FLASH_SLOT_MARK_PATH + ".%d.tmp" % os.getpid()
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False)
        for _ in range(5):
            try:
                os.replace(tmp, FLASH_SLOT_MARK_PATH)
                break
            except OSError:
                time.sleep(0.05)
        return True
    except Exception:
        return True
    finally:
        _byte_lock_release(lock_fd)


def try_acquire_flash_lock():
    """抢全系统唯一的闪烁权；抢不到说明已有另一条闪烁条在显示。"""
    global _flash_lock_fd
    if _flash_lock_fd is not None:
        return False
    try:
        _flash_lock_fd = _byte_lock_acquire(FLASH_LOCK_PATH, blocking=False)
        return True
    except Exception:
        _flash_lock_fd = None
        return False


def release_flash_lock():
    global _flash_lock_fd
    fd = _flash_lock_fd
    _flash_lock_fd = None
    _byte_lock_release(fd)


def wake_existing():
    """已有实例在跑：通知它显示窗口，本进程直接退出。"""
    try:
        if IS_WIN:
            # Windows 7 没有 AF_UNIX 套接字，改用本机回环 TCP，端口号由已运行实例写入 IPC_PORT_PATH
            if not os.path.exists(IPC_PORT_PATH):
                return False
            with open(IPC_PORT_PATH, "r", encoding="utf-8") as f:
                port = int((f.read() or "0").strip() or 0)
            if port <= 0:
                return False
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.settimeout(0.4)
            s.connect(("127.0.0.1", port))
        else:
            s = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
            s.settimeout(0.4)
            s.connect(SOCK_PATH)
        s.sendall(b"show\n")
        s.close()
        return True
    except Exception:
        return False


def now_str():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def now_date():
    return datetime.datetime.now().strftime("%Y-%m-%d")


def task_input_date(task):
    """提醒的输入日期（录入当天）；旧数据没有该字段时退回创建日期的日期部分。"""
    d = str(task.get("input_date") or "").strip()
    if d:
        return d
    return str(task.get("created") or "")[:10]


def hhmm_to_min(value):
    """把 '08:30' / '8:30' / '8点半' / '0830' / 分钟数 解析为当天分钟数，失败返回 None。"""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        m = int(value)
        return m if 0 <= m < 24 * 60 else None
    s = str(value or "").strip().replace("：", ":").replace("。", ":")
    if not s:
        return None
    h = mi = None
    m = re.match(r"^(\d{1,2})\s*:\s*(\d{1,2})$", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
    else:
        m = re.match(r"^(\d{1,2})\s*[点時时]\s*(半|一刻|三刻|\d{1,2}\s*分?)?$", s)
        if m:
            h = int(m.group(1))
            tail = (m.group(2) or "").strip()
            if tail == "半":
                mi = 30
            elif tail == "一刻":
                mi = 15
            elif tail == "三刻":
                mi = 45
            elif tail:
                mi = int(re.sub(r"\D", "", tail) or 0)
            else:
                mi = 0
        else:
            m = re.match(r"^(\d{1,2})(\d{2})$", s)
            if m:
                h, mi = int(m.group(1)), int(m.group(2))
    if h is None or mi is None:
        return None
    if 0 <= h <= 23 and 0 <= mi <= 59:
        return h * 60 + mi
    return None


def fmt_hhmm(minutes):
    minutes = int(minutes)
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def apply_work_schedule(days=None, start=None, end=None):
    """更新当前生效的工作日和起止时间。参数非法时整体不生效并返回 False。"""
    global WORK_DAYS, WORK_START_MIN, WORK_END_MIN
    new_days, new_start, new_end = WORK_DAYS, WORK_START_MIN, WORK_END_MIN
    if days is not None:
        try:
            ds = sorted({int(x) for x in days if 0 <= int(x) <= 6})
        except Exception:
            return False
        if not ds:
            return False
        new_days = ds
    if start is not None:
        v = hhmm_to_min(start)
        if v is None:
            return False
        new_start = v
    if end is not None:
        v = hhmm_to_min(end)
        if v is None:
            return False
        new_end = v
    if new_start >= new_end:
        return False
    WORK_DAYS, WORK_START_MIN, WORK_END_MIN = new_days, new_start, new_end
    return True


def work_schedule_text(days=None, start=None, end=None):
    """把工作日和时段说成一句话，例如「周一至周五 08:30—17:00」。"""
    ds = sorted(set(WORK_DAYS if days is None else days))
    st = WORK_START_MIN if start is None else start
    en = WORK_END_MIN if end is None else end
    if ds == [0, 1, 2, 3, 4, 5, 6]:
        d_txt = "每天"
    elif ds == [0, 1, 2, 3, 4]:
        d_txt = "周一至周五"
    elif ds == [5, 6]:
        d_txt = "周六、周日"
    elif len(ds) > 1 and ds == list(range(ds[0], ds[-1] + 1)):
        d_txt = f"{WEEKDAY_NAMES[ds[0]]}至{WEEKDAY_NAMES[ds[-1]]}"
    else:
        d_txt = "、".join(WEEKDAY_NAMES[d] for d in ds)
    return f"{d_txt} {fmt_hhmm(st)}—{fmt_hhmm(en)}"


def slot_key(dt):
    day_min = dt.hour * 60 + dt.minute
    idx = (day_min - WORK_START_MIN) // REMIND_EVERY_MIN
    return dt.strftime("%Y%m%d") + f"-{idx}"


def is_work_time(dt):
    """是否在自主设置的工作日和工作时段内。"""
    return dt.weekday() in WORK_DAYS and WORK_START_MIN <= dt.hour * 60 + dt.minute < WORK_END_MIN


def should_remind_slot(now_dt, last_key):
    """工作日工作时段内每 10 分钟触发一次（每跨入一个 10 分钟时段就提醒一条）。
    返回 (是否提醒, 新的 last_key)。即使轮询错过整点那一秒也能在下一个周期内补上，
    长时间休眠后醒来也只补一条，不会一次连弹多条。"""
    if not is_work_time(now_dt):
        return False, last_key
    key = slot_key(now_dt)
    if key != last_key:
        return True, key
    return False, last_key


# ---------- 提醒内容里的时间要求解析 ----------
_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
              "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_WEEK_CN = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6,
            "1": 0, "2": 1, "3": 2, "4": 3, "5": 4, "6": 5, "7": 6}
_DEADLINE_CUES = ("截止", "之前", "以前", "前", "为止", "上交", "提交", "报送", "上报", "交付", "完成", "结束", "交")
_TIME_WORDS = ("下班", "上班", "中午", "傍晚", "晚上", "早上", "上午", "下午")


def _cn_int(s, default=None):
    s = (s or "").strip()
    if not s:
        return default
    if s.isdigit():
        return int(s)
    if s in _CN_DIGITS:
        return _CN_DIGITS[s]
    if "十" in s:
        a, _, b = s.partition("十")
        tens = _CN_DIGITS.get(a, 1) if a else 1
        ones = _CN_DIGITS.get(b, 0) if b else 0
        return tens * 10 + ones
    return default


def parse_deadline(text, now=None):
    """从提醒文字里解析时间要求（截止时间）。解析不到返回 None。

    支持：今天/明天/后天/周几/下周几/本月底/12月25日/2026-12-25，
    以及 15:00 / 下午3点 / 3点半 / 中午12点 / 下班前 / 周五前 等写法。
    只有日期没有具体时间时按当前设置的结束时间算；且只有出现
    “前/截止/交/完成”等截止措辞或时间词时才当作时间要求。
    """
    if not text:
        return None
    now = now or datetime.datetime.now()
    s = str(text).replace("：", ":").replace("／", "/")
    date_part = None
    has_date = False
    has_time = False
    hour = minute = None
    moniker = ""

    # 1) 绝对日期
    m = re.search(r"(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})\s*[日号]?", s)
    if m:
        try:
            date_part = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            has_date = True
        except ValueError:
            date_part = None
    if not has_date:
        m = re.search(r"(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]", s)
        if m:
            try:
                date_part = datetime.date(now.year, int(m.group(1)), int(m.group(2)))
                has_date = True
            except ValueError:
                pass
    if not has_date:
        m = re.search(r"(?<![\d:])(\d{1,2})\s*[/\-]\s*(\d{1,2})(?![\d:])", s)
        if m:
            mo, d = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12 and 1 <= d <= 31:
                try:
                    date_part = datetime.date(now.year, mo, d)
                    has_date = True
                except ValueError:
                    pass

    # 2) 相对日期 / 星期 / 月底
    if not has_date:
        if "大后天" in s:
            date_part = now.date() + datetime.timedelta(days=3)
            has_date = True
        elif "后天" in s:
            date_part = now.date() + datetime.timedelta(days=2)
            has_date = True
        elif "明天" in s or "明日" in s or "明早" in s or "明晚" in s:
            date_part = now.date() + datetime.timedelta(days=1)
            has_date = True
        elif "今天" in s or "今日" in s or "今晚" in s or "今早" in s or "当天" in s:
            date_part = now.date()
            has_date = True
    if not has_date:
        m = re.search(r"(下下|下|本|这|这个)?\s*(?:周|星期|礼拜)\s*([一二三四五六日天1-7])", s)
        if m:
            pref = m.group(1) or ""
            target = _WEEK_CN[m.group(2)]
            wd = now.weekday()
            if pref.startswith("下下"):
                d = (7 - wd) + 7 + target
            elif pref.startswith("下"):
                d = (7 - wd) + target
            elif pref:
                d = target - wd
            else:
                d = (target - wd) % 7
            date_part = now.date() + datetime.timedelta(days=d)
            has_date = True
    if not has_date:
        m = re.search(r"(下下|下个?|这个?|本)?月(?:底|末)|(下下|下个?|这个?|本)?月最后一天", s)
        if m:
            pref = m.group(1) or m.group(2) or ""
            add = 2 if pref.startswith("下下") else (1 if pref.startswith("下") else 0)
            y, mo = now.year, now.month + add
            while mo > 12:
                mo -= 12
                y += 1
            nm = datetime.date(y + (1 if mo == 12 else 0), 1 if mo == 12 else mo + 1, 1)
            date_part = nm - datetime.timedelta(days=1)
            has_date = True
    if not has_date and ("年底" in s or "年末" in s):
        date_part = datetime.date(now.year, 12, 31)
        has_date = True

    # 3) 具体时刻
    mt = re.search(r"(凌晨|早上|早晨|上午|中午|下午|傍晚|晚上|夜里|夜晚|今晚|明晚|今早|明早)?\s*(\d{1,2})\s*:\s*(\d{1,2})", s)
    if mt:
        moniker = mt.group(1) or ""
        hour, minute = int(mt.group(2)), int(mt.group(3))
        has_time = True
    else:
        mt = re.search(
            r"(凌晨|早上|早晨|上午|中午|下午|傍晚|晚上|夜里|夜晚|今晚|明晚|今早|明早)?\s*"
            r"(\d{1,2}|[零〇一二两三四五六七八九十]{1,3})\s*[点时]"
            r"\s*(半|一刻|三刻|[零〇一二两三四五六七八九十0-9]{1,2}\s*分?)?", s)
        if mt:
            moniker = mt.group(1) or ""
            hour = _cn_int(mt.group(2))
            tail = (mt.group(3) or "").strip()
            if "半" in tail:
                minute = 30
            elif "一刻" in tail:
                minute = 15
            elif "三刻" in tail:
                minute = 45
            elif tail:
                minute = _cn_int(tail.rstrip("分").strip(), 0)
            else:
                minute = 0
            has_time = hour is not None
    if has_time:
        if not (0 <= hour <= 23 and 0 <= minute <= 59):
            has_time = False
        else:
            if moniker in ("今晚", "明晚"):
                moniker = "晚上"
            elif moniker in ("今早", "明早"):
                moniker = "早上"
            if moniker in ("下午", "傍晚"):
                if hour < 12:
                    hour += 12
            elif moniker in ("晚上", "夜里", "夜晚"):
                if hour < 12:
                    hour += 12
                elif hour == 12:
                    hour = 0
            elif moniker == "中午":
                if hour < 11:
                    hour += 12
            elif moniker == "凌晨" and hour == 12:
                hour = 0
            elif not moniker and 1 <= hour <= 7:
                # 没写上午/下午时，习惯按上班语境理解为下午（如“3点前”=15:00）
                hour += 12

    # 4) 只有“下班前 / 中午前”这类词，没有具体数字
    #    “下班 / 上班”跟随当前自定义的工作时段
    if not has_time:
        for kw, mins in (("下班", WORK_END_MIN), ("上班", WORK_START_MIN), ("中午", 12 * 60),
                         ("傍晚", 18 * 60), ("晚上", 20 * 60), ("早上", 8 * 60),
                         ("上午", 12 * 60), ("下午", 18 * 60)):
            if kw in s:
                hour, minute = divmod(mins, 60)
                has_time = True
                break

    if not has_date and not has_time:
        return None
    if has_date and not has_time:
        # 只有日期没有时刻：要有截止措辞或时间词才算时间要求，避免把普通叙述当截止
        if not any(c in s for c in _DEADLINE_CUES) and not any(k in s for k in _TIME_WORDS):
            return None
        hour, minute = WORK_END_MIN // 60, WORK_END_MIN % 60
    if has_time and not has_date:
        date_part = now.date()
    try:
        return datetime.datetime.combine(date_part, datetime.time(hour, minute))
    except ValueError:
        return None


def deadline_from_task(task):
    raw = task.get("deadline")
    if not raw:
        return None
    try:
        return datetime.datetime.strptime(str(raw), "%Y-%m-%d %H:%M")
    except (ValueError, TypeError):
        return None


def deadline_to_str(dt):
    return dt.strftime("%Y-%m-%d %H:%M") if dt else None


def urgency_of(deadline, now=None):
    """距截止越近越接近 1（到期及超时为 1），4 小时外为 0。"""
    if deadline is None:
        return 0.0
    now = now or datetime.datetime.now()
    rem = (deadline - now).total_seconds()
    if rem <= 0:
        return 1.0
    if rem >= URGENCY_WINDOW_SEC:
        return 0.0
    return 1.0 - rem / URGENCY_WINDOW_SEC


def fmt_duration(sec):
    sec = int(abs(sec))
    if sec < 60:
        return f"{sec} 秒"
    mins = int(math.ceil(sec / 60.0))
    if mins < 60:
        return f"{mins} 分钟"
    h, m = divmod(mins, 60)
    if h < 24:
        return f"{h} 小时" + (f" {m} 分钟" if m else "")
    d, h = divmod(h, 24)
    return f"{d} 天" + (f" {h} 小时" if h else "")


def _day_label(dt, now):
    delta = (dt.date() - now.date()).days
    return {0: "今天", 1: "明天", 2: "后天"}.get(delta, dt.strftime("%m-%d"))


def deadline_status(deadline, now=None):
    """返回 (简短状态文字, 是否已到/超时)。如 '剩 8 分钟' / '已超时 3 分钟'。"""
    if deadline is None:
        return "", False
    now = now or datetime.datetime.now()
    rem = (deadline - now).total_seconds()
    if rem < -30:
        return f"已超时 {fmt_duration(rem)}", True
    if rem <= 30:
        return "已到时间", True
    return f"剩 {fmt_duration(rem)}", False


def deadline_brief(deadline, now=None):
    if deadline is None:
        return ""
    now = now or datetime.datetime.now()
    st, _ = deadline_status(deadline, now)
    when = f"{_day_label(deadline, now)} {deadline.strftime('%H:%M')}"
    return f"截止 {when} · {st}"


def task_color(task):
    seq = int(task.get("seq", 1) or 1)
    return TASK_PALETTE[(seq - 1) % len(TASK_PALETTE)]


def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb_to_hex(rgb):
    return "#%02X%02X%02X" % tuple(max(0, min(255, int(round(c)))) for c in rgb)


def mix_color(c1, c2, t):
    r1, g1, b1 = hex_to_rgb(c1)
    r2, g2, b2 = hex_to_rgb(c2)
    t = max(0.0, min(1.0, t))
    return rgb_to_hex((r1 + (r2 - r1) * t, g1 + (g2 - g1) * t, b1 + (b2 - b1) * t))


def luminance(hex_color):
    r, g, b = hex_to_rgb(hex_color)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


def _text_on(bg):
    """按背景亮度取易读的前景色 (主文字, 次级文字)。"""
    if luminance(bg) > 0.58:
        return "#111827", "#374151"
    return "#FFFFFF", "#F1F5F9"


def flash_spec(base_color, urgency):
    """闪烁两相位配色：{a:(bg,fg,sub), b:(bg,fg,sub)}。

    urgency 0→1 时相位色逐步向白色提亮，即离截止越近颜色越亮。
    """
    u = max(0.0, min(1.0, float(urgency or 0.0)))
    a_bg = mix_color(base_color, "#FFFFFF", 0.12 + 0.55 * u)
    b_bg = mix_color(base_color, "#FFFFFF", 0.00 + 0.28 * u)
    fg, sub = _text_on(mix_color(a_bg, b_bg, 0.5))
    return {"a": (a_bg, fg, sub), "b": (b_bg, fg, sub)}


def play_system_sound(root=None):
    """调用系统提示音（异步播放，不阻塞界面）。"""
    log = os.environ.get("REMINDER_SOUND_LOG")
    if log:
        try:
            with open(log, "a", encoding="utf-8") as f:
                f.write(datetime.datetime.now().strftime("%H:%M:%S") + " sound\n")
        except OSError:
            pass
    if IS_WIN:
        try:
            import winsound
            winsound.PlaySound("SystemExclamation", winsound.SND_ALIAS | winsound.SND_ASYNC)
            return True
        except Exception:
            try:
                import winsound
                winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
                return True
            except Exception:
                pass
    elif IS_MAC:
        p = "/System/Library/Sounds/Glass.aiff"
        if os.path.exists(p):
            try:
                subprocess.Popen(["afplay", p], stdout=subprocess.DEVNULL,
                                 stderr=subprocess.DEVNULL)
                return True
            except OSError:
                pass
    else:
        player = shutil.which("paplay") or shutil.which("aplay")
        if player:
            for path in SYSTEM_SOUNDS:
                if os.path.exists(path):
                    try:
                        subprocess.Popen([player, path], stdout=subprocess.DEVNULL,
                                         stderr=subprocess.DEVNULL)
                        return True
                    except OSError:
                        pass
    if root is not None:
        try:
            root.bell()
            return True
        except tk.TclError:
            pass
    return False


class SystemIME:
    """把 Tk 文本框接到系统自带的 fcitx 输入法（极点五笔 / 拼音）。

    本机 Tk 9 的 XIM 不可用（tk useinputmethods 恒为 0），这里改走 fcitx4 的
    D-Bus 输入上下文接口：按键先交给 fcitx 判断，候选窗由系统输入法界面弹出，
    上屏文字通过 CommitString 信号插入文本框。连接失败时静默降级，不影响使用。
    """

    PREFERRED_IMS = ("freewb",)    # 系统自带中文输入法：极点五笔
    POLL_MS = 20

    def __init__(self, root, on_commit=None):
        self.root = root
        self.on_commit = on_commit
        self.conn = None
        self.ok = False
        self.active = None
        self._q = None
        self._fctx = None
        self._primed = False
        self._last_try = 0.0
        self._warned = False
        if IS_LINUX:
            self._init_conn()

    def _init_conn(self):
        self._last_try = time.time()
        try:
            if LIB_DIR not in sys.path:
                sys.path.insert(0, LIB_DIR)
            from jeepney import DBusAddress, new_method_call, MessageType, MatchRule, HeaderFields
            from jeepney.io.blocking import open_dbus_connection
            from jeepney.bus_messages import message_bus
            self._new_method_call = new_method_call
            self._MessageType = MessageType
            self._HeaderFields = HeaderFields
            self.conn = open_dbus_connection(bus="SESSION")
            self.im_addr = DBusAddress("/inputmethod", bus_name="org.fcitx.Fcitx",
                                       interface="org.fcitx.Fcitx.InputMethod")
            ic = self._call(self.im_addr, "CreateICv3", "si", ("桌面提醒", os.getpid()))
            ic_path = f"/inputcontext_{ic[0]}"
            self.ic_addr = DBusAddress(ic_path, bus_name="org.fcitx.Fcitx",
                                       interface="org.fcitx.Fcitx.InputContext")
            rule = MatchRule(type="signal", interface="org.fcitx.Fcitx.InputContext", path=ic_path)
            rep = self.conn.send_and_get_reply(message_bus.AddMatch(rule), timeout=1.5)
            if rep.header.message_type == MessageType.error:
                raise RuntimeError(f"AddMatch 失败：{rep.body}")
            self._q = deque(maxlen=2000)
            self._fctx = self.conn.filter(rule, queue=self._q, bufsize=2000)
            self._fctx.__enter__()
            self._call(self.ic_addr, "EnableIC")
            self._call(self.ic_addr, "SetCapacity", "u", (1,))
            self.ok = True
            self._primed = False
            self.root.after(self.POLL_MS, self._poll)
        except Exception as e:
            if not self._warned:
                print(f"系统输入法接入失败（不影响基本使用）：{e!r}", flush=True)
                self._warned = True
            self._close_conn()

    def _close_conn(self):
        try:
            if self._fctx is not None:
                self._fctx.__exit__(None, None, None)
        except Exception:
            pass
        self._fctx = None
        self._q = None
        try:
            if self.conn is not None:
                self.conn.close()
        except Exception:
            pass
        self.conn = None
        self.ok = False
        self.active = None

    def close(self):
        if self.ok and self.conn is not None:
            try:
                self._call(self.ic_addr, "DestroyIC")
            except Exception:
                pass
        self._close_conn()

    def _maybe_connect(self):
        if self.ok or self.conn is not None:
            return
        if time.time() - self._last_try < 2.0:
            return
        self._init_conn()

    def _call(self, addr, member, sig=None, body=()):
        msg = self._new_method_call(addr, member, sig, body) if sig else self._new_method_call(addr, member)
        reply = self.conn.send_and_get_reply(msg, timeout=1.0)
        if reply.header.message_type == self._MessageType.error:
            raise RuntimeError(f"{member} 出错：{reply.body}")
        return reply.body

    # ---------- 绑定文本框 ----------
    def attach(self, widget):
        if not IS_LINUX:
            return       # Windows / macOS 的 Tk 原生支持系统输入法，无需额外接管
        tag = f"ReminderIME{id(widget)}"
        tags = widget.bindtags()
        if tag not in tags:
            widget.bindtags((tag,) + tags)
        widget.bind_class(tag, "<KeyPress>", lambda e, w=widget: self._on_key(w, e))
        widget.bind("<FocusIn>", lambda e, w=widget: self._on_focus_in(w), add="+")
        widget.bind("<FocusOut>", lambda e, w=widget: self._on_focus_out(w), add="+")

    def _prime(self):
        """新输入上下文默认落在英文键盘上；首次聚焦时切到系统自带中文输入法。"""
        if self._primed or not self.ok:
            return
        self._primed = True
        try:
            cur = str(self._call(self.im_addr, "GetCurrentIM")[0])
            if not cur.startswith("fcitx-keyboard"):
                return
            for name in self.PREFERRED_IMS:
                try:
                    self._call(self.im_addr, "SetCurrentIM", "s", (name,))
                    break
                except Exception:
                    continue
        except Exception:
            pass

    def _on_focus_in(self, w):
        self._maybe_connect()
        if not self.ok:
            return
        self.active = w
        try:
            self._update_cursor_rect(w)
            self._call(self.ic_addr, "FocusIn")
            self._prime()
            self._drain()
        except Exception:
            self._close_conn()

    def _on_focus_out(self, w):
        if self.active is not w:
            return
        self.active = None
        if not self.ok:
            return
        try:
            self._call(self.ic_addr, "Reset")
            self._call(self.ic_addr, "FocusOut")
        except Exception:
            self._close_conn()

    def reset(self):
        if not self.ok:
            return
        try:
            self._call(self.ic_addr, "Reset")
            self._drain()
        except Exception:
            self._close_conn()

    def _update_cursor_rect(self, w):
        try:
            w.update_idletasks()
            bbox = None
            try:
                bbox = w.bbox("insert")
            except (AttributeError, tk.TclError):
                bbox = None
            if bbox:
                x = w.winfo_rootx() + bbox[0]
                y = w.winfo_rooty() + bbox[1]
                h = bbox[3] or 20
            elif "Entry" in str(w.winfo_class()):
                x = w.winfo_rootx() + 10
                h = max(16, w.winfo_height() - 10)
                y = w.winfo_rooty() + 5
            else:
                x = w.winfo_rootx() + 8
                y = w.winfo_rooty() + 8
                h = 20
            self._call(self.ic_addr, "SetCursorRect", "iiii", (int(x), int(y), 2, int(h)))
        except Exception:
            pass

    # ---------- 按键转发 ----------
    def _on_key(self, w, e):
        if not self.ok:
            return None
        try:
            kv = int(e.keysym_num)
            if kv <= 0 or kv > 0x10FFFF:
                return None
            self._update_cursor_rect(w)
            ret = self._call(self.ic_addr, "ProcessKeyEvent", "uuuiu",
                             (kv, int(e.keycode), int(e.state), 0, 0))
            if ret and ret[0]:
                self._drain()
                return "break"
            self._drain()
        except Exception:
            self._close_conn()
        return None

    def _poll(self):
        if not self.ok:
            return
        try:
            while True:
                self.conn.recv_messages(timeout=0)
        except TimeoutError:
            pass
        except Exception:
            self._close_conn()
            return
        try:
            self._drain()
        except Exception:
            self._close_conn()
            return
        self.root.after(self.POLL_MS, self._poll)

    def _drain(self):
        q = self._q
        if q is None:
            return
        while q:
            m = q.popleft()
            if m.header.fields.get(self._HeaderFields.member) == "CommitString" and m.body:
                self._commit(str(m.body[0]))

    def _commit(self, text):
        w = self.active
        if w is None or not text:
            return
        try:
            if not w.winfo_exists():
                return
            if "Entry" in str(w.winfo_class()):
                if w.selection_present():
                    w.delete("sel.first", "sel.last")
                w.insert("insert", text)
                w.icursor("end")
            else:
                if w.tag_ranges("sel"):
                    w.delete("sel.first", "sel.last")
                w.insert("insert", text)
                w.see("insert")
            if self.on_commit:
                self.on_commit(w)
        except Exception:
            pass


# ---------- 导入 / 模板 ----------
IMPORT_CSV_HEADER = ["序号", "状态", "输入日期", "提醒内容", "创建时间", "更新时间", "完成时间"]
IMPORT_TEMPLATE_PLAIN = "提醒导入模板_纯文本.txt"
IMPORT_TEMPLATE_EXPORT = "提醒导入模板_导出格式.csv"
IMPORT_MODE_LABELS = {
    "auto": "自动识别",
    "export": "导出格式文件",
    "plain": "纯文本（一行一条）",
}


def desktop_dir():
    """返回当前系统桌面文件夹（测试可用 REMINDER_DESKTOP_DIR 指定）。"""
    env = os.environ.get("REMINDER_DESKTOP_DIR")
    if env and os.path.isdir(env):
        return env
    return _system_desktop_dir()


def decode_text_bytes(raw):
    """读取导入文件：自动识别 UTF-8(含 BOM)、UTF-16、GB18030/GBK。"""
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        try:
            return raw.decode("utf-16")
        except Exception:
            pass
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except Exception:
            continue
    return raw.decode("utf-8", "ignore")


def read_import_file(path):
    with open(path, "rb") as f:
        return decode_text_bytes(f.read())


def _norm_text(text):
    return (text or "").replace("\r\n", "\n").replace("\r", "\n")


def _looks_like_export_csv(text):
    for line in _norm_text(text).split("\n"):
        if line.strip():
            first = line.lstrip("\ufeff")
            return ("提醒内容" in first) and ("," in first or "\t" in first)
    return False


def _parse_export_csv(text):
    """解析本应用导出的 CSV（按“提醒内容”列取值，忽略状态等其它列）。"""
    try:
        rows = list(csv.reader(io.StringIO(_norm_text(text))))
    except Exception:
        return None
    if not rows:
        return None
    hdr_idx = col = None
    for i, row in enumerate(rows[:10]):
        cells = [str(c).strip().lstrip("\ufeff") for c in row]
        if "提醒内容" in cells:
            hdr_idx = i
            col = cells.index("提醒内容")
            break
    if hdr_idx is None:
        return None
    out = []
    for row in rows[hdr_idx + 1:]:
        if col < len(row):
            val = str(row[col]).strip()
            if val:
                out.append(val)
    return out


def _parse_export_txt(text):
    """解析本应用导出的 TXT（“提醒清单”标题 +【待办中】分组 + 编号条目）。"""
    text = _norm_text(text)
    lines = text.split("\n")
    firsts = [l.strip() for l in lines[:5] if l.strip()]
    has_section = any(re.match(r"^【(待办中|办理中|已完成)】", l) for l in lines)
    if not (has_section or (firsts and firsts[0] == "提醒清单")):
        return None
    out = []
    entry = None

    def finish():
        nonlocal entry
        if entry is not None:
            body = "\n".join(entry).strip()
            if body:
                out.append(body)
            entry = None

    for line in lines:
        if re.match(r"^【(待办中|办理中|已完成)】", line.strip()):
            finish()
            continue
        m = re.match(r"^\d+\.\s?(.*)$", line)
        if m:
            finish()
            entry = [m.group(1)]
            continue
        if entry is None:
            continue
        if re.match(r"^\s{3}输入日期：", line):
            finish()
            continue
        if line.startswith("     "):
            entry.append(line[5:])
            continue
        if not line.strip():
            finish()
            continue
        entry.append(line.strip())
    finish()
    return out


def _parse_export_md(text):
    """解析本应用导出的 Markdown（# 提醒清单 + ## 状态分组 + 编号条目）。"""
    text = _norm_text(text)
    lines = text.split("\n")
    has_title = any(l.strip().startswith("# 提醒清单") for l in lines[:8])
    has_section = any(re.match(r"^##\s*(待办中|办理中|已完成)", l.strip()) for l in lines)
    if not (has_title or has_section):
        return None
    out = []
    entry = None

    def finish():
        nonlocal entry
        if entry is not None:
            body = "\n".join(entry).strip()
            if body:
                out.append(body)
            entry = None

    for line in lines:
        if line.startswith("## "):
            finish()
            continue
        m = re.match(r"^\d+\.\s(.*)$", line)
        if m:
            finish()
            body = m.group(1).rstrip()
            if body.startswith("~~") and body.endswith("~~") and len(body) >= 4:
                body = body[2:-2].rstrip()
            entry = [body]
            continue
        if entry is None:
            continue
        if re.match(r"^\s{3}-\s*输入日期：", line):
            finish()
            continue
        if line.startswith("   "):
            entry.append(line[3:])
            continue
        if not line.strip():
            finish()
            continue
        entry.append(line.strip())
    finish()
    # 修正多行中因删除线 ~~ 导致的行尾：若正文里每行末尾带两个空格已由 strip 处理；这里只处理整体
    return out


def parse_import_content(text, mode="auto", filename=""):
    """解析导入文件内容，返回 (提醒文本列表, 格式说明)；解析失败抛 ValueError。"""
    text = _norm_text(text)
    low = (filename or "").lower()
    fmt = None
    items = None
    if mode in ("auto", "export"):
        if _looks_like_export_csv(text):
            items = _parse_export_csv(text)
            fmt = "导出格式 CSV"
        if items is None and (any(l.strip().startswith("# 提醒清单") for l in text.split("\n")[:8])
                              or re.search(r"(?m)^##\s*(待办中|办理中|已完成)", text)):
            items = _parse_export_md(text)
            fmt = "导出格式 Markdown"
        if items is None and (re.search(r"(?m)^【(待办中|办理中|已完成)】", text)
                              or text.lstrip("\ufeff").startswith("提醒清单")):
            items = _parse_export_txt(text)
            fmt = "导出格式 TXT"
        if items is None and low.endswith(".md"):
            items = _parse_export_md(text)
            fmt = "导出格式 Markdown"
        if items is None and mode == "export":
            raise ValueError("不是本应用导出的格式（未找到“提醒清单”标题或“提醒内容”列），可改选“自动识别”或“纯文本”再试")
        if items is not None:
            if not items:
                raise ValueError("文件里没有可导入的提醒内容")
            return items, fmt
    # 纯文本：一行一条，空行忽略
    plain = [line.strip() for line in text.split("\n") if line.strip()]
    if not plain:
        raise ValueError("文件里没有可导入的提醒内容")
    return plain, "纯文本（一行一条）"


def write_import_templates(out_dir=None):
    """在桌面生成两份导入模板（纯文本一行一条、导出格式 CSV），返回生成的文件路径列表。"""
    out_dir = out_dir or desktop_dir()
    os.makedirs(out_dir, exist_ok=True)
    now = datetime.datetime.now()
    stamp = now.strftime("%Y%m%d_%H%M%S")
    date = now.strftime("%Y-%m-%d")
    ts = now.strftime("%Y-%m-%d %H:%M:%S")

    def target(base):
        q = os.path.join(out_dir, base)
        if os.path.exists(q):
            stem, ext = os.path.splitext(base)
            q = os.path.join(out_dir, f"{stem}_{stamp}{ext}")
        return q

    samples = ["明天上午9点前提交周报", "给张主任回电话确认会议时间", "整理三季度台账并归档"]
    p_plain = target(IMPORT_TEMPLATE_PLAIN)
    with open(p_plain, "w", encoding="utf-8-sig", newline="") as f:
        f.write("\n".join(samples) + "\n")
    p_export = target(IMPORT_TEMPLATE_EXPORT)
    buf = io.StringIO(newline="")
    wtr = csv.writer(buf)
    wtr.writerow(IMPORT_CSV_HEADER)
    for i, t in enumerate(samples, 1):
        wtr.writerow([i, "待办中", date, t, ts, ts, ""])
    with open(p_export, "w", encoding="utf-8-sig", newline="") as f:
        f.write(buf.getvalue())
    return [p_plain, p_export]


class ReminderApp:
    def __init__(self):
        self.tasks = []
        self.next_seq = 1
        self.win_x = None
        self.win_y = None
        self.dark = detect_dark()
        if os.environ.get("REMINDER_FORCE_DARK"):
            self.dark = True
        self.accent = system_accent_color()
        self.icon_theme = system_icon_theme()
        self.pal = build_palette(self.dark, self.accent)
        self.native_theme = None
        self.hidden = False
        self.flashing = False
        self._wake_ev = threading.Event()
        self._theme_ev = threading.Event()
        self._flash_phase = 0
        self.flash_win = None
        self._flash_widgets = []
        self._flash_spec = None       # 当前闪烁配色 {a:(bg,fg,sub), b:(bg,fg,sub)}
        self._flash_stop_job = None   # 自动停闪定时器
        self.flash_task_id = None     # 当前闪烁的提醒 id
        self._flash_canvas = None     # 闪烁条正文滚动区
        self._flash_overflow = False  # 闪烁条正文是否处于可滚动状态
        self.popup_win = None         # 点击后只显示本条内容的详情窗
        self.popup_task_id = None
        self._popup_canvas = None     # 详情窗正文滚动区
        self._popup_overflow = False  # 详情窗正文是否处于可滚动状态
        self.last_slot_key = slot_key(datetime.datetime.now())
        self._slot_flash_key = None   # 本进程已为哪个 10 分钟时段闪过（防同时段重复弹）
        self._last_flash_ts = 0.0     # 本进程上一次真正弹出闪烁的时间戳（硬间隔防连弹）
        self.remind_cursor = None     # 上次提醒过的提醒 id，用于逐条轮换
        self._round_seen = set()      # 本轮已提醒过的提醒 id（本轮内不再重复，未处理的下轮再来）
        self._round_cursor_seq = None # 本轮上次提醒的录入序号（保持按录入顺序往后走）
        self._sound_done = set()      # 已播放过“结束前提醒音”的 (id, deadline)
        self._dl_labels = {}          # 卡片上的截止小字 {tid: (label, deadline)}
        self._tw = []        # 常驻控件配色登记 (widget, {opt: key})
        self._card_tw = []   # 列表卡片配色登记（每次重建清空）
        self._ph_on = False
        self._dx = self._dy = 0
        self.editing_id = None    # 正在编辑的提醒 id
        self.edit_txt = None      # 正在编辑的 Text 控件
        self.export_win = None    # 导出弹窗
        self.import_win = None    # 导入弹窗
        self._import_mode = "auto"
        self._import_mode_rows = {}
        self._import_path_ent = None
        self._import_hint = None
        self._import_preview = None
        self.export_dir = DEFAULT_EXPORT_DIR
        self.import_dir = ""         # 上次导入文件所在文件夹（下次打开选择窗时沿用）
        self._export_selected = set()
        self._export_rows = {}
        self._export_scope_var = None     # 导出范围："all_done" / "overdue" / "picked"
        self._export_scope_btns = {}
        self._export_field_vars = {}      # 导出字段明细开关 {key: BooleanVar}
        self._export_field_cells = {}
        self._export_del_var = None       # 导出后是否在应用内删除
        self._export_del_cell = None
        self._export_from_cleanup = False # 本次导出窗是否由「已完成提醒已满 1 天」弹窗打开
        self._toast_job = None
        self.data_win = None      # 数据保存位置弹窗
        self._data_path_lbl = None
        self._data_hint = None
        self.cleanup_win = None   # “已完成提醒已满 1 天”提示窗
        self.cleanup_snooze_until = 0.0   # 清理提示的“稍后再提示”截止时间戳
        self._cleanup_next_check = 0.0    # 清理检查节流时间戳
        self._edit_save_job = None        # 编辑内容自动保存的防抖定时器
        self._edit_orig = None            # 进入编辑时的原始内容（取消时回滚）
        self.work_win = None      # 工作日期与时间弹窗
        self._work_btns = {}
        self._work_start_ent = None
        self._work_end_ent = None
        self._work_hint = None
        self.dir_chooser_win = None   # 选择数据文件夹弹窗
        self._dc_cur = None
        self._dc_path_entry = None
        self._dc_path_btn = None      # 路径后的下拉按钮
        self._dc_view = None          # 文件夹图形视图（Canvas 图标网格）
        self._dc_cells = []           # 每个图标的命中区域 [(x1,y1,x2,y2,item,idx), ...]
        self._dc_items = []
        self._dc_sel = None
        self._dc_cols = 1
        self._dc_total_h = 0
        self._dc_view_w = 0
        self._dc_history = []         # 最近访问过的位置
        self._dc_mode = None          # 选择窗用途："data"（数据位置）/ "export"（导出窗内改目录）/ "export_pick"（点导出先选目录）/ "import_file"（选要导入的文件）
        self._dc_show_hidden = False  # 文件夹选择窗是否显示隐藏文件夹
        self._dc_hide_btn = None
        self._dc_menu = None
        self._dc_item_menu = None     # 图标右键菜单
        self._dc_del_btn = None       # 底部“删除文件夹”按钮
        self._dc_hint = None
        self._dc_nf_row = None
        self._dc_nf_ent = None

        self.win_w = WIN_W
        self.win_h = WIN_H
        _enable_dpi_awareness()
        self.root = tk.Tk()
        # 按当前系统 DPI 自动缩放界面（可用 REMINDER_UI_SCALE 手动覆盖，便于调试）
        scale = None
        env_scale = os.environ.get("REMINDER_UI_SCALE", "").strip()
        if env_scale:
            try:
                v = float(env_scale)
                if 0.5 <= v <= 4.0:
                    scale = v
            except ValueError:
                scale = None
        if scale is None:
            scale = compute_ui_scale(self.root)
        apply_ui_scale(scale)
        self.win_w, self.win_h = WIN_W, WIN_H
        self._fallback_img = None
        self._apply_window_icon(self.root)
        self.root.title(f"桌面提醒 v{APP_VERSION}")
        self.root.configure(background=self.pal["bg"])
        self.fam = pick_font(self.root)
        self._init_fonts()
        if not os.environ.get("REMINDER_TEST"):
            self._load()
        self._build_ui()
        self.ime = SystemIME(self.root, on_commit=self._ime_after_commit)
        self.ime.attach(self.input)
        self._apply_geometry()
        self._render_tasks()
        self._bind_wheel()
        self._sync_theme_counters()

        self.root.after(1500, self._check_schedule)
        self.root.after(250, self._poll_flags)
        self._start_theme_watch()
        self._start_ipc()
        if os.environ.get("REMINDER_TEST"):
            self._run_test_mode()
        self.root.protocol("WM_DELETE_WINDOW", self.hide_main)
        self.root.mainloop()

    # ---------- 字体 ----------
    def _icon(self, names, px=32):
        """按当前系统图标主题取图标；取不到返回 None（调用方退回自绘）。"""
        try:
            return SystemIcons.photo(self.root, names, px, self.icon_theme, bool(self.dark))
        except Exception:
            return None

    def _apply_window_icon(self, win):
        """把系统应用图标设置到窗口/任务栏；取不到退回自绘小图标。"""
        img = self._icon(("appointment-new", "appointment", "document-new",
                          "distributor-logo-kylin", "utilities-default"), S(32))
        if img is None:
            img = self._fallback_icon()
        if img is not None:
            try:
                win.iconphoto(True, img)
            except Exception:
                pass

    def _fallback_icon(self):
        """无系统图标时的自绘兜底图标（纯 Tk，不依赖外部库）。"""
        if getattr(self, "_fallback_img", None) is not None:
            return self._fallback_img
        try:
            px = S(32)
            c = tk.PhotoImage(width=px, height=px, master=self.root)
            bg = self.pal["doing"]
            fg = "#FFFFFF"
            for y in range(px):
                row = []
                for x in range(px):
                    # 圆角方块 + 白色对勾
                    inside = (px // 8 <= x < px - px // 8 and px // 8 <= y < px - px // 8)
                    tick = (S(9) <= x <= S(14) and abs(y - (S(18) + (x - S(9)) // 2)) <= S(1)) or \
                           (S(14) <= x <= S(23) and abs(y - (S(23) - (x - S(14)))) <= S(1))
                    row.append(fg if tick else (bg if inside else self.pal["bg"]))
                c.put(" ".join(f"{{{v}}}" for v in row), to=(0, y))
            self._fallback_img = c
            return c
        except Exception:
            return None

    def _init_fonts(self):
        fam = self.fam
        F = lambda px, **kw: tkfont.Font(family=fam, size=-S(px), **kw)
        self.f_body = F(14)
        self.f_bold = F(14, weight="bold")
        self.f_small = F(12, weight="bold")
        self.f_tiny = F(12)
        self.f_title = F(15, weight="bold")
        self.f_big = F(16, weight="bold")
        self.f_done = F(14, overstrike=1)

    # ---------- 数据 ----------
    def _load(self, path=None):
        path = path or DATA_FILE
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self.tasks = list(data.get("tasks", []))
            for t in self.tasks:
                t.setdefault("deadline", None)
                t["input_date"] = task_input_date(t)
                # 已完成提醒记录完成时间（旧数据没有 done_at 时按 updated/created 推算）
                if t.get("status") == "done":
                    if not t.get("done_at"):
                        for _k in ("updated", "created"):
                            _v = str(t.get(_k) or "").strip()
                            try:
                                datetime.datetime.strptime(_v[:19], "%Y-%m-%d %H:%M:%S")
                                t["done_at"] = _v[:19]
                                break
                            except Exception:
                                continue
                        else:
                            t["done_at"] = now_str()
                else:
                    t.pop("done_at", None)
            _snz = data.get("cleanup_snooze_until")
            if isinstance(_snz, (int, float)):
                self.cleanup_snooze_until = float(_snz)
            pos = data.get("pos")
            if isinstance(pos, list) and len(pos) == 2:
                self.win_x, self.win_y = int(pos[0]), int(pos[1])
            # 轮次进度（本轮已闪过的 id / 本轮上次闪过的录入序号）：重启后接着走，不把上轮重复演一遍
            ids = {t.get("id") for t in self.tasks}
            rs = data.get("round_seen")
            if isinstance(rs, list):
                self._round_seen = {x for x in rs if x in ids}
            rc = data.get("round_cursor_seq")
            if rc is not None:
                try:
                    self._round_cursor_seq = int(rc)
                except (TypeError, ValueError):
                    self._round_cursor_seq = None
            self.next_seq = max([int(t.get("seq", 0)) for t in self.tasks], default=0) + 1
            ed = data.get("export_dir")
            if isinstance(ed, str) and ed.strip() and not os.environ.get("REMINDER_EXPORT_DIR"):
                self.export_dir = ed
            idir = data.get("import_dir")
            if isinstance(idir, str) and idir.strip() and os.path.isdir(idir):
                self.import_dir = idir
            # 工作日 / 工作时段（缺省或非法时回到默认周一至周五 8:30—17:00）
            apply_work_schedule(DEFAULT_WORK_DAYS, DEFAULT_WORK_START_MIN, DEFAULT_WORK_END_MIN)
            wd = data.get("work_days")
            ws = data.get("work_start")
            we = data.get("work_end")
            if isinstance(wd, list) or ws is not None or we is not None:
                if not apply_work_schedule(wd if isinstance(wd, list) else None, ws, we):
                    apply_work_schedule(DEFAULT_WORK_DAYS, DEFAULT_WORK_START_MIN, DEFAULT_WORK_END_MIN)
            return True
        except Exception:
            self.tasks = []
            return False

    def save(self):
        tmp = DATA_FILE + ".tmp"
        try:
            os.makedirs(os.path.dirname(DATA_FILE) or ".", exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"tasks": self.tasks, "pos": [self.win_x, self.win_y],
                           "export_dir": self.export_dir,
                           "import_dir": getattr(self, "import_dir", ""),
                           "cleanup_snooze_until": self.cleanup_snooze_until,
                           "work_days": list(WORK_DAYS),
                           "work_start": fmt_hhmm(WORK_START_MIN),
                           "work_end": fmt_hhmm(WORK_END_MIN),
                           "round_seen": sorted(self._round_seen),
                           "round_cursor_seq": self._round_cursor_seq},
                          f, ensure_ascii=False, indent=1)
            os.replace(tmp, DATA_FILE)
            return True
        except Exception as e:
            print("保存失败:", e, flush=True)
            return False

    # ---------- 主题登记 ----------
    def _reg(self, w, card=False, **mapping):
        (self._card_tw if card else self._tw).append((w, mapping))
        return w

    def _apply_theme(self):
        self.accent = system_accent_color()
        self.pal = build_palette(self.dark, self.accent)
        self._fallback_img = None
        self._apply_window_icon(self.root)
        p = self.pal
        for w, m in self._tw + self._card_tw:
            try:
                for opt, key in m.items():
                    w.configure(**{opt: p[key]})
            except tk.TclError:
                pass
        try:
            self.input.tag_configure("ph", foreground=p["sub"])
        except tk.TclError:
            pass
        self._style_scrollbar()
        if self.export_win is not None:
            try:
                if self.export_win.winfo_exists():
                    self.export_win.destroy()
            except tk.TclError:
                pass
            self.export_win = None
        if self.import_win is not None:
            try:
                if self.import_win.winfo_exists():
                    self.import_win.destroy()
            except tk.TclError:
                pass
            self.import_win = None
        if self.data_win is not None:
            try:
                if self.data_win.winfo_exists():
                    self.data_win.destroy()
            except tk.TclError:
                pass
            self.data_win = None
        if self.dir_chooser_win is not None:
            try:
                if self.dir_chooser_win.winfo_exists():
                    self.dir_chooser_win.destroy()
            except tk.TclError:
                pass
            self.dir_chooser_win = None
        if self.work_win is not None:
            try:
                if self.work_win.winfo_exists():
                    self.work_win.destroy()
            except tk.TclError:
                pass
            self.work_win = None
        if self.cleanup_win is not None:
            try:
                if self.cleanup_win.winfo_exists():
                    self.cleanup_win.destroy()
            except tk.TclError:
                pass
            self.cleanup_win = None
        if self.popup_win is not None:
            self._close_popup()
        self._refresh_flash_spec()
        if self.flash_win is not None and self.flash_win.winfo_exists():
            self._paint_flash(self._flash_phase)

    def _sync_theme(self):
        d = detect_dark()
        if d != self.dark:
            self.dark = d
            self._apply_theme()

    def _poll_flags(self):
        """主线程轮询后台线程传来的标志，避免跨线程直接操作 Tk。"""
        if self._wake_ev.is_set():
            self._wake_ev.clear()
            self.show_main()
        if self._theme_ev.is_set():
            self._theme_ev.clear()
            self._sync_theme()
        self.root.after(250, self._poll_flags)

    def _start_theme_watch(self):
        def watch():
            # Linux 桌面有 gsettings 时用 monitor 即时响应；其它系统/无 monitor 时定时轮询兜底
            if IS_LINUX and shutil.which("gsettings"):
                try:
                    p = subprocess.Popen(
                        ["gsettings", "monitor", "org.ukui.style", "style-name", "widget-theme-name"],
                        stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True,
                    )
                    for _line in p.stdout:
                        self._theme_ev.set()
                except Exception:
                    pass
            while True:
                time.sleep(4)
                self._theme_ev.set()

        threading.Thread(target=watch, daemon=True).start()

    def _style_scrollbar(self):
        p = self.pal
        s = getattr(self, "sty", None)
        if s is None:
            return
        # 系统原生主题下不覆盖滚动条配色，交给系统绘制
        if getattr(self, "native_theme", "clam") in ("vista", "xpnative", "winnative", "aqua"):
            return
        for name, trough in (("Rem.Vertical.TScrollbar", p["bg"]), ("Exp.Vertical.TScrollbar", p["panel"])):
            s.configure(name,
                        troughcolor=trough, background=p["border"],
                        bordercolor=trough, darkcolor=p["border"], lightcolor=p["border"],
                        arrowcolor=p["sub"], gripcount=0, arrowsize=S(9), width=S(9))
            s.map(name, background=[("active", p["sub"])], arrowcolor=[("active", p["text"])])

    # ---------- 界面 ----------
    def _build_ui(self):
        p = self.pal
        self.sty = ttk.Style(self.root)
        self.native_theme = system_ttk_theme(self.root)
        try:
            self.sty.theme_use(self.native_theme)
        except tk.TclError:
            self.native_theme = "clam"
        # 原生主题（Windows vista/xpnative、macOS aqua）下尽量保留系统原生观感，
        # 只调字体；clam 等可定制主题再按系统色细化滚动条。
        try:
            self.sty.configure("TScrollbar", arrowsize=S(9), width=S(9))
        except tk.TclError:
            pass

        outer = tk.Frame(self.root, background=p["bg"], highlightthickness=1,
                         highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)
        self._reg(outer, background="bg", highlightbackground="border")

        # 输入区
        pad = tk.Frame(outer, background=p["bg"])
        pad.pack(fill="x", padx=12, pady=(12, 10))
        self._reg(pad, background="bg")

        inp = tk.Frame(pad, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        inp.pack(fill="x")
        self._reg(inp, background="panel", highlightbackground="border")

        self.input = tk.Text(inp, width=10, height=3, background=p["panel"], foreground=p["text"], insertbackground=p["text"],
                             relief="flat", bd=0, wrap="word", font=self.f_body,
                             padx=8, pady=7, highlightthickness=0)
        self.input.pack(side="left", fill="both", expand=True)
        self._reg(self.input, background="panel", foreground="text", insertbackground="text")
        self.input.tag_configure("ph", foreground=p["sub"])

        add_btn = tk.Label(inp, text="添加", background=p["hover"], foreground=p["text"], font=self.f_bold,
                            padx=12, pady=0)
        # 先于输入框占用右侧空间（字体/缩放变化时不会被输入框挤掉）
        add_btn.pack(side="right", fill="y", padx=4, pady=4, before=self.input)
        self._reg(add_btn, background="hover", foreground="text")
        add_btn.bind("<Button-1>", lambda e: self._add_task())
        add_btn.bind("<Enter>", lambda e: add_btn.configure(background=self.pal["border"]))
        add_btn.bind("<Leave>", lambda e: add_btn.configure(background=self.pal["hover"]))

        self.input.bind("<Return>", self._on_input_return)
        self.input.bind("<FocusIn>", self._input_focus_in)
        self.input.bind("<FocusOut>", self._input_focus_out)
        self._show_ph()

        # 列表上方工具栏：标题 + 一键清除
        bar = tk.Frame(outer, background=p["bg"])
        bar.pack(fill="x", padx=12, pady=(0, 4))
        self._reg(bar, background="bg")
        tk.Label(bar, text="提醒内容", background=p["bg"], foreground=p["sub"],
                  font=self.f_tiny).pack(side="left")
        clear_lbl = tk.Label(bar, text="一键清除", background=p["bg"], foreground=p["sub"],
                              font=self.f_tiny, padx=6, pady=1)
        clear_lbl.pack(side="right")
        self._reg(clear_lbl, background="bg", foreground="sub")
        clear_lbl.bind("<Button-1>", lambda e: self._clear_tasks())
        clear_lbl.bind("<Enter>", lambda e: clear_lbl.configure(foreground="#E5484D"))
        clear_lbl.bind("<Leave>", lambda e: clear_lbl.configure(foreground=self.pal["sub"]))

        # 列表区
        list_wrap = tk.Frame(outer, background=p["bg"])
        list_wrap.pack(fill="both", expand=True, padx=(12, 6), pady=(0, 4))
        self._reg(list_wrap, background="bg")

        self.canvas = tk.Canvas(list_wrap, background=p["bg"], highlightthickness=0, bd=0)
        self.scrollbar = ttk.Scrollbar(list_wrap, orient="vertical", style="Rem.Vertical.TScrollbar",
                                       command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y", padx=(4, 0))
        self._reg(self.canvas, background="bg")

        self.list_frame = tk.Frame(self.canvas, background=p["bg"])
        self._reg(self.list_frame, background="bg")
        self.list_win = self.canvas.create_window((0, 0), window=self.list_frame, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.list_win, width=e.width))
        self.list_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._style_scrollbar()

        # 底栏
        foot = tk.Frame(outer, background=p["bg"])
        foot.pack(fill="x", padx=12, pady=(0, 8))
        self._reg(foot, background="bg")
        self.foot_lbl = tk.Label(foot, text="", background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w")
        self.foot_lbl.pack(side="left")
        self._reg(self.foot_lbl, background="bg", foreground="sub")
        self._btn(foot, "退出", self.quit, font=self.f_tiny, pad=(7, 2), fg_key="sub").pack(side="right")
        self._btn(foot, "测试", lambda: self._trigger_reminder("test"), font=self.f_tiny, pad=(7, 2)).pack(side="right", padx=(0, 2))
        self._btn(foot, "导出", self._export_clicked, font=self.f_tiny, pad=(7, 2)).pack(side="right", padx=(0, 2))
        self._btn(foot, "导入", self._import_clicked, font=self.f_tiny, pad=(7, 2)).pack(side="right", padx=(0, 2))
        self._btn(foot, "数据位置", self._open_data_dialog, font=self.f_tiny, pad=(7, 2)).pack(side="right", padx=(0, 2))
        self._btn(foot, "工作时段", self._open_work_dialog, font=self.f_tiny, pad=(7, 2)).pack(side="right", padx=(0, 2))

    def _btn(self, parent, text, cmd, font=None, pad=(10, 4), fg_key="text"):
        p = self.pal
        lbl = tk.Label(parent, text=text, background=p["bg"], foreground=p[fg_key], font=font or self.f_body,
                        padx=pad[0], pady=pad[1])
        self._reg(lbl, background="bg", foreground=fg_key)
        lbl.bind("<Button-1>", lambda e: cmd())
        lbl.bind("<Enter>", lambda e: lbl.configure(background=self.pal["hover"]))
        lbl.bind("<Leave>", lambda e: lbl.configure(background=self.pal["bg"]))
        return lbl

    def _bind_wheel(self):
        # 整窗任意位置（卡片文字、列表、边距、输入框、滚动条、底栏）滚轮都能翻清单
        self.canvas.configure(yscrollincrement=1)

        for w in (self.input, self.canvas, self.scrollbar):
            for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
                w.bind(seq, self._on_wheel)   # 控件级绑定优先，挡掉 Text 自带的滚轮

        for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
            self.root.bind_all(seq, self._on_wheel)

    def _scroll_list(self, px):
        try:
            if self.canvas.bbox("all") is None:
                return
            self.canvas.yview_scroll(int(px), "units")
        except tk.TclError:
            pass

    def _on_wheel(self, e):
        num = getattr(e, "num", None)
        delta = getattr(e, "delta", 0)
        if num == 4 or delta > 0:
            self._scroll_list(-WHEEL_STEP)
        elif num == 5 or delta < 0:
            self._scroll_list(WHEEL_STEP)
        return "break"

    # ---------- 窗口位置 ----------
    def _apply_geometry(self):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        # 小屏幕/高分屏下窗口尺寸不超过可用屏幕区域（给标题栏和任务栏留出空间）
        self.win_w = min(WIN_W, max(S(300), sw - S(16)))
        self.win_h = min(WIN_H, max(S(360), sh - S(96)))
        if self.win_x is None:
            self.win_x = sw - self.win_w - S(36)
            self.win_y = S(96)
        self.win_x = max(0, min(self.win_x, sw - self.win_w))
        self.win_y = max(0, min(self.win_y, sh - self.win_h - S(48)))
        self.root.geometry(f"{self.win_w}x{self.win_h}+{self.win_x}+{self.win_y}")
        self.root.update_idletasks()

    def _remember_pos(self):
        try:
            m = re.search(r"([+-]-?\d+)([+-]-?\d+)$", self.root.geometry())
            if m:
                self.win_x, self.win_y = int(m.group(1)), int(m.group(2))
        except Exception:
            pass
        self.save()

    # ---------- 输入法上屏后的收尾 ----------
    def _ime_after_commit(self, widget):
        try:
            if widget is self.edit_txt and widget.winfo_exists():
                self._autosize_edit(widget, widget.master.winfo_width())
        except (tk.TclError, AttributeError):
            pass

    # ---------- 输入框 placeholder ----------
    def _show_ph(self):
        self.input.delete("1.0", "end")
        self.input.insert("1.0", PH_TEXT, "ph")
        self._ph_on = True

    def _input_focus_in(self, e):
        if self._ph_on:
            self.input.delete("1.0", "end")
            self._ph_on = False

    def _input_focus_out(self, e):
        if self._ph_on:
            return
        if not self.input.get("1.0", "end-1c").strip():
            self._show_ph()

    def _on_input_return(self, e):
        if e.state & 0x1:      # Shift+回车=换行
            return None
        self._add_task()
        return "break"

    # ---------- 任务操作 ----------
    def _add_task(self):
        self.ime.reset()
        if self._ph_on:
            return
        text = self.input.get("1.0", "end-1c").strip()
        if not text:
            return
        self.tasks.append({
            "id": uuid4().hex[:8],
            "text": text,
            "status": "todo",
            "seq": self.next_seq,
            "input_date": now_date(),
            "created": now_str(),
            "updated": now_str(),
            "deadline": deadline_to_str(parse_deadline(text)),
        })
        self.next_seq += 1
        self.save()
        self.input.delete("1.0", "end")
        self._ph_on = False
        try:
            focused = self.root.focus_get() is self.input
        except Exception:
            focused = False
        if not focused:
            self._show_ph()
        self._render_tasks()
        self.canvas.yview_moveto(0)

    def _set_status(self, tid, status):
        """把指定任务直接设为某个状态（单条提醒窗里的状态选择按钮用）。"""
        self._harvest_edit(tid)
        self._close_cleanup_if_open()
        for t in self.tasks:
            if t["id"] == tid:
                if t["status"] != status:
                    t["status"] = status
                    t["updated"] = now_str()
                    if status == "done":
                        t["done_at"] = now_str()
                    else:
                        t.pop("done_at", None)
                break
        self.save()
        self._render_tasks()

    def _cycle_status(self, tid):
        self._harvest_edit(tid)
        self._close_cleanup_if_open()
        for t in self.tasks:
            if t["id"] == tid:
                t["status"] = STATUS_ORDER[(STATUS_ORDER.index(t["status"]) + 1) % 3]
                t["updated"] = now_str()
                if t["status"] == "done":
                    t["done_at"] = now_str()
                else:
                    t.pop("done_at", None)
                break
        self.save()
        self._render_tasks()

    def _delete_task(self, tid):
        if self.editing_id == tid:
            self.editing_id = None
            self.edit_txt = None
            self._edit_orig = None
            self._cancel_edit_job()
        self._close_cleanup_if_open()
        self.tasks = [t for t in self.tasks if t["id"] != tid]
        self.save()
        self._render_tasks()

    def _clear_tasks(self):
        """一键清除全部提醒内容（需确认）。"""
        if not self.tasks:
            self._toast("没有可清除的提醒内容", 2500)
            return
        self.ime.reset()
        n = len(self.tasks)
        try:
            ans = messagebox.askyesno(
                "一键清除",
                f"确定清除全部 {n} 条提醒内容吗？\n清除后无法恢复。",
                parent=self.root)
        except Exception:
            ans = False
        if not ans:
            return
        self._stop_flash()
        self._close_popup()
        self._close_cleanup_if_open()
        self.editing_id = None
        self.edit_txt = None
        self._edit_orig = None
        self._cancel_edit_job()
        self.tasks = []
        self.next_seq = 1
        self._sound_done.clear()
        self.remind_cursor = None
        self._round_seen = set()
        self._round_cursor_seq = None
        self.save()
        self._render_tasks()
        self._toast(f"已清除全部 {n} 条提醒内容", 3000)

    # ---------- 修改提醒内容 ----------
    def _harvest_edit(self, tid, reset_ime=True):
        """该条正在编辑时，把编辑框里当前的文字收回任务（不重绘）。"""
        if self.editing_id != tid or self.edit_txt is None:
            return
        if reset_ime:
            self.ime.reset()
        try:
            if self.edit_txt.winfo_exists():
                val = self.edit_txt.get("1.0", "end-1c").strip()
                if val:
                    for t in self.tasks:
                        if t["id"] == tid and t["text"] != val:
                            t["text"] = val
                            t["updated"] = now_str()
                            t["deadline"] = deadline_to_str(parse_deadline(val))
                            break
        except tk.TclError:
            pass

    def _cancel_edit_job(self):
        if self._edit_save_job is not None:
            try:
                self.root.after_cancel(self._edit_save_job)
            except Exception:
                pass
            self._edit_save_job = None

    def _schedule_edit_autosave(self, tid):
        """停止输入约 1.2 秒后自动把编辑内容写回提醒并保存到数据文件。"""
        self._cancel_edit_job()
        self._edit_save_job = self.root.after(1200, lambda: self._autosave_edit(tid))

    def _autosave_edit(self, tid):
        self._edit_save_job = None
        if self.editing_id != tid or self.edit_txt is None:
            return
        try:
            if not self.edit_txt.winfo_exists():
                return
        except tk.TclError:
            return
        self._harvest_edit(tid, reset_ime=False)
        self.save()

    def _on_edit_focus_out(self, tid, widget):
        """编辑框失焦（点到别处/切到别的窗口）时立即收回文字并保存，避免内容丢失。"""
        if self.editing_id != tid or self.edit_txt is not widget:
            return
        try:
            if not widget.winfo_exists():
                return
        except tk.TclError:
            return
        self._harvest_edit(tid)
        self.save()

    def _start_edit(self, tid):
        if self.editing_id == tid:
            self._focus_edit(self.edit_txt)
            return
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        self._cancel_edit_job()
        task = self._find_task(tid)
        self._edit_orig = None
        if task is not None:
            self._edit_orig = {"text": task.get("text", ""), "updated": task.get("updated"),
                               "deadline": task.get("deadline")}
        self.editing_id = tid
        self._render_tasks()

    def _cancel_edit(self):
        self.ime.reset()
        self._cancel_edit_job()
        tid = self.editing_id
        orig = self._edit_orig
        if tid and orig is not None:
            for t in self.tasks:
                if t["id"] == tid:
                    t["text"] = orig.get("text", t.get("text", ""))
                    t["updated"] = orig.get("updated", t.get("updated"))
                    t["deadline"] = orig.get("deadline")
                    break
            self.save()
        self.editing_id = None
        self.edit_txt = None
        self._edit_orig = None
        self._render_tasks()

    def _save_edit(self, tid=None, txt=None):
        tid = tid or self.editing_id
        txt = txt or self.edit_txt
        if not tid or txt is None:
            return
        self.ime.reset()
        try:
            new = txt.get("1.0", "end-1c").strip()
        except tk.TclError:
            return
        if not new:
            self._toast("内容不能为空；不要这条可点右上角 × 删除", 3200)
            return
        for t in self.tasks:
            if t["id"] == tid:
                if t["text"] != new:
                    t["text"] = new
                    t["updated"] = now_str()
                    t["deadline"] = deadline_to_str(parse_deadline(new))
                break
        self._cancel_edit_job()
        self.editing_id = None
        self.edit_txt = None
        self._edit_orig = None
        self.save()
        self._render_tasks()

    def _estimate_edit_height(self, text):
        lines = 0
        for para in str(text).split("\n"):
            lines += max(1, (len(para) + 21) // 22)
        return max(2, min(10, lines))

    def _edit_lines(self, text, width_px):
        """按可用像素宽度估算折行后的行数（不依赖 Tk 的 displaylines，稳定可控）。"""
        avail = max(S(80), width_px)
        lines = 0
        for para in str(text).split("\n"):
            if not para:
                lines += 1
                continue
            cur = 0
            cnt = 1
            for ch in para:
                try:
                    cw = self.f_body.measure(ch)
                except tk.TclError:
                    cw = S(14)
                if cur + cw > avail:
                    cnt += 1
                    cur = cw
                else:
                    cur += cw
            lines += cnt
        return max(2, min(10, lines))

    def _autosize_edit(self, txt, width_px=0):
        try:
            if txt is None or not txt.winfo_exists():
                return
            w_px = width_px if width_px > S(20) else txt.winfo_width()
            if w_px <= S(20):
                return
            n = self._edit_lines(txt.get("1.0", "end-1c"), w_px - S(12))
            cur = int(float(str(txt.cget("height"))))
            if cur != n:
                txt.configure(height=n)
        except (tk.TclError, ValueError, TypeError):
            pass

    def _focus_edit(self, txt):
        try:
            if txt is None or not txt.winfo_exists():
                return
            txt.focus_set()
            txt.mark_set("insert", "end-1c")
            txt.see("insert")
        except tk.TclError:
            pass

    def _toast(self, msg, ms=3500):
        try:
            self.foot_lbl.configure(text=msg)
        except tk.TclError:
            return
        if self._toast_job is not None:
            try:
                self.root.after_cancel(self._toast_job)
            except Exception:
                pass

        def restore():
            self._toast_job = None
            self._sync_theme_counters()

        self._toast_job = self.root.after(ms, restore)

    def _render_tasks(self):
        p = self.pal
        if getattr(self, "ime", None) is not None:
            self.ime.reset()
        prev_y = 0.0
        try:
            prev_y = self.canvas.yview()[0]
        except tk.TclError:
            pass
        self.edit_txt = None
        for w in self.list_frame.winfo_children():
            w.destroy()
        self._card_tw.clear()
        self._dl_labels.clear()

        if not self.tasks:
            hint = tk.Label(self.list_frame, text="还没有提醒事项\n在上面写一条，回车即可添加",
                            background=p["bg"], foreground=p["sub"], font=self.f_body, justify="center", padx=0, pady=60)
            hint.pack(fill="x")
            self._reg(hint, card=True, background="bg", foreground="sub")
        else:
            ordered = sorted(self.tasks, key=lambda t: (STATUS_ORDER.index(t["status"]), t.get("seq", 0)))
            for t in ordered:
                self._build_card(t)
        self.list_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        try:
            self.canvas.yview_moveto(prev_y)
        except tk.TclError:
            pass
        self._sync_theme_counters()

    def _build_card(self, task):
        p = self.pal
        st = task["status"]
        wrap = tk.Frame(self.list_frame, background=p["bg"])
        wrap.pack(fill="x", pady=(0, 8))
        self._reg(wrap, card=True, background="bg")

        card = tk.Frame(wrap, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        card.pack(fill="x")
        self._reg(card, card=True, background="panel", highlightbackground="border")

        bar = tk.Frame(card, background=p[st], width=S(4))
        bar.pack(side="left", fill="y")
        self._reg(bar, card=True, background=st)

        body = tk.Frame(card, background=p["panel"])
        body.pack(side="left", fill="both", expand=True, padx=(S(10), S(6)), pady=S(7))
        self._reg(body, card=True, background="panel")

        top = tk.Frame(body, background=p["panel"])
        top.pack(fill="x")
        self._reg(top, card=True, background="panel")

        badge = tk.Label(top, text=STATUS_LABEL[st], background=p[st + "_bg"], foreground=p[st],
                          font=self.f_small, padx=7, pady=1)
        badge.pack(side="left")
        self._reg(badge, card=True, background=st + "_bg", foreground=st)
        badge.bind("<Button-1>", lambda e, tid=task["id"]: self._cycle_status(tid))

        del_lbl = tk.Label(top, text="×", background=p["panel"], foreground=p["sub"], font=self.f_body,
                            padx=6, pady=0)
        del_lbl.pack(side="right")
        self._reg(del_lbl, card=True, background="panel", foreground="sub")
        del_lbl.bind("<Button-1>", lambda e, tid=task["id"]: self._delete_task(tid))
        del_lbl.bind("<Enter>", lambda e: del_lbl.configure(foreground="#E5484D"))
        del_lbl.bind("<Leave>", lambda e: del_lbl.configure(foreground=self.pal["sub"]))

        edit_lbl = tk.Label(top, text="改", background=p["panel"], foreground=p["sub"], font=self.f_tiny,
                             padx=6, pady=0)
        edit_lbl.pack(side="right")
        self._reg(edit_lbl, card=True, background="panel", foreground="sub")
        edit_lbl.bind("<Button-1>", lambda e, tid=task["id"]: self._start_edit(tid))
        edit_lbl.bind("<Enter>", lambda e: edit_lbl.configure(foreground=self.pal["text"]))
        edit_lbl.bind("<Leave>", lambda e: edit_lbl.configure(foreground=self.pal["sub"]))

        if self.editing_id == task["id"]:
            # ---- 编辑态：卡片内直接改文字 ----
            edit = tk.Text(body, height=self._estimate_edit_height(task["text"]), background=p["panel"],
                           foreground=p["text"], insertbackground=p["text"], relief="flat", bd=0,
                           wrap="word", font=self.f_body, padx=3, pady=3, highlightthickness=1,
                           highlightbackground=p["border"], highlightcolor=p["doing"])
            edit.pack(fill="x", pady=(5, 0))
            self._reg(edit, card=True, background="panel", foreground="text", insertbackground="text",
                      highlightbackground="border", highlightcolor="doing")
            self.ime.attach(edit)
            edit.insert("1.0", task["text"])
            self.edit_txt = edit

            row = tk.Frame(body, background=p["panel"])
            row.pack(fill="x", pady=(6, 0))
            self._reg(row, card=True, background="panel")

            save = tk.Label(row, text="保存", background=p["text"], foreground=p["panel"], font=self.f_small,
                             padx=10, pady=2)
            save.pack(side="left")
            self._reg(save, card=True, background="text", foreground="panel")
            save.bind("<Button-1>", lambda e, tid=task["id"], w=edit: self._save_edit(tid, w))

            cancel = tk.Label(row, text="取消", background=p["hover"], foreground=p["text"], font=self.f_small,
                               padx=10, pady=2)
            cancel.pack(side="left", padx=(6, 0))
            self._reg(cancel, card=True, background="hover", foreground="text")
            cancel.bind("<Button-1>", lambda e: self._cancel_edit())

            hint = tk.Label(row, text="Ctrl+回车 保存 · Esc 取消", background=p["panel"], foreground=p["sub"],
                             font=self.f_tiny)
            hint.pack(side="right")
            self._reg(hint, card=True, background="panel", foreground="sub")

            edit.bind("<Control-Return>", lambda e, tid=task["id"], w=edit: (self._save_edit(tid, w), "break")[1])
            edit.bind("<Escape>", lambda e: (self._cancel_edit(), "break")[1])

            def _edit_wheel(e, w=edit):
                try:
                    top, bottom = w.yview()
                except tk.TclError:
                    return "break"
                num = getattr(e, "num", None)
                delta = getattr(e, "delta", 0)
                if top > 0.0001 or bottom < 0.9999:
                    if num == 4 or delta > 0:
                        w.yview_scroll(-2, "units")
                    elif num == 5 or delta < 0:
                        w.yview_scroll(2, "units")
                    return "break"
                return self._on_wheel(e)

            for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
                edit.bind(seq, _edit_wheel)

            def _fit(e=None, w=edit, b=body):
                try:
                    if not b.winfo_exists() or not w.winfo_exists():
                        return
                    self._autosize_edit(w, b.winfo_width())
                except tk.TclError:
                    pass

            def _on_key_release(e=None, tid=task["id"], w=edit):
                _fit()
                self._schedule_edit_autosave(tid)

            edit.bind("<KeyRelease>", _on_key_release)
            edit.bind("<FocusOut>", lambda e, tid=task["id"], w=edit: self._on_edit_focus_out(tid, w))
            body.bind("<Configure>", _fit)
            self.root.after(60, _fit)
            self.root.after(90, lambda w=edit: self._focus_edit(w))
        else:
            done = (st == "done")
            txt = tk.Label(body, text=task["text"], background=p["panel"],
                           foreground=p["done_text"] if done else p["text"],
                           font=self.f_done if done else self.f_body,
                           anchor="w", justify="left", wraplength=S(330))
            txt.pack(fill="x", anchor="w", pady=(5, 0))
            self._reg(txt, card=True, background="panel", foreground="done_text" if done else "text")
            txt._done_flag = done
            txt.bind("<Double-Button-1>", lambda e, tid=task["id"]: self._start_edit(tid))

            dl_dt = deadline_from_task(task)
            if dl_dt is not None and not done:
                dl_lbl = tk.Label(body, text=deadline_brief(dl_dt), background=p["panel"],
                                   foreground=p["sub"], font=self.f_tiny, anchor="w")
                dl_lbl.pack(fill="x", anchor="w", pady=(3, 0))
                self._reg(dl_lbl, card=True, background="panel", foreground="sub")
                self._dl_labels[task["id"]] = dl_lbl

            def _on_body_cfg(e, lbl=txt, b=body):
                try:
                    w = max(S(120), b.winfo_width() - S(8))
                    if abs(lbl.cget("wraplength") - w) > S(4):
                        lbl.configure(wraplength=w)
                except tk.TclError:
                    pass
            body.bind("<Configure>", _on_body_cfg)

    # ---------- 工作日期与时间 ----------
    def _open_work_dialog(self):
        if self.work_win is not None:
            try:
                if self.work_win.winfo_exists():
                    self.work_win.lift()
                    self.work_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.work_win = None
        p = self.pal
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W, H = min(S(424), sw - S(16)), min(S(306), sh - S(80))
        x = self.root.winfo_rootx() + (self.win_w - W) // 2
        y = self.root.winfo_rooty() + S(40)
        x = max(S(8), min(x, sw - W - S(8)))
        y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.work_win = w
        w.title("工作日期与时间")
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.transient(self.root)
        w.geometry(f"{W}x{H}+{x}+{y}")

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        head = tk.Label(outer, text="工作日期与时间", background=p["bg"], foreground=p["text"],
                         font=self.f_title, anchor="w")
        head.pack(fill="x", padx=16, pady=(12, 4))

        cur = tk.Label(outer, text=f"当前：{work_schedule_text()}，每 {REMIND_EVERY_MIN} 分钟提醒一次",
                        background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w")
        cur.pack(fill="x", padx=16, pady=(0, 8))

        box = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        box.pack(fill="x", padx=16, pady=(0, 6))

        tk.Label(box, text="工作日（可多选，点一下选中 / 再点取消）", background=p["panel"],
                  foreground=p["sub"], font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(8, 4))

        dayrow = tk.Frame(box, background=p["panel"])
        dayrow.pack(fill="x", padx=10, pady=(0, 10))
        selected = set(WORK_DAYS)
        self._work_btns = {}
        for d in range(7):
            b = tk.Label(dayrow, text=WEEKDAY_NAMES[d], background=p["hover"], foreground=p["text"],
                          font=self.f_tiny, padx=8, pady=4)
            b.pack(side="left", padx=(0, 4))
            self._work_btns[d] = b

        def refresh_days():
            for d, b in self._work_btns.items():
                if d in selected:
                    b.configure(background=p["doing"], foreground="#FFFFFF")
                else:
                    b.configure(background=p["hover"], foreground=p["text"])

        def make_toggle(d):
            def handler(e=None):
                if d in selected:
                    selected.discard(d)
                else:
                    selected.add(d)
                refresh_days()
                self._set_work_hint(" ")
                return "break"
            return handler

        for d, b in self._work_btns.items():
            b.bind("<Button-1>", make_toggle(d))
        refresh_days()

        tk.Label(box, text="工作时段（24 小时制，如 08:30、17:00）", background=p["panel"],
                  foreground=p["sub"], font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(0, 4))

        trow = tk.Frame(box, background=p["panel"])
        trow.pack(fill="x", padx=10, pady=(0, 10))

        def make_entry(init):
            ent = tk.Entry(trow, width=7, background=p["bg"], foreground=p["text"],
                           insertbackground=p["text"], relief="flat", highlightthickness=1,
                           highlightbackground=p["border"], highlightcolor=p["doing"],
                           font=self.f_tiny, justify="center")
            ent.insert(0, init)

            def on_focus_in(e=None, x=ent):
                try:
                    x.selection_range(0, "end")
                    x.icursor("end")
                except tk.TclError:
                    pass
            ent.bind("<FocusIn>", on_focus_in)
            return ent

        tk.Label(trow, text="从", background=p["panel"], foreground=p["text"],
                  font=self.f_tiny).pack(side="left")
        self._work_start_ent = make_entry(fmt_hhmm(WORK_START_MIN))
        self._work_start_ent.pack(side="left", padx=(6, 10), ipady=3)
        tk.Label(trow, text="到", background=p["panel"], foreground=p["text"],
                  font=self.f_tiny).pack(side="left")
        self._work_end_ent = make_entry(fmt_hhmm(WORK_END_MIN))
        self._work_end_ent.pack(side="left", padx=(6, 0), ipady=3)
        tk.Label(box, text="结束时刻本身不含在工作时段内；“下班前 / 上班前”等文字时间也按这里的起止时间计算。",
                  background=p["panel"], foreground=p["sub"], font=self.f_tiny, anchor="w",
                  justify="left", wraplength=W - S(60)).pack(anchor="w", padx=10, pady=(0, 8))

        self._work_hint = tk.Label(outer, text=" ", background=p["bg"], foreground=p["sub"],
                                    font=self.f_tiny, anchor="w", justify="left", wraplength=W - S(40))
        self._work_hint.pack(fill="x", padx=16, pady=(0, 2))

        bottom = tk.Frame(outer, background=p["bg"])
        bottom.pack(fill="x", padx=16, pady=(0, 10), side="bottom", before=head)

        def on_save(e=None):
            days = sorted(selected)
            if not days:
                self._set_work_hint("至少选择一个工作日", True)
                return "break"
            st = hhmm_to_min(self._work_start_ent.get())
            if st is None:
                self._set_work_hint("开始时间格式不对，请按 08:30 这样填写", True)
                return "break"
            en = hhmm_to_min(self._work_end_ent.get())
            if en is None:
                self._set_work_hint("结束时间格式不对，请按 17:00 这样填写", True)
                return "break"
            if st >= en:
                self._set_work_hint("结束时间要晚于开始时间", True)
                return "break"
            if not apply_work_schedule(days, st, en):
                self._set_work_hint("设置无效，请检查后重试", True)
                return "break"
            self.save()
            self.last_slot_key = slot_key(datetime.datetime.now())
            self._close_work_dialog()
            self._toast(f"工作时段已设为 {work_schedule_text(days, st, en)}", 4000)
            return "break"

        def on_reset(e=None):
            selected.clear()
            selected.update(DEFAULT_WORK_DAYS)
            refresh_days()
            self._work_start_ent.delete(0, "end")
            self._work_start_ent.insert(0, fmt_hhmm(DEFAULT_WORK_START_MIN))
            self._work_end_ent.delete(0, "end")
            self._work_end_ent.insert(0, fmt_hhmm(DEFAULT_WORK_END_MIN))
            self._set_work_hint("已填入默认值（周一至周五 08:30—17:00），点“保存”生效")
            return "break"

        save_b = tk.Label(bottom, text="保存", background=p["doing"], foreground="#FFFFFF",
                           font=self.f_tiny, padx=14, pady=4)
        save_b.pack(side="right")
        save_b.bind("<Button-1>", on_save)
        cancel = tk.Label(bottom, text="取消", background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                           padx=10, pady=2)
        cancel.pack(side="right", padx=(0, 6))
        cancel.bind("<Button-1>", lambda e: self._close_work_dialog())
        cancel.bind("<Enter>", lambda e: cancel.configure(foreground=self.pal["text"]))
        cancel.bind("<Leave>", lambda e: cancel.configure(foreground=self.pal["sub"]))
        reset = tk.Label(bottom, text="恢复默认", background=p["bg"], foreground=p["doing"], font=self.f_tiny,
                          padx=4, pady=2)
        reset.pack(side="left")
        reset.bind("<Button-1>", on_reset)

        w.protocol("WM_DELETE_WINDOW", self._close_work_dialog)
        w.bind("<Escape>", lambda e: self._close_work_dialog())
        w.bind("<Return>", on_save)
        # 按实际内容所需高度自适应（适配不同系统字体/DPI），避免底部被裁掉或留大片空白
        w.update_idletasks()
        need_h = outer.winfo_reqheight()
        new_h = min(sh - S(80), max(S(160), need_h))
        if abs(new_h - H) > 2:
            H = new_h
            y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
            w.geometry(f"{W}x{H}+{x}+{y}")
        w.lift()
        w.focus_force()

    def _close_work_dialog(self):
        if self.work_win is not None:
            try:
                if self.work_win.winfo_exists():
                    self.work_win.destroy()
            except tk.TclError:
                pass
        self.work_win = None
        self._work_btns = {}
        self._work_start_ent = None
        self._work_end_ent = None
        self._work_hint = None

    def _set_work_hint(self, msg, error=False):
        try:
            if self._work_hint is not None and self._work_hint.winfo_exists():
                self._work_hint.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
        except (tk.TclError, AttributeError):
            pass

    # ---------- 数据保存位置 ----------
    def _open_data_dialog(self):
        if self.data_win is not None:
            try:
                if self.data_win.winfo_exists():
                    self.data_win.lift()
                    self.data_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.data_win = None
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        p = self.pal
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W, H = min(S(424), sw - S(16)), min(S(248), sh - S(80))
        x = self.root.winfo_rootx() + (self.win_w - W) // 2
        y = self.root.winfo_rooty() + S(40)
        x = max(S(8), min(x, sw - W - S(8)))
        y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.data_win = w
        w.title("数据保存位置")
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.transient(self.root)
        w.geometry(f"{W}x{H}+{x}+{y}")

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        head = tk.Label(outer, text="数据保存位置", background=p["bg"], foreground=p["text"],
                         font=self.f_title, anchor="w")
        head.pack(fill="x", padx=16, pady=(12, 4))

        desc = tk.Label(outer,
                         text="提醒数据保存在下面文件夹的 reminders_data.json 里。使用期间可随时更改位置，改后立即把当前数据迁过去并记住，下次启动继续用这里。",
                         background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w",
                         justify="left", wraplength=W - S(40))
        desc.pack(fill="x", padx=16, pady=(0, 8))

        box = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        box.pack(fill="x", padx=16, pady=(0, 6))
        tk.Label(box, text="当前数据文件夹", background=p["panel"], foreground=p["sub"],
                  font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(6, 2))
        self._data_path_lbl = tk.Label(box, text=os.path.dirname(DATA_FILE), background=p["panel"],
                                        foreground=p["text"], font=self.f_tiny, anchor="w",
                                        justify="left", wraplength=W - S(60))
        self._data_path_lbl.pack(fill="x", padx=10, pady=(0, 6))
        brow = tk.Frame(box, background=p["panel"])
        brow.pack(fill="x", padx=10, pady=(0, 8))

        chg = tk.Label(brow, text="更改位置…", background=p["doing"], foreground="#FFFFFF",
                        font=self.f_tiny, padx=10, pady=3)
        chg.pack(side="left")
        chg.bind("<Button-1>", lambda e: self._choose_data_dir())

        rst = tk.Label(brow, text="恢复默认位置", background=p["hover"], foreground=p["text"],
                        font=self.f_tiny, padx=10, pady=3)
        rst.pack(side="left", padx=(8, 0))
        rst.bind("<Button-1>", lambda e: self._reset_data_dir())
        rst.bind("<Enter>", lambda e: rst.configure(background=self.pal["border"]))
        rst.bind("<Leave>", lambda e: rst.configure(background=self.pal["hover"]))

        opn = tk.Label(brow, text="打开文件夹", background=p["panel"], foreground=p["doing"],
                        font=self.f_tiny, padx=8, pady=3)
        opn.pack(side="left", padx=(8, 0))
        opn.bind("<Button-1>", lambda e: self._open_data_folder())

        self._data_hint = tk.Label(outer, text=" ", background=p["bg"], foreground=p["sub"],
                                    font=self.f_tiny, anchor="w", justify="left", wraplength=W - S(40))
        self._data_hint.pack(fill="x", padx=16, pady=(0, 2))

        bottom = tk.Frame(outer, background=p["bg"])
        bottom.pack(fill="x", padx=16, pady=(0, 10), side="bottom", before=head)
        cancel = tk.Label(bottom, text="关闭", background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                           padx=10, pady=2)
        cancel.pack(side="right")
        cancel.bind("<Button-1>", lambda e: self._close_data_dialog())
        cancel.bind("<Enter>", lambda e: cancel.configure(foreground=self.pal["text"]))
        cancel.bind("<Leave>", lambda e: cancel.configure(foreground=self.pal["sub"]))

        w.protocol("WM_DELETE_WINDOW", self._close_data_dialog)
        w.bind("<Escape>", lambda e: self._close_data_dialog())
        w.update_idletasks()
        need_h = outer.winfo_reqheight()
        new_h = min(sh - S(80), max(S(140), need_h))
        if abs(new_h - H) > 2:
            H = new_h
            y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
            w.geometry(f"{W}x{H}+{x}+{y}")
        w.lift()
        w.focus_force()

    def _close_data_dialog(self):
        self._close_dir_chooser()
        if self.data_win is not None:
            try:
                if self.data_win.winfo_exists():
                    self.data_win.destroy()
            except tk.TclError:
                pass
        self.data_win = None
        self._data_path_lbl = None
        self._data_hint = None

    def _data_set_hint(self, msg, error=False):
        try:
            if self._data_hint is not None and self._data_hint.winfo_exists():
                self._data_hint.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
        except (tk.TclError, AttributeError):
            pass

    def _refresh_data_labels(self):
        try:
            if self._data_path_lbl is not None and self._data_path_lbl.winfo_exists():
                self._data_path_lbl.configure(text=os.path.dirname(DATA_FILE))
        except tk.TclError:
            pass

    def _choose_data_dir(self):
        cur = os.path.dirname(DATA_FILE)
        init = cur if os.path.isdir(cur) else os.path.expanduser("~")
        self._open_dir_chooser(init)

    # ---------- 选择文件夹（数据保存位置 / 导出文件夹 共用同一图形选择窗） ----------
    def _open_dir_chooser(self, start_dir, mode="data"):
        if self.dir_chooser_win is not None:
            try:
                if self.dir_chooser_win.winfo_exists():
                    if getattr(self, "_dc_mode", "data") == mode:
                        self.dir_chooser_win.lift()
                        self.dir_chooser_win.focus_force()
                        return
                    self._close_dir_chooser()
            except tk.TclError:
                pass
            self.dir_chooser_win = None
        self._dc_mode = mode
        is_file = mode == "import_file"
        is_export = mode in ("export", "export_pick")
        is_pick = mode == "export_pick"
        p = self.pal
        if is_file and os.path.isfile(start_dir):
            start_dir = os.path.dirname(start_dir)
        if not start_dir or not os.path.isdir(start_dir):
            desk = desktop_dir()
            start_dir = desk if os.path.isdir(desk) else os.path.expanduser("~")
        self._dc_cur = start_dir
        self._dc_items = []
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W = min(S(620), sw - S(16))
        H = min(S(600), sh - S(80))
        par = self.root
        try:
            if is_export:
                if self.export_win is not None and self.export_win.winfo_exists():
                    par = self.export_win
            elif is_file:
                if self.import_win is not None and self.import_win.winfo_exists():
                    par = self.import_win
            elif self.data_win is not None and self.data_win.winfo_exists():
                par = self.data_win
        except tk.TclError:
            par = self.root
        x = par.winfo_rootx() + (par.winfo_width() - W) // 2
        y = par.winfo_rooty() + max(0, (par.winfo_height() - H) // 2)
        x = max(S(8), min(x, sw - W - S(8)))
        y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.dir_chooser_win = w
        w.title("选择要导入的文件" if is_file else ("选择导出文件夹" if is_export else "选择数据保存文件夹"))
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.transient(par)
        w.geometry(f"{W}x{H}+{x}+{y}")

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        tk.Label(outer, text=("选择要导入的文件" if is_file else ("选择导出文件夹" if is_export else "选择数据保存文件夹")),
                  background=p["bg"], foreground=p["text"], font=self.f_title, anchor="w").pack(fill="x", padx=16, pady=(12, 4))
        desc_text = (
            "选中的文件将导入到提醒清单（支持 .txt / .csv / .md 等文本文件，编码自动识别）。可在整台电脑范围内选：路径框直接输入或粘贴文件/文件夹路径（支持根目录、其它分区、U 盘、隐藏文件夹）按回车；下拉按钮可切换所有磁盘/挂载点与常用位置；双击文件夹进入，单击文件后点「选择此文件」；「新建文件夹」在当前文件夹新建，不合适可按 Delete、右键菜单或点「删除文件夹」删掉（只能删空文件夹）。"
            if is_file else
            ("选中的文件夹将作为导出目标，随后打开导出清单勾选条目和格式。可在整台电脑范围内选：路径框直接输入或粘贴任意路径（支持根目录、其它分区、U 盘、隐藏文件夹）按回车；下拉按钮可切换所有磁盘/挂载点与常用位置；「新建文件夹」在当前位置新建，不合适可按 Delete、右键菜单或点「删除文件夹」删掉（只能删空文件夹）。"
             if is_pick else
             "选中的文件夹将用来保存导出的提醒文件。可在整台电脑范围内选：路径框直接输入或粘贴任意路径（支持根目录、其它分区、U 盘、隐藏文件夹），按回车跳转；点路径后的下拉按钮可切换所有磁盘/挂载点与常用位置；「新建文件夹」在当前位置新建，不合适可按 Delete、右键菜单或点「删除文件夹」删掉（只能删空文件夹）。")
            if is_export else
            "选中的文件夹将保存 reminders_data.json，当前提醒数据会立即迁过去并记住。可在整台电脑范围内选：路径框直接输入或粘贴任意路径（支持根目录、其它分区、U 盘、隐藏文件夹），按回车跳转；点路径后的下拉按钮可切换所有磁盘/挂载点与常用位置；「新建文件夹」在当前位置新建，不合适可按 Delete、右键菜单或点「删除文件夹」删掉（只能删空文件夹）。"
        )
        tk.Label(outer, text=desc_text,
                  background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w",
                  justify="left", wraplength=W - S(40)).pack(fill="x", padx=16, pady=(0, 8))

        box = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        box.pack(fill="both", expand=True, padx=16, pady=(0, 6))

        # 路径行：路径输入框 + 新建文件夹按钮 + 上级
        prow = tk.Frame(box, background=p["panel"])
        prow.pack(fill="x", padx=10, pady=(10, 6))
        tk.Label(prow, text="路径", background=p["panel"], foreground=p["sub"],
                  font=self.f_tiny).pack(side="left", padx=(0, 6))
        self._dc_path_entry = tk.Entry(prow, width=10, background=p["bg"], foreground=p["text"],
                                       insertbackground=p["text"], relief="flat", highlightthickness=1,
                                       highlightbackground=p["border"], highlightcolor=p["doing"],
                                       font=self.f_tiny)
        self._dc_path_entry.pack(side="left", fill="x", expand=True, ipady=4)
        self._dc_path_entry.bind("<Return>", lambda e: self._dc_go_path())
        self._dc_path_entry.bind("<FocusIn>", lambda e: self._dc_path_entry.selection_range(0, "end"))

        # 路径后的下拉按钮：展开常用位置与最近使用的位置（自绘三角，避免字体缺字）
        self._dc_path_btn = tk.Canvas(prow, width=S(28), height=S(24), background=p["hover"],
                                      highlightthickness=1, highlightbackground=p["border"], bd=0,
                                      cursor="hand2", takefocus=0)
        self._dc_path_btn.pack(side="left", padx=(0, 0))
        down_img = self._icon(("go-down", "pan-down-symbolic"), S(16))
        if down_img is not None:
            self._dc_path_btn.create_image(S(14), S(12), image=down_img, anchor="center")
        else:
            self._dc_path_btn.create_polygon(S(14), S(18), S(7), S(9), S(21), S(9), fill=p["text"], outline="")
        self._dc_path_btn.bind("<Button-1>", self._dc_show_path_menu)
        self._dc_path_btn.bind("<Enter>", lambda e: self._dc_path_btn.configure(background=p["border"]))
        self._dc_path_btn.bind("<Leave>", lambda e: self._dc_path_btn.configure(background=p["hover"]))
        self._dc_path_entry.bind("<Down>", self._dc_show_path_menu)

        mk = tk.Label(prow, text="新建文件夹", background=p["doing"], foreground="#FFFFFF",
                       font=self.f_tiny, padx=9, pady=3)
        mk.pack(side="left", padx=(6, 0))
        mk.bind("<Button-1>", lambda e: self._dc_show_new_row())

        up = tk.Label(prow, text="上级", background=p["hover"], foreground=p["text"],
                       font=self.f_tiny, padx=8, pady=3)
        up.pack(side="left", padx=(6, 0))
        up.bind("<Button-1>", lambda e: self._dc_go_up())
        up.bind("<Enter>", lambda e: up.configure(background=self.pal["border"]))
        up.bind("<Leave>", lambda e: up.configure(background=self.pal["hover"]))

        self._dc_hide_btn = tk.Label(prow, text="显示隐藏", background=p["hover"],
                                      foreground=self.pal["doing"] if self._dc_show_hidden else p["sub"],
                                      font=self.f_tiny, padx=8, pady=3, cursor="hand2")
        self._dc_hide_btn.pack(side="left", padx=(6, 0))
        self._dc_hide_btn.bind("<Button-1>", lambda e: self._dc_toggle_hidden())
        self._dc_hide_btn.bind("<Enter>", lambda e: self._dc_hide_btn.configure(background=self.pal["border"]))
        self._dc_hide_btn.bind("<Leave>", lambda e: self._dc_hide_btn.configure(background=self.pal["hover"]))

        # 新建文件夹（点按钮后出现的内联输入行）
        self._dc_nf_row = tk.Frame(box, background=p["panel"])
        tk.Label(self._dc_nf_row, text="新文件夹名称", background=p["panel"], foreground=p["sub"],
                  font=self.f_tiny).pack(side="left", padx=(0, 6))
        self._dc_nf_ent = tk.Entry(self._dc_nf_row, width=22, background=p["bg"], foreground=p["text"],
                                   insertbackground=p["text"], relief="flat", highlightthickness=1,
                                   highlightbackground=p["border"], highlightcolor=p["doing"],
                                   font=self.f_tiny)
        self._dc_nf_ent.pack(side="left", ipady=4)
        self._dc_nf_ent.bind("<FocusIn>", lambda e: self._dc_nf_ent.selection_range(0, "end"))
        self._dc_nf_ent.bind("<Return>", lambda e: self._dc_create_folder())

        def _select_all(e=None):
            self._dc_nf_ent.selection_range(0, "end")
            self._dc_nf_ent.icursor("end")
            return "break"
        for seq in ("<Control-a>", "<Control-A>"):
            self._dc_nf_ent.bind(seq, _select_all)

        create_b = tk.Label(self._dc_nf_row, text="创建", background=p["doing"], foreground="#FFFFFF",
                             font=self.f_tiny, padx=10, pady=3)
        create_b.pack(side="left", padx=(6, 0))
        create_b.bind("<Button-1>", lambda e: self._dc_create_folder())
        nf_cancel = tk.Label(self._dc_nf_row, text="取消", background=p["panel"], foreground=p["sub"],
                              font=self.f_tiny, padx=8, pady=3)
        nf_cancel.pack(side="left", padx=(4, 0))
        nf_cancel.bind("<Button-1>", lambda e: self._dc_hide_new_row())

        # 目录图形视图（文件夹图标网格）
        lwrap = tk.Frame(box, background=p["panel"])
        lwrap.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self._dc_view = tk.Canvas(lwrap, background=p["bg"], highlightthickness=1,
                                  highlightbackground=p["border"], highlightcolor=p["doing"],
                                  relief="flat", takefocus=1)
        sb = ttk.Scrollbar(lwrap, orient="vertical", style="Rem.Vertical.TScrollbar",
                           command=self._dc_view.yview)
        self._dc_view.configure(yscrollcommand=sb.set)
        self._dc_view.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y", padx=(4, 0))
        cv = self._dc_view
        cv.bind("<Button-1>", self._dc_on_click)
        cv.bind("<Button-3>", self._dc_on_right_click)
        cv.bind("<Double-Button-1>", self._dc_on_double)
        cv.bind("<Return>", lambda e: self._dc_enter_selected())
        cv.bind("<Left>", lambda e: self._dc_move_sel(-1))
        cv.bind("<Right>", lambda e: self._dc_move_sel(1))
        cv.bind("<Up>", lambda e: self._dc_move_sel(-max(1, self._dc_cols)))
        cv.bind("<Down>", lambda e: self._dc_move_sel(max(1, self._dc_cols)))
        cv.bind("<BackSpace>", lambda e: self._dc_go_up())
        cv.bind("<Configure>", self._dc_on_resize)
        for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
            cv.bind(seq, self._dc_on_wheel)

        self._dc_hint = tk.Label(outer, text=" ", background=p["bg"], foreground=p["sub"],
                                  font=self.f_tiny, anchor="w", justify="left", wraplength=W - S(40))

        bottom = tk.Frame(outer, background=p["bg"])
        # 底部按钮栏和提示行先于可伸缩的图标区占位，窗口再小也不会把按钮挤出去
        bottom.pack(fill="x", padx=16, pady=(0, 10), side="bottom", before=box)
        self._dc_hint.pack(side="bottom", fill="x", padx=16, pady=(0, 2), before=box)
        self._dc_del_btn = tk.Label(bottom, text="删除文件夹", background=p["bg"], foreground=p["sub"],
                                     font=self.f_tiny, padx=10, pady=2)
        del_b = self._dc_del_btn
        del_b.pack(side="left")
        del_b.bind("<Button-1>", lambda e: self._dc_delete_selected())
        del_b.bind("<Enter>", lambda e: del_b.configure(foreground="#FF8A8A" if self.dark else "#E5484D"))
        del_b.bind("<Leave>", lambda e: self._dc_update_del_btn())
        choose_b = tk.Label(bottom, text=("选择此文件" if is_file else ("选择文件夹并继续" if is_pick else "选择此文件夹")),
                             background=p["doing"], foreground="#FFFFFF",
                             font=self.f_tiny, padx=14, pady=4)
        choose_b.pack(side="right")
        choose_b.bind("<Button-1>", lambda e: self._dc_confirm())
        cancel = tk.Label(bottom, text="取消", background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                           padx=10, pady=2)
        cancel.pack(side="right", padx=(0, 6))
        cancel.bind("<Button-1>", lambda e: self._close_dir_chooser())
        cancel.bind("<Enter>", lambda e: cancel.configure(foreground=self.pal["text"]))
        cancel.bind("<Leave>", lambda e: cancel.configure(foreground=self.pal["sub"]))

        try:
            if getattr(self, "ime", None) is not None:
                if self._dc_nf_ent is not None:
                    self.ime.attach(self._dc_nf_ent)
                if self._dc_path_entry is not None:
                    self.ime.attach(self._dc_path_entry)
        except Exception:
            pass
        w.protocol("WM_DELETE_WINDOW", self._close_dir_chooser)
        w.bind("<Escape>", lambda e: self._dc_on_escape())
        w.bind("<Delete>", self._dc_on_delete_key)
        w.bind("<KP_Delete>", self._dc_on_delete_key)
        self._dc_load(start_dir)
        # 内容（尤其高缩放下）比默认高度更高时自动加高，屏幕放不下时由图标区收缩
        w.update_idletasks()
        need_h = outer.winfo_reqheight()
        new_h = min(sh - S(80), max(H, need_h))
        if new_h > H + 2:
            H = new_h
            y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
            w.geometry(f"{W}x{H}+{x}+{y}")
        w.lift()
        w.focus_force()

    def _dc_file_mode(self):
        """当前选择窗是否是“选择要导入的文件”模式（列表同时显示文件夹和文件）。"""
        return getattr(self, "_dc_mode", None) == "import_file"

    def _dc_resolve_path(self, raw, keep_file=False):
        """把用户输入的路径整理成绝对路径：去引号、展开 ~ 与环境变量、相对路径按当前位置解析。"""
        raw = str(raw or "").strip()
        if len(raw) >= 2 and raw[0] == raw[-1] and raw[0] in ("'", '"'):
            raw = raw[1:-1].strip()
        if not raw:
            return ""
        try:
            raw = os.path.expandvars(os.path.expanduser(raw))
        except Exception:
            pass
        if IS_WIN:
            if re.match(r"^[A-Za-z]:$", raw):
                raw += "\\"
            raw = raw.replace("/", "\\")
        if not os.path.isabs(raw):
            base = getattr(self, "_dc_cur", None)
            if not base or not os.path.isdir(base):
                base = os.path.expanduser("~")
            raw = os.path.join(base, raw)
        try:
            raw = os.path.abspath(raw)
            if not keep_file and os.path.isfile(raw):
                raw = os.path.dirname(raw)
        except Exception:
            return ""
        return raw

    def _dc_norm_path(self, raw):
        """把用户输入的路径整理成所在的文件夹（文件路径取其所在目录）。"""
        return self._dc_resolve_path(raw, keep_file=False)

    def _dc_toggle_hidden(self):
        self._dc_show_hidden = not getattr(self, "_dc_show_hidden", False)
        btn = getattr(self, "_dc_hide_btn", None)
        if btn is not None:
            try:
                btn.configure(foreground=self.pal["doing"] if self._dc_show_hidden else self.pal["sub"])
            except tk.TclError:
                pass
        if self._dc_cur:
            self._dc_load(self._dc_cur, note=("已显示隐藏文件夹" if self._dc_show_hidden else "已隐藏隐藏文件夹"))

    def _fs_root_entries(self):
        """列出整台电脑的根目录/磁盘/挂载点：Linux 根目录与 /media、/mnt 等挂载点，Windows 各盘符。"""
        out = []
        seen = set()

        def add(label, path):
            try:
                if not path or not os.path.isdir(path):
                    return
                rp = os.path.realpath(path)
            except Exception:
                return
            if rp in seen:
                return
            seen.add(rp)
            out.append((label, os.path.abspath(path)))

        if IS_WIN:
            import string
            for ch in string.ascii_uppercase:
                root = ch + ":\\"
                if os.path.isdir(root):
                    add(f"{ch}: 盘", root)
            return out
        add("根目录 /", "/")
        for base in ("/media", "/mnt", "/run/media", "/Volumes", "/srv", "/opt"):
            try:
                if not os.path.isdir(base):
                    continue
                for n in sorted(os.listdir(base), key=str.lower):
                    if n.startswith("."):
                        continue
                    q = os.path.join(base, n)
                    if not os.path.isdir(q):
                        continue
                    add(self._dc_display_path(q), q)
                    # 例如 /media/用户名/U盘名：再向下展开一层
                    if base in ("/media", "/run/media"):
                        try:
                            for n2 in sorted(os.listdir(q), key=str.lower):
                                if n2.startswith("."):
                                    continue
                                q2 = os.path.join(q, n2)
                                if os.path.isdir(q2):
                                    add(self._dc_display_path(q2), q2)
                        except OSError:
                            pass
            except OSError:
                continue
        return out

    def _dc_load(self, path, note=None, error=False):
        """加载并显示某个文件夹下的子文件夹；导入文件模式同时列出文件。"""
        path = self._dc_norm_path(path)
        if not path or not os.path.isdir(path):
            self._dc_set_hint("文件夹不存在，请检查路径后重试", True)
            return False
        try:
            show_hidden = bool(getattr(self, "_dc_show_hidden", False))
            dirs = []
            files = []
            for n in os.listdir(path):
                if not show_hidden and n.startswith("."):
                    continue
                q = os.path.join(path, n)
                if os.path.isdir(q):
                    dirs.append(n)
                elif self._dc_file_mode() and os.path.isfile(q):
                    files.append(n)
            dirs.sort(key=lambda x: x.lower())
            files.sort(key=lambda x: x.lower())
            names = dirs + files
        except Exception as ex:
            self._dc_set_hint(f"打不开这个文件夹：{ex}", True)
            return False
        self._dc_cur = path
        try:
            if self._dc_path_entry is not None:
                self._dc_path_entry.delete(0, "end")
                self._dc_path_entry.insert(0, path)
        except tk.TclError:
            return False
        # 记录历史位置（最近在前，去重，最多 8 个）
        try:
            hist = [h for h in self._dc_history if h != path]
            hist.insert(0, path)
            self._dc_history = hist[:8]
        except Exception:
            self._dc_history = [path]
        parent = os.path.dirname(path)
        items = []
        if parent and parent != path:
            items.append("..")
        items.extend(names)
        self._dc_items = items
        self._dc_sel = None
        self._dc_redraw(keep_view=False)
        if self._dc_file_mode():
            if not dirs and not files:
                self._dc_set_hint("这个文件夹下没有子文件夹或文件，可点“新建文件夹”新建，或切换到别的位置", False)
            elif note:
                self._dc_set_hint(note, error)
            else:
                self._dc_set_hint(
                    f"共 {len(dirs)} 个文件夹、{len(files)} 个文件；双击文件夹进入，单击文件后点“选择此文件”（.txt / .csv / .md 等文本都可导入）", False)
        elif not names and not items:
            self._dc_set_hint("这个文件夹下没有子文件夹，可直接“选择此文件夹”，或点“新建文件夹”", False)
        elif note:
            self._dc_set_hint(note, error)
        else:
            self._dc_set_hint(f"共 {len(names)} 个子文件夹；双击图标进入，单击选中后点“选择此文件夹”，右键图标可打开或删除", False)
        return True
    @staticmethod
    def _dc_short_name(name, max_units=32):
        """按显示宽度截断很长的文件夹名（中文按 2 个单位），超出加省略号。"""
        units = 0
        out = []
        for ch in name:
            u = 2 if ord(ch) > 127 else 1
            if units + u > max_units:
                return "".join(out).rstrip() + "…"
            units += u
            out.append(ch)
        return name

    @staticmethod
    def _dc_display_path(path):
        home = os.path.expanduser("~")
        try:
            if path == home:
                return "~"
            if path.startswith(home + os.sep):
                return "~" + path[len(home):]
        except Exception:
            pass
        return path

    def _dc_on_resize(self, event=None):
        cv = self._dc_view
        if cv is None:
            return
        try:
            if not cv.winfo_exists():
                return
            w = cv.winfo_width()
        except tk.TclError:
            return
        if abs(w - self._dc_view_w) >= 4:
            self._dc_redraw(keep_view=True)

    def _dc_on_wheel(self, e):
        cv = self._dc_view
        if cv is None:
            return "break"
        num = getattr(e, "num", None)
        delta = getattr(e, "delta", 0)
        try:
            if num == 4 or delta > 0:
                cv.yview_scroll(-3, "units")
            elif num == 5 or delta < 0:
                cv.yview_scroll(3, "units")
        except tk.TclError:
            pass
        return "break"

    def _dc_redraw(self, keep_view=False):
        """按网格重绘图标（文件夹模式画文件夹；导入文件模式同时画文件图标）。"""
        cv = self._dc_view
        if cv is None:
            return
        p = self.pal
        try:
            if not cv.winfo_exists():
                return
            wpx = max(cv.winfo_width(), S(240))
            hpx = max(cv.winfo_height(), S(120))
        except tk.TclError:
            return
        top_frac = 0.0
        if keep_view:
            try:
                top_frac = cv.yview()[0]
            except tk.TclError:
                top_frac = 0.0
        self._dc_view_w = wpx
        if self.dark:
            f_back, f_front, f_line, f_arrow = "#7E5B1D", "#C3943A", "#E2C27A", "#FFF3D6"
        else:
            f_back, f_front, f_line, f_arrow = "#E2A43A", "#F8C75D", "#FFE7AE", "#FFFFFF"
        # 系统文件夹/上级/文件图标（取不到时退回下面的自绘图形）
        folder_img = self._icon(("folder",), S(48))
        up_img = self._icon(("go-up", "folder-parent"), S(40))
        file_img = self._icon(("text-x-generic", "document", "file"), S(40)) if self._dc_file_mode() else None
        paper = "#F4F1E8" if not self.dark else "#CFC8B8"
        paper_line = "#8A8272" if not self.dark else "#5B564B"
        cw, ch = S(112), S(100)
        gx, gy, pad = S(6), S(6), S(10)
        cols = max(1, (wpx - 2 * pad + gx) // (cw + gx))
        self._dc_cols = cols
        left = max(pad, (wpx - (cols * cw + (cols - 1) * gx)) // 2)
        try:
            cv.delete("all")
        except tk.TclError:
            return
        cells = []
        for idx, item in enumerate(self._dc_items):
            r, c = divmod(idx, cols)
            x1 = left + c * (cw + gx)
            y1 = pad + r * (ch + gy)
            x2, y2 = x1 + cw, y1 + ch
            cells.append((x1, y1, x2, y2, item, idx))
            if self._dc_sel == idx:
                cv.create_rectangle(x1, y1, x2, y2, fill=p["doing_bg"], outline=p["doing"], width=S(2))
            cx = (x1 + x2) // 2
            ix = cx - S(28)
            iy = y1 + S(12)
            is_file_item = False
            if item != ".." and self._dc_file_mode():
                try:
                    is_file_item = os.path.isfile(os.path.join(self._dc_cur or "", item))
                except Exception:
                    is_file_item = False
            if item == "..":
                if up_img is not None:
                    cv.create_image(cx, iy + S(24), image=up_img, anchor="center")
                else:
                    cv.create_polygon(cx, iy + S(22), cx - S(9), iy + S(34), cx + S(9), iy + S(34),
                                      fill=f_arrow, outline="")
                    cv.create_rectangle(cx - S(3), iy + S(33), cx + S(3), iy + S(41), fill=f_arrow, outline="")
                label = "上一级"
            elif is_file_item:
                if file_img is not None:
                    cv.create_image(cx, iy + S(22), image=file_img, anchor="center")
                else:
                    px, py = cx - S(16), iy + S(4)
                    cv.create_rectangle(px, py, px + S(32), py + S(42), fill=paper, outline=paper_line)
                    cv.create_polygon(px + S(20), py, px + S(32), py + S(12), px + S(20), py + S(12),
                                      fill=paper, outline=paper_line)
                    for k in range(3):
                        yy = py + S(20) + k * S(7)
                        cv.create_line(px + S(6), yy, px + (S(26) if k < 2 else S(22)), yy,
                                       fill=paper_line, width=S(1))
                label = self._dc_short_name(item)
            else:
                if folder_img is not None:
                    cv.create_image(cx, iy + S(24), image=folder_img, anchor="center")
                else:
                    # 文件夹图形：后片（含标签页）+ 前片 + 高光（所有尺寸随系统缩放）
                    cv.create_polygon(ix + S(2), iy + S(5), ix + S(20), iy + S(5), ix + S(27), iy + S(12),
                                      ix + S(54), iy + S(12), ix + S(54), iy + S(44), ix + S(2), iy + S(44),
                                      fill=f_back, outline="", joinstyle="round")
                    cv.create_rectangle(ix + S(2), iy + S(17), ix + S(54), iy + S(44), fill=f_front, outline="")
                    cv.create_line(ix + S(8), iy + S(23), ix + S(48), iy + S(23), fill=f_line, width=S(2))
                label = self._dc_short_name(item)
            cv.create_text(cx, y1 + S(64), text=label, width=cw - S(6), anchor="n", justify="center",
                           font=self.f_tiny, fill=p["text"])
        rows = (len(self._dc_items) + cols - 1) // cols if self._dc_items else 1
        total_h = max(hpx, pad * 2 + rows * ch + max(0, rows - 1) * gy)
        self._dc_total_h = total_h
        self._dc_cells = cells
        try:
            cv.configure(scrollregion=(0, 0, wpx, total_h))
            if keep_view:
                cv.yview_moveto(top_frac)
            else:
                cv.yview_moveto(0.0)
        except tk.TclError:
            pass
        self._dc_update_del_btn()
    def _dc_hit(self, e):
        cv = self._dc_view
        if cv is None:
            return None
        try:
            x = cv.canvasx(e.x)
            y = cv.canvasy(e.y)
        except tk.TclError:
            return None
        for (x1, y1, x2, y2, item, idx) in self._dc_cells:
            if x1 <= x <= x2 and y1 <= y <= y2:
                return idx
        return None

    def _dc_on_click(self, e):
        idx = self._dc_hit(e)
        if self._dc_view is not None:
            try:
                self._dc_view.focus_set()
            except tk.TclError:
                pass
        if idx != self._dc_sel:
            self._dc_sel = idx
            self._dc_redraw(keep_view=True)
        return "break"

    def _dc_on_right_click(self, e):
        """右键点击图标：弹出菜单（打开文件夹 / 选择 / 删除文件夹）。"""
        idx = self._dc_hit(e)
        if idx is None:
            return "break"
        if idx != self._dc_sel:
            self._dc_sel = idx
            self._dc_redraw(keep_view=True)
        item = self._dc_items[idx]
        target = os.path.join(self._dc_cur or "", item) if item != ".." else ""
        is_file_item = self._dc_file_mode() and item != ".." and os.path.isfile(target)
        p = self.pal
        try:
            menu = tk.Menu(self.dir_chooser_win, tearoff=0, background=p["panel"], foreground=p["text"],
                           activebackground=p["doing"], activeforeground="#FFFFFF",
                           disabledforeground=p["sub"], font=self.f_tiny, bd=1, relief="solid",
                           activeborderwidth=0)
        except tk.TclError:
            return "break"
        if item == "..":
            menu.add_command(label="返回上一级", command=self._dc_enter_selected)
        elif is_file_item:
            menu.add_command(label="选择此文件", command=self._dc_confirm)
        else:
            menu.add_command(label="打开文件夹", command=self._dc_enter_selected)
            if not self._dc_file_mode():
                menu.add_command(label="选择此文件夹", command=self._dc_confirm)
            menu.add_separator()
            menu.add_command(label="删除文件夹", foreground=("#FF8A8A" if self.dark else "#E5484D"),
                             command=self._dc_delete_selected)
        self._dc_item_menu = menu
        try:
            menu.tk_popup(e.x_root, e.y_root)
        except tk.TclError:
            pass
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return "break"
    def _dc_on_double(self, e):
        idx = self._dc_hit(e)
        if idx is None:
            return "break"
        self._dc_sel = idx
        return self._dc_enter_selected()

    def _dc_move_sel(self, delta):
        n = len(self._dc_items)
        if n == 0:
            return "break"
        if self._dc_sel is None:
            idx = 0 if delta >= 0 else n - 1
        else:
            idx = max(0, min(n - 1, self._dc_sel + delta))
        self._dc_sel = idx
        self._dc_redraw(keep_view=True)
        self._dc_ensure_visible(idx)
        return "break"

    def _dc_ensure_visible(self, idx):
        cv = self._dc_view
        try:
            x1, y1, x2, y2, item, i = self._dc_cells[idx]
            h = cv.winfo_height()
            top = cv.canvasy(0)
            bot = top + h
            th = max(1, self._dc_total_h)
            if y1 < top:
                cv.yview_moveto(max(0.0, (y1 - 4) / th))
            elif y2 > bot:
                cv.yview_moveto(max(0.0, (y2 - h + 4) / th))
        except Exception:
            pass

    def _dc_show_path_menu(self, event=None):
        """路径后的下拉按钮：常用位置 + 最近使用。"""
        if self.dir_chooser_win is None:
            return "break"
        try:
            if not self.dir_chooser_win.winfo_exists():
                return "break"
        except tk.TclError:
            return "break"
        p = self.pal
        menu = tk.Menu(self.dir_chooser_win, tearoff=0, background=p["panel"], foreground=p["text"],
                       activebackground=p["doing"], activeforeground="#FFFFFF",
                       disabledforeground=p["sub"], font=self.f_tiny, bd=1, relief="solid",
                       activeborderwidth=0)
        hist = [h for h in self._dc_history if os.path.isdir(h)]
        if hist:
            menu.add_command(label="最近使用", state="disabled")
            for h in hist[:6]:
                menu.add_command(label="   " + self._dc_display_path(h),
                                 command=lambda q=h: self._dc_load(q))
            menu.add_separator()
        roots = self._fs_root_entries()
        if roots:
            menu.add_command(label="整个电脑（磁盘 / 挂载点）", state="disabled")
            for label, rp in roots[:24]:
                menu.add_command(label="   " + label + "    " + self._dc_display_path(rp),
                                 command=lambda q=rp: self._dc_load(q))
            menu.add_separator()
        menu.add_command(label="常用位置", state="disabled")
        home = os.path.expanduser("~")

        def _first_dir(*names):
            for nm in names:
                q = os.path.join(home, nm)
                if os.path.isdir(q):
                    return q
            return None

        common = [("主目录", home), ("桌面", _first_dir("桌面", "Desktop")),
                  ("文档", _first_dir("文档", "Documents")), ("下载", _first_dir("下载", "Downloads")),
                  ("应用所在文件夹", BASE_DIR), ("当前数据位置", os.path.dirname(DATA_FILE))]
        seen = set()
        for label, path in common:
            try:
                if not path or not os.path.isdir(path):
                    continue
                rp = os.path.realpath(path)
                if rp in seen:
                    continue
                seen.add(rp)
            except Exception:
                continue
            menu.add_command(label=f"{label}    {self._dc_display_path(path)}",
                             command=lambda q=path: self._dc_load(q))
        self._dc_menu = menu
        try:
            btn = self._dc_path_btn
            x = btn.winfo_rootx()
            y = btn.winfo_rooty() + btn.winfo_height()
            menu.tk_popup(x, y)
        except tk.TclError:
            pass
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return "break"

    def _dc_set_hint(self, msg, error=False):
        try:
            if self._dc_hint is not None and self._dc_hint.winfo_exists():
                self._dc_hint.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
        except (tk.TclError, AttributeError):
            pass

    def _dc_go_path(self):
        p = self._dc_path_entry.get().strip()
        if not p:
            self._dc_set_hint("请填写要前往的文件夹路径，或文件的完整路径", True)
            return "break"
        if self._dc_file_mode():
            full = self._dc_resolve_path(p, keep_file=True)
            if full and os.path.isfile(full):
                self._close_dir_chooser()
                self._on_import_file_picked(full)
                return "break"
        self._dc_load(p)
        return "break"
    def _dc_go_up(self):
        cur = self._dc_cur or os.path.expanduser("~")
        parent = os.path.dirname(cur)
        if parent and parent != cur:
            self._dc_load(parent)
        else:
            self._dc_set_hint("已经是根目录，没有上一级了")
        return "break"

    def _dc_enter_selected(self):
        if not self._dc_items:
            self._dc_set_hint("这个文件夹下没有可选的子文件夹或文件", True)
            return "break"
        if self._dc_sel is None or not (0 <= self._dc_sel < len(self._dc_items)):
            self._dc_set_hint("先在下面点选一个图标", True)
            return "break"
        item = self._dc_items[self._dc_sel]
        if item == "..":
            cur = self._dc_cur or os.path.expanduser("~")
            parent = os.path.dirname(cur)
            if parent and parent != cur:
                self._dc_load(parent)
            return "break"
        target = os.path.join(self._dc_cur, item)
        if self._dc_file_mode() and os.path.isfile(target):
            self._close_dir_chooser()
            self._on_import_file_picked(target)
            return "break"
        self._dc_load(target)
        return "break"
    def _dc_show_new_row(self):
        if self._dc_nf_row is None:
            return
        try:
            if not self._dc_nf_row.winfo_ismapped():
                self._dc_nf_row.pack(fill="x", padx=10, pady=(0, 8), after=self._dc_path_entry.master)
            self._dc_nf_ent.delete(0, "end")
            mode = getattr(self, "_dc_mode", "data")
            if mode == "import_file":
                default_name = "提醒导入"
            elif mode in ("export", "export_pick"):
                default_name = "提醒导出"
            else:
                default_name = "提醒数据"
            self._dc_nf_ent.insert(0, default_name)
            self._dc_nf_ent.focus_set()
            self._dc_nf_ent.selection_range(0, "end")
            self._dc_nf_ent.icursor("end")
            self._dc_set_hint(f"将在当前文件夹里新建：{self._dc_cur}")
        except tk.TclError:
            pass
    def _dc_hide_new_row(self):
        if self._dc_nf_row is not None:
            try:
                self._dc_nf_row.pack_forget()
            except tk.TclError:
                pass
        self._dc_set_hint(" ")

    def _dc_update_del_btn(self):
        """有选中的可删除子文件夹时，“删除文件夹”按钮显示为警示色。"""
        btn = self._dc_del_btn
        if btn is None:
            return
        try:
            if not btn.winfo_exists():
                return
            ok = False
            if self._dc_sel is not None and 0 <= self._dc_sel < len(self._dc_items):
                item = self._dc_items[self._dc_sel]
                if item != ".." and os.path.isdir(os.path.join(self._dc_cur or "", item)):
                    ok = True
            btn.configure(foreground=("#FF8A8A" if self.dark else "#E5484D") if ok else self.pal["sub"])
        except (tk.TclError, AttributeError):
            pass
    def _dc_selected_target(self):
        """返回当前选中的子文件夹 (名称, 完整路径)，未选中或选中的是“上一级”则返回 (None, None)。"""
        if self._dc_sel is None or not (0 <= self._dc_sel < len(self._dc_items)):
            return None, None
        item = self._dc_items[self._dc_sel]
        if item == "..":
            return None, None
        return item, os.path.join(self._dc_cur or "", item)

    def _dc_on_delete_key(self, e):
        if isinstance(getattr(e, "widget", None), tk.Entry):
            return None
        return self._dc_delete_selected()

    def _dc_delete_selected(self):
        """删除网格中选中的空文件夹（不适合时可删掉刚新建的文件夹）。"""
        item, target = self._dc_selected_target()
        if not item or not target:
            self._dc_set_hint("先在网格里选中要删除的文件夹（“上一级”不能删除）", True)
            return "break"
        if os.path.islink(target) or not os.path.isdir(target):
            self._dc_set_hint("只能删除空文件夹；文件或快捷方式请到文件管理器里处理", True)
            return "break"
        try:
            entries = os.listdir(target)
        except Exception as ex:
            self._dc_set_hint(f"打不开这个文件夹：{ex}", True)
            return "break"
        if entries:
            self._dc_set_hint("只支持删除空文件夹：这个文件夹里还有内容，未删除", True)
            return "break"
        try:
            ok = messagebox.askyesno("删除文件夹",
                                     f"确定删除空文件夹“{item}”吗？\n{target}",
                                     parent=self.dir_chooser_win)
        except Exception:
            ok = False
        if not ok:
            self._dc_set_hint(f"已取消删除“{item}”")
            return "break"
        try:
            os.rmdir(target)
        except Exception as ex:
            self._dc_set_hint(f"删除失败：{ex}", True)
            return "break"
        self._dc_load(self._dc_cur, note=f"已删除“{item}”")
        return "break"
    def _dc_create_folder(self):
        if self._dc_nf_ent is None:
            return "break"
        name = self._dc_nf_ent.get().strip()
        if not name:
            self._dc_set_hint("请填写新文件夹名称", True)
            return "break"
        if name in (".", "..") or "/" in name or "\\" in name or "\0" in name:
            self._dc_set_hint("文件夹名称不能包含 / 或 \\", True)
            return "break"
        if IS_WIN and (any(ch in name for ch in ':*?"<>|') or name.endswith((".", " "))):
            self._dc_set_hint('文件夹名称不能包含 : * ? " < > |，也不能以点或空格结尾', True)
            return "break"
        parent = self._dc_cur
        if not parent or not os.path.isdir(parent):
            self._dc_set_hint("当前文件夹不可用，请重新选择", True)
            return "break"
        target = os.path.join(parent, name)
        if os.path.exists(target):
            self._dc_set_hint("同名文件夹已存在，请换个名称", True)
            return "break"
        try:
            os.makedirs(target, exist_ok=False)
        except Exception as ex:
            self._dc_set_hint(f"新建失败：{ex}", True)
            return "break"
        self._dc_hide_new_row()
        # 新建后留在当前文件夹并自动选中它：不合适可按 Delete / 点“删除文件夹”删掉
        self._dc_load(parent)
        try:
            self._dc_sel = self._dc_items.index(name)
        except ValueError:
            self._dc_sel = None
        self._dc_redraw(keep_view=True)
        if self._dc_sel is not None:
            self._dc_ensure_visible(self._dc_sel)
        if self._dc_view is not None:
            try:
                self._dc_view.focus_set()
            except tk.TclError:
                pass
        if self._dc_sel is not None:
            if self._dc_file_mode():
                self._dc_set_hint(
                    f"已在当前文件夹新建“{name}”并选中；双击它进入后可继续新建或选文件，不合适可按 Delete 或点“删除文件夹”删掉")
            else:
                self._dc_set_hint(
                    f"已新建“{name}”并选中；直接点“选择此文件夹”即用它，不合适可按 Delete、右键选“删除文件夹”或点左下角“删除文件夹”删掉")
        return "break"

    def _dc_on_escape(self):
        try:
            if self._dc_nf_row is not None and self._dc_nf_row.winfo_ismapped():
                self._dc_hide_new_row()
                return
        except tk.TclError:
            pass
        self._close_dir_chooser()

    def _dc_confirm(self):
        mode = getattr(self, "_dc_mode", "data")
        is_file = mode == "import_file"
        # 路径框里改过但没按回车的，也按框里的路径来
        try:
            typed_raw = self._dc_path_entry.get().strip()
        except Exception:
            typed_raw = ""
        typed = self._dc_resolve_path(typed_raw, keep_file=is_file) if typed_raw else ""
        if typed:
            if is_file and os.path.isfile(typed):
                self._close_dir_chooser()
                self._on_import_file_picked(typed)
                return "break"
            if typed != self._dc_cur:
                if not os.path.isdir(typed):
                    self._dc_set_hint("路径框里的文件夹或文件不存在，请检查后重试", True)
                    return "break"
                if not self._dc_load(typed):
                    return "break"
        cur = self._dc_cur
        target = cur
        sel_item = None
        try:
            if self._dc_sel is not None and 0 <= self._dc_sel < len(self._dc_items):
                sel_item = self._dc_items[self._dc_sel]
                if sel_item != "..":
                    target = os.path.join(cur, sel_item)
        except (tk.TclError, IndexError):
            sel_item = None
        if is_file:
            if sel_item and sel_item != "..":
                if os.path.isfile(target):
                    self._close_dir_chooser()
                    self._on_import_file_picked(target)
                    return "break"
                if os.path.isdir(target):
                    # 选中的是文件夹：进入它继续挑选文件
                    self._dc_load(target)
                    return "break"
            self._dc_set_hint("请先点选一个要导入的文件（或双击文件夹进入；也可在路径框粘贴文件完整路径按回车）", True)
            return "break"
        if not target or not os.path.isdir(target):
            self._dc_set_hint("请先选择一个存在的文件夹", True)
            return "break"
        if mode == "export_pick":
            if not self._apply_export_dir(target):
                return "break"
            self._close_dir_chooser()
            self._open_export()
            return "break"
        self._close_dir_chooser()
        if mode == "export":
            self._apply_export_dir(target)
        else:
            self._change_data_dir(target)
        return "break"
    def _close_dir_chooser(self):
        try:
            if getattr(self, "ime", None) is not None and self.ime.active in (
                    self._dc_nf_ent, self._dc_path_entry):
                self.ime.reset()
                self.ime.active = None
        except Exception:
            pass
        if self._dc_menu is not None:
            try:
                self._dc_menu.grab_release()
                self._dc_menu.unpost()
            except Exception:
                pass
        self._dc_menu = None
        if self._dc_item_menu is not None:
            try:
                self._dc_item_menu.grab_release()
                self._dc_item_menu.unpost()
            except Exception:
                pass
        self._dc_item_menu = None
        if self.dir_chooser_win is not None:
            try:
                if self.dir_chooser_win.winfo_exists():
                    self.dir_chooser_win.destroy()
            except tk.TclError:
                pass
        self.dir_chooser_win = None
        self._dc_mode = None
        self._dc_cur = None
        self._dc_path_entry = None
        self._dc_path_btn = None
        self._dc_view = None
        self._dc_cells = []
        self._dc_items = []
        self._dc_sel = None
        self._dc_cols = 1
        self._dc_total_h = 0
        self._dc_view_w = 0
        self._dc_hint = None
        self._dc_nf_row = None
        self._dc_nf_ent = None
        self._dc_del_btn = None

    def _reset_data_dir(self):
        if os.path.realpath(os.path.dirname(DATA_FILE)) == os.path.realpath(BASE_DIR):
            self._data_set_hint("当前已在默认位置（应用文件夹）")
            return
        return self._change_data_dir(BASE_DIR)

    def _open_data_folder(self):
        d = os.path.dirname(DATA_FILE)
        try:
            open_folder(d)
        except Exception as e:
            self._data_set_hint(f"打不开文件夹：{e}", True)

    def _change_data_dir(self, new_dir):
        global DATA_DIR, DATA_FILE
        new_dir = os.path.abspath(os.path.expanduser(str(new_dir)))
        old_file = DATA_FILE
        old_dir = os.path.dirname(old_file)
        if os.path.realpath(new_dir) == os.path.realpath(old_dir):
            self._data_set_hint("已经在这个文件夹，无需更改")
            return False
        try:
            os.makedirs(new_dir, exist_ok=True)
            probe = os.path.join(new_dir, f".reminder_write_test_{os.getpid()}")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            try:
                os.remove(probe)
            except OSError:
                pass
        except Exception as e:
            self._data_set_hint(f"该文件夹无法写入：{e}", True)
            return False
        new_file = os.path.join(new_dir, "reminders_data.json")
        use_existing = False
        if os.path.isfile(new_file) and os.path.realpath(new_file) != os.path.realpath(old_file):
            try:
                ans = messagebox.askyesnocancel(
                    "目标文件夹已有数据",
                    f"目标文件夹里已有 reminders_data.json：\n{new_file}\n\n"
                    "“是”：改用那里的数据（当前清单会被替换）\n"
                    "“否”：用当前的数据覆盖那里\n"
                    "“取消”：不改",
                    parent=self.data_win)
            except Exception:
                ans = None
            if ans is None:
                self._data_set_hint("已取消，未更改")
                return False
            use_existing = bool(ans)

        # 记下旧状态，失败时可回滚
        snap = (list(self.tasks), self.next_seq, self.export_dir, self.win_x, self.win_y)
        DATA_DIR = new_dir
        DATA_FILE = new_file
        try:
            if use_existing:
                if not self._load(new_file):
                    self.tasks, self.next_seq, self.export_dir, self.win_x, self.win_y = snap
                    raise RuntimeError("目标文件夹的数据文件无法读取")
            else:
                if not self.save():
                    raise RuntimeError("写入新位置失败")
            # 记住位置：默认位置不写指针文件
            if os.path.realpath(new_dir) == os.path.realpath(BASE_DIR):
                try:
                    if os.path.exists(DATA_LOCATION_FILE):
                        os.remove(DATA_LOCATION_FILE)
                except OSError:
                    pass
            else:
                tmp = DATA_LOCATION_FILE + ".tmp"
                with open(tmp, "w", encoding="utf-8") as f:
                    json.dump({"data_dir": new_dir}, f, ensure_ascii=False, indent=1)
                os.replace(tmp, DATA_LOCATION_FILE)
        except Exception as e:
            DATA_DIR = old_dir
            DATA_FILE = old_file
            self.tasks, self.next_seq, self.export_dir, self.win_x, self.win_y = snap
            self._data_set_hint(f"更改失败：{e}", True)
            return False
        # 旧位置的数据已迁走，删掉旧文件避免两份数据并存
        if os.path.realpath(old_file) != os.path.realpath(new_file):
            try:
                if os.path.isfile(old_file):
                    os.remove(old_file)
            except OSError:
                pass
        self._render_tasks()
        self._refresh_data_labels()
        if os.path.realpath(new_dir) == os.path.realpath(BASE_DIR):
            where = f"应用文件夹（默认位置）{new_dir}"
        else:
            where = new_dir
        self._data_set_hint(f"已改存到：{where}" + ("，并载入那里的现有数据" if use_existing else "，当前数据已迁过去"))
        self._toast("数据保存位置已更改", 3000)
        return True

    # ---------- 导出 ----------
    def _sorted_tasks(self):
        return sorted(self.tasks, key=lambda t: (STATUS_ORDER.index(t["status"]), t.get("seq", 0)))

    def _short_path(self, path, max_px=None):
        """按实际像素宽度截断路径，保留末尾更有辨识度的部分。"""
        path = str(path)
        if max_px is None:
            max_px = S(300)
        try:
            if self.f_tiny.measure(path) <= max_px:
                return path
            best = "…"
            for i in range(1, len(path)):
                cand = "…" + path[-i:]
                if self.f_tiny.measure(cand) > max_px:
                    break
                best = cand
            return best
        except Exception:
            return path if len(path) <= 30 else "…" + path[-29:]

    @staticmethod
    def _preview_text(text, limit=19):
        one = " ".join(str(text).replace("\r", " ").replace("\n", " ").split())
        return one if len(one) <= limit else one[:limit] + "…"

    def _export_clicked(self):
        """底栏“导出”：先在统一的路径选择窗里选目标文件夹（可在整台电脑任意位置），确认后再打开导出清单。"""
        if self.export_win is not None:
            try:
                if self.export_win.winfo_exists():
                    self.export_win.lift()
                    self.export_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.export_win = None
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        init = self.export_dir if os.path.isdir(self.export_dir) else desktop_dir()
        if not os.path.isdir(init):
            init = os.path.expanduser("~")
        self._open_dir_chooser(init, mode="export_pick")

    def _export_candidates(self):
        """导出候选：仅限已完成事项，按录入顺序。"""
        return [t for t in self._sorted_tasks() if t["status"] == "done"]

    def _scope_ids(self, scope):
        """按导出范围算出默认勾选的已完成条目 id 集合。"""
        if scope == "overdue":
            return {t["id"] for t in self._done_overdue_tasks()}
        return {t["id"] for t in self._export_candidates()}

    def _open_export(self, scope="all_done", from_cleanup=False):
        if self.export_win is not None:
            try:
                if self.export_win.winfo_exists():
                    self.export_win.lift()
                    self.export_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.export_win = None
        # 有正在编辑的条目时，先收回当前文字，保证导出的是最新内容
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        p = self.pal
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W, H = min(S(424), sw - S(16)), min(S(500), sh - S(80))
        x = self.root.winfo_rootx() + (self.win_w - W) // 2
        y = self.root.winfo_rooty() + S(26)
        x = max(S(8), min(x, sw - W - S(8)))
        y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.export_win = w
        self._export_from_cleanup = from_cleanup
        self._export_rows = {}
        self._export_scope_var = tk.StringVar(value=scope)
        self._export_scope_btns = {}
        self._export_field_vars = {
            "done_at": tk.BooleanVar(value=True),
            "input_date": tk.BooleanVar(value=True),
            "created": tk.BooleanVar(value=True),
            "updated": tk.BooleanVar(value=True),
        }
        self._export_field_cells = {}
        self._export_del_var = tk.BooleanVar(value=False)
        self._export_del_cell = None
        self._export_selected = self._scope_ids(scope)
        w.title(f"导出已完成提醒 v{APP_VERSION}")
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.transient(self.root)
        w.geometry(f"{W}x{H}+{x}+{y}")

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        # 标题行（标题 + 已选计数）
        headbar = tk.Frame(outer, background=p["bg"])
        headbar.pack(fill="x", padx=16, pady=(12, 6))
        head = tk.Label(headbar, text="导出已完成提醒", background=p["bg"], foreground=p["text"],
                         font=self.f_title, anchor="w")
        head.pack(side="left")
        self.export_count_lbl = tk.Label(headbar, text="", background=p["bg"], foreground=p["sub"],
                                          font=self.f_tiny, anchor="e")
        self.export_count_lbl.pack(side="right", pady=(4, 0))

        # 选择行（说明 + 全选/全不选）
        selbar = tk.Frame(outer, background=p["bg"])
        selbar.pack(fill="x", padx=16, pady=(0, 5))
        sel_lbl = tk.Label(selbar, text="仅导出已完成事项（点条目勾选 / 取消）", background=p["bg"],
                            foreground=p["sub"], font=self.f_tiny, anchor="w")
        sel_lbl.pack(side="left")
        none_lbl = tk.Label(selbar, text="全不选", background=p["bg"], foreground=p["sub"],
                             font=self.f_tiny, padx=6, pady=0)
        none_lbl.pack(side="right")
        all_lbl = tk.Label(selbar, text="全选", background=p["bg"], foreground=p["doing"],
                            font=self.f_tiny, padx=6, pady=0)
        all_lbl.pack(side="right")
        all_lbl.bind("<Button-1>", lambda e: self._select_all_export(True))
        none_lbl.bind("<Button-1>", lambda e: self._select_all_export(False))
        for l, ck in ((all_lbl, "doing"), (none_lbl, "sub")):
            l.bind("<Enter>", lambda e, x=l: x.configure(foreground=self.pal["text"]))
            l.bind("<Leave>", lambda e, x=l, c=ck: x.configure(foreground=self.pal[c]))

        # 条目清单（可滚动）
        list_card = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        list_card.pack(fill="x", padx=16, pady=(0, 4))
        exp_canvas = tk.Canvas(list_card, background=p["panel"], highlightthickness=0, bd=0, height=S(160))
        exp_bar = ttk.Scrollbar(list_card, orient="vertical", style="Exp.Vertical.TScrollbar",
                                command=exp_canvas.yview)
        exp_canvas.configure(yscrollcommand=exp_bar.set, yscrollincrement=1)
        exp_canvas.pack(side="left", fill="both", expand=True, padx=(0, 0))
        exp_bar.pack(side="right", fill="y")
        self.export_canvas = exp_canvas
        inner = tk.Frame(exp_canvas, background=p["panel"])
        self.export_inner = inner
        exp_win = exp_canvas.create_window((0, 0), window=inner, anchor="nw")
        exp_canvas.bind("<Configure>", lambda e, c=exp_canvas, iw=exp_win: c.itemconfigure(iw, width=e.width))
        inner.bind("<Configure>", lambda e, c=exp_canvas: c.configure(scrollregion=c.bbox("all")))

        candidates = self._export_candidates()
        if not candidates:
            empty = tk.Label(inner, text="还没有已完成提醒，先把条目标为「已完成」再导出",
                              background=p["panel"], foreground=p["sub"], font=self.f_tiny, padx=10, pady=26)
            empty.pack(fill="x")
        else:
            for t in candidates:
                self._build_export_row(inner, t)

        # 提示行（勾选为空、改目录结果等）
        self._export_hint = tk.Label(outer, text=" ", background=p["bg"], foreground=p["sub"],
                                      font=self.f_tiny, anchor="w")
        self._export_hint.pack(fill="x", padx=16, pady=(0, 2))

        # 导出范围（快捷勾选已完成条目）
        scope_card = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        scope_card.pack(fill="x", padx=16, pady=(0, 6))
        tk.Label(scope_card, text="导出范围", background=p["panel"], foreground=p["sub"],
                 font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(5, 0))
        srow = tk.Frame(scope_card, background=p["panel"])
        srow.pack(fill="x", padx=10, pady=(0, 6))
        for key, text in (("all_done", "全部已完成"), ("overdue", "仅满 1 天"), ("picked", "手动勾选")):
            b = tk.Label(srow, text=text, background=p["hover"], foreground=p["sub"],
                         font=self.f_tiny, padx=8, pady=2)
            b.pack(side="left", padx=(0, 6))
            b.bind("<Button-1>", lambda e, k=key: self._set_export_scope(k))
            self._export_scope_btns[key] = b
        self._paint_export_scope()

        # 字段明细 + 导出后是否删除
        opt_card = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        opt_card.pack(fill="x", padx=16, pady=(0, 6))
        tk.Label(opt_card, text="导出字段明细", background=p["panel"], foreground=p["sub"],
                 font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(5, 0))
        frow_opt = tk.Frame(opt_card, background=p["panel"])
        frow_opt.pack(fill="x", padx=10, pady=(0, 4))
        for key, text in (("done_at", "完成时间"), ("input_date", "输入日期"),
                          ("created", "创建时间"), ("updated", "更新时间")):
            cell = tk.Canvas(frow_opt, width=S(16), height=S(16), background=p["panel"],
                             highlightthickness=0, bd=0)
            cell.pack(side="left")
            flbl = tk.Label(frow_opt, text=text, background=p["panel"], foreground=p["text"],
                            font=self.f_tiny, pady=2)
            flbl.pack(side="left", padx=(3, 10))
            self._export_field_cells[key] = (cell, flbl, self._export_field_vars[key])

            def toggle_field(e=None, k=key):
                v = self._export_field_vars[k]
                v.set(not v.get())
                self._paint_export_field(k)
                return "break"

            for ww in (cell, flbl):
                ww.bind("<Button-1>", toggle_field)
            self._paint_export_field(key)

        drow = tk.Frame(opt_card, background=p["panel"])
        drow.pack(fill="x", padx=10, pady=(0, 6))
        dcell = tk.Canvas(drow, width=S(16), height=S(16), background=p["panel"],
                          highlightthickness=0, bd=0)
        dcell.pack(side="left")
        dlbl = tk.Label(drow, text="导出后在应用内删除这些已完成提醒（删除前会再确认）",
                        background=p["panel"], foreground=p["text"], font=self.f_tiny, pady=2)
        dlbl.pack(side="left", padx=(3, 0))
        self._export_del_cell = (dcell, dlbl, self._export_del_var)

        def toggle_del(e=None):
            self._export_del_var.set(not self._export_del_var.get())
            self._paint_export_del()
            return "break"

        for ww in (dcell, dlbl):
            ww.bind("<Button-1>", toggle_del)
        self._paint_export_del()

        # 导出文件夹
        fold = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        fold.pack(fill="x", padx=16, pady=(0, 8))
        fl = tk.Label(fold, text="导出文件夹", background=p["panel"], foreground=p["sub"],
                       font=self.f_tiny, anchor="w")
        fl.pack(anchor="w", padx=10, pady=(5, 0))
        frow = tk.Frame(fold, background=p["panel"])
        frow.pack(fill="x", padx=10, pady=(0, 6))
        self.export_dir_lbl = tk.Label(frow, text=self._short_path(self.export_dir), background=p["panel"],
                                        foreground=p["text"], font=self.f_tiny, anchor="w")
        self.export_dir_lbl.pack(side="left", fill="x", expand=True)
        chg = tk.Label(frow, text="更改…", background=p["hover"], foreground=p["text"], font=self.f_tiny,
                        padx=9, pady=2)
        chg.pack(side="right")
        chg.bind("<Button-1>", lambda e: self._change_export_dir())
        chg.bind("<Enter>", lambda e: chg.configure(background=self.pal["border"]))
        chg.bind("<Leave>", lambda e: chg.configure(background=self.pal["hover"]))

        def add_choice(title, fmt):
            row = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
            row.pack(fill="x", padx=16, pady=(0, 6))
            lbl = tk.Label(row, text=title, background=p["panel"], foreground=p["text"], font=self.f_tiny,
                            anchor="w", padx=12, pady=6)
            lbl.pack(fill="x")

            def go(e=None, f=fmt):
                self._do_export(f)
                return "break"

            def hover(e, rr=row, ll=lbl):
                c = self.pal["hover"]
                rr.configure(background=c)
                ll.configure(background=c)

            def leave(e, rr=row, ll=lbl):
                c = self.pal["panel"]
                rr.configure(background=c)
                ll.configure(background=c)

            for ww in (row, lbl):
                ww.bind("<Button-1>", go)
                ww.bind("<Enter>", hover)
                ww.bind("<Leave>", leave)

        add_choice("清单文档 · Markdown（.md）", "md")
        add_choice("表格 · CSV（.csv，WPS / Excel 可打开）", "csv")
        add_choice("纯文本 · TXT（.txt）", "txt")

        bottom = tk.Frame(outer, background=p["bg"])
        bottom.pack(fill="x", padx=16, pady=(0, 8), side="bottom", before=headbar)
        open_lbl = tk.Label(bottom, text="打开导出文件夹", background=p["bg"], foreground=p["doing"],
                             font=self.f_tiny, padx=0, pady=2)
        open_lbl.pack(side="left")
        open_lbl.bind("<Button-1>", lambda e: self._open_export_dir())
        cancel_lbl = tk.Label(bottom, text="取消", background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                               padx=8, pady=2)
        cancel_lbl.pack(side="right")
        cancel_lbl.bind("<Button-1>", lambda e: self._close_export())
        cancel_lbl.bind("<Enter>", lambda e: cancel_lbl.configure(foreground=self.pal["text"]))
        cancel_lbl.bind("<Leave>", lambda e: cancel_lbl.configure(foreground=self.pal["sub"]))

        # 导出弹窗内滚轮只滚勾选清单，不带动主窗口列表
        def exp_wheel(e):
            num = getattr(e, "num", None)
            d = getattr(e, "delta", 0)
            try:
                if exp_canvas.bbox("all") is not None:
                    if num == 4 or d > 0:
                        exp_canvas.yview_scroll(-S(40), "units")
                    elif num == 5 or d < 0:
                        exp_canvas.yview_scroll(S(40), "units")
            except tk.TclError:
                pass
            return "break"

        for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
            w.bind(seq, exp_wheel)

        w.protocol("WM_DELETE_WINDOW", self._close_export)
        w.bind("<Escape>", lambda e: self._close_export())
        self._update_export_count()
        w.update_idletasks()
        need_h = outer.winfo_reqheight()
        max_h = sh - S(80)
        if need_h > max_h:   # 屏幕较矮时优先压缩清单高度，保证底部选项与按钮不被裁掉
            list_h = exp_canvas.cget("height")
            reduce = min(need_h - max_h, max(0, int(list_h) - S(84)))
            if reduce > 0:
                exp_canvas.configure(height=int(list_h) - reduce)
                w.update_idletasks()
                need_h = outer.winfo_reqheight()
        new_h = min(max_h, max(S(260), need_h))
        if abs(new_h - H) > 2:
            H = new_h
            y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
            w.geometry(f"{W}x{H}+{x}+{y}")
        w.lift()
        w.focus_force()

    def _draw_export_check(self, canvas, on, bg):
        """统一绘制导出窗内的小勾选框。"""
        canvas.delete("all")
        canvas.configure(background=bg)
        if on:
            col = self.pal["accent"]
            canvas.create_rectangle(S(1), S(1), S(14), S(14), fill=col, outline=col)
            canvas.create_line(S(4), S(8), S(6), S(11), S(11), S(4), fill="#FFFFFF", width=S(2))
        else:
            canvas.create_rectangle(S(1), S(1), S(14), S(14), fill=bg, outline=self.pal["sub"])

    def _paint_export_scope(self):
        cur = getattr(self, "_export_scope_var", None)
        if cur is None:
            return
        key = cur.get()
        for k, b in getattr(self, "_export_scope_btns", {}).items():
            try:
                if k == key:
                    b.configure(background=self.pal["done_bg"], foreground=self.pal["done"])
                else:
                    b.configure(background=self.pal["hover"], foreground=self.pal["sub"])
            except tk.TclError:
                pass

    def _set_export_scope(self, key):
        """切换导出范围：快捷重算勾选，并同步刷新条目勾选状态与计数。"""
        if getattr(self, "_export_scope_var", None) is None:
            return
        self._export_scope_var.set(key)
        self._paint_export_scope()
        if key != "picked":
            self._export_selected = self._scope_ids(key)
            for tid in self._export_rows:
                self._refresh_export_row(tid)
        self._set_export_hint(" ")
        self._update_export_count()

    def _paint_export_field(self, key):
        cell = getattr(self, "_export_field_cells", {}).get(key)
        if cell is None:
            return
        c, lbl, var = cell
        try:
            self._draw_export_check(c, var.get(), self.pal["panel"])
        except tk.TclError:
            pass

    def _paint_export_del(self):
        cell = getattr(self, "_export_del_cell", None)
        if cell is None:
            return
        c, lbl, var = cell
        try:
            self._draw_export_check(c, var.get(), self.pal["panel"])
        except tk.TclError:
            pass

    def _build_export_row(self, parent, task):
        p = self.pal
        tid = task["id"]
        st = task["status"]
        row = tk.Frame(parent, background=p["panel"])
        row.pack(fill="x", padx=(8, 6), pady=1)
        chk = tk.Canvas(row, width=S(18), height=S(18), background=p["panel"], highlightthickness=0,
                        bd=0)
        chk.pack(side="left", padx=(0, 6), pady=5)
        badge = tk.Label(row, text=STATUS_LABEL[st], background=p[st + "_bg"], foreground=p[st],
                          font=self.f_small, padx=5, pady=0)
        badge.pack(side="left")
        txt = tk.Label(row, text=self._preview_text(task["text"]), background=p["panel"],
                        foreground=p["done_text"] if st == "done" else p["text"],
                        font=self.f_tiny, anchor="w")
        txt.pack(side="left", fill="x", expand=True, padx=(6, 0))
        self._export_rows[tid] = {"frame": row, "chk": chk, "txt": txt}

        check_img = self._icon(("object-select", "object-select-symbolic"), S(16))

        def draw(bg):
            chk.delete("all")
            chk.configure(background=bg)
            if tid in self._export_selected:
                if check_img is not None:
                    chk.create_image(S(8), S(9), image=check_img, anchor="center")
                else:
                    col = self.pal["accent"]
                    chk.create_rectangle(S(2), S(2), S(15), S(15), fill=col, outline=col)
                    chk.create_line(S(5), S(9), S(8), S(12), S(12), S(5), fill="#FFFFFF", width=S(2))
            else:
                chk.create_rectangle(S(2), S(2), S(15), S(15), fill=bg, outline=self.pal["sub"])

        def paint():
            draw(self.pal["panel"])

        self._export_rows[tid]["paint"] = paint

        def toggle(e=None):
            if tid in self._export_selected:
                self._export_selected.discard(tid)
            else:
                self._export_selected.add(tid)
            self._set_export_hint(" ")
            self._refresh_export_row(tid)
            self._mark_export_picked()
            self._update_export_count()
            return "break"

        def enter(e=None):
            c = self.pal["hover"]
            row.configure(background=c)
            txt.configure(background=c)
            draw(c)

        def leave(e=None):
            c = self.pal["panel"]
            row.configure(background=c)
            txt.configure(background=c)
            draw(c)

        for ww in (row, chk, txt):
            ww.bind("<Button-1>", toggle)
            ww.bind("<Enter>", enter)
            ww.bind("<Leave>", leave)
        paint()

    def _refresh_export_row(self, tid):
        item = self._export_rows.get(tid)
        if item is not None:
            try:
                item["paint"]()
            except tk.TclError:
                pass

    def _mark_export_picked(self):
        """手动改勾选后，把导出范围标签同步切到「手动勾选」。"""
        v = getattr(self, "_export_scope_var", None)
        if v is not None and v.get() != "picked":
            v.set("picked")
            self._paint_export_scope()

    def _update_export_count(self):
        total = len(self._export_candidates())
        sel = len(self._export_selected)
        try:
            self.export_count_lbl.configure(text=f"已选 {sel} / {total} 条")
        except (tk.TclError, AttributeError):
            pass

    def _select_all_export(self, on):
        ids = [t["id"] for t in self._export_candidates()]
        self._export_selected = set(ids) if on else set()
        for tid in ids:
            self._refresh_export_row(tid)
        self._mark_export_picked()
        self._set_export_hint(" ")
        self._update_export_count()

    def _set_export_hint(self, msg, error=False):
        try:
            self._export_hint.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
        except (tk.TclError, AttributeError):
            pass

    def _change_export_dir(self):
        init = self.export_dir if os.path.isdir(self.export_dir) else os.path.expanduser("~")
        self._open_dir_chooser(init, mode="export")

    def _apply_export_dir(self, chosen):
        if not chosen:
            return False
        chosen = os.path.abspath(chosen)
        try:
            os.makedirs(chosen, exist_ok=True)
            probe = os.path.join(chosen, f".reminder_write_test_{os.getpid()}")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            try:
                os.remove(probe)
            except OSError:
                pass
        except Exception as e:
            msg = f"该文件夹无法写入：{e}"
            self._set_export_hint(msg, True)
            if getattr(self, "_dc_mode", None) == "export_pick":
                self._dc_set_hint(msg, True)
            self._toast(msg, 4000)
            return False
        self.export_dir = chosen
        try:
            self.save()
        except Exception:
            pass
        try:
            self.export_dir_lbl.configure(text=self._short_path(chosen))
        except (tk.TclError, AttributeError):
            pass
        self._set_export_hint("导出文件夹已更改并记住")
        return True

    def _close_export(self):
        was_from_cleanup = getattr(self, "_export_from_cleanup", False)
        if getattr(self, "_dc_mode", "data") in ("export", "export_pick"):
            self._close_dir_chooser()
        if self.export_win is not None:
            try:
                if self.export_win.winfo_exists():
                    self.export_win.destroy()
            except tk.TclError:
                pass
        self.export_win = None
        self.export_canvas = None
        self.export_inner = None
        self._export_rows = {}
        self._export_hint = None
        self.export_count_lbl = None
        self.export_dir_lbl = None
        self._export_scope_var = None
        self._export_scope_btns = {}
        self._export_field_vars = {}
        self._export_field_cells = {}
        self._export_del_var = None
        self._export_del_cell = None
        self._export_from_cleanup = False
        if was_from_cleanup:
            self._snooze_cleanup()

    def _open_export_dir(self):
        try:
            open_folder(self.export_dir)
        except Exception as e:
            self._toast(f"打不开文件夹：{e}", 3000)

    def _export_fields(self):
        """读取导出字段明细开关；全关时返回全 False。"""
        return {k: bool(v.get()) for k, v in getattr(self, "_export_field_vars", {}).items()}

    def _do_export(self, fmt):
        ids = set(getattr(self, "_export_selected", set()))
        # 双保险：导出内容严格限定在已完成事项
        tasks = [t for t in self._export_candidates() if t["id"] in ids and t["status"] == "done"]
        if not tasks:
            msg = "请至少勾选一条已完成提醒" if self._export_candidates() else "还没有已完成的提醒"
            self._set_export_hint(msg, True)
            return
        try:
            path = self._write_export(fmt, tasks, self.export_dir, fields=self._export_fields())
        except Exception as e:
            self._set_export_hint(f"导出失败：{e}", True)
            self._toast(f"导出失败：{e}", 5000)
            return
        del_after = bool(getattr(self, "_export_del_var", None) and self._export_del_var.get())
        ans = False
        if del_after:
            try:
                ans = messagebox.askyesno(
                    "删除已完成提醒",
                    f"已导出 {len(tasks)} 条到：\n{path}\n\n是否现在在应用内删除这 {len(tasks)} 条已完成提醒？\n删除后无法恢复。",
                    parent=self.export_win)
            except Exception:
                ans = False
        self._close_export()
        if del_after and ans:
            removed = self._delete_done_items(tasks)
            self._toast(f"已导出并在应用内删除 {removed} 条已完成提醒", 5000)
        else:
            self._toast(f"已导出 {len(tasks)} 条：{os.path.basename(path)}", 5000)

    def _write_export(self, fmt, tasks=None, out_dir=None, base_name=None, fields=None):
        if tasks is None:
            tasks = self._export_candidates()
        if fields is None:
            fields = {"done_at": True, "input_date": True, "created": True, "updated": True}
        out_dir = out_dir or self.export_dir
        now = datetime.datetime.now()
        stamp = now.strftime("%Y%m%d_%H%M%S")
        shown = now.strftime("%Y-%m-%d %H:%M:%S")
        os.makedirs(out_dir, exist_ok=True)
        base = base_name or (f"提醒清单_{len(tasks)}条_{stamp}" if len(tasks) < len(self.tasks) else f"提醒清单_{stamp}")
        counts = "，".join(
            f"{STATUS_LABEL[s]} {sum(1 for t in tasks if t['status'] == s)} 条" for s in STATUS_ORDER
        )

        def meta_of(t, sep):
            parts = []
            if fields.get("input_date", True):
                parts.append(f"输入日期：{task_input_date(t)}")
            if fields.get("created", True):
                parts.append(f"创建：{t.get('created', '')}")
            if fields.get("updated", True):
                parts.append(f"更新：{t.get('updated', '')}")
            if fields.get("done_at", True) and t.get("done_at"):
                parts.append(f"完成：{t['done_at']}")
            return sep.join(parts)

        if fmt == "md":
            path = os.path.join(out_dir, base + ".md")
            lines = ["# 提醒清单", "", f"导出时间：{shown}", f"共 {len(tasks)} 条：{counts}", ""]
            for s in STATUS_ORDER:
                group = [t for t in tasks if t["status"] == s]
                if not group:
                    continue
                lines.append(f"## {STATUS_LABEL[s]}（{len(group)} 条）")
                lines.append("")
                for i, t in enumerate(group, 1):
                    body = t["text"].replace("\r\n", "\n").replace("\n", "  \n   ")
                    if s == "done":
                        lines.append(f"{i}. ~~{body}~~  ")
                    else:
                        lines.append(f"{i}. {body}  ")
                    meta = meta_of(t, "　")
                    if meta:
                        lines.append(f"   - {meta}")
                lines.append("")
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines).rstrip() + "\n")
        elif fmt == "csv":
            path = os.path.join(out_dir, base + ".csv")
            buf = io.StringIO(newline="")
            wtr = csv.writer(buf)
            all_cols = [
                ("序号", None, lambda t, i: i),
                ("状态", None, lambda t, i: STATUS_LABEL[t["status"]]),
                ("输入日期", "input_date", lambda t, i: task_input_date(t)),
                ("提醒内容", None, lambda t, i: t["text"]),
                ("创建时间", "created", lambda t, i: t.get("created", "")),
                ("更新时间", "updated", lambda t, i: t.get("updated", "")),
                ("完成时间", "done_at", lambda t, i: t.get("done_at", "")),
            ]
            cols = [c for c in all_cols if c[1] is None or fields.get(c[1], True)]
            wtr.writerow([c[0] for c in cols])
            for i, t in enumerate(tasks, 1):
                wtr.writerow([c[2](t, i) for c in cols])
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                f.write(buf.getvalue())
        else:
            path = os.path.join(out_dir, base + ".txt")
            lines = ["提醒清单", f"导出时间：{shown}", f"共 {len(tasks)} 条：{counts}", ""]
            for s in STATUS_ORDER:
                group = [t for t in tasks if t["status"] == s]
                if not group:
                    continue
                lines.append(f"【{STATUS_LABEL[s]}】{len(group)} 条")
                for i, t in enumerate(group, 1):
                    body = t["text"].replace("\n", "\n     ")
                    lines.append(f"{i}. {body}")
                    meta = meta_of(t, "  ")
                    if meta:
                        lines.append(f"   {meta}")
                lines.append("")
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines).rstrip() + "\n")
        return path

    # ---------- 导入 ----------
    def _import_clicked(self):
        """底栏“导入”：先在统一的路径选择窗里选要导入的文件（可在整台电脑任意位置），选好后再打开导入确认窗。"""
        if self.import_win is not None:
            try:
                if self.import_win.winfo_exists():
                    self.import_win.lift()
                    self.import_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.import_win = None
        self._open_dir_chooser(self._start_import_dir(), mode="import_file")

    def _start_import_dir(self):
        """导入文件选择窗的起始文件夹：输入框里已有路径就用它所在目录 > 上次导入目录 > 桌面 > 主目录。"""
        p = ""
        try:
            ent = getattr(self, "_import_path_ent", None)
            if ent is not None and ent.winfo_exists():
                p = ent.get().strip().strip('"').strip("'")
        except Exception:
            p = ""
        if p:
            try:
                if os.path.isfile(p):
                    return os.path.dirname(os.path.abspath(p))
                if os.path.isdir(p):
                    return os.path.abspath(p)
            except Exception:
                pass
        d = getattr(self, "import_dir", "") or ""
        if d and os.path.isdir(d):
            return d
        desk = desktop_dir()
        if os.path.isdir(desk):
            return desk
        return os.path.expanduser("~")

    def _on_import_file_picked(self, path):
        """路径选择窗选定导入文件后的统一回调：记住目录；已开导入窗就更新预览，否则打开导入窗。"""
        path = os.path.abspath(str(path or ""))
        if not path or not os.path.isfile(path):
            return
        self.import_dir = os.path.dirname(path)
        try:
            self.save()
        except Exception:
            pass
        win_open = False
        if self.import_win is not None:
            try:
                win_open = bool(self.import_win.winfo_exists())
            except tk.TclError:
                win_open = False
        if win_open:
            try:
                self._import_path_ent.delete(0, "end")
                self._import_path_ent.insert(0, path)
            except (tk.TclError, AttributeError):
                pass
            self._set_import_hint(" ")
            self._import_refresh_preview()
            try:
                self.import_win.lift()
                self.import_win.focus_force()
            except tk.TclError:
                pass
            return
        self._open_import(path)

    def _open_import(self, preselect_path=None):
        if self.import_win is not None:
            try:
                if self.import_win.winfo_exists():
                    if preselect_path:
                        try:
                            self._import_path_ent.delete(0, "end")
                            self._import_path_ent.insert(0, preselect_path)
                        except (tk.TclError, AttributeError):
                            pass
                        self._set_import_hint(" ")
                        self._import_refresh_preview()
                    self.import_win.lift()
                    self.import_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.import_win = None
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        p = self.pal
        self._import_mode = "auto"
        self._import_mode_rows = {}
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W, H = min(S(452), sw - S(16)), min(S(470), sh - S(80))
        x = self.root.winfo_rootx() + (self.win_w - W) // 2
        y = self.root.winfo_rooty() + S(26)
        x = max(S(8), min(x, sw - W - S(8)))
        y = max(S(8), min(y, sh - H - S(48)))
        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.import_win = w
        w.title("导入提醒")
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.transient(self.root)
        w.geometry(f"{W}x{H}+{x}+{y}")

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        tk.Label(outer, text="导入提醒", background=p["bg"], foreground=p["text"],
                  font=self.f_title, anchor="w").pack(fill="x", padx=16, pady=(12, 4))
        tk.Label(outer,
                  text="支持两种方式：①本应用导出的文件（Markdown / CSV / TXT，自动识别）；②纯文本，一行一条。导入的每条提醒统一为「待办中」，按原有录入顺序接着往后排。",
                  background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w",
                  justify="left", wraplength=W - S(40)).pack(fill="x", padx=16, pady=(0, 8))

        mode_box = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        mode_box.pack(fill="x", padx=16, pady=(0, 8))
        tk.Label(mode_box, text="导入方式（点选切换）", background=p["panel"], foreground=p["sub"],
                  font=self.f_tiny, anchor="w").pack(fill="x", padx=10, pady=(6, 2))
        mode_specs = [
            ("auto", "自动识别（推荐）", "按文件内容判断：是导出格式就按导出格式解析，否则按纯文本一行一条"),
            ("export", "导出格式文件（.md / .csv / .txt）", "读取「导出」生成的清单文件，只取提醒内容，状态统一记待办中"),
            ("plain", "纯文本（一行一条）", "每行一条提醒，空行自动忽略"),
        ]
        for key, title, desc in mode_specs:
            row = tk.Frame(mode_box, background=p["panel"])
            row.pack(fill="x", padx=8, pady=(0, 4))
            dot = tk.Label(row, text="○", background=p["panel"], foreground=p["sub"],
                            font=self.f_small, width=2, anchor="center")
            dot.pack(side="left", anchor="n", padx=(2, 4), pady=(1, 0))
            txtbox = tk.Frame(row, background=p["panel"])
            txtbox.pack(side="left", fill="x", expand=True)
            t_lbl = tk.Label(txtbox, text=title, background=p["panel"], foreground=p["text"],
                              font=self.f_tiny, anchor="w")
            t_lbl.pack(fill="x")
            d_lbl = tk.Label(txtbox, text=desc, background=p["panel"], foreground=p["sub"],
                              font=self.f_tiny, anchor="w", justify="left", wraplength=W - S(110))
            d_lbl.pack(fill="x")
            self._import_mode_rows[key] = {"frame": row, "dot": dot, "txtbox": txtbox,
                                            "title": t_lbl, "desc": d_lbl}
            for ww in (row, dot, txtbox, t_lbl, d_lbl):
                ww.bind("<Button-1>", lambda e, k=key: self._set_import_mode(k))
                ww.configure(cursor="hand2")
        self._paint_import_modes()

        fbox = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        fbox.pack(fill="x", padx=16, pady=(0, 6))
        tk.Label(fbox, text="导入文件", background=p["panel"], foreground=p["sub"],
                  font=self.f_tiny, anchor="w").pack(anchor="w", padx=10, pady=(6, 2))
        frow = tk.Frame(fbox, background=p["panel"])
        frow.pack(fill="x", padx=10, pady=(0, 8))
        self._import_path_ent = tk.Entry(frow, width=10, background=p["bg"], foreground=p["text"],
                                          insertbackground=p["text"], relief="flat", highlightthickness=1,
                                          highlightbackground=p["border"], highlightcolor=p["doing"],
                                          font=self.f_tiny)
        self._import_path_ent.pack(side="left", fill="x", expand=True, ipady=4)
        self._import_path_ent.bind("<Return>", lambda e: (self._import_refresh_preview(), "break")[1])
        pick = tk.Label(frow, text="选择文件…", background=p["doing"], foreground="#FFFFFF",
                         font=self.f_tiny, padx=10, pady=3)
        pick.pack(side="left", padx=(6, 0))
        pick.bind("<Button-1>", lambda e: self._import_pick_file())

        self._import_preview = tk.Label(outer, text="尚未选择文件；可直接在上面的输入框粘贴文件路径后按回车。",
                                         background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                                         anchor="w", justify="left", wraplength=W - S(40))
        self._import_preview.pack(fill="x", padx=16, pady=(0, 2))
        self._import_hint = tk.Label(outer, text=" ", background=p["bg"], foreground=p["sub"],
                                      font=self.f_tiny, anchor="w", justify="left", wraplength=W - S(40))
        self._import_hint.pack(fill="x", padx=16, pady=(0, 4))

        bottom = tk.Frame(outer, background=p["bg"])
        bottom.pack(fill="x", padx=16, pady=(0, 10), side="bottom", before=outer.winfo_children()[0])
        tpl = tk.Label(bottom, text="生成模板", background=p["hover"], foreground=p["text"],
                        font=self.f_tiny, padx=10, pady=3)
        tpl.pack(side="left")
        tpl.bind("<Button-1>", lambda e: self._import_gen_templates())
        tpl.bind("<Enter>", lambda e: tpl.configure(background=self.pal["border"]))
        tpl.bind("<Leave>", lambda e: tpl.configure(background=self.pal["hover"]))
        tk.Label(bottom, text="（在桌面生成两份模板）", background=p["bg"], foreground=p["sub"],
                  font=self.f_tiny).pack(side="left", padx=(6, 0))
        cancel = tk.Label(bottom, text="取消", background=p["bg"], foreground=p["sub"], font=self.f_tiny,
                           padx=10, pady=2)
        cancel.pack(side="right")
        cancel.bind("<Button-1>", lambda e: self._close_import())
        cancel.bind("<Enter>", lambda e: cancel.configure(foreground=self.pal["text"]))
        cancel.bind("<Leave>", lambda e: cancel.configure(foreground=self.pal["sub"]))
        go = tk.Label(bottom, text="开始导入", background=p["doing"], foreground="#FFFFFF",
                       font=self.f_tiny, padx=14, pady=4)
        go.pack(side="right", padx=(0, 6))
        go.bind("<Button-1>", lambda e: self._import_do())
        go.configure(cursor="hand2")

        w.protocol("WM_DELETE_WINDOW", self._close_import)
        w.bind("<Escape>", lambda e: self._close_import())
        w.update_idletasks()
        need_h = outer.winfo_reqheight()
        new_h = min(sh - S(80), max(S(260), need_h))
        if abs(new_h - H) > 2:
            H = new_h
            y = max(S(8), min(y, sh - H - S(48)))   # 底部留出标题栏/边框空间，避免窗口被屏幕截掉
            w.geometry(f"{W}x{H}+{x}+{y}")
        if preselect_path:
            try:
                self._import_path_ent.delete(0, "end")
                self._import_path_ent.insert(0, preselect_path)
            except (tk.TclError, AttributeError):
                pass
            self._import_refresh_preview()
        w.lift()
        w.focus_force()

    def _paint_import_modes(self):
        p = self.pal
        for key, item in getattr(self, "_import_mode_rows", {}).items():
            active = key == self._import_mode
            bg = p["doing_bg"] if active else p["panel"]
            try:
                item["frame"].configure(background=bg)
                item["txtbox"].configure(background=bg)
                item["dot"].configure(background=bg, text="●" if active else "○",
                                      foreground=p["doing"] if active else p["sub"])
                item["title"].configure(background=bg, foreground=p["doing"] if active else p["text"])
                item["desc"].configure(background=bg)
            except tk.TclError:
                pass

    def _set_import_mode(self, key):
        self._import_mode = key
        self._paint_import_modes()
        self._set_import_hint(" ")
        if self._import_path_ent is not None:
            try:
                if self._import_path_ent.get().strip():
                    self._import_refresh_preview()
            except tk.TclError:
                pass

    def _import_pick_file(self):
        """导入窗内“选择文件…”：同样打开统一的路径选择窗（可在整台电脑任意位置选）。"""
        self._open_dir_chooser(self._start_import_dir(), mode="import_file")

    def _import_refresh_preview(self):
        """解析输入框里的文件并在预览行显示识别结果；返回 (items, fmt) 或 None。"""
        try:
            path = self._import_path_ent.get().strip().strip('"').strip("'")
        except Exception:
            path = ""
        if not path:
            self._set_import_preview("尚未选择文件；可直接在上面的输入框粘贴文件路径后按回车。")
            return None
        if not os.path.isfile(path):
            self._set_import_preview("找不到这个文件，请检查路径或点「选择文件…」重新选择。", True)
            return None
        try:
            text = read_import_file(path)
            items, fmt = parse_import_content(text, self._import_mode, os.path.basename(path))
        except ValueError as ex:
            self._set_import_preview(str(ex), True)
            return None
        except Exception as ex:
            self._set_import_preview(f"读取失败：{ex}", True)
            return None
        self._set_import_preview(f"识别为：{fmt} · 共 {len(items)} 条；导入后状态均为「待办中」。")
        return items, fmt

    def _import_gen_templates(self):
        try:
            paths = write_import_templates()
        except Exception as ex:
            self._set_import_hint(f"生成模板失败：{ex}", True)
            self._toast(f"生成模板失败：{ex}", 4000)
            return
        names = "、".join(os.path.basename(q) for q in paths)
        self._set_import_hint("已生成到桌面：" + names + "（填好内容后用「选择文件…」选它即可，模板里的示例行可改可删）")
        self._toast(f"模板已生成到桌面：{names}", 5000)

    def _import_do(self):
        try:
            raw = self._import_path_ent.get().strip()
        except Exception:
            raw = ""
        path = raw.strip('"').strip("'")
        if not path:
            self._set_import_hint("请先选择要导入的文件，或点「生成模板」在桌面生成一份。", True)
            return
        if not os.path.isfile(path):
            self._set_import_hint("找不到这个文件，请检查路径后重试。", True)
            return
        try:
            text = read_import_file(path)
            items, fmt = parse_import_content(text, self._import_mode, os.path.basename(path))
        except ValueError as ex:
            self._set_import_hint(str(ex), True)
            return
        except Exception as ex:
            self._set_import_hint(f"读取失败：{ex}", True)
            return
        n = self._import_texts(items)
        if n <= 0:
            self._set_import_hint("文件里没有可导入的提醒内容。", True)
            return
        self._close_import()
        self._toast(f"已导入 {n} 条提醒（均为待办中，识别为 {fmt}）", 5000)

    def _import_texts(self, items):
        """把解析好的提醒文本追加到清单，全部记为待办中；返回实际导入条数。"""
        clean = []
        for x in items:
            t = str(x).strip()
            if t:
                clean.append(t)
        if not clean:
            return 0
        if self.editing_id:
            try:
                self._harvest_edit(self.editing_id)
            except Exception:
                pass
        if getattr(self, "ime", None) is not None:
            self.ime.reset()
        self._close_cleanup_if_open()
        date = now_date()
        ts = now_str()
        for text in clean:
            self.tasks.append({
                "id": uuid4().hex[:8],
                "text": text,
                "status": "todo",
                "seq": self.next_seq,
                "input_date": date,
                "created": ts,
                "updated": ts,
                "deadline": deadline_to_str(parse_deadline(text)),
            })
            self.next_seq += 1
        self.save()
        self._render_tasks()
        try:
            self.canvas.yview_moveto(1.0)
        except tk.TclError:
            pass
        runtime_log(f"导入 {len(clean)} 条提醒（均为待办中）")
        return len(clean)

    def _import_autofit(self):
        """提示/预览文字换行变多行时，自动调整导入窗高度，避免底部按钮或提示被裁掉。"""
        w = self.import_win
        if w is None:
            return
        try:
            if not w.winfo_exists():
                return
            w.update_idletasks()
            outer = w.winfo_children()[0]
            need = outer.winfo_reqheight()
            cur_w, cur_h = w.winfo_width(), w.winfo_height()
            sw, sh = w.winfo_screenwidth(), w.winfo_screenheight()
            new_h = min(sh - S(80), max(S(260), need))
            if abs(new_h - cur_h) > 2:
                x, y = w.winfo_x(), w.winfo_y()
                if y + new_h > sh - S(48):
                    y = max(S(8), sh - new_h - S(48))
                w.geometry(f"{cur_w}x{new_h}+{x}+{y}")
        except (tk.TclError, AttributeError):
            pass

    def _set_import_preview(self, msg, error=False):
        try:
            self._import_preview.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
            self._import_autofit()
        except (tk.TclError, AttributeError):
            pass

    def _set_import_hint(self, msg, error=False):
        try:
            self._import_hint.configure(text=msg, foreground="#E5484D" if error else self.pal["sub"])
            self._import_autofit()
        except (tk.TclError, AttributeError):
            pass

    def _close_import(self):
        if self.import_win is not None:
            try:
                if self.import_win.winfo_exists():
                    self.import_win.destroy()
            except tk.TclError:
                pass
        self.import_win = None
        self._import_mode_rows = {}
        self._import_path_ent = None
        self._import_hint = None
        self._import_preview = None

    def _sync_theme_counters(self):
        total = len(self.tasks)
        n_todo = sum(1 for t in self.tasks if t["status"] == "todo")
        n_doing = sum(1 for t in self.tasks if t["status"] == "doing")
        n_done = sum(1 for t in self.tasks if t["status"] == "done")
        if total == 0:
            self.foot_lbl.configure(text="暂无提醒")
        else:
            self.foot_lbl.configure(text=f"待办{n_todo}·办理{n_doing}·完成{n_done}")

    # ---------- 隐藏 / 显示 ----------
    def hide_main(self):
        if self.editing_id:
            try:
                self._harvest_edit(self.editing_id)
                self.save()
            except Exception:
                pass
        self._remember_pos()
        self.ime.reset()
        self.root.withdraw()
        self.hidden = True

    def show_main(self):
        self._close_popup()
        self._stop_flash()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.win_x = max(0, min(self.win_x or 0, sw - self.win_w))
        self.win_y = max(0, min(self.win_y or 0, sh - self.win_h - S(48)))
        self.root.deiconify()
        self.root.geometry(f"{self.win_w}x{self.win_h}+{self.win_x}+{self.win_y}")
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.focus_force()
        self.root.after(80, lambda: self.root.focus_force())
        self.root.after(350, self._drop_topmost)
        self.hidden = False

    def _drop_topmost(self):
        try:
            self.root.attributes("-topmost", False)
        except tk.TclError:
            pass

    def quit(self):
        if self.editing_id:
            try:
                self._harvest_edit(self.editing_id)
            except Exception:
                pass
        try:
            self.save()
        except Exception:
            pass
        self._cancel_edit_job()
        self._remember_pos()
        release_flash_lock()
        try:
            self.ime.close()
        except Exception:
            pass
        try:
            if os.path.exists(SOCK_PATH):
                os.unlink(SOCK_PATH)
            if os.path.exists(IPC_PORT_PATH):
                os.unlink(IPC_PORT_PATH)
        except OSError:
            pass
        release_instance_lock()
        self.root.destroy()

    # ---------- 定时提醒（工作日工作时段每 10 分钟逐条） ----------
    def _check_schedule(self):
        now_dt = datetime.datetime.now()
        fire, key = should_remind_slot(now_dt, self.last_slot_key)
        if fire:
            self.last_slot_key = key
            self._trigger_reminder("slot", key)
        self._refresh_deadline_labels()
        self._check_cleanup(now_dt)
        self.root.after(2000, self._check_schedule)

    def _refresh_deadline_labels(self):
        if not self._dl_labels:
            return
        now_dt = datetime.datetime.now()
        by_id = {t["id"]: t for t in self.tasks}
        for tid, lbl in list(self._dl_labels.items()):
            t = by_id.get(tid)
            if t is None:
                continue
            dl = deadline_from_task(t)
            if dl is None:
                continue
            text = deadline_brief(dl, now_dt)
            try:
                if lbl.cget("text") != text:
                    lbl.configure(text=text)
            except tk.TclError:
                self._dl_labels.pop(tid, None)

    def _find_task(self, tid):
        for t in self.tasks:
            if t["id"] == tid:
                return t
        return None

    def _needs_due_sound(self, task, now_dt):
        """该条是否处于“结束前最后一次提醒”窗口内（10 分钟内到期且还没响过）。"""
        dl = deadline_from_task(task)
        if dl is None:
            return False
        if (task["id"], task.get("deadline")) in self._sound_done:
            return False
        rem = (dl - now_dt).total_seconds()
        return -30 <= rem <= DUE_SOUND_WINDOW_SEC

    def _pick_reminder_task(self, now_dt, peek=False):
        """按录入顺序逐条轮换：一轮内每条未完成提醒只闪一次，跳过已完成。

        未被处理（没点、没改状态）的提醒留在清单里，等这一轮全部走完后的下一轮再提醒，
        本轮内不会插队重复；新录入的提醒按录入顺序加入本轮后半段（若已过其序号位置）或下一轮。
        轮次进度（_round_seen / _round_cursor_seq）随数据文件保存，重启后接着走，不从头重演。
        """
        saved = None
        if peek:
            saved = (set(self._round_seen), self._round_cursor_seq, self.remind_cursor)
        all_ids = {t.get("id") for t in self.tasks}
        self._round_seen = {x for x in self._round_seen if x in all_ids}
        active = [t for t in sorted(self.tasks, key=lambda t: t.get("seq", 0))
                  if t["status"] != "done"]
        if not active:
            self._round_seen = set()
            self._round_cursor_seq = None
            return None, False
        pending = [t for t in active if t["id"] not in self._round_seen]
        if not pending:
            # 本轮全部提醒过一遍：开启下一轮，未处理的重新进入下一轮
            self._round_seen = set()
            self._round_cursor_seq = None
            pending = active
            runtime_log("本轮全部提醒过一遍，进入下一轮（未处理的按顺序重新排队）")
        cursor = self._round_cursor_seq
        pick = None
        if cursor is not None:
            later = [t for t in pending if int(t.get("seq", 0)) > cursor]
            if later:
                pick = later[0]
        if pick is None:
            if cursor is not None and pending:
                # 本轮排在后面的都提醒完了（剩下的都是后来才恢复/新增到前面的），直接进入下一轮
                self._round_seen = set()
                self._round_cursor_seq = None
                pending = active
                runtime_log("本轮后面没有待闪条目了，进入下一轮")
            pick = pending[0]
        need_sound = self._needs_due_sound(pick, now_dt)
        if saved is not None:
            self._round_seen, self._round_cursor_seq, self.remind_cursor = saved
        else:
            self.remind_cursor = pick["id"]
            self._round_cursor_seq = int(pick.get("seq", 0))
            self._round_seen.add(pick["id"])
            runtime_log("选中第 %s 条 seq=%s（本轮已闪 %d 条）" % (
                pick.get("seq"), pick.get("seq"), len(self._round_seen)))
            try:
                self.save()
            except Exception:
                pass
        return pick, need_sound

    def _trigger_reminder(self, source="slot", slot_key_value=None):
        now_dt = datetime.datetime.now()
        now_ts = now_dt.timestamp()
        sk = slot_key_value or slot_key(now_dt)
        # 每个 10 分钟时段全系统只闪一条：本进程或别的副本/重启前已为本时段闪过，直接不再弹
        if source == "slot" and sk == self._slot_flash_key:
            return
        # 硬间隔兜底：距上一次真正弹出不足 3 分钟，不管什么原因都不再弹第二条
        if source == "slot" and self._last_flash_ts and 0 <= now_ts - self._last_flash_ts < FLASH_MIN_GAP_SEC:
            runtime_log("跳过时段 %s：距上次闪烁仅 %.0f 秒（不足 %d 秒硬间隔）" % (
                sk, now_ts - self._last_flash_ts, FLASH_MIN_GAP_SEC))
            self._slot_flash_key = sk
            return
        # 上一轮闪烁若还没收（极少见：系统睡眠让 60 秒定时器延后或上一时段没收），先结束它并释放锁
        if self.flashing or (self.flash_win is not None and self.flash_win.winfo_exists()):
            self._stop_flash("被新提醒替换")
        # 同一时刻只允许一条闪烁条：抢全局互斥锁，抢不到说明另一个实例正在闪，本次放弃
        if not try_acquire_flash_lock():
            runtime_log("跳过时段 %s：全局闪烁锁被占用（有别的实例正在闪）" % sk)
            return
        if source == "slot":
            # 全局时段认领：其他副本或重启前已经为这个时段闪过（或距上次闪烁太近），就不再弹第二条
            if not claim_flash_slot(sk, now_ts):
                self._slot_flash_key = sk
                release_flash_lock()
                runtime_log("跳过时段 %s：全局认领未通过（本时段已闪过，或距上次闪烁不足硬间隔）" % sk)
                return
            self._slot_flash_key = sk
        p = self.pal
        task, need_sound = self._pick_reminder_task(now_dt, peek=(source == "test"))
        if task is None and source != "test":
            release_flash_lock()
            return
        if need_sound and task is not None:
            self._sound_done.add((task["id"], task.get("deadline")))
            play_system_sound(self.root)

        self._close_popup()
        if self.flash_win is not None and self.flash_win.winfo_exists():
            self.flash_win.destroy()
        self._cancel_flash_stop()
        self._flash_widgets = []
        self.flashing = True
        self._flash_phase = 0

        if task is not None:
            st = task["status"]
            dl = deadline_from_task(task)
            if dl is not None:
                dst, overdue = deadline_status(dl, now_dt)
                title = f"{STATUS_LABEL[st]} · {dst}"
            else:
                title = f"提醒 · {STATUS_LABEL[st]}"
            full_text = str(task["text"]).replace("\r\n", "\n").replace("\r", "\n").strip() or "（无内容）"
            self.flash_task_id = task["id"]
            self._flash_base = task_color(task)
            self._flash_urgency = urgency_of(dl, now_dt)
            self._flash_spec = flash_spec(self._flash_base, self._flash_urgency)
        else:
            title = "提醒测试"
            full_text = "目前没有未完成的提醒事项"
            self.flash_task_id = None
            self._flash_urgency = 0.0
            self._flash_spec = {
                "a": (p["flash_a"], p["flash_fg_a"], p["flash_sub_a"]),
                "b": (p["flash_b"], p["flash_fg_b"], p["flash_sub_b"]),
            }

        bg, fg, sub_fg = self._current_flash_colors(0)

        fw = tk.Toplevel(self.root)
        self._apply_window_icon(fw)
        self.flash_win = fw
        fw.overrideredirect(True)
        fw.attributes("-topmost", True)
        sw, sh = fw.winfo_screenwidth(), fw.winfo_screenheight()
        fw_w = min(FLASH_W, max(S(260), sw - S(32)))
        fx = max(S(8), (sw - fw_w) // 2)
        fy = min(S(56), max(S(8), sh // 12))
        fw.configure(background=bg)
        self._flash_widgets.append((fw, "bg"))

        inner = tk.Frame(fw, background=bg)
        inner.pack(fill="both", expand=True, padx=S(16), pady=S(10))
        self._flash_widgets.append((inner, "bg"))

        top = tk.Frame(inner, background=bg)
        top.pack(fill="x")
        self._flash_widgets.append((top, "bg"))

        t1 = tk.Label(top, text=title, background=bg, foreground=fg, font=self.f_big, anchor="w")
        t1.pack(side="left")
        self._flash_widgets.append((t1, "title"))

        close = tk.Label(top, text="×", background=bg, foreground=sub_fg, font=self.f_big,
                          padx=S(4), pady=0)
        close.pack(side="right")
        self._flash_widgets.append((close, "close"))

        # 正文区：内容少时完整显示；最多占 3 行高度，更长时出现细滚动条，可用鼠标滚轮滑动查看全部
        max_txt_h = S(60)
        content_w = max(S(140), fw_w - S(32))
        cwrap = tk.Frame(inner, background=bg)
        cwrap.pack(fill="x", pady=(S(4), 0))
        cwrap.grid_columnconfigure(0, weight=1)
        self._flash_widgets.append((cwrap, "bg"))

        fcv = tk.Canvas(cwrap, background=bg, highlightthickness=0, bd=0, width=content_w,
                        height=max_txt_h)
        fcv.configure(yscrollincrement=1)
        fcv.grid(row=0, column=0, sticky="ew")
        self._flash_widgets.append((fcv, "bg"))

        finner = tk.Frame(fcv, background=bg)
        self._flash_widgets.append((finner, "bg"))
        t2 = tk.Label(finner, text=full_text, background=bg, foreground=sub_fg, font=self.f_tiny,
                       anchor="w", justify="left", wraplength=content_w)
        t2.pack(fill="x", anchor="w")
        fcv.create_window((0, 0), window=finner, anchor="nw", width=content_w)

        # 内容超出显示区时，标题栏出现“滚轮查看全文”提示（不占正文空间、不随闪烁相位变色错乱）
        overflow_flag = [False]
        flash_hint = tk.Label(top, text="滚轮查看全文", background=bg, foreground=sub_fg,
                               font=self.f_tiny, padx=0, pady=0)
        self._flash_widgets.append((flash_hint, "sub"))

        def update_flash_overflow():
            try:
                finner.update_idletasks()
                need_h = max(1, t2.winfo_reqheight())
            except tk.TclError:
                need_h = max_txt_h
            overflow = need_h > max_txt_h
            overflow_flag[0] = overflow
            vis_h = min(need_h, max_txt_h)
            try:
                fcv.configure(height=vis_h, scrollregion=(0, 0, content_w, need_h))
            except tk.TclError:
                pass
            try:
                if overflow and not flash_hint.winfo_ismapped():
                    flash_hint.pack(side="right", padx=(0, S(8)))
                elif not overflow and flash_hint.winfo_ismapped():
                    flash_hint.pack_forget()
            except tk.TclError:
                pass
            return overflow

        def flash_wheel(e):
            num = getattr(e, "num", None)
            delta = getattr(e, "delta", 0)
            try:
                if overflow_flag[0]:
                    if num == 4 or delta > 0:
                        fcv.yview_scroll(-S(24), "units")
                    elif num == 5 or delta < 0:
                        fcv.yview_scroll(S(24), "units")
            except tk.TclError:
                pass
            return "break"

        update_flash_overflow()

        for w in (fw, inner, top, t1, t2, cwrap, fcv, finner, flash_hint):
            w.bind("<Button-1>", self._on_flash_click)
            for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
                w.bind(seq, flash_wheel)

        def close_only(e):
            self._stop_flash("点 × 关闭")
            return "break"

        close.bind("<Button-1>", close_only)
        close.bind("<Enter>", lambda e: close.configure(foreground=self._current_flash_colors()[1]))
        close.bind("<Leave>", lambda e: close.configure(foreground=self._current_flash_colors()[2]))
        for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
            close.bind(seq, flash_wheel)

        fw.update_idletasks()
        fh = inner.winfo_reqheight() + S(20)
        fh = min(fh, max(S(72), sh - fy - S(24)))
        fw.geometry(f"{fw_w}x{fh}+{fx}+{fy}")

        self._flash_canvas = fcv
        self._flash_overflow = overflow_flag[0]

        self._paint_flash(self._flash_phase)
        fw.after(520, self._flash_tick)
        self._flash_stop_job = self.root.after(
            FLASH_AUTO_STOP_MS, lambda: self._stop_flash("满 60 秒无人处理，自动停止"))
        if source == "slot":
            self._last_flash_ts = time.time()
        runtime_log("弹出闪烁：时段=%s 第 %s 条 id=%s%s" % (
            sk if source == "slot" else "测试",
            task.get("seq") if task else "-",
            task.get("id") if task else "-",
            "（测试，不占轮次）" if source == "test" else ""))

    # ---------- 已完成提醒满 1 天：提示导出备份并可在应用内删除 ----------
    @staticmethod
    def _parse_dt_str(val):
        try:
            return datetime.datetime.strptime(str(val or "").strip()[:19], "%Y-%m-%d %H:%M:%S")
        except Exception:
            return None

    def _task_done_dt(self, task):
        if task.get("status") != "done":
            return None
        for k in ("done_at", "updated", "created"):
            dt = self._parse_dt_str(task.get(k))
            if dt is not None:
                return dt
        return None

    def _done_overdue_tasks(self, now_dt=None):
        """已完成且完成时间距现在满 1 天的提醒（按录入顺序）。"""
        now_dt = now_dt or datetime.datetime.now()
        out = []
        for t in sorted(self.tasks, key=lambda t: t.get("seq", 0)):
            if t.get("status") != "done":
                continue
            dt = self._task_done_dt(t)
            if dt is not None and (now_dt - dt).total_seconds() >= CLEANUP_AFTER_SEC:
                out.append(t)
        return out

    def _close_cleanup_if_open(self):
        if self.cleanup_win is not None:
            try:
                if self.cleanup_win.winfo_exists():
                    self.cleanup_win.destroy()
            except tk.TclError:
                pass
        self.cleanup_win = None

    def _snooze_cleanup(self):
        """“稍后再说”/关窗后 24 小时不再弹，到点再提示。"""
        self.cleanup_snooze_until = time.time() + CLEANUP_SNOOZE_SEC
        self._cleanup_next_check = 0.0
        self.save()

    def _delete_done_items(self, items):
        """在应用内删除指定的已完成提醒（不写外部文件，删前应由调用方先导出备份）。"""
        ids = {t.get("id") for t in items}
        if not ids:
            return 0
        if self.editing_id in ids:
            self.editing_id = None
            self.edit_txt = None
            self._edit_orig = None
            self._cancel_edit_job()
        if self.popup_task_id in ids:
            self._close_popup()
        if self.flash_task_id in ids:
            self._stop_flash()
        before = len(self.tasks)
        self.tasks = [t for t in self.tasks if t.get("id") not in ids]
        self._sound_done = {x for x in self._sound_done if x[0] not in ids}
        self.save()
        self._render_tasks()
        return before - len(self.tasks)

    def _check_cleanup(self, now_dt=None):
        """每次调度检查时顺带看一眼：有没有满 1 天的已完成提醒需要提示导出备份/删除。"""
        if os.environ.get("REMINDER_TEST"):
            return
        now_dt = now_dt or datetime.datetime.now()
        if self.cleanup_win is not None:
            try:
                if self.cleanup_win.winfo_exists():
                    return
            except tk.TclError:
                pass
            self.cleanup_win = None
        ts = now_dt.timestamp()
        if ts < self.cleanup_snooze_until:
            return
        if ts < self._cleanup_next_check:
            return
        self._cleanup_next_check = ts + CLEANUP_RECHECK_SEC
        overdue = self._done_overdue_tasks(now_dt)
        if overdue:
            self._open_cleanup_dialog(overdue)

    def _open_cleanup_dialog(self, items=None):
        if self.cleanup_win is not None:
            try:
                if self.cleanup_win.winfo_exists():
                    self.cleanup_win.lift()
                    self.cleanup_win.focus_force()
                    return
            except tk.TclError:
                pass
            self.cleanup_win = None
        if items is None:
            items = self._done_overdue_tasks()
        items = [t for t in items if self._find_task(t.get("id")) is not None]
        if not items:
            return
        if self.editing_id:
            self._harvest_edit(self.editing_id)
            self.save()
        p = self.pal
        n = len(items)
        rows = items[:5]
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        W = min(S(440), sw - S(16))
        H = min(S(152) + S(29) * len(rows) + (S(24) if n > len(rows) else 0), S(360), sh - S(80))
        if self.hidden:
            x = max(S(8), (sw - W) // 2)
            y = max(S(8), sh // 7)
        else:
            x = self.root.winfo_rootx() + (self.win_w - W) // 2
            y = self.root.winfo_rooty() + S(30)
            x = max(S(8), min(x, sw - W - S(8)))
            y = max(S(8), min(y, sh - H - S(48)))

        w = tk.Toplevel(self.root)
        self._apply_window_icon(w)
        self.cleanup_win = w
        w.title("已完成提醒已满 1 天")
        w.configure(background=p["bg"])
        w.resizable(False, False)
        w.geometry(f"{W}x{H}+{x}+{y}")
        try:
            w.attributes("-topmost", True)
        except tk.TclError:
            pass

        def drop_top():
            try:
                if w.winfo_exists():
                    w.attributes("-topmost", False)
                    w.lift()
                    w.focus_force()
            except tk.TclError:
                pass

        w.after(700, drop_top)

        outer = tk.Frame(w, background=p["bg"], highlightthickness=1, highlightbackground=p["border"])
        outer.pack(fill="both", expand=True)

        tk.Label(outer, text="已完成提醒已满 1 天", background=p["bg"], foreground=p["text"],
                 font=self.f_title, anchor="w").pack(fill="x", padx=S(16), pady=(S(12), S(4)))

        tk.Label(outer, text=f"以下 {n} 条已完成提醒已经超过 1 天。\n可点「导出已完成」自选范围、字段和保存位置，并可一并删除。",
                 background=p["bg"], foreground=p["sub"], font=self.f_tiny, anchor="w",
                 justify="left", wraplength=W - S(32)).pack(fill="x", padx=S(16), pady=(0, S(8)))

        box = tk.Frame(outer, background=p["panel"], highlightthickness=1, highlightbackground=p["border"])
        box.pack(fill="x", padx=S(16), pady=(0, S(6)))
        for i, t in enumerate(rows, 1):
            r = tk.Frame(box, background=p["panel"])
            r.pack(fill="x", padx=S(10), pady=(S(7) if i == 1 else S(2), 0))
            tk.Label(r, text=f"{i}.", background=p["panel"], foreground=p["sub"],
                     font=self.f_tiny).pack(side="left")
            tk.Label(r, text=self._preview_text(t.get("text", ""), limit=17), background=p["panel"],
                     foreground=p["text"], font=self.f_tiny).pack(side="left", padx=(S(4), 0))
            tk.Label(r, text="完成于 " + str(t.get("done_at") or "")[:16], background=p["panel"],
                     foreground=p["sub"], font=self.f_tiny).pack(side="right")
        if n > len(rows):
            tk.Label(box, text=f"…… 另有 {n - len(rows)} 条，导出/删除时一并处理", background=p["panel"],
                     foreground=p["sub"], font=self.f_tiny, anchor="w").pack(fill="x", padx=S(10), pady=(S(4), 0))
        tk.Frame(box, background=p["panel"], height=S(8)).pack(fill="x")

        btns = tk.Frame(outer, background=p["bg"])
        btns.pack(fill="x", padx=S(16), pady=(0, S(10)))

        b_later = tk.Label(btns, text="稍后再说", background=p["hover"], foreground=p["text"],
                           font=self.f_small, padx=S(10), pady=S(4))
        b_later.pack(side="left")

        b_del = tk.Label(btns, text="在应用内删除", background="#E5484D", foreground="#FFFFFF",
                         font=self.f_small, padx=S(10), pady=S(4))
        b_del.pack(side="right")

        b_exp = tk.Label(btns, text="导出已完成", background=p["text"], foreground=p["panel"],
                         font=self.f_small, padx=S(12), pady=S(4))
        b_exp.pack(side="right", padx=(0, S(8)))

        def on_later(e=None):
            self._snooze_cleanup()
            self._close_cleanup_if_open()
            self._toast("已稍后处理，24 小时后再提示整理已完成提醒", 4000)
            return "break"

        def on_delete(e=None):
            try:
                ans = messagebox.askyesno(
                    "删除已完成提醒",
                    f"将删除 {n} 条已完成提醒，删除后无法恢复。\n建议先点「导出已完成」。\n\n确定现在删除吗？",
                    parent=w)
            except Exception:
                ans = False
            if not ans:
                return "break"
            removed = self._delete_done_items(items)
            self._snooze_cleanup()
            self._close_cleanup_if_open()
            self._toast(f"已在应用内删除 {removed} 条已完成提醒", 5000)
            return "break"

        def on_export(e=None):
            # 转入统一的「导出已完成」窗口：默认选中满 1 天的已完成条目，
            # 可选导出范围 / 字段明细 / 导出后是否删除，并可自选保存文件夹
            self._close_cleanup_if_open()
            self._open_export(scope="overdue", from_cleanup=True)
            return "break"

        def on_close_window(e=None):
            self._snooze_cleanup()
            self._close_cleanup_if_open()
            return "break"

        for lbl, fn in ((b_later, on_later), (b_del, on_delete), (b_exp, on_export)):
            lbl.bind("<Button-1>", fn)
            lbl.bind("<Enter>", lambda e, x=lbl: x.configure(cursor="hand2"))
        w.protocol("WM_DELETE_WINDOW", on_close_window)
        w.bind("<Escape>", on_close_window)

    def _current_flash_colors(self, phase=None):
        if phase is None:
            phase = self._flash_phase
        spec = self._flash_spec
        if not spec:
            p = self.pal
            spec = {
                "a": (p["flash_a"], p["flash_fg_a"], p["flash_sub_a"]),
                "b": (p["flash_b"], p["flash_fg_b"], p["flash_sub_b"]),
            }
        return spec["a" if phase == 0 else "b"]

    def _paint_flash(self, phase):
        bg, fg, sub_fg = self._current_flash_colors(phase)
        for w, role in list(self._flash_widgets):
            try:
                if role == "bg":
                    w.configure(background=bg)
                elif role == "title":
                    w.configure(background=bg, foreground=fg)
                else:
                    w.configure(background=bg, foreground=sub_fg)
            except tk.TclError:
                pass

    def _refresh_flash_spec(self):
        """主题切换或时间流逝后，按当前截止紧急度重算闪烁颜色。"""
        if self.flash_win is None or not self.flash_win.winfo_exists():
            return
        if not self.flash_task_id:
            p = self.pal
            self._flash_spec = {
                "a": (p["flash_a"], p["flash_fg_a"], p["flash_sub_a"]),
                "b": (p["flash_b"], p["flash_fg_b"], p["flash_sub_b"]),
            }
            return
        task = self._find_task(self.flash_task_id)
        base = task_color(task) if task else getattr(self, "_flash_base", "#2563EB")
        dl = deadline_from_task(task) if task else None
        self._flash_urgency = urgency_of(dl)
        self._flash_spec = flash_spec(base, self._flash_urgency)

    def _flash_tick(self):
        if not self.flashing or self.flash_win is None or not self.flash_win.winfo_exists():
            return
        self._refresh_flash_spec()
        self._flash_phase ^= 1
        self._paint_flash(self._flash_phase)
        self.flash_win.after(520, self._flash_tick)

    def _cancel_flash_stop(self):
        if self._flash_stop_job is not None:
            try:
                self.root.after_cancel(self._flash_stop_job)
            except Exception:
                pass
            self._flash_stop_job = None

    def _stop_flash(self, reason=""):
        was_showing = bool(self.flashing or (self.flash_win is not None))
        tid = self.flash_task_id
        self.flashing = False
        self._cancel_flash_stop()
        release_flash_lock()
        if self.flash_win is not None:
            try:
                self.flash_win.destroy()
            except tk.TclError:
                pass
        self.flash_win = None
        self._flash_widgets = []
        self._flash_spec = None
        self.flash_task_id = None
        self._flash_canvas = None
        self._flash_overflow = False
        if was_showing:
            runtime_log("闪烁结束（%s）%s" % (reason or "关闭", ("id=%s" % tid) if tid else ""))

    def _on_flash_click(self, e=None):
        """点击闪烁条：只显示这一条提醒的内容；点“更多”才展开全部。"""
        tid = self.flash_task_id
        self._stop_flash("点击查看单条")
        if tid and self._find_task(tid) is not None:
            self._open_single(tid)
        else:
            self.show_main()

    # ---------- 单条提醒详情（点击闪烁条后） ----------
    def _close_popup(self):
        if self.popup_win is not None:
            try:
                self.popup_win.destroy()
            except tk.TclError:
                pass
        self.popup_win = None
        self.popup_task_id = None
        self._popup_canvas = None
        self._popup_overflow = False

    def _open_single(self, tid):
        task = self._find_task(tid)
        if task is None:
            return
        self._stop_flash()
        self._close_popup()
        p = self.pal
        now_dt = datetime.datetime.now()
        st = task["status"]
        dl = deadline_from_task(task)
        urgent = urgency_of(dl, now_dt) if dl is not None else 0.0
        accent = mix_color(task_color(task), "#FFFFFF", 0.25 * urgent)

        fw = tk.Toplevel(self.root)
        self._apply_window_icon(fw)
        self.popup_win = fw
        self.popup_task_id = tid
        fw.overrideredirect(True)
        fw.attributes("-topmost", True)
        fw.configure(background=p["border"])
        sw, sh = fw.winfo_screenwidth(), fw.winfo_screenheight()
        pop_w = min(FLASH_W, max(S(260), sw - S(32)))
        x = max(S(8), (sw - pop_w) // 2)

        card = tk.Frame(fw, background=p["panel"])
        card.pack(fill="both", expand=True, padx=1, pady=1)

        bar = tk.Frame(card, background=accent, width=S(5))
        bar.pack(side="left", fill="y")

        body_pad = S(12)
        body_w = max(S(200), pop_w - 2 - S(5) - body_pad * 2)
        body = tk.Frame(card, background=p["panel"])
        body.pack(side="left", fill="both", expand=True, padx=body_pad, pady=S(10))

        top = tk.Frame(body, background=p["panel"])
        top.pack(fill="x")

        badge = tk.Label(top, text=STATUS_LABEL[st], background=p[st + "_bg"], foreground=p[st],
                          font=self.f_small, padx=S(7), pady=S(1))
        badge.pack(side="left")

        close = tk.Label(top, text="×", background=p["panel"], foreground=p["sub"], font=self.f_body,
                          padx=S(6), pady=0)
        close.pack(side="right")

        dlabel = None
        if dl is not None:
            dlabel = tk.Label(top, text=deadline_brief(dl, now_dt), background=p["panel"],
                               foreground=p["sub"], font=self.f_tiny)
            dlabel.pack(side="right", padx=(0, S(6)))

        # ---- 正文：短内容完整显示；长内容限制在屏幕内并可鼠标滚轮滑动，底部按钮始终可见 ----
        max_txt_h = max(S(80), min(S(340), int(sh * 0.46), sh - S(200)))
        txt_row = tk.Frame(body, background=p["panel"])
        txt_row.pack(fill="x", pady=(S(10), S(12)))
        txt_canvas = tk.Canvas(txt_row, background=p["panel"], highlightthickness=0, bd=0,
                               width=body_w, height=max_txt_h)
        txt_canvas.configure(yscrollincrement=1)
        txt_canvas.pack(side="left", fill="x", expand=True)
        txt_inner = tk.Frame(txt_canvas, background=p["panel"])
        txt_lbl = tk.Label(txt_inner, text=task["text"], background=p["panel"], foreground=p["text"],
                            font=self.f_body, anchor="w", justify="left", wraplength=body_w)
        txt_lbl.pack(fill="x", anchor="w")
        txt_win = txt_canvas.create_window((0, 0), window=txt_inner, anchor="nw", width=body_w)

        # 先按“留出滚动条宽度”测量，判断是否真的需要上下滑动
        sb_w = S(14)
        wrap_with_bar = max(S(120), body_w - sb_w)
        txt_lbl.configure(wraplength=wrap_with_bar)
        fw.update_idletasks()
        need_h = max(1, txt_lbl.winfo_reqheight())
        overflow = need_h > max_txt_h
        txt_scroll = None
        if overflow:
            txt_canvas.configure(width=wrap_with_bar, height=max_txt_h)
            txt_canvas.itemconfigure(txt_win, width=wrap_with_bar)
            txt_lbl.configure(wraplength=wrap_with_bar)
            txt_scroll = ttk.Scrollbar(txt_row, orient="vertical", style="Rem.Vertical.TScrollbar",
                                       command=txt_canvas.yview)
            txt_scroll.pack(side="right", fill="y", padx=(S(3), 0))
            txt_canvas.configure(yscrollcommand=txt_scroll.set)
            win_w = wrap_with_bar
        else:
            txt_canvas.configure(width=body_w, height=max(1, need_h))
            txt_canvas.itemconfigure(txt_win, width=body_w)
            txt_lbl.configure(wraplength=body_w)
            win_w = body_w
        txt_inner.bind("<Configure>", lambda e, c=txt_canvas, w=txt_win, ww=win_w:
                       (c.itemconfigure(w, width=ww), c.configure(scrollregion=(0, 0, ww, e.height))))
        fw.update_idletasks()
        try:
            txt_canvas.configure(scrollregion=(0, 0, win_w, max(need_h, txt_lbl.winfo_reqheight())))
        except tk.TclError:
            pass

        btns = tk.Frame(body, background=p["panel"])
        btns.pack(fill="x")

        more = tk.Label(btns, text="更多", background=p["text"], foreground=p["panel"],
                         font=self.f_small, padx=S(16), pady=S(4))
        more.pack(side="right")

        ok = tk.Label(btns, text="知道了", background=p["hover"], foreground=p["text"],
                       font=self.f_small, padx=S(12), pady=S(4))
        ok.pack(side="right", padx=(0, S(8)))

        # 状态选择按钮：待办中 / 办理中 / 已完成（排在“知道了”前面）
        status_btns = {}

        def refresh_status_btns():
            cur = task["status"]
            for s, b in status_btns.items():
                if s == cur:
                    b.configure(background=p[s], foreground="#FFFFFF")
                else:
                    b.configure(background=p[s + "_bg"], foreground=p[s])

        def on_pick_status(s):
            def handler(e=None):
                if task["status"] != s:
                    self._set_status(tid, s)
                    badge.configure(text=STATUS_LABEL[s], background=p[s + "_bg"], foreground=p[s])
                    refresh_status_btns()
                return "break"
            return handler

        for s in reversed(STATUS_ORDER):
            b = tk.Label(btns, text=STATUS_LABEL[s], background=p[s + "_bg"], foreground=p[s],
                          font=self.f_small, padx=S(10), pady=S(4))
            b.pack(side="right", padx=(0, S(6)))
            b.bind("<Button-1>", on_pick_status(s))
            status_btns[s] = b
        refresh_status_btns()

        def pop_wheel(e):
            num = getattr(e, "num", None)
            delta = getattr(e, "delta", 0)
            if overflow:
                try:
                    if num == 4 or delta > 0:
                        txt_canvas.yview_scroll(-S(26), "units")
                    elif num == 5 or delta < 0:
                        txt_canvas.yview_scroll(S(26), "units")
                except tk.TclError:
                    pass
            return "break"

        wheel_targets = [fw, card, bar, body, top, badge, close, txt_row, txt_canvas,
                         txt_inner, txt_lbl, btns, more, ok] + list(status_btns.values())
        if dlabel is not None:
            wheel_targets.append(dlabel)
        if txt_scroll is not None:
            wheel_targets.append(txt_scroll)
        for w in wheel_targets:
            for seq in ("<Button-4>", "<Button-5>", "<MouseWheel>"):
                w.bind(seq, pop_wheel)

        def on_more(e=None):
            self._close_popup()
            self.show_main()
            return "break"

        def on_close(e=None):
            self._close_popup()
            return "break"

        more.bind("<Button-1>", on_more)
        ok.bind("<Button-1>", on_close)
        close.bind("<Button-1>", on_close)

        fw.update_idletasks()
        # 窗口高度要包含 body 上下的 pady(10*2) 与边框，否则底部按钮会被裁掉
        h = max(S(120), body.winfo_reqheight() + S(20) + 4)
        y = max(S(12), min(S(56), sh - h - S(24)))
        fw.geometry(f"{pop_w}x{h}+{x}+{y}")
        self._popup_canvas = txt_canvas
        self._popup_overflow = overflow

    # ---------- 单实例唤醒 ----------
    def _start_ipc(self):
        if IS_WIN:
            srv = None
            try:
                srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                srv.bind(("127.0.0.1", 0))
                srv.listen(5)
                port = srv.getsockname()[1]
                tmp = IPC_PORT_PATH + ".%d.tmp" % os.getpid()
                with open(tmp, "w", encoding="utf-8") as f:
                    f.write(str(port))
                os.replace(tmp, IPC_PORT_PATH)
            except OSError:
                if srv is not None:
                    try:
                        srv.close()
                    except OSError:
                        pass
                return
        else:
            try:
                if os.path.exists(SOCK_PATH):
                    os.unlink(SOCK_PATH)
                srv = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
                srv.bind(SOCK_PATH)
                srv.listen(5)
            except OSError:
                return

        def serve():
            while True:
                try:
                    c, _ = srv.accept()
                    data = c.recv(64).decode("utf-8", "ignore")
                    c.close()
                    if "show" in data:
                        self._wake_ev.set()
                except OSError:
                    break

        threading.Thread(target=serve, daemon=True).start()

    # ---------- 测试模式（仅 REMINDER_TEST=1） ----------
    def _run_test_mode(self):
        self.tasks = [
            {"id": "t1", "text": "核对各县市区政协预备会议材料报送清单，今天下班前交办公室汇总。", "status": "todo", "seq": 1, "input_date": now_date(), "created": now_str(), "updated": now_str(), "deadline": deadline_to_str(parse_deadline("今天下班前"))},
            {"id": "t2", "text": "给财务打个电话，问问上个月的差旅报销什么时候能到账，顺便确认一下发票抬头有没有写错。", "status": "todo", "seq": 2, "input_date": now_date(), "created": now_str(), "updated": now_str(), "deadline": None},
            {"id": "t3", "text": "把年初工作要点草稿再看一遍", "status": "doing", "seq": 3, "input_date": now_date(), "created": now_str(), "updated": now_str(), "deadline": None},
            {"id": "t4", "text": "订周五去沈阳的票", "status": "done", "seq": 4, "input_date": now_date(), "created": now_str(), "updated": now_str(), "deadline": None},
        ]
        self._render_tasks()
        self.root.after(4200, lambda: self._trigger_reminder("test"))
        self.root.after(9200, lambda: self._on_flash_click(None))


def _parse_tasklist_output(raw):
    """解析 tasklist /FO CSV /NH 的输出（bytes），返回 [(映像名, pid), ...]。"""
    out = []
    if isinstance(raw, bytes):
        try:
            text = raw.decode("gb18030", "ignore")
        except Exception:
            text = raw.decode("latin-1", "ignore")
    else:
        text = raw or ""
    for line in text.splitlines():
        line = line.strip()
        if not line.startswith('"'):
            continue
        try:
            parts = next(csv.reader([line]))
        except Exception:
            continue
        if len(parts) < 2:
            continue
        try:
            pid = int(parts[1].strip())
        except ValueError:
            continue
        out.append((parts[0], pid))
    return out


def _same_app_pids():
    """找本机正在运行的本程序其他进程（含旧版本残留），返回 [pid...]。"""
    me = os.getpid()
    out = []
    if IS_WIN:
        # Windows：用系统自带 tasklist 列出全部进程，按映像名识别本程序，
        # 不受 32/64 位限制（Win7 也自带），避免旧版本残留进程与新版本各弹各的提醒
        try:
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            res = subprocess.run(
                ["tasklist", "/FO", "CSV", "/NH"],
                stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                startupinfo=si, creationflags=0x08000000, timeout=8,
            )
            raw = res.stdout or b""
        except Exception:
            return out
        for name, pid in _parse_tasklist_output(raw):
            if pid == me:
                continue
            low = name.lower()
            base = os.path.splitext(low)[0]
            if "desktopreminder" in base or "desktop_reminder" in base or "桌面提醒" in name:
                out.append(pid)
        return out
    try:
        names = os.listdir("/proc")
    except OSError:
        return out
    try:
        self_real = os.path.realpath(__file__)
    except Exception:
        self_real = ""
    for name in names:
        if not name.isdigit():
            continue
        pid = int(name)
        if pid == me:
            continue
        try:
            with open("/proc/%s/cmdline" % name, "rb") as f:
                raw = f.read()
            args = [x.decode("utf-8", "ignore") for x in raw.split(b"\x00") if x]
            if not args:
                continue
            joined = " ".join(args)
            if not (self_real in joined or "桌面提醒工具.py" in joined or "desktop_reminder.py" in joined):
                continue
            try:
                exe = os.path.basename(os.path.realpath("/proc/%s/exe" % name))
            except OSError:
                exe = ""
            low = exe.lower()
            if not ("python" in low or "desktopreminder" in low or "desktop_reminder" in low
                    or "桌面提醒" in exe):
                continue
            out.append(pid)
        except OSError:
            continue
    return out


def _terminate_other_instances():
    """启动前清掉旧版本/残留的同程序进程：旧版本不认时段认领，留着会和新进程各自弹提醒造成连弹。"""
    pids = _same_app_pids()
    if not pids:
        return
    for pid in pids:
        try:
            os.kill(pid, signal.SIGTERM)
        except OSError:
            pass
    for _ in range(15):
        if not any(_pid_is_alive(p) for p in pids):
            break
        time.sleep(0.1)
    kill_sig = getattr(signal, "SIGKILL", signal.SIGTERM)
    for pid in pids:
        if _pid_is_alive(pid):
            try:
                os.kill(pid, kill_sig)
            except OSError:
                pass
    time.sleep(0.15)
    runtime_log("启动时清理旧实例：pid=%s" % ",".join(str(p) for p in pids))


def main():
    if not os.environ.get("REMINDER_TEST"):
        # 先清掉旧的/残留的同程序进程，保证全系统只有一个实例按新规则跑
        _terminate_other_instances()
        if wake_existing():
            print("已有实例在运行，已唤起它的窗口。")
            return
        if not acquire_instance_lock():
            # 另一个副本可能刚启动还没建好套接字，稍等重试唤起它，本进程不再多开一份
            for _ in range(12):
                if wake_existing():
                    break
                time.sleep(0.25)
            print("已有实例在运行，已唤起它的窗口。")
            return
        runtime_log("启动 v%s：本实例 pid=%d" % (APP_VERSION, os.getpid()))
    ReminderApp()


if __name__ == "__main__":
    main()
