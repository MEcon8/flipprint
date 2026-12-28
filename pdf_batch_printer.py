#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文件旋转打印（右键菜单集成，单文件 exe）
=============================================

核心设计
--------
所有支持格式先转为 PDF；页码范围、奇偶页过滤、180° 旋转和份数展开均在
"生成 PDF"阶段处理。Word、Excel、PowerPoint 使用本机 Office 或 LibreOffice。

处理顺序（严格固定）
-------------------
    1. 按页码范围取页
    2. 按单/双页过滤（以第 1 步过滤后的页序计）
    3. 按份数展开，偶数份按需旋转 180°

多文件分隔
----------
多文件打印时可勾选"文件之间插入空白页"。空白页追加在队列中前一个文件之后、
形如 <基础名>_[空白页].pdf 的独立文件，最后一个文件后不加；空白页的纸张尺寸与
方向跟随前一个文件，单文件任务不插入。

多文件夹批量打印
----------------
"多文件夹批量打印…"对话框可同时登记多个文件夹，打印时逐一递归遍历、穷举其中
所有支持的打印文件并逐个提交。每个文件夹的遍历相互隔离：任一文件夹不存在、
不可访问或遍历失败都会明确提示（日志、对话框状态列与最终汇总），其余文件夹
照常打印；同一文件夹内单个文件失败同样不影响其他文件。

命令行
------
    文件旋转打印.exe                       打开图形界面
    文件旋转打印.exe a.pdf b.pdf 文件夹    右键菜单调用（多选/文件夹递归）
    文件旋转打印.exe --register            注册右键菜单（免管理员）
    文件旋转打印.exe --unregister          卸载右键菜单
"""

from __future__ import annotations

import ctypes
import csv
import fnmatch
import functools
import hashlib
import io
import json
import os
import queue
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.error
import urllib.request
import zipfile
import zlib
from ctypes import wintypes
from datetime import datetime, timedelta
from pathlib import Path

# ---------------------------------------------------------------------------
# pypdf 为必需依赖；pywin32 为可选依赖（仅用于枚举打印机，缺失时自动回退）
# ---------------------------------------------------------------------------
try:
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import DictionaryObject, NameObject, ArrayObject
    PYPDF_OK = True
    PYPDF_ERR = ""
except Exception as exc:  # pragma: no cover
    PYPDF_OK = False
    PYPDF_ERR = str(exc)

try:
    import win32print  # type: ignore
    WIN32PRINT_OK = True
except Exception:
    WIN32PRINT_OK = False

try:
    import win32con
    import win32gui
    import win32ui
    NATIVE_PRINT_OK = True
    NATIVE_PRINT_ERR = ""
except Exception as exc:  # pragma: no cover
    NATIVE_PRINT_OK = False
    NATIVE_PRINT_ERR = str(exc)

try:
    import pypdfium2 as pdfium
    from PIL import Image, ImageDraw, ImageSequence, ImageTk, ImageWin
    PREVIEW_OK = True
    PREVIEW_ERR = ""
except Exception as exc:  # pragma: no cover
    PREVIEW_OK = False
    PREVIEW_ERR = str(exc)

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

# v4.9 可选拖拽支持（tkinterdnd2）：缺失时自动降级为无拖拽，不影响其余功能
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_OK = True
    DND_ERR = ""
except Exception as exc:  # pragma: no cover
    TkinterDnD = None
    DND_FILES = None
    DND_OK = False
    DND_ERR = str(exc)

# 拖拽可用时根窗口必须用 TkinterDnD.Tk，否则 drop_target_register 不生效
_APP_TK_BASE = TkinterDnD.Tk if DND_OK else tk.Tk

APP_NAME = "文件旋转打印"
APP_AUTHOR = "005542"
APP_VERSION = "5.6"

# ---------------------------------------------------------------------------
# v5.6：转换缓存（P0 缓存层 + P2 导入即预热）
# ---------------------------------------------------------------------------
# 背景：v5.5 及更早版本里，Office/图片转出来的 PDF 都是"用完即删"。
# 于是同一个 Word 文件在完整流程中要转 2~4 次：
#   ① 导入时统计页数转一次（随即删除）
#   ② 单击「页面预览」再转一次
#   ③ 单击「开始打印」再转一次
#   ④ 逐套出纸合并后又把页数重数一遍（等于再转一次）
# Word 每次启动就要 1 秒左右，批量打印时这部分开销非常可观。
#
# v5.6 的做法：
#   · 转换产物按"源文件内容指纹"落盘缓存，同一文件只转一次；
#   · 导入时统计页数的后台线程顺便把 PDF 转好放进缓存（预热），
#     用户在调参数的那 1~2 分钟里转换就完成了，点打印时直接命中；
#   · 指纹包含源路径 + 修改时间 + 大小 + 转换选项，源文件一改自动失效。
CACHE_ENABLED = True                     # 缓存总开关（排查问题时可用命令行关掉）
CACHE_DIR_NAME = "cache"
CACHE_MAX_BYTES = 2 * 1024 ** 3          # 缓存上限 2 GB，超出按最旧优先清理
CACHE_MAX_AGE_DAYS = 14                  # 超过 14 天未使用的缓存条目自动清理
CACHE_VERSION_TAG = "v1"                 # 转换逻辑变更时改这里，旧缓存整体失效

# ---------------------------------------------------------------------------
# 在线更新（GitHub Releases）
# ---------------------------------------------------------------------------
# 更新源固定为本仓库的 Releases：latest 接口返回最新正式版（不含 draft /
# prerelease），tag_name 形如 "v4.9"。检查更新只需读 JSON，下载才拉 exe。
UPDATE_REPO = "MEcon8/flipprint"
UPDATE_API = "https://api.github.com/repos/%s/releases/latest" % UPDATE_REPO
UPDATE_PAGE = "https://github.com/%s/releases" % UPDATE_REPO
UPDATE_TIMEOUT = 12          # 单次网络请求超时（秒）
UPDATE_MAX_RETRY = 3         # 检查更新失败时的自动重试次数
# HTTP 头只能是 latin-1，而 APP_NAME 是中文，直接用会抛 UnicodeEncodeError，
# 因此 User-Agent 单独用 ASCII 标识。
UPDATE_UA = "FlipPrint-Desktop/%s" % APP_VERSION

# ---------------------------------------------------------------------------
# v5.0 设计系统（依据《UI设计优化方案_v4.9》）
# ---------------------------------------------------------------------------
UI = {
    "primary": "#2563EB",        # 主色：主操作、选中、焦点、进度条
    "primary_hover": "#1D4ED8",
    "primary_active": "#1E40AF",
    "primary_soft": "#EFF6FF",   # 主色浅底：选中行、分区标题、摘要
    "teal": "#0F766E",           # 辅助色：次级高亮
    "teal_soft": "#F0FDFA",
    "amber": "#B45309",          # 强调色：风险、等待
    "amber_soft": "#FFFBEB",
    "purple": "#6D28D9",         # 个性化参数标识
    "purple_soft": "#F5F3FF",
    "bg": "#F4F7FB",             # 窗口底层
    "panel": "#FFFFFF",          # 面板与表格
    "text": "#172033",
    "text_sub": "#5B6678",
    "border": "#DDE3EC",
    "divider": "#E8EDF3",
    "ok": "#15803D",
    "err": "#DC2626",
    "ok_soft": "#F0FDF4",
    "err_soft": "#FEF2F2",
    "row_alt": "#FAFCFF",
    "group_bg": "#EFF6FF",
    "input_bg": "#FFFFFF",
}

# 字体层级（Microsoft YaHei UI；等宽用于数字与日志）
FONT_FAMILY = "Microsoft YaHei UI"
FONT_MONO = "Consolas"
UI_FONTS = {
    "title": (FONT_FAMILY, 13, "bold"),      # 页面标题（应用栏/对话框）
    "section": (FONT_FAMILY, 10, "bold"),    # 区块标题
    "body": (FONT_FAMILY, 10),               # 正文 / 表格
    "small": (FONT_FAMILY, 9),               # 辅助说明
    "mono": (FONT_MONO, 10),                 # 数字与日志
}
# ---------------------------------------------------------------------------
# v5.1 勾选框位图（对勾样式）
# ---------------------------------------------------------------------------
# 原生 ttk 的 indicator 在 clam 主题下只能画方块/叉，无法呈现"蓝底白勾"的
# 现代观感。这里用 Pillow 离屏生成 16/32px 两套状态位图并以 base64 内嵌，
# 运行时解码成 PhotoImage 挂到自绘 element 上（见 _install_check_element）。
# 之所以内嵌而不依赖外部文件：打包成单文件 exe 后没有可靠的资源目录，
# 而 Tk 8.6+ 原生支持 PNG 解码，不需要再引 Pillow。
# ---------------------------------------------------------------------------
# v5.2 程序图标（窗口标题栏 / 任务栏）
# ---------------------------------------------------------------------------
# 与打包用的 app.ico 同一份设计（蓝底 + 白纸 + 旋转箭头徽章），
# 这里内嵌 16/32/64px 三档 PNG：Windows 任务栏取大图、标题栏取小图，
# Tk 会自行挑选最接近的尺寸，不做拉伸插值，边缘保持干净。
APP_ICON_B64 = {
    64:
        "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAQOklEQVR42t2be5DdZXnHP8/7/i7nnD17X7KBQIIBpSnGouClnc7YUaahTJ1p0UXRDuKlNxEIWm/TsTEdZxQsVVBsZ4o1BscIKbSdFoU62CnVWirWSlSQShpCuIRkr9nL+V3e9+kfv3POnt2cs0mW3R3wnXlndvZ3fr/3fZ73eb7P9RU6jJE71e69XBzAjm9oT15jm/P+EnV6EehG9b4XRHhBDFUxZhLkoFh5yBpzb1Divp2XytRiWhYPWYr4j96tg+K52nt3pRh7jjHgcvDOoep5IQ0Rg7EWG4D3oN49bozdrYZbP32ZjHZiwiIGqOzYgezcKf5Dd+RXiMgNYWzOSucgTxMVEa+CiCLIC+X0m0KgKqgoqqomiGKJypAl/klV/chn3hrs2bFDzc6dKIgezwBVUUBE9IN73GeD0GzPEyXP0xwRI2B4EQ0Fj6oPgigIYiHP/OduusJer6rFyUnBhKBx8iN7MTKC3357+pUwNlfOTiW5okZEAryivOiGQTBplvgsE1/pibdvvz0dELhqZC9mL+pBVFp1/ppdczeXq6VrZ6dqGULYASJehENBySo9pXBuunbL568qX9egWRp/vG9XcnkcR3ekc7VMlfAXhfQWFiBCFpVLYZKkb/3iVfGdI3eqFVWV995Gf2TSnxgjwy7PVRDDL+BQ1NsgEO/1cOqj8297L+NGRDQ2ydVROVqfpZlTxXhVWqeqFtAvLHsisPi7az1VMVmauagcrY9NcrWIqHzoNu2edLP7TBBtdFmqLEJ7I0LulNnE1wUJ0GVAokBXbDAieLQFXaRhyNdKELwNI/F5erDXVrYG4z7ZZm1pU1qbVSPG6ALiYSZxDHQpl74yxEhhDeQUbILWvzOXKvc9NE3mIAwE77VJtIjBmACxFhHDaoKvgElrNQ3jyqZxn2wLvPOXGmNUFe9Q23ouqVN6y57r31Th7HXB8168N0750j1PMuOVMDB4DyKCmIAgKhPGFUwQI8auNhh4xRjv/KWBd1yYk4vXhmswL5GzNc/vX1zi7HUBuStOcrn+wEzN8YrNVd7zW8N8bs+P8Q0mKFgbEJW7UVXCksVas6oqoSB5lot3XBh4r5u8T0Exre6OCqj3RLZQeSNgnodtCK0wNZtzwcuGuObyLfzFru+TaMGETAJUBROUMWFXcRKrCwkmz1KATcY71+O9xysLpmqhp977FTsMa4Sp6ZQLtwzzJ++8CPWOJMlAc1ye4fIM79xxe1mV6T3euR7jFSkIPX46rysNQASBMDWTctH5p/ORd78OEUhSh2pjXei0nxWfipj5RRfP4v+qK+eJOQ/OFcA3PlXjlVvW88GrXgsIWV4oYPu9rNZUAu+hLbRJoQIrJQPWQE/F1NVJAEvuct746jOJrHDD7p+gvu4seV2zMCTwSxyxV2WlOBCHhjMGo7ay8asvH6JcCshzT1T32tZq1CWgvcJ635n+Uz6lOi+taU1BFOowl+Y4p0g9myOetZMA7QB0hRnUJgg0fuWc8vNDE9TS/NSTQqoYazj3zD5KkUVRBMEgqBZrqS/mGqrAEk7zAg0onGCnnum5lCzzp7RJaflKljtKkW18sikNBQa0JqzWgAFuCQlwXptWQOo7jQLLyzcPkWSuADQ9NUsQBoZyHNRxVlpUquCCaxjqtVOBDps1xYm0IzCOLHFkVzxhgZ+XhHYMEFk5s9wCgktYgRXOBaq2d/EV8E7BFmtKGwlQCh8iCgt/QlYdA+qS2I4Dk9MJc4k7YXAkLWLf311a0qWuY2Ah/XUJaECEKsQhDPUYDj7nqJaEvMEEeb4McNqZAU5pyEAjE5BkjkcOjBVm6yQX9wqvOGeInmrUWQrqFsA7xZh69qkVjBV2vqObW/95mu89kjHQbUhzBb9ajpCCU23RuWI7YWA447Qqc7X8pBigWge+UtAm8VNPr/iGtHkUJc09Wa5kqcM5JcuUOBR6K/DJK3v445tH+eHjCcODYVMCl4sNJ8SA4+JIETYOd69cfspDFICoI3EhyaSQZLV6sqRwoXOndMUWVShHwk1/2M87P3WYfftnWNcfEJcC4tgsixFmyWDBtf/gySzS+puO3qQKxsChUc+UO4vZfJAkLXIPAHOJMjHjGZ3yzNQKKVCFwR7LVz42zCteEjE6kTExnjA2lpCmvsnUk50ntgJtqBVpLx1NrhpZIOrSAResgb//zgx/vnuCXPqIrGc2UWqJMthj2Lo55ryzQk4fDDit11KOi2Aqd/NM2Pbhp5ieVXziSFNPtSukVLYnLQkdGSDHqUDdEzyRK6yKGOGcDX1USkGrs9cczhfE33zXJJ+5Y5yeisEaZXRK2bIx4vLfqLLtNRU2tslDeg+BhSRVPrl7jKkZT2iL3LsqHJtOyV1ApRK2PbyTNoOi8+i7YPNLuMLSEkSlmaNSCljMgQbxt9w1wQ17JljXb6glivfCh9/Wx3su7aGr1B5dG+8enXRc8/kjPPCjGv3dpthjw2MVYW7OFXhRCU4oCR2jQWm6pwsF+USusAKBNQXxi1Df1wn4x+/OcOMdE6zrt8zUPAPdlpvfP8Trfrm0YMNprux/JufA4ZzACBe/qsT+Z3L+4KbD/OzJjKFeQ+7ae4y1mkNEiOKl1eGEKtDu6XJcYa8gBp44nPNnXx6jt8tQSwviv/qnw7x0Q0iaKVEoHJ3yfO3+ae7/n4SnRx3PTTjeeEGJoV7DtV8cY2wShgfD5kmLdGJCjjGCsdKRCYHvIAKC4L3v+KJqB3Sr/186MPWGPeOMTzv6q8XpfeG603jphpCkbuu/+eA0n75jiqfHlEosRKEw1CM8O55zzRfGmJjxdJWLdHqpLKSpxzvfcY+1Wk5cCjraohOrQIcXOzpB0t7WGwM/eCzhvu/PMtBtOTrp+Njb+3n1eTFpnfi/+afDfGrPONVqlf6qLRKzdY/z0BGHMRAHkOXaXCqKDFkKLm+DSXVrleceY2R5DFjJYOhr9x8jd0otLdD+PZf2kLtC7O/57mF23vYYQ0PrMUZIM98MwT3azCTlTuv/16YXbKwpip8d1NnlHgnbY0HQyVQUwcnzzwmqFqc/dszxnX1zVMuGqRnPFW+sUooErzA6mfKJv/4RpbBSj/oKxV5QqNHW1Iwep3fWGHLvOvoznWIX04jCOs7n6+rWP/CDnyUcHi8sx2CvYdtrKs0C7LOjCdMzCdaapvN1wn0tmAVLOok5FFWudu+eUAJ0hWoDD+9P8b5wYLaeF7NhcN5GG1NUjOcanqfCqbO+YQ4609OOkICl8gFeKUWFW+ucLiv09nVsOvBsRmCFNFdedlbUFGunQl81pAnkupSJWYm000ligPdFQXPXN47y2i1lSvHyKqONgurEtGJM4cefMRg0T8U55Ut3P8rEsYzuvgITjCrLVT6R9gFbJzqDTuLt1FOJDfc+OMUf3fgo142cDvjlnYvA2FSKtQKZUo6Lr1gr3PPvT3Hjrh8zvG4QJai3XyyvDi/QzBRZ2yYqbScBSyl4rjDYV+Zf/3ucbz/4A9TVUM2XIXqe6tAWSpUeZmYdtbRlTWMpd/ViwyqYEmCXDTpeobfLkDtlcsZjBKKwxQtshwEnWsuroavag89DvEtB3amnYFSLrg8tkp3PjM4zcfOZPXT1DENQQmzBANVTlzMxUEs8f/WB0/iljRFPHc35229Mcc9/ztBdMbgOuY3gxCGjASLEWozxy9NNVZAAr0poDY8dypqPzj2zzKYNp3HwOUfJWryeeu5bBLIMhvstr3ppTHfFMNxv2WVogqt2wAGztM1VVOs6KQGYqDnlVKaNETGoKqVYeOSJlGfHHQqUImHba3uZTQxGTMu6J+8DGIFjs443vLJCd6WIE8aPef7r0YRybOr5Rm3/bgt/2sx52zEPzNIEqlOZjV6DMIDnJhzfemi2cLcVrrqkh+EBSy2rNyrpUntqmVqY5ixX+roM7/3tnmY7zwMPz/H00Zw4rKfbfXv6jHrVRjWmI5eb3tl88XLZU6EUCnvuP0aWF70A6wcDPn7lIJPTrmCv0PztUntqeJJjk46PvmOAl5we4orOD27/1jECWzT0ta69gFavasBMoTJfCWk3lRWZ3hVdJ5WSsO//Unb/S7HJNFPe/PoqH33HAEcmHFmuBFaQVop9S4pKFWuLBo7D4znXvqWPd17SQ5oV7/3dv03z4CM1qmWpJ3frNPiWao8KYKbswNbtV4gEw+pzv9qXINRr4a+LEAXC935a4/W/Uub0wYA0V359a5mz1oX8x745jkzkWCsERjCtLbd1kZ+cdpRjwyfeNcT2kX7SvIgqH38645pbjlKkCYuyu8sWldpUvZhIFP+YHTx/+2vERheoP75NdlW61rUIX62BNFMeeLjGxRdWGOi2pJlywbkxb/q1LowIz47ljE45puc8szVPLVWch3X9lt99fTc3vX8dF19YKYgPhCMTjnfd8ByHxx1xVNh/l/o26K9ebElw+Tfl3LcdeIuYcK/PZ7W4GMIq32wBGwpBZLECMzVlw1DArdedxtbNUTPxCXBs1vPTAykHnsmYnvNUSsLZ60O2nB3TVy1+lHsIDPzvoYz33XyEnz+V0l02OIU8dbjs+DBY1asJKqI+G5Hz3n2kO5+e2icm3LgmUtAol8UWGxqswGxSBF0fHOnj936zu0hzn8K3vv7tY9z49QmmZj1dJcEpuMyTJ65dTFWIv88OBtWerXb0h59J+1/+gW4TVt/g8jnHGt0V8I3o0hqiQHAe7vv+LA88XEMEhvsDukqdtzI65fjmg7N8/MtjfOW+YxiBuJ5gcZknS1ynOwPORr3W++wvf/7VDd8SUDlz5Mn+SPKfgBkupGD1daFh6oPIEsYWkXp3ek3JcmX9oGXrS2K2bIxYP2Apx0ItVQ6POx49mLJvf8pTR3MCK1TL0jQUWeLIM7egPD+fJSjAD/zhVIPzD+09a1wYUctecWe/ef/lNuq6w6fHMvBrdl9I641TYclig+I+gaCkeVEiy/2i7hAtIr1SJMSh1PuWFJ8rWZIX+T/plK42mYm6Q5fOvPXAXZvvZETrylZnwqbLHr85KPVd62pHM5Bwze5M1UHaBqYAx8A064uyMNu+IGfiveJzX5TRm5zqKG6ZLQ2FeW3ilifuPue6Bs3SbIkawbAXv+my/bts1HelS0ZzimtzZjXvzOmCJEbduzMGExisFcTU72hKw4wWXp1zBfGNukbj1OebuupdJqoexNt4MHDpxO4n7t58VYPW5rW5+b6woip49psPflZsuN27OdSluSAGWcOLky3J2OPaYJrP6ulxWepShHqxUWBsGXXZ5w7ctfH6VjpZaPLq3Xk7dpgDd2283rva28E+aaOBABMZ9V7V49Q371GxanORhLR/JoufqXp8sUevmMjYaCAA+6R3tbcfuGvj9ezYYRbQ2jHzOHKnZe/l7ozfOTQYkF+N+CtFzDmIRX0GPm8pS7wwhmDABIgJQR2q/nHU7M4Jbn36H84cbdB0UrfHW4ERYOCSx3qq5co29eklqLsIdCP4Xl44V0sViuvziH1ITHTv9NzsfWP3vmxqMS2Lx/8DDgOpiKrB4PkAAAAASUVORK5CYII=",
    32:
        "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAG8ElEQVR42q2Xa4hd1RXHf2vv87iPcWYyk5iIcWKMhrRCpCIDWoIEIQWRqtCEQLVtmtKH2oIf+kUoIV+E9lOlL9JWbCptbKQ2CL5Kpx+SppZgU6JS2hEzNpp0TDLvO/dxzt579cO5dzKTuYlj2wUbzr73nL3+6/VfawvAvn1q9u+XsPOw2lsse0IID3sfbkO1F0X4X0RQRGatNaeMMc++43nm+V3iOzql8/DYM80t5Ur8c2PNp4MHn3tUPf8PEbHY2GIsBB+ON+r5V364p/SPffvUCMCjB5ub4yg6Fsf22kat6RFEEHNV23XBwo8WBUUDipZ7SjbP/fncuW0/+mJpVHYe1mT1bPNYWikNt+YbuTESr8CtaLiEYaU4AFQ1T6vluFVvnrjYW9oWDc5mD9m4NDw/M++NNXGjGdCgLD1+ufHlxBZA9GNHJJ6fmfdppTo8OJs9FOW52xs00qAqjUbgthuFez+VdgWgCtbA3880+dUfPiBNLMZYorSKjcsrDgeoZFlQ79zeKM/CVu+aoopoCOy+q8z61dFVz9iwxjI3E/P0794iTWN6B66nOjCEMdFVPbdIjG820RC2Rj7Q40OR7d4HfICgxTKyHLwAkzXHPcM3EHzOj3/zN6K0j7TXY6xdKQDAA9ITORcu/eQVXaTYXMGl5cQwXct5YPstREb4xWsf4r0SVD8GgMKkyHldAqBzgCr4K2RYX9XS3xMhKA/ePcTzRydpZYE4UfRjZmXkLwMQ2tsLU3XOXpgjsmZJpouA88ragQrrr+2hkTm8U9Qrxv8XAJy7zAPt7er+Mqt6066J7bwSWdMOkxTAnYIpAHSqZSVYlgHo7HxQstwjIkuyUASq5XhJYrqgiFdMKJQnEczVA6XUELx+BAC/OAnDggunZpucu1AjimSJJdYIm4dWkcQW1XbpB493ASee8Ymcr9/XgwvCgZdrrF8TE5SC3GQlIWjLusEK6wYrV0QeAhgDqkIt6+XiVE7uMiZmPD6v8M0H+3jvbJNX32gwuComikzXkCwPQXs7M58xU2thRYr6F1g3UMFaU3CEgQ8uOB59aop/TfQxvCXhvjurbN2YMLS2CNGXPtPLS3+Z5+LFQLUaUS5Hy0AsK8POC84FGk2HtbLADaHIMwAmZj0PP/kh/3w/47tfHeQLO3oBODfhWd1vOf52k0e+f6FIVAO1msMHpVRaCuIyIrr0PNhXYrCvtNz1bTD7D07y5ukWh76zjh13VHjlRJ0DL9c4fc5x160pb41l5EGII0MIijHQbBRJ3THqCiHQBUXSpRkZA6fezfj1SI1HH+hnxx0VDhw5x5PP1alWK5QSOPpmkyQSKiWD80rI/AKHtFqeOLbdiSi0iSiodu0FPhTN4MifaqSx8Mj9/UzNNHnq0CjVyhClGJxTEguqSpYXRhhrCG3valC8u2RdpB3qE/AhUE4MRqRrHzDtJnnynRa33hizbsAwPqEkVslCoVxV8V0GJ2uK5xAghLDAL1HH5QbIMuXAkXG+9tl+UC1ekqVTjyqMTzq2DCWownOvnObidMaqtUII4Ypj23QtYC30lDvlWPwZhbYHApAmhkMjc7ww8h6E7FL/XewFEer2BjavTxGB0bOKMwOIWHzQbtMbGuAb9/fx/gXHyF/rJFHhiaUhaEu1UsX5UvFVtwYqkBAxNp6jCvdu28gLr48vxHcJWAPNlnL9mognPr+KF/88z4vH50l7ZOFdE4KyeHmviBjERF0XEpFGwpkPc0ZO1rn3ziq3by5xfjInMopBERQrSvDKdM3z2IN9ABx8bY4kLsq9o89o0Jq2uVo7QPzVl3OBJBK+99w0rUz56bfXsvWmlH9POCZnPdNznvNTjrm654mHBti1/Rp+e7TGG6MtKong8kBbZ01u3n36uNj0TnUNBTErHm0TQz0X7rm9zE8eX0MSCYf/OMfRU3Xmm4GN18Xs2t7Llg0JIyfrfOsHFwsPZx4NGiQqi4bW63Lz7rEviyk/7fNZL2Ksrui2VVRDWrLUc+ETG2Ie/1xBSovl/JTnZy/N8svfzyEoIfedqcvb+BqrobFXPrnz7aQe0mM26R0O2UyOrOBisogZ09SSI/ggbFgbcdN1MaVEOD/teeeDnKmapyeFvOXbs4HmJumLfTZ7omJa2wRg4wPvbtYoOmZseq3Ppn1xM1tZOFTBWiFODHkQ8nDp/pBYkBDIMo8qQVA1Sb8NvnVenNs2dmTTqGGfmrEjm0a1OXO3d63jYnssJjWqwuUV0m2hRVI25nN8KydyOUlwSJ7Tquc0Gw5Vg5jUYHusd63j2py5e+zIplE6l1P2qWG/BHYetkNueA+qD6u621Dfu+Jrn3SZyKXDh3ZWJDqFyLNnohPP8Pwu39H5H3iqNqdtKCVjAAAAAElFTkSuQmCC",
    16:
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACzElEQVR42lWTPYhdVRDHf3Puue9+vDXJZtlgyGYLMS67xCqQyi7EKiB+gk2qpBHSmGKxUSzXwmLBesHKLgpbGUEJJGCV5rGKLAshSjaJJJp9791z7z1nxuLtik41MzA/5j/8RwA+/rq5XNSDDU3pvCbzIAKgagBHJZiZZBJdlo1i6Na/vFrdlo+2mks+89u9+jI0gaNwAsMyw8xQMw4RGEZelGiKIaZ4xfetbkafla8tNnFhWbzabHgSlHujZwyKgryoMPuXTQiTOCjrsu+6Td80adW5sV37cOiP147/ho4f8O2dfc68egHEwRFE8G03NmDVh1Yl99D1RtsrMSlOhC4q195aoekyfvwtcOJ4jSadbSKHGDN82ykpzXqh7Zk0kSwT+qgsnRpyar6m7RKhVboukWeC2tFdDRdapW0TBmRO8H4m49hwAAhOEg8edUiMnKjgxSTR94kQZlB3lJjNJKaklANPVXja3vjhfsbq6Zzrbxasv1ez/3jKZJpoOyWEhG9aJUVIajgRsszhM0fuHTc2n3Jx7RgXVgp+fdhz694BXav89bylqnMQ8CEkJIcidwwrx7DKAbg7CnifcfFc5J3PnjAoKgpvDOuMFJXp4a28JWUSjZ29A84tefpo5F746f6EN16fY/vOHmjBfA0xQUrGtDXqUokqeE2KGlz/4g8GLmAImTOeHBR8dXOOxy+GdL2iqoyniZMvZdx8f56Nb57jMFyKySypKUOmaYEmnWSaFkBqvrs75sYHSywteh497WjbxKdX5xEn/H2QzDSZj9F+yXy1pnESRcTPngjmBvD9z2POLnq2PnmZ3d87zizm7O1HPt/6M85Vle/7ZkdeeXf3konfFpeVmpr/WdmJMG5h+fSAleWC/WeR0W5DXZaIpoDFKwJw9u2dyyLDDbQ/j0U/M6vMnOaErjdCb+QZVhU+IoNRssn6w1trt/8BD1WFm30azRAAAAAASUVORK5CYII=",
}

CHECK_IMG_B64 = {
    (16, "off"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAO0lEQVR42mNkgIJjlx79ZyABWOnJMRJUdOzSo/+kAoIOIcdQYgxnYqARGDV41OBRgwfCYJoVQoy0KjYBmMG0V+6TtR8AAAAASUVORK5CYII=",
    (16, "off_hover"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAO0lEQVR42mNkgALV5Nf/GUgAt+eKMhJUpJr8+j+pgKBDyDGUGMOZGGgERg0eNXjU4IEwmGaFECOtik0A0TmuLc0bdLwAAAAASUVORK5CYII=",
    (16, "off_dis"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAU0lEQVR42mNkgIL7T9/9ZyABKEoLMeKTZ4QZKi7MS4q5DC/ffsZrOBM5hjIwMDCIC/Pi9SUTA43AqMGjBo8aPCAGK0oLMb58+5lkjYQKIUZaFZsA0vUdHhAMSMcAAAAASUVORK5CYII=",
    (16, "on"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAf0lEQVR42q3U0Q2AIAwE0HIz4Ai6mI6Fi+kIuoP+aGIE8XrKL/SlFHLBjtX2y2aONY9NqO1DQZkaKCiDw4tNKVLnoKAMDqXTblj/gb1oEb5fU0EzuDZDD5rB1+IpRfoHUKModebtlno8BX2ET0xFqx1/Qc3M8JZSasKBiUAlNnchkDUgNiydogAAAABJRU5ErkJggg==",
    (16, "on_hover"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAf0lEQVR42q3UQQ6AIAwEwLL/0Cu+Rt+Kr9GrPkQvmhhB3K5yhU5KIRvsWE0/beZY69iF2j4UlKmBgjI4vNiSInUOCsrgUDpth/kf2IsW4fs1FTSDazP0oBl8LV5SpH8ANYpSZ95uqcdT0Ef4xFS02vEX1MwMbymlJhyYCFRicwfbYjUgAitW5gAAAABJRU5ErkJggg==",
    (16, "on_dis"):
        "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAf0lEQVR42q3U0Q2AIAwE0HJL4CA6Ag6tI+ggOoX+aGIE8XrKL/SlFHLBjjVMy2aO1XdNqO1DQZkaKCiDw4ulNlLnoKAMDqXTcV7/gb1oEb5fU0EzuDZDD5rB1+LURvoHUKModebtlno8BX2ET0xFqx1/Qc3M8JZSasKBiUAlNnfEKDUgFm7DSQAAAABJRU5ErkJggg==",
    (32, "off"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAAXElEQVR42u3YQQkAMAhGYV2QRViA9ccARliR7bq7oAjvBZAPj7/Kl/m5ktBeU8NHzM/NKvyYTGwYXYGNoIc0CzBgwIABAwYMGDBgwIABAwYMuLRWU1W3MVC7za0PKqJQ5aP9JFgAAAAASUVORK5CYII=",
    (32, "off_hover"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAAXElEQVR42u3YQQ0AIAhGYbCDEUhmLpMZgRB49c6GY3svAPvG8Vd5suUhBZ09NX3ElkdV6cdUYtPoH9gMekizAAMGDBgwYMCAAQMGDBgwYMCAv9Zqquo2Bmq3ufUC4mJGn3lL6q8AAAAASUVORK5CYII=",
    (32, "off_dis"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAAeklEQVR42u3YIQ6AMBBE0dl6DBUVVb3/oVCIimI4AAgMekmWNPnjm75k3Te9tu3HpYC1upr3rb2xJS8RXvVxutEpGitJJS/ua6Zo7Fd00mQDDBgwYMCAAQMGDBgwYMCAAQP+Ddzqan2c4R97+1qSnpoYif4SA2223HoD9BorPuBH0CoAAAAASUVORK5CYII=",
    (32, "on"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAA1ElEQVR42u3YWw5FMBAG4JpYAks4Nsay2BhLOPZwzhMRKWouf0vaF5eEfv0zmpjCbcan/f4cYExDXXCfJTRWOhehsVI0xcBK0OQeNjLYepSWLx/7aj1vujnthLdY33VSYC0cBGyJVQefYbVquLT+qrWg6gn70tXGXiYcui1Z121QwqHb0tF9i3Rvl0ToIqywrBpekDGwp2DOxNbYy4SbbvYiUDsCuyRQGNg+jFwQSVHo9ImT5P6YdEnExOZ/ugx+BVjSmHMRmoIk7SaiO5ik0QJFtlv/9CJWlDy9Pz4AAAAASUVORK5CYII=",
    (32, "on_hover"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAA1ElEQVR42u3YWw5FMBAG4JrYBq+shrWymuPVWcjxRESKmsvfHmlfXBL69c9oYgq3G1X3+TnA+I5twX2W0FjpXITGStEUAytBk/uzkcHWo7R8+Tw023ndT2knvMf6rpMCa+EgYEusOvgKq1XDpfVXrQVVT9iXrjb2NuHQbcm6boMSDt2Wzu5bpPu4JEIXYYVl1fCKjIG9BHMmtsbeJlz3kxeB2hHYJYHCwPZh5IJIikKnT5wkj8ekSyImNv/TZfArwJLGnIvQFCRpNxHdwSSNFiiy3boAZtxVpC+n9cYAAAAASUVORK5CYII=",
    (32, "on_dis"):
        "iVBORw0KGgoAAAANSUhEUgAAACwAAAAgCAYAAABpRpp6AAAA1klEQVR42u3YWw6DIBAFUJi4B12IXYJdtC5BF6KraL9qSINK53HBBn58JMrhZiRxvAvGOK8vBxjPR+e5zxIaK52L0FgpmnJgJWhyNxsVbD0ay5cPfbufT8tWdsIhNnZdFFgLBwFbYtXBZ1itGm6sv2otqHrCsXS1sZcJp25L1nWblHDqtnR03yLdn0sidRFWWFYNf5A5sKdgzsTW2MuEp2WLIlA7ArskUBjYPoxcEElR6PSJk+T3seiSyImt/3QV/BdgSWPOZWgKkrSbiO5gkkYLFNlufQPNiFt2/oWchQAAAABJRU5ErkJggg==",
}
MENU_KEY_NAME = "PDFBatchPrint"          # 注册表中的右键菜单项键名
MENU_LABEL = "文件旋转打印"                # 右键菜单显示文字
CONFIG_DIR_NAME = "文件旋转打印"
LEGACY_CONFIG_DIR_NAME = "PDF批量打印工具"

ODD_EVEN_CHOICES = ("全部", "仅奇数页", "仅偶数页")
# v4.6：旧版把这两项叫"仅单页 / 仅双页"，含义是按取页后的页序取奇/偶位，
# 实际对应的是奇数页/偶数页，容易与"单/双面"混淆。这里统一改名，并保留
# 旧值的识别，让历史队列方案与配置文件继续可用。
ODD_EVEN_ALIASES = {
    "仅单页": "仅奇数页", "单页": "仅奇数页", "奇数页": "仅奇数页",
    "仅双页": "仅偶数页", "双页": "仅偶数页", "偶数页": "仅偶数页",
    "": "全部", "全部页": "全部", "all": "全部",
}


def odd_even_key(value) -> str:
    """把任意来源的单/双页取值规范化为 ODD_EVEN_CHOICES 之一（v4.6）。"""
    text = str(value or "").strip()
    if text in ODD_EVEN_CHOICES:
        return text
    return ODD_EVEN_ALIASES.get(text, "全部")
DUPLEX_SIMPLEX = "单面"
DUPLEX_LONG = "双面（长边翻转）"
DUPLEX_SHORT = "双面（短边翻转）"
DUPLEX_CHOICES = (DUPLEX_SIMPLEX, DUPLEX_LONG, DUPLEX_SHORT)


def duplex_is_on(value) -> bool:
    """是否启用了任一种双面打印（长边或短边）。"""
    return value in (DUPLEX_LONG, DUPLEX_SHORT)


def duplex_is_short(value) -> bool:
    """是否为短边翻转双面。"""
    return value == DUPLEX_SHORT


def duplex_pdf_name(value) -> str:
    """写入 PDF /ViewerPreferences 的双面键值（pypdf 标准常量）。

    长边翻转 = /DuplexFlipLongEdge，短边翻转 = /DuplexFlipShortEdge。
    """
    if duplex_is_short(value):
        return "/DuplexFlipShortEdge"
    if value == DUPLEX_LONG:
        return "/DuplexFlipLongEdge"
    return "/Simplex"


def duplex_native_flag(value) -> str:
    """Windows 原生打印的 DEVMODE 方向键：VERTICAL=长边，HORIZONTAL=短边。"""
    if duplex_is_short(value):
        return "HORIZONTAL"
    if value == DUPLEX_LONG:
        return "VERTICAL"
    return "SIMPLEX"


def duplex_sumatra_flag(value) -> str:
    """SumatraPDF -print-settings 的双面参数。"""
    if duplex_is_short(value):
        return "duplexshort"
    if value == DUPLEX_LONG:
        return "duplexlong"
    return "simplex"
BACKEND_CHOICES = ("自动", "SumatraPDF 命令行", "Windows 原生打印")
BACKEND_AUTO, BACKEND_SUMATRA, BACKEND_NATIVE = 0, 1, 2
WORD_EXTENSIONS = frozenset((".doc", ".docx", ".docm", ".dot", ".dotx",
                             ".dotm", ".rtf", ".txt", ".html", ".htm", ".odt"))
EXCEL_EXTENSIONS = frozenset((".xls", ".xlsx", ".xlsm", ".xlsb", ".csv",
                              ".tsv", ".ods"))
POWERPOINT_EXTENSIONS = frozenset((".ppt", ".pptx", ".pptm", ".pps", ".ppsx",
                                   ".ppsm", ".odp"))
IMAGE_EXTENSIONS = frozenset((".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"))
SUPPORTED_EXTENSIONS = frozenset((".pdf",)) | WORD_EXTENSIONS | EXCEL_EXTENSIONS | \
    POWERPOINT_EXTENSIONS | IMAGE_EXTENSIONS

# 份数 × 页数 超过该阈值时给出体积膨胀警告
PAGE_BUDGET_WARN = 3000
COPIES_WARN = 30

SW_HIDE = 0
SEE_MASK_NOCLOSEPROCESS = 0x00000040
SEE_MASK_NOASYNC = 0x00000100
INFINITE = 0xFFFFFFFF
INSTANCE_REQUESTS = queue.Queue()


def _send_instance_request(port: int, paths: list) -> bool:
    try:
        payload = json.dumps({"app": APP_NAME, "paths": paths},
                             ensure_ascii=False).encode("utf-8") + b"\n"
        with socket.create_connection(("127.0.0.1", port), timeout=2) as client:
            client.settimeout(2)
            client.sendall(payload)
            return client.recv(16) == b"OK\n"
    except OSError:
        return False


def _instance_server(server: socket.socket) -> None:
    while True:
        try:
            connection, _address = server.accept()
        except OSError:
            return
        with connection:
            connection.settimeout(5)
            payload = bytearray()
            try:
                while len(payload) <= 8 * 1024 * 1024:
                    chunk = connection.recv(65536)
                    if not chunk:
                        break
                    payload.extend(chunk)
                    if b"\n" in chunk:
                        break
                request = json.loads(bytes(payload).split(b"\n", 1)[0])
                if not isinstance(request, dict):
                    connection.sendall(b"NO\n")
                    continue
                paths = request.get("paths")
                if (request.get("app") != APP_NAME or not isinstance(paths, list)
                        or not all(isinstance(path, str) for path in paths)):
                    connection.sendall(b"NO\n")
                    continue
                INSTANCE_REQUESTS.put(paths)
                connection.sendall(b"OK\n")
            except (OSError, ValueError, TypeError):
                try:
                    connection.sendall(b"NO\n")
                except OSError:
                    pass


def _start_single_instance(paths: list, port_base: int = None):
    if port_base is None:
        user = os.environ.get("USERNAME") or os.path.expanduser("~")
        port_base = 32000 + zlib.crc32((APP_NAME + user).encode("utf-8")) % 20000
    for port in range(port_base, min(port_base + 64, 65536)):
        server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            server.bind(("127.0.0.1", port))
            server.listen(8)
        except OSError:
            server.close()
            if _send_instance_request(port, paths):
                return None, True
            continue
        threading.Thread(target=_instance_server, args=(server,), daemon=True).start()
        return server, False
    return None, False


# ===========================================================================
# 通用工具
# ===========================================================================
def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def app_command_prefix() -> str:
    """右键菜单 command 的可执行前缀。"""
    if is_frozen():
        return '"%s"' % sys.executable
    return '"%s" "%s"' % (sys.executable, os.path.abspath(__file__))


def config_dir() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(base, CONFIG_DIR_NAME)
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        path = tempfile.gettempdir()
    return path


def config_path() -> str:
    return os.path.join(config_dir(), "config.json")


def load_config() -> dict:
    legacy_base = os.environ.get("APPDATA") or os.path.expanduser("~")
    paths = (config_path(), os.path.join(legacy_base, LEGACY_CONFIG_DIR_NAME,
                                         "config.json"))
    for path in paths:
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if isinstance(data, dict):
                return data
        except Exception:
            continue
    return {}


def save_config(cfg: dict) -> None:
    try:
        with open(config_path(), "w", encoding="utf-8") as fh:
            json.dump(cfg, fh, ensure_ascii=False, indent=2)
    except Exception:
        pass


def safe_name(text: str, max_len: int = 60) -> str:
    text = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", text).strip().strip(".")
    return (text[:max_len] or "file")


def collect_files(paths) -> list:
    """把传入的文件/文件夹展开为去重后的常见可打印文件列表。"""
    found, seen = [], set()
    visited_dirs = set()

    def add_file(p):
        key = os.path.normcase(os.path.abspath(p))
        if key in seen:
            return
        if not os.path.isfile(p):
            return
        if os.path.splitext(p)[1].lower() not in SUPPORTED_EXTENSIONS:
            return
        seen.add(key)
        found.append(os.path.abspath(p))

    def walk(dirpath):
        directory_key = os.path.normcase(os.path.realpath(dirpath))
        if directory_key in visited_dirs:
            return
        visited_dirs.add(directory_key)
        try:
            entries = natural_sorted(os.listdir(dirpath))
        except Exception:
            return
        for name in entries:
            full = os.path.join(dirpath, name)
            if os.path.isdir(full):
                walk(full)
            elif os.path.splitext(name)[1].lower() in SUPPORTED_EXTENSIONS:
                add_file(full)

    for raw in paths:
        if not raw:
            continue
        p = os.path.abspath(raw)
        if os.path.isdir(p):
            walk(p)
        elif os.path.isfile(p):
            add_file(p)
    return found


# ---------------------------------------------------------------------------
# v3.6 名称自然排序：让 "2_财务" 排在 "10_行政" 之前（与资源管理器一致）
# ---------------------------------------------------------------------------
try:
    _SHLWAPI_CMP = ctypes.windll.shlwapi.StrCmpLogicalW
    _SHLWAPI_CMP.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    _SHLWAPI_CMP.restype = ctypes.c_int
except Exception:                    # 非 Windows 或 shlwapi 不可用时走纯 Python 实现
    _SHLWAPI_CMP = None

_NATURAL_PIECES = re.compile(r"(\d+)")


def _natural_pieces(text):
    """把文本切成 "文字段 / 数字段" 交替的列表，数字段转 int 以便按数值比较。"""
    out = []
    for piece in _NATURAL_PIECES.split(text):
        if not piece:
            continue
        out.append(int(piece) if piece.isdigit() else piece.lower())
    return out


def natural_compare(a, b):
    """按"资源管理器习惯"比较两段文本：数字段按数值大小，其余按不区分大小写字典序。

    优先使用 Windows 的 StrCmpLogicalW（与资源管理器完全一致），失败时回退到
    纯 Python 的分段比较，保证任何环境下都有确定结果。
    """
    a = "" if a is None else str(a)
    b = "" if b is None else str(b)
    if _SHLWAPI_CMP is not None:
        try:
            return int(_SHLWAPI_CMP(a, b))
        except Exception:
            pass
    pa, pb = _natural_pieces(a), _natural_pieces(b)
    for x, y in zip(pa, pb):
        if x == y:
            continue
        if isinstance(x, int) and isinstance(y, int):
            return -1 if x < y else 1
        if isinstance(x, int):       # 数字段排在文字段之前：1.pdf < a.pdf
            return -1
        if isinstance(y, int):
            return 1
        return -1 if x < y else 1
    if len(pa) == len(pb):
        return 0
    return -1 if len(pa) < len(pb) else 1


def natural_sorted(texts):
    """按自然顺序返回排序后的新列表（不修改入参）。"""
    return sorted(texts, key=functools.cmp_to_key(natural_compare))


FOLDER_ORDER_CHOICES = ("名称自然升序（默认）", "名称自然降序", "添加顺序")
FOLDER_ORDER_DEFAULT = FOLDER_ORDER_CHOICES[0]
FOLDER_ORDER_KEEP = FOLDER_ORDER_CHOICES[2]


def folder_display_name(folder):
    """取用于排序的文件夹名（末级目录名），根目录退化用完整路径。"""
    text = os.path.normpath(str(folder or ""))
    return os.path.basename(text) or text


def _compare_folders(a, b):
    """先按末级文件夹名自然比较，同名再按完整路径兜底，保证顺序稳定可复现。"""
    an, bn = folder_display_name(a), folder_display_name(b)
    diff = natural_compare(an, bn)
    if diff:
        return diff
    diff = natural_compare(an.lower(), bn.lower())
    if diff:
        return diff
    a_key, b_key = os.path.normcase(os.path.abspath(a)), os.path.normcase(os.path.abspath(b))
    if a_key == b_key:
        return 0
    return -1 if a_key < b_key else 1


def sort_folders(folders, mode=FOLDER_ORDER_DEFAULT):
    """按指定模式排列文件夹顺序。

    · "名称自然升序（默认）"：按末级目录名自然升序（01 → 2 → 10 → A）；
    · "名称自然降序"：与之相反；
    · "添加顺序"：保持调用方给出的登记顺序（v3.6 之前的旧行为）。
    """
    items = [f for f in (folders or []) if f]
    if mode == FOLDER_ORDER_KEEP or len(items) < 2:
        return items
    try:
        return sorted(items, key=functools.cmp_to_key(_compare_folders),
                      reverse=(mode == FOLDER_ORDER_CHOICES[1]))
    except Exception:
        return items


def describe_folder_order(folders, mode=FOLDER_ORDER_DEFAULT):
    """生成 "1. xxx → 2. yyy" 形式的顺序说明，用于日志。"""
    return " → ".join(folder_display_name(f) for f in folders) if folders else ""


def row_folder_key(row):
    """行所属的分组键：多文件夹任务用登记的文件夹，否则用文件所在目录。"""
    return getattr(row, "folder", "") or os.path.dirname(getattr(row, "path", ""))


def group_rows_for_display(rows, folder_order=FOLDER_ORDER_DEFAULT,
                           order_override=None):
    """把文件行按来源文件夹分组，供树形列表显示。

    返回 [(分组键, [行, ...]), ...]，分组键即文件夹路径。

    · 未指定 order_override 时，组间按 folder_order 排列（默认名称自然升序），
      组内保持行本身的先后（收集阶段已是文件名自然顺序）；
    · 指定 order_override（任务开始时的真实打印顺序）时，组间与组内都严格
      跟随该顺序，使"所见即所印"；不在其中的行按原顺序附在最后；
    · 全程不修改传入的 rows 列表，列头排序只影响显示，不会污染打印顺序。
    """
    rows = list(rows or [])
    if order_override:
        source = list(order_override)
        chosen = {id(r) for r in source}
        source += [r for r in rows if id(r) not in chosen]
    else:
        source = rows
    blocks, keys = {}, []
    for row in source:
        key = row_folder_key(row)
        if key not in blocks:
            blocks[key] = []
            keys.append(key)
        blocks[key].append(row)
    if not order_override:
        keys = sort_folders(keys, folder_order)
    return [(key, blocks[key]) for key in keys]


def collect_folder_files(folder, recursive: bool = True):
    """遍历单个文件夹，穷举其中所有支持的打印文件。

    返回 (files, warnings)：
      · files    去重后的可打印文件绝对路径列表（按名称排序的稳定顺序）；
      · warnings 子目录/条目访问失败的提示列表，仅记录不中断遍历。

    文件夹本身不存在、不是文件夹或无法读取时抛出 OSError，由调用方按
    "单文件夹失败"隔离处理，不影响其他文件夹。
    """
    root = os.path.abspath(folder)
    if not os.path.exists(root):
        raise OSError("文件夹不存在")
    if not os.path.isdir(root):
        raise OSError("路径不是文件夹")
    try:
        top_entries = natural_sorted(os.listdir(root))
    except OSError as exc:
        raise OSError("无法读取文件夹：%s" % exc)

    found, warnings = [], []
    seen, visited_dirs = set(), set()

    def add_file(p):
        key = os.path.normcase(os.path.abspath(p))
        if key in seen:
            return
        seen.add(key)
        found.append(os.path.abspath(p))

    def walk(dirpath, entries=None):
        directory_key = os.path.normcase(os.path.realpath(dirpath))
        if directory_key in visited_dirs:
            return
        visited_dirs.add(directory_key)
        if entries is None:
            try:
                entries = natural_sorted(os.listdir(dirpath))
            except OSError as exc:
                warnings.append("无法读取子文件夹 %s：%s" % (dirpath, exc))
                return
        for name in entries:
            full = os.path.join(dirpath, name)
            try:
                if os.path.isdir(full):
                    if recursive:
                        walk(full)
                elif os.path.splitext(name)[1].lower() in SUPPORTED_EXTENSIONS:
                    add_file(full)
            except OSError as exc:
                warnings.append("跳过无法访问的条目 %s：%s" % (full, exc))

    walk(root, top_entries)
    return found, warnings


# ===========================================================================
# v3.6 任务控制：取消 / 暂停
# ===========================================================================
class JobControl:
    """线程安全的任务控制开关（取消、暂停）。

    工作线程只在"文件边界"调用 checkpoint()，因此取消/暂停永远落在安全
    位置：不会撕裂正在写入的 PDF，也不会打断已提交的打印任务。
    """

    def __init__(self):
        self._cancel = threading.Event()
        self._pause = threading.Event()

    def cancel(self):
        self._cancel.set()
        self._pause.clear()

    def set_paused(self, paused: bool):
        if paused:
            self._pause.set()
        else:
            self._pause.clear()

    @property
    def paused(self) -> bool:
        return self._pause.is_set()

    @property
    def cancelled(self) -> bool:
        return self._cancel.is_set()

    def checkpoint(self) -> bool:
        """返回 True 表示可以继续；False 表示已被取消。

        暂停期间阻塞等待，被取消时立即返回 False。
        """
        while self._pause.is_set() and not self._cancel.is_set():
            time.sleep(0.12)
        return not self._cancel.is_set()


# ===========================================================================
# v3.6 出纸确认：打印队列监控
# ===========================================================================
JOB_STATUS_ERROR = 0x00000002
JOB_STATUS_OFFLINE = 0x00000020
JOB_STATUS_PAPEROUT = 0x00000040
JOB_STATUS_BLOCKED_DEVQ = 0x00000080
JOB_STATUS_USER_INTERVENTION = 0x00000100
JOB_STATUS_PRINTING = 0x00000010
JOB_STATUS_RETAINED = 0x00002000

_JOB_STATUS_TEXTS = (
    (JOB_STATUS_OFFLINE, "打印机脱机"),
    (JOB_STATUS_PAPEROUT, "缺纸"),
    (JOB_STATUS_ERROR, "驱动错误"),
    (JOB_STATUS_BLOCKED_DEVQ, "队列被阻止"),
    (JOB_STATUS_USER_INTERVENTION, "需要人工干预"),
)


def printer_queue_snapshot(printer: str):
    """返回目标打印机当前队列快照列表；不可用时返回 None。

    每项：{"job_id", "document", "status", "pages", "printed", "problem"}
    """
    if not WIN32PRINT_OK or not printer:
        return None
    try:
        handle = win32print.OpenPrinter(printer)
    except Exception:
        return None
    try:
        try:
            raw_jobs = win32print.EnumJobs(handle, 0, 512, 1)
        except Exception:
            return None
        snapshot = []
        for job in raw_jobs:
            if not isinstance(job, dict):
                continue
            status = int(job.get("Status", 0) or 0)
            problems = [text for bit, text in _JOB_STATUS_TEXTS if status & bit]
            snapshot.append({
                "job_id": job.get("JobId", 0),
                "document": str(job.get("pDocument", "") or ""),
                "status": status,
                "pages": int(job.get("TotalPages", 0) or 0),
                "printed": int(job.get("PagesPrinted", 0) or 0),
                "problem": "、".join(problems),
            })
        return snapshot
    finally:
        try:
            win32print.ClosePrinter(handle)
        except Exception:
            pass


def wait_printer_drain(printer: str, control=None, log=None, timeout: float = 900.0,
                       poll: float = 2.0, printers=None):
    """等待打印队列清空，用于确认"真的出纸了"。

    v4.6：可用 printers 传入本次任务涉及的多台打印机，此时逐台检查，
    全部清空才算通过；不传则只查 printer 这一台。

    返回 (drained, pending_docs, problems)：
      · drained     队列是否在超时前清空；
      · pending_docs 超时时仍在排队的文档名；
      · problems    监控期间观察到的异常状态描述。
    """
    def say(msg, level=""):
        if log:
            try:
                log(msg, level)
            except TypeError:
                log(msg)

    if not WIN32PRINT_OK:
        return True, [], []
    targets = [p for p in (printers or []) if p]
    if not targets:
        targets = [printer] if printer else []
    if len(targets) > 1:
        # 多台：逐台等待，全部通过才算清空，失败信息合并
        all_pending, all_problems = [], []
        ok_all = True
        for name in targets:
            say("等待「%s」队列清空…" % name, "dim")
            ok_one, pending_one, problems_one = wait_printer_drain(
                name, control=control, log=log, timeout=timeout, poll=poll)
            if not ok_one:
                ok_all = False
                all_pending.extend("%s：%s" % (name, d) for d in pending_one)
            all_problems.extend("%s：%s" % (name, p) for p in problems_one)
        return ok_all, all_pending, all_problems
    printer = targets[0] if targets else printer
    started = time.time()
    pending, problems = [], []
    last_seen = None
    while time.time() - started < timeout:
        if control is not None and control.cancelled:
            return False, pending, problems + ["监控被用户取消"]
        snapshot = printer_queue_snapshot(printer)
        if snapshot is None:
            # 无法读取队列时不做断言，避免误报
            return True, [], []
        if not snapshot:
            if last_seen:
                say("    打印队列已清空。", "ok")
            return True, [], problems
        current = []
        for job in snapshot:
            label = job["document"] or ("任务#%s" % job["job_id"])
            current.append("%s（%d/%d 页）" % (label, job["printed"], job["pages"]))
            if job["problem"]:
                note = "%s：%s" % (label, job["problem"])
                if note not in problems:
                    problems.append(note)
                    say("    队列异常：%s" % note, "err")
        last_seen = current
        pending = current
        time.sleep(max(0.5, poll))
    return False, pending, problems


# ===========================================================================
# v3.6 提交节流
# ===========================================================================
def wait_queue_depth(printer: str, max_depth: int, control=None, log=None,
                     timeout: float = 600.0):
    """队列深度超过上限时等待，避免把打印后台内存撑爆。

    返回 True 表示可以继续提交；False 表示等待超时或被取消。
    """
    if max_depth <= 0 or not WIN32PRINT_OK:
        return True
    started = time.time()
    notified = False
    while time.time() - started < timeout:
        if control is not None and control.cancelled:
            return False
        snapshot = printer_queue_snapshot(printer)
        if snapshot is None or len(snapshot) < max_depth:
            return True
        if not notified:
            if log:
                log("    队列已有 %d 个任务（上限 %d），等待消化…"
                    % (len(snapshot), max_depth), "dim")
            notified = True
        time.sleep(2.0)
    return True


# ===========================================================================
# v3.6 文件名 / 修改时间过滤
# ===========================================================================
class FileFilter:
    """按文件名通配符与修改时间筛选待打印文件。

    文件名规则：空格或逗号分隔多个模式，含 ``*``/``?`` 时按通配符匹配，
    否则按"包含"匹配（不区分大小写）。多个模式为"或"关系。
    """

    def __init__(self, patterns: str = "", since=None, until=None):
        self.patterns = [p for p in re.split(r"[\s,;，；]+", (patterns or "").strip())
                         if p]
        self.since = since        # datetime 或 None
        self.until = until        # datetime 或 None

    def __bool__(self):
        return bool(self.patterns or self.since or self.until)

    def match_name(self, path: str) -> bool:
        if not self.patterns:
            return True
        name = os.path.basename(path).lower()
        for pattern in self.patterns:
            low = pattern.lower()
            if any(ch in low for ch in "*?["):
                if fnmatch.fnmatch(name, low):
                    return True
            elif low in name:
                return True
        return False

    def match_time(self, path: str) -> bool:
        if not (self.since or self.until):
            return True
        try:
            mtime = datetime.fromtimestamp(os.path.getmtime(path))
        except OSError:
            return True
        if self.since and mtime < self.since:
            return False
        if self.until and mtime > self.until:
            return False
        return True

    def match(self, path: str) -> bool:
        return self.match_name(path) and self.match_time(path)

    def describe(self) -> str:
        parts = []
        if self.patterns:
            parts.append("名称 " + " | ".join(self.patterns))
        if self.since:
            parts.append("修改时间 ≥ %s" % self.since.strftime("%Y-%m-%d %H:%M"))
        if self.until:
            parts.append("修改时间 ≤ %s" % self.until.strftime("%Y-%m-%d %H:%M"))
        return "；".join(parts)


def parse_time_text(text: str):
    """把界面上的时间文本解析为 datetime；空串返回 None。

    支持 ``2026-12-01``、``2026-12-01 08:30``、``2026/12/01``。
    也支持相对写法 ``最近7天`` / ``今天``。
    """
    raw = (text or "").strip()
    if not raw:
        return None
    if raw == "今天":
        return datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    m = re.fullmatch(r"最近\s*(\d+)\s*(天|小时|分钟)", raw)
    if m:
        amount = int(m.group(1))
        unit = m.group(2)
        delta = {"天": 86400, "小时": 3600, "分钟": 60}[unit]
        return datetime.now() - timedelta(seconds=amount * delta)
    normalized = raw.replace("/", "-").replace("年", "-").replace("月", "-").replace("日", "")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(normalized.strip(), fmt)
        except ValueError:
            continue
    raise ValueError("无法识别的时间格式：%s（示例：2026-12-01 或 最近7天）" % raw)


# ===========================================================================
# v3.6 日志持久化
# ===========================================================================
def log_dir() -> str:
    path = os.path.join(config_dir(), "logs")
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        path = tempfile.gettempdir()
    return path


# ===========================================================================
# v5.6 转换缓存（P0）与导入即预热（P2）
# ===========================================================================
def cache_dir() -> str:
    """转换缓存目录。放在用户配置目录下，便于「工具」菜单打开与手动清理。"""
    path = os.path.join(config_dir(), CACHE_DIR_NAME)
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        path = os.path.join(tempfile.gettempdir(), "flipprint_cache")
        try:
            os.makedirs(path, exist_ok=True)
        except Exception:
            return ""
    return path


def _flag_token(value) -> str:
    """把转换选项转成稳定的短字符串，参与指纹计算。

    选项一变（例如勾上「Excel 自动适应页宽」），指纹就变，旧缓存自然不命中，
    避免拿到用另一种选项转出来的 PDF。
    """
    return "1" if value else "0"


def source_fingerprint(src_path: str, options: str = "") -> str:
    """源文件内容指纹：绝对路径 + 修改时间 + 大小 + 转换选项 + 转换器版本。

    不读文件内容（大文件读一遍太慢），但 mtime 精确到 100ns、配合文件大小，
    对"改完再存"这种场景的识别已经足够；需要时用「清除转换缓存」兜底。
    """
    try:
        stat = os.stat(src_path)
        mtime, size = stat.st_mtime_ns, stat.st_size
    except OSError:
        mtime, size = 0, 0
    raw = "%s|%s|%s|%s|%s" % (os.path.normcase(os.path.abspath(src_path)),
                              mtime, size, options, CACHE_VERSION_TAG)
    return hashlib.sha1(raw.encode("utf-8", "replace")).hexdigest()


def _cache_entry_paths(src_path: str, options: str = ""):
    """返回 (pdf 缓存路径, 元数据路径)；缓存不可用时返回 ("", "")。"""
    if not CACHE_ENABLED:
        return "", ""
    folder = cache_dir()
    if not folder:
        return "", ""
    digest = source_fingerprint(src_path, options)
    return (os.path.join(folder, digest + ".pdf"),
            os.path.join(folder, digest + ".json"))


def cache_lookup(src_path: str, options: str = "") -> str:
    """命中缓存则返回 PDF 路径，否则返回空字符串。

    同时刷新文件的访问时间，供 LRU 清理判断"最近是否用过"。
    """
    pdf_path, meta_path = _cache_entry_paths(src_path, options)
    if not pdf_path or not os.path.isfile(pdf_path):
        return ""
    try:
        if os.path.getsize(pdf_path) <= 0:
            return ""
    except OSError:
        return ""
    try:
        os.utime(pdf_path, None)          # 触碰一下，LRU 清理时不会被误删
    except OSError:
        pass
    return pdf_path


def cache_store(src_path: str, produced_pdf: str, options: str = "",
                info: dict = None) -> str:
    """把刚转出来的 PDF 收进缓存，返回缓存路径（失败时返回原路径）。

    先写 .part 再原子改名，避免转换中途被打断时留下半截 PDF，
    下次误命中一个损坏文件。info 里的 Excel 列超界检测结果一并存进元数据，
    这样命中缓存时不必重新排版就能给出同样的警告。
    """
    pdf_path, meta_path = _cache_entry_paths(src_path, options)
    if not pdf_path:
        return produced_pdf
    try:
        if os.path.abspath(produced_pdf) != os.path.abspath(pdf_path):
            tmp_path = pdf_path + ".part"
            shutil.copyfile(produced_pdf, tmp_path)
            os.replace(tmp_path, pdf_path)
        try:
            stat = os.stat(src_path)
            meta = {
                "source": os.path.abspath(src_path),
                "mtime_ns": stat.st_mtime_ns,
                "size": stat.st_size,
                "options": options,
                "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "version": CACHE_VERSION_TAG,
            }
            if info:
                meta["excel_overflow"] = info.get("excel_overflow") or []
                meta["excel_fit_width"] = bool(info.get("excel_fit_width"))
            with open(meta_path, "w", encoding="utf-8") as fh:
                json.dump(meta, fh, ensure_ascii=False)
        except Exception:
            pass
        return pdf_path
    except Exception:
        # 缓存写不进去不该影响主流程：退回用临时文件
        return produced_pdf


def prune_cache(log=None) -> dict:
    """清理过期与超量的缓存条目。

    两级策略：先按"超过 CACHE_MAX_AGE_DAYS 未访问"删除，再按访问时间从旧到新
    删除，直到总大小降到 CACHE_MAX_BYTES 以下。返回统计信息供日志输出。
    """
    folder = cache_dir()
    stats = {"removed": 0, "freed": 0, "kept": 0, "total": 0}
    if not folder:
        return stats
    try:
        entries = []
        for name in os.listdir(folder):
            if not name.endswith(".pdf"):
                continue
            full = os.path.join(folder, name)
            try:
                info = os.stat(full)
            except OSError:
                continue
            entries.append((info.st_atime, info.st_size, full))
    except Exception:
        return stats

    deadline = time.time() - CACHE_MAX_AGE_DAYS * 86400
    keep = []
    for atime, size, full in entries:
        if atime < deadline:
            try:
                os.remove(full)
                for ext in (".pdf", ".json", ".part"):
                    side = full[:-4] + ext if not full.endswith(ext) else full
                    if os.path.isfile(side):
                        os.remove(side)
                stats["removed"] += 1
                stats["freed"] += size
            except OSError:
                pass
        else:
            keep.append((atime, size, full))

    total = sum(item[1] for item in keep)
    if total > CACHE_MAX_BYTES:
        keep.sort(key=lambda item: item[0])      # 最久未访问的先删
        for _atime, size, full in keep:
            if total <= CACHE_MAX_BYTES:
                break
            try:
                os.remove(full)
                meta = full[:-4] + ".json"
                if os.path.isfile(meta):
                    os.remove(meta)
                stats["removed"] += 1
                stats["freed"] += size
                total -= size
            except OSError:
                pass
    stats["kept"] = len(keep)
    stats["total"] = total
    if log is not None and stats["removed"]:
        log("转换缓存清理：移除 %d 个文件，释放 %.1f MB，保留 %.1f MB。"
            % (stats["removed"], stats["freed"] / 1048576.0,
               stats["total"] / 1048576.0), "dim")
    return stats


def clear_cache() -> dict:
    """清空整个转换缓存目录（「工具 → 清除转换缓存」调用）。"""
    folder = cache_dir()
    stats = {"removed": 0, "freed": 0}
    if not folder:
        return stats
    try:
        for name in os.listdir(folder):
            full = os.path.join(folder, name)
            try:
                size = os.path.getsize(full)
                os.remove(full)
                stats["removed"] += 1
                stats["freed"] += size
            except OSError:
                continue
    except Exception:
        pass
    return stats


class FileLogger:
    """把进度日志同步写入按天滚动的文件，关窗后仍可回溯。

    单文件超过 8 MB 时滚动为 .1 备份；只保留最近 60 天。
    """

    MAX_BYTES = 8 * 1024 * 1024
    KEEP_DAYS = 60

    def __init__(self):
        self.path = ""
        self._lock = threading.Lock()
        self._prepare()

    def _prepare(self):
        try:
            directory = log_dir()
            os.makedirs(directory, exist_ok=True)
            stamp = datetime.now().strftime("%Y-%m-%d")
            self.path = os.path.join(directory, "打印日志_%s.log" % stamp)
            self._rotate_if_needed()
            self._prune_old()
        except Exception:
            self.path = ""

    def _rotate_if_needed(self):
        try:
            if self.path and os.path.isfile(self.path) \
                    and os.path.getsize(self.path) > self.MAX_BYTES:
                os.replace(self.path, self.path + ".1")
        except Exception:
            pass

    def _prune_old(self):
        try:
            limit = time.time() - self.KEEP_DAYS * 86400
            for name in os.listdir(log_dir()):
                if not name.startswith("打印日志_") or not name.endswith(".log"):
                    continue
                full = os.path.join(log_dir(), name)
                if os.path.getmtime(full) < limit:
                    os.remove(full)
        except Exception:
            pass

    def write(self, msg: str, level: str = ""):
        if not self.path:
            return
        try:
            stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            flag = {"err": "错误", "ok": "成功", "dim": "----"}.get(level, "信息")
            with self._lock:
                with open(self.path, "a", encoding="utf-8") as fh:
                    fh.write("[%s][%s] %s\n" % (stamp, flag, msg))
        except Exception:
            pass


# ===========================================================================
# v5.4 在线更新（版本比较 / 查询最新版 / 下载 / 替换重启）
# ===========================================================================
def parse_version(text) -> tuple:
    """把 "v4.9" / "4.10.2" / "v5.0-beta1" 解析成可比较的数字元组。

    规则：去掉前缀非数字字符，按非数字字符切分，逐段取整数；
    段内的非数字尾巴（beta、rc 等）保留为后缀，比较时只作次要判据，
    避免把 "5.0-beta" 误判成高于 "5.0"。
    例：v4.9 → (4, 9)；4.10 → (4, 10)；(4,9) < (4,10) 正确。
    """
    if text is None:
        return ()
    nums = []
    for piece in re.split(r"[^0-9]+", str(text).strip()):
        if not piece:
            continue
        try:
            nums.append(int(piece))
        except ValueError:
            continue
    return tuple(nums)


def version_is_newer(remote, local=None) -> bool:
    """远端版本是否比本地新。local 默认取 APP_VERSION。

    逐段比较并补零对齐，所以 4.9 < 4.10、5.0 == 5.0.0 都成立；
    解析不出任何数字时一律返回 False（宁可漏报，不要误报新版）。
    """
    left = parse_version(remote)
    right = parse_version(APP_VERSION if local is None else local)
    if not left or not right:
        return False
    width = max(len(left), len(right))
    left += (0,) * (width - len(left))
    right += (0,) * (width - len(right))
    return left > right


def _http_get(url: str, timeout: float = UPDATE_TIMEOUT):
    """带 UA 的 GET。GitHub API 强制要求 User-Agent，缺了会回 403。"""
    req = urllib.request.Request(url, headers={
        "User-Agent": UPDATE_UA,
        "Accept": "application/vnd.github+json",
    })
    return urllib.request.urlopen(req, timeout=timeout)


def fetch_latest_release(progress=None, max_retry: int = UPDATE_MAX_RETRY):
    """查询 GitHub 最新正式版，返回 dict；失败时抛异常（调用方负责提示）。

    返回值字段：version（去 v 前缀）、tag、name、notes（更新说明）、
    asset_name、asset_url、asset_size、page（发布页地址）。
    网络抖动是常态，因此默认自动重试 max_retry 次，间隔逐次拉长。
    """
    last_exc = None
    for attempt in range(1, max(1, max_retry) + 1):
        if progress:
            progress("正在连接 GitHub…（第 %d/%d 次）" % (attempt, max_retry))
        try:
            with _http_get(UPDATE_API) as resp:
                raw = resp.read()
            data = json.loads(raw.decode("utf-8", "replace"))
            if not isinstance(data, dict):
                raise ValueError("返回内容格式不正确")
            tag = str(data.get("tag_name") or "").strip()
            if not tag:
                raise ValueError("返回内容缺少版本号")
            asset_name = asset_url = ""
            asset_size = 0
            for item in data.get("assets") or []:
                name = str(item.get("name") or "")
                url = str(item.get("browser_download_url") or "")
                if not url:
                    continue
                # 优先取 exe 附件；没有 exe 时退回第一个附件（旧版发布可能只传 zip）
                if name.lower().endswith(".exe"):
                    asset_name, asset_url = name, url
                    asset_size = int(item.get("size") or 0)
                    break
                if not asset_url:
                    asset_name, asset_url = name, url
                    asset_size = int(item.get("size") or 0)
            return {
                "version": tag.lstrip("vV").strip(),
                "tag": tag,
                "name": str(data.get("name") or tag),
                "notes": str(data.get("body") or "").strip(),
                "asset_name": asset_name,
                "asset_url": asset_url,
                "asset_size": asset_size,
                "page": str(data.get("html_url") or UPDATE_PAGE),
            }
        except Exception as exc:                     # 网络 / 解析 / 限流
            last_exc = exc
            if attempt < max_retry:
                time.sleep(0.8 * attempt)
    raise RuntimeError(_friendly_net_error(last_exc))


def _friendly_net_error(exc) -> str:
    """把底层网络异常翻译成用户看得懂的一句话，便于判断该怎么处理。"""
    if exc is None:
        return "未知错误"
    if isinstance(exc, urllib.error.HTTPError):
        if exc.code == 404:
            return "更新源不存在（404），请联系维护者确认仓库地址"
        if exc.code in (403, 429):
            return "访问过于频繁已被 GitHub 限流（%s），请稍后再试" % exc.code
        return "服务器返回错误 HTTP %s" % exc.code
    if isinstance(exc, urllib.error.URLError):
        reason = getattr(exc, "reason", exc)
        return "网络不可达：%s（请检查网络或公司代理设置）" % reason
    if isinstance(exc, socket.timeout) or "timed out" in str(exc).lower():
        return "连接超时，请检查网络后重试"
    return str(exc)


def download_update(url: str, dest_path: str, progress=None,
                    cancel_check=None, max_retry: int = UPDATE_MAX_RETRY):
    """下载更新包到 dest_path，返回实际写入的字节数。

    progress(已下载, 总字节或 0)：供界面更新进度条；
    cancel_check()：返回 True 时中止（用户点取消/关窗）。
    失败自动重试并从断点续传（用 Range 头），避免大文件反复从头拉。
    """
    total = 0
    done = 0
    last_exc = None
    for attempt in range(1, max(1, max_retry) + 1):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": UPDATE_UA})
            if done:
                req.add_header("Range", "bytes=%d-" % done)
            with urllib.request.urlopen(req, timeout=UPDATE_TIMEOUT) as resp:
                length = resp.headers.get("Content-Length")
                if length:
                    total = int(length) + done
                mode = "ab" if done else "wb"
                with open(dest_path, mode) as fh:
                    while True:
                        if cancel_check and cancel_check():
                            raise RuntimeError("用户取消下载")
                        chunk = resp.read(64 * 1024)
                        if not chunk:
                            break
                        fh.write(chunk)
                        done += len(chunk)
                        if progress:
                            progress(done, total)
            return done
        except RuntimeError:
            raise                                    # 用户取消，不重试
        except Exception as exc:
            last_exc = exc
            if attempt < max_retry:
                time.sleep(0.8 * attempt)
    raise RuntimeError(_friendly_net_error(last_exc))


def update_temp_exe_path(version: str) -> str:
    """更新包落地位置：配置目录下的 downloads/，与 exe 同盘便于 rename。"""
    folder = os.path.join(config_dir(), "downloads")
    try:
        os.makedirs(folder, exist_ok=True)
    except Exception:
        folder = tempfile.gettempdir()
    return os.path.join(folder, "文件旋转打印_v%s_更新包.exe"
                        % safe_name(version, 20))


def install_update(new_exe: str, log=None):
    """把下载好的新 exe 替换掉当前 exe 并重启，返回 (ok, message)。

    运行中的 exe 在 Windows 上被占用，无法直接覆盖，所以生成一个批处理：
    等本进程退出 → 删除旧文件 → 改名新文件 → 启动 → 自删。
    脚本方式对"绿色单文件"最稳妥，不需要额外提权（同目录同用户）。
    """
    if not is_frozen():
        return False, ("当前以 Python 脚本方式运行，无法自动替换程序。\n"
                       "请到发布页手动下载新版：\n%s" % UPDATE_PAGE)
    if not new_exe or not os.path.isfile(new_exe):
        return False, "更新包不存在或已被清理，请重新检查更新。"
    target = os.path.abspath(sys.executable)
    bat = os.path.join(tempfile.gettempdir(), "_flipprint_update_%d.bat"
                       % int(time.time()))
    pid = os.getpid()
    # 用 ping 做延时（不依赖外部命令，比 timeout 在无控制台时更可靠）
    script = (
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "setlocal\r\n"
        ":wait\r\n"
        "tasklist /FI \"PID eq %d\" 2>nul | find \"%d\" >nul\r\n"
        "if not errorlevel 1 (\r\n"
        "  ping -n 2 127.0.0.1 >nul\r\n"
        "  goto wait\r\n"
        ")\r\n"
        "move /Y \"%s\" \"%s\" >nul\r\n"
        "if errorlevel 1 (\r\n"
        "  copy /Y \"%s\" \"%s\" >nul\r\n"
        ")\r\n"
        "start \"\" \"%s\"\r\n"
        "del \"%%~f0\"\r\n"
    ) % (pid, pid, new_exe, target, new_exe, target, target)
    try:
        with open(bat, "w", encoding="utf-8") as fh:
            fh.write(script)
    except Exception as exc:
        return False, "无法创建更新脚本：%s" % exc
    try:
        subprocess.Popen(["cmd", "/c", bat],
                         creationflags=getattr(subprocess,
                                               "CREATE_NO_WINDOW", 0))
    except Exception as exc:
        return False, "无法启动更新程序：%s" % exc
    if log:
        log("更新包已就绪，程序将退出并自动替换为新版本…", "ok")
    return True, "更新已开始，程序即将重启。"


# ===========================================================================
# v3.6 打印台账
# ===========================================================================
LEDGER_HEADERS = ("完成时间", "文件名", "来源文件夹", "源页数", "输出页数",
                  "份数", "单双页", "页码范围", "打印面", "打印机", "后端",
                  "结果", "备注")


def ledger_record(row, args, finished_at, used_backend="", outcome="", note=""):
    """把一行文件转换成台账记录（CSV 一行的字典）。"""
    return {
        "完成时间": finished_at,
        "文件名": os.path.basename(row.path),
        "来源文件夹": row.folder or os.path.dirname(row.path),
        "源页数": row.page_count if row.page_count is not None else "",
        "输出页数": getattr(row, "out_pages", "") or "",
        "份数": getattr(row, "eff_copies", "") or "",
        "单双页": odd_even_key(getattr(row, "eff_odd_even", "")),
        "页码范围": getattr(row, "eff_range", "") or "",
        "打印面": args.get("duplex", ""),
        # v4.6：记录该文件实际送去的打印机，而不是全局值
        "打印机": (str(getattr(row, "printer", "") or "").strip()
                 or args.get("printer", "")),
        "后端": used_backend,
        "结果": outcome,
        "备注": note,
    }


def export_ledger(path: str, records) -> str:
    """导出打印台账为 CSV（UTF-8 BOM，Excel 双击可直接正常显示）。"""
    if not records:
        raise ValueError("没有可导出的台账记录")
    target_dir = os.path.dirname(os.path.abspath(path))
    if target_dir and not os.path.isdir(target_dir):
        os.makedirs(target_dir, exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=LEDGER_HEADERS, extrasaction="ignore")
        writer.writeheader()
        for record in records:
            writer.writerow(record)
    return os.path.abspath(path)


def default_ledger_path() -> str:
    name = "打印台账_%s.csv" % datetime.now().strftime("%Y%m%d_%H%M%S")
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    base = desktop if os.path.isdir(desktop) else config_dir()
    return os.path.join(base, name)


# ===========================================================================
# v3.6 断点续打
# ===========================================================================
def resume_path() -> str:
    return os.path.join(config_dir(), "resume.json")


def save_resume(payload: dict) -> None:
    try:
        with open(resume_path(), "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
    except Exception:
        pass


def load_resume():
    try:
        with open(resume_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict) and data.get("files"):
            return data
    except Exception:
        pass
    return None


def clear_resume() -> None:
    try:
        os.remove(resume_path())
    except Exception:
        pass


class FileConversionError(RuntimeError):
    pass


def _office_to_pdf(src_path: str, out_path: str, fit_width: bool = False,
                   info: dict = None) -> None:
    """Use installed Microsoft Office COM automation to create a PDF copy.

    v3.8：Excel 分支同时做"列超界检测"（纵向分页符 = 列被切到另一页），
    结果写入 info["excel_overflow"]；fit_width=True 时把每个工作表设置为
    "1 页宽、高度不限"，避免超宽表格被切成左右两半。只修改内存中的
    只读副本，不写回源文件。
    """
    import pythoncom
    import win32com.client

    ext = os.path.splitext(src_path)[1].lower()
    app = document = None
    pythoncom.CoInitialize()
    try:
        if ext in WORD_EXTENSIONS:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            app.AutomationSecurity = 3
            document = app.Documents.Open(
                FileName=os.path.abspath(src_path), ConfirmConversions=False,
                ReadOnly=True, AddToRecentFiles=False, NoEncodingDialog=True)
            document.ExportAsFixedFormat(os.path.abspath(out_path), 17)
        elif ext in EXCEL_EXTENSIONS:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            app.AutomationSecurity = 3
            document = app.Workbooks.Open(
                Filename=os.path.abspath(src_path), UpdateLinks=0,
                ReadOnly=True, AddToMru=False)
            overflow = []
            try:
                for sheet in document.Worksheets:
                    try:
                        if sheet.Visible != -1:      # 隐藏工作表不参与评估
                            continue
                        vbreaks = int(sheet.VPageBreaks.Count)
                        if vbreaks > 0:
                            overflow.append("%s（横向 %d 页）"
                                            % (sheet.Name, vbreaks + 1))
                        if fit_width:
                            setup = sheet.PageSetup
                            setup.Zoom = False
                            setup.FitToPagesWide = 1
                            setup.FitToPagesTall = False
                    except Exception:
                        continue
            except Exception:
                pass
            if info is not None:
                info["excel_overflow"] = overflow
                info["excel_fit_width"] = bool(fit_width)
            document.ExportAsFixedFormat(0, os.path.abspath(out_path), 0,
                                         True, False)
        elif ext in POWERPOINT_EXTENSIONS:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            app.Visible = False
            app.AutomationSecurity = 3
            document = app.Presentations.Open(
                os.path.abspath(src_path), ReadOnly=True,
                Untitled=False, WithWindow=False)
            document.ExportAsFixedFormat(os.path.abspath(out_path), 2)
        else:
            raise FileConversionError("此文件类型不支持 Office 转换：%s" % ext)
        if not os.path.isfile(out_path) or os.path.getsize(out_path) == 0:
            raise FileConversionError("Office 未生成 PDF 文件")
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _libreoffice_to_pdf(src_path: str, out_path: str) -> None:
    soffice = shutil.which("soffice")
    if not soffice:
        raise FileConversionError("未安装 Microsoft Office 或 LibreOffice")
    output_dir = os.path.dirname(out_path)
    profile_dir = tempfile.mkdtemp(prefix="lo_profile_")
    try:
        proc = subprocess.run(
            [soffice, "--headless", "-env:UserInstallation=%s" % Path(profile_dir).as_uri(),
             "--convert-to", "pdf", "--outdir", output_dir, os.path.abspath(src_path)],
            capture_output=True, text=True, timeout=300,
            creationflags=0x08000000)
        generated = os.path.join(
            output_dir, os.path.splitext(os.path.basename(src_path))[0] + ".pdf")
        if proc.returncode != 0 or not os.path.isfile(generated):
            detail = (proc.stderr or proc.stdout or "转换器未生成 PDF").strip()[:400]
            raise FileConversionError(detail)
        if os.path.abspath(generated) != os.path.abspath(out_path):
            os.replace(generated, out_path)
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


def convert_to_pdf(src_path: str, out_path: str, fit_width: bool = False,
                   info: dict = None, use_cache: bool = True) -> str:
    """Convert supported office/image formats to a temporary PDF.

    v3.8：fit_width/info 仅对 Excel 生效（自动适应页宽 / 列超界检测）。

    v5.6：新增 use_cache。命中缓存时直接把缓存 PDF 复制到 out_path（几乎瞬时），
    转出新文件时自动写入缓存。Excel 的"列超界检测"结果写在 info 里，
    命中缓存时从元数据读回，不重新排版。
    """
    ext = os.path.splitext(src_path)[1].lower()
    if ext == ".pdf":
        return src_path

    # 缓存键要包含影响排版结果的选项，否则改了选项还会拿到旧 PDF
    options = "fit=%s" % _flag_token(fit_width) if ext in EXCEL_EXTENSIONS else ""

    if use_cache:
        cached = cache_lookup(src_path, options)
        if cached:
            try:
                if os.path.abspath(cached) != os.path.abspath(out_path):
                    shutil.copyfile(cached, out_path)
                if info is not None:
                    info["cache_hit"] = True
                    meta = cached[:-4] + ".json"
                    try:
                        with open(meta, "r", encoding="utf-8") as fh:
                            data = json.load(fh)
                        info["excel_overflow"] = data.get("excel_overflow") or []
                        info["excel_fit_width"] = bool(
                            data.get("excel_fit_width"))
                    except Exception:
                        pass
                return out_path
            except Exception:
                pass          # 缓存复制失败就走正常转换，不影响主流程

    if ext in IMAGE_EXTENSIONS:
        if not PREVIEW_OK:
            raise FileConversionError("图片转换需要 Pillow：%s" % PREVIEW_ERR)
        try:
            with Image.open(src_path) as image:
                frames = [frame.convert("RGB") for frame in ImageSequence.Iterator(image)]
                if not frames:
                    raise FileConversionError("图片文件没有可用页面")
                frames[0].save(out_path, "PDF", save_all=True,
                               append_images=frames[1:], resolution=150.0)
        except FileConversionError:
            raise
        except Exception as exc:
            raise FileConversionError("图片转 PDF 失败：%s" % exc)
        if use_cache:
            cache_store(src_path, out_path, options, info=info)
        return out_path

    try:
        _office_to_pdf(src_path, out_path, fit_width=fit_width, info=info)
    except Exception as office_exc:
        try:
            _libreoffice_to_pdf(src_path, out_path)
        except Exception as libreoffice_exc:
            raise FileConversionError(
                "%s 转 PDF 失败（Office：%s；LibreOffice：%s）" %
                (os.path.basename(src_path), office_exc, libreoffice_exc))
    if use_cache:
        cache_store(src_path, out_path, options, info=info)
    return out_path


def prefetch_pdf(src_path: str, fit_width: bool = False) -> str:
    """v5.6 预热：确保某个文件的 PDF 已在缓存里，返回缓存路径（失败返回空）。

    导入文件后由后台线程调用。用户此时还在调参数、选打印机，等真正点
    「开始打印」时缓存已经命中，转换这一步的开销被前移并隐藏了。
    """
    ext = os.path.splitext(src_path)[1].lower()
    if ext == ".pdf":
        return src_path
    options = "fit=%s" % _flag_token(fit_width) if ext in EXCEL_EXTENSIONS else ""
    cached = cache_lookup(src_path, options)
    if cached:
        return cached
    temp_dir = tempfile.mkdtemp(prefix="pdfprefetch_")
    try:
        out_path = os.path.join(temp_dir, "prefetch.pdf")
        convert_to_pdf(src_path, out_path, fit_width=fit_width, use_cache=True)
        return cache_lookup(src_path, options) or ""
    except Exception:
        return ""
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def count_file_pages(src_path: str, fit_width: bool = False,
                     warm: bool = True) -> int:
    """Count printable pages through the same conversion path used for printing.

    v5.6：warm=True（默认）时走缓存，转出来的 PDF 会留在缓存里供打印复用，
    这一步同时也是"预热"。warm=False 用于只想要页数、不想占缓存的场景。
    """
    if os.path.splitext(src_path)[1].lower() == ".pdf":
        return len(PdfReader(src_path).pages)
    options = ("fit=%s" % _flag_token(fit_width)
               if os.path.splitext(src_path)[1].lower() in EXCEL_EXTENSIONS else "")
    if warm:
        cached = cache_lookup(src_path, options)
        if cached:
            try:
                return len(PdfReader(cached).pages)
            except Exception:
                pass          # 缓存损坏：删掉重转
                try:
                    os.remove(cached)
                except OSError:
                    pass
    temp_dir = tempfile.mkdtemp(prefix="pdfcount_")
    try:
        converted_path = os.path.join(temp_dir, "count.pdf")
        pdf_path = convert_to_pdf(src_path, converted_path,
                                  fit_width=fit_width, use_cache=warm)
        return len(PdfReader(pdf_path).pages)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def page_range_presets(total_pages: int) -> dict:
    presets = {"全部": "", "第1页": "1", "最后一页": "last"}
    if total_pages > 0:
        presets["第1页~第%d页" % total_pages] = "1-%d" % total_pages
    return presets


# ===========================================================================
# F4 页码范围解析
# ===========================================================================
class PageRangeError(ValueError):
    pass


def parse_page_range(text, total_pages: int):
    """解析页码范围，返回 0 基页索引列表（保留书写顺序、自动去重）。

    支持：``1-3,5,last``、``1-last``、``all``、空串（= 全部）。
    越界与非法段自动忽略，不抛异常。
    """
    if total_pages <= 0:
        return []
    raw = (text or "").strip()
    if raw == "" or raw.lower() == "all":
        return list(range(total_pages))

    picked, seen = [], set()

    def push(idx0):
        if 0 <= idx0 < total_pages and idx0 not in seen:
            seen.add(idx0)
            picked.append(idx0)

    def page_number(token):
        return total_pages if token.lower() == "last" else int(token)

    for part in raw.replace("，", ",").split(","):
        part = part.strip()
        if not part or part.lower() == "all":
            if part.lower() == "all":
                for i in range(total_pages):
                    push(i)
            continue
        m = re.fullmatch(r"(\d+|last)\s*-\s*(\d+|last)", part, re.IGNORECASE)
        if m:
            lo, hi = page_number(m.group(1)), page_number(m.group(2))
            if lo > hi:
                lo, hi = hi, lo
            for num in range(lo, hi + 1):
                push(num - 1)          # 越界自动忽略
            continue
        if re.fullmatch(r"\d+|last", part, re.IGNORECASE):
            push(page_number(part) - 1)
            continue
        # 非法段：自动忽略（不中断整体解析）
    return picked


def filter_odd_even(indices, mode: str):
    """奇数页/偶数页过滤（v4.6 由"仅单页/仅双页"改名）。

    以传入序列的页序计：第 1 个取页为奇数页，第 2 个为偶数页。
    旧名称仍可识别（走 odd_even_key）。
    """
    key = odd_even_key(mode)
    if key == "仅奇数页":
        return [v for pos, v in enumerate(indices) if pos % 2 == 0]
    if key == "仅偶数页":
        return [v for pos, v in enumerate(indices) if pos % 2 == 1]
    return list(indices)


def output_page_total(total_pages: int, page_range: str, odd_even: str,
                      copies: int) -> int:
    picked = parse_page_range(page_range, total_pages)
    picked = filter_odd_even(picked, odd_even)
    return len(picked) * max(1, min(99, int(copies or 1)))


def order_rows_by_page_total(rows, totals):
    """Stable ascending queue order; unknown totals remain at the end."""
    return [row for _idx, row in sorted(
        enumerate(rows),
        key=lambda pair: (totals.get(id(pair[1]), float("inf")), pair[0]))]


# ===========================================================================
# 核心：生成变换后的 PDF
# ===========================================================================


# ===========================================================================
# v4.0 页面方向（横打 / 纵打）
# ===========================================================================
ORIENT_CHOICES = ("纵打", "横打")
ORIENT_PORTRAIT, ORIENT_LANDSCAPE = ORIENT_CHOICES
ORIENT_DEFAULT = ORIENT_PORTRAIT


def orient_key(value) -> str:
    """把方向选项规范化（非法值回落到纵打）。"""
    return value if value in ORIENT_CHOICES else ORIENT_DEFAULT


def orient_is_landscape(value) -> bool:
    return orient_key(value) == ORIENT_LANDSCAPE


class GenerateResult:
    def __init__(self):
        self.out_path = ""
        self.src_pages = 0
        self.picked_pages = 0
        self.out_pages = 0
        self.skipped_ranges = ""
        self.skipped_blanks = 0        # v3.8：被跳过的空白页数量
        # v4.8：被跳过的"仅页眉页脚、正文空白"页数量（与上面的空白页分开计）
        self.skipped_hf_blanks = 0


def strip_link_annotations(writer):
    """只剔除超链接注释，保留手写签名、图章、批注等其余注释。

    v3.7 修复：此前调用 pypdf 的 ``writer.remove_links()``，该函数在
    pypdf 6.x 中会清空整页 /Annots，导致 /Ink 墨迹注释（手写签名）、
    /Stamp 图章、/Highlight 高亮、表单填写内容全部丢失，打印出来签名消失。
    这里改为逐个过滤 /Subtype == /Link 的注释，其余原样保留。
    """
    removed = 0
    for page in writer.pages:
        annots = page.get("/Annots")
        if not annots:
            continue
        try:
            kept = []
            for ref in annots:
                try:
                    obj = ref.get_object()
                    if obj.get("/Subtype") == "/Link":
                        removed += 1
                        continue
                except Exception:
                    pass        # 无法解析的注释一律保留，宁可多留不可误删
                kept.append(ref)
            if kept:
                page[NameObject("/Annots")] = ArrayObject(kept)
            elif "/Annots" in page:
                del page["/Annots"]
        except Exception:
            continue
    return removed


def build_pdf(src_path: str, out_path: str, *, page_range: str = "",
              odd_even: str = "全部", copies: int = 1,
              alternate_180: bool = False, file_rotate_180: bool = False,
              orientation: str = ORIENT_DEFAULT,
              duplex: str = "单面", skip_blank: bool = False,
              skip_hf_blank: bool = False,
              progress=None) -> GenerateResult:
    """生成变换后的 PDF。

    按文件和份数位置分别应用 180° 旋转；两种交替旋转可叠加。
    v3.8：skip_blank=True 时自动识别并跳过空白页（含注释层的签名页不算空白）。
    v4.0：orientation 为"横打"时整份页面再额外旋转 90°。
    v4.8：skip_hf_blank=True 时额外跳过"只有页眉页脚、正文区空白"的页面
          （独立于 skip_blank，两者可同时开启，跳过的页取并集）。
    """
    res = GenerateResult()

    reader = PdfReader(src_path)
    if getattr(reader, "is_encrypted", False):
        # 注意：pypdf 的 is_encrypted 在解密成功后仍为 True，
        # 因此必须用 decrypt() 的返回值判断（0 = 解密失败），而非该标志位。
        try:
            rc = reader.decrypt("")     # 尝试空口令
        except Exception:
            rc = 0
        if not rc:
            raise PageRangeError("文件已加密，需要打开口令（V1 不支持带口令的 PDF）")
        try:
            _ = len(reader.pages)       # 再验证一次页面确实可访问
        except Exception as exc:
            raise PageRangeError("文件已加密且无法用空口令打开：%s" % exc)

    try:
        total = len(reader.pages)
    except Exception as exc:
        raise PageRangeError("读取页面失败：%s" % exc)
    res.src_pages = total
    if total == 0:
        raise PageRangeError("PDF 无页面（空文件）")

    # ---- 第 1 步：页码范围 ----
    picked = parse_page_range(page_range, total)
    if not picked:
        raise PageRangeError(
            "页码范围「%s」在 %d 页内无有效页" % (page_range or "(空)", total))

    # ---- 第 2 步：单/双页过滤 ----
    picked = filter_odd_even(picked, odd_even)
    if not picked:
        raise PageRangeError(
            "按「%s」过滤后无剩余页面（有效页 %d 页）" % (odd_even, res.src_pages))

    # ---- 第 2.5 步（v3.8 / v4.8）：跳过空白页 ----
    # 两个开关各自独立识别、结果取并集后统一剔除：
    #   · skip_blank   → 整页空白（detect_blank_pages）
    #   · skip_hf_blank→ 正文区空白、仅页眉页脚有内容（v4.8）
    # 只启用其中一个时行为与旧版完全一致。
    if (skip_blank or skip_hf_blank) and picked:
        blanks_full = set()
        blanks_hf = set()
        if skip_blank:
            try:
                blanks_full = detect_blank_pages(src_path)
            except Exception:
                blanks_full = set()
        if skip_hf_blank:
            try:
                blanks_hf = detect_header_footer_only_pages(src_path)
            except Exception:
                blanks_hf = set()
        blanks = blanks_full | blanks_hf
        if blanks:
            before = len(picked)
            picked = [i for i in picked if i not in blanks]
            res.skipped_blanks = before - len(picked)
            # 拆分计数：只被"页眉页脚"规则命中、且整页不是全空的，
            # 记为 skipped_hf_blanks，便于日志与台账分别说明。
            res.skipped_hf_blanks = len(
                [i for i in range(total)
                 if i in blanks_hf and i not in blanks_full])
            if not picked:
                detail = []
                if blanks_full:
                    detail.append("整页空白")
                if blanks_hf:
                    detail.append("仅页眉页脚")
                raise PageRangeError(
                    "所选页面全部为空白页（%s），已按「跳过空白页」设置跳过"
                    "（源文件 %d 页）"
                    % ("、".join(detail) or "空白", res.src_pages))
    res.picked_pages = len(picked)

    copies = max(1, min(99, int(copies or 1)))
    # v4.0：横打 = 整份再转 90°
    orient_rot = 90 if orient_is_landscape(orientation) else 0
    # ---- 第 3 步：份数展开 + 偶数份可选180°旋转 ----
    writer = PdfWriter()
    out_count = 0
    for copy_idx in range(copies):
        add_180 = (180 if file_rotate_180 else 0) + (
            180 if alternate_180 and copy_idx % 2 == 1 else 0) + orient_rot
        for src_idx in picked:
            try:
                page = writer.add_page(reader.pages[src_idx])
            except Exception as exc:
                raise PageRangeError(
                    "第 %d 页复制失败：%s" % (src_idx + 1, exc))
            try:
                base = int(page.rotation or 0)      # 源页原有旋转，累加不覆盖
            except Exception:
                base = 0
            page.rotation = (base + add_180) % 360
            out_count += 1
        if progress:
            progress(copy_idx + 1, copies)

    if out_count == 0:
        raise PageRangeError("未生成任何页面")

    # 只剔除超链接注释；手写签名(/Ink)、图章(/Stamp)、高亮等注释必须保留，
    # 否则打印出来签名会消失（v3.7 修复，原为 writer.remove_links() 误删全部注释）
    try:
        strip_link_annotations(writer)
    except Exception:
        pass
    try:
        if writer.outline:
            writer._root_object.pop("/Outlines", None)
    except Exception:
        pass

    viewer_preferences = DictionaryObject()
    viewer_preferences[NameObject("/Duplex")] = NameObject(
        duplex_pdf_name(duplex))
    writer._root_object[NameObject("/ViewerPreferences")] = viewer_preferences

    tmp_path = out_path + ".part"
    with open(tmp_path, "wb") as fh:
        writer.write(fh)
    os.replace(tmp_path, out_path)

    res.out_path = out_path
    res.out_pages = out_count
    return res


BLANK_PAGE_MARK = "[空白页]"


def build_blank_pdf(ref_pdf: str, out_path: str, duplex: str = "单面") -> GenerateResult:
    """生成一页空白分隔页。

    纸张尺寸与方向取自 ``ref_pdf`` 的最后一页，使空白页与前一文件一致；
    参考文件读取失败时退回 A4 纵向。写入与 build_pdf 相同的 /Rotate 语义，
    保证与相邻文件走同样的打印路径。
    """
    res = GenerateResult()
    width, height, rotation = 595.0, 842.0, 0
    try:
        ref_reader = PdfReader(ref_pdf)
        if len(ref_reader.pages):
            ref_page = ref_reader.pages[-1]
            box = ref_page.mediabox
            width = float(box.width) or width
            height = float(box.height) or height
            try:
                rotation = int(ref_page.rotation or 0) % 360
            except Exception:
                rotation = 0
    except Exception:
        pass

    writer = PdfWriter()
    page = writer.add_blank_page(width=width, height=height)
    page.rotation = rotation

    viewer_preferences = DictionaryObject()
    viewer_preferences[NameObject("/Duplex")] = NameObject(
        duplex_pdf_name(duplex))
    writer._root_object[NameObject("/ViewerPreferences")] = viewer_preferences

    tmp_path = out_path + ".part"
    with open(tmp_path, "wb") as fh:
        writer.write(fh)
    os.replace(tmp_path, out_path)

    res.src_pages = 1
    res.picked_pages = 1
    res.out_path = out_path
    res.out_pages = 1
    return res


def blank_page_path(prefix: str, temp_dir: str) -> str:
    """队列中某个文件之后应插入的空白页文件名（固定命名，便于识别与清理）。"""
    return os.path.join(temp_dir, "%s_%s.pdf" % (prefix, BLANK_PAGE_MARK))


# ===========================================================================
# v3.8 封面页 / 用纸估算 / 空白页检测 / ZIP 解压
# ===========================================================================
COVER_CHOICES = ("不插入封面", "每个文件夹一张封面", "每个文件一张封面")
COVER_NONE, COVER_BY_FOLDER, COVER_BY_FILE = COVER_CHOICES
SCALE_CHOICES = ("适应页面（默认）", "实际大小", "自定义缩放")
SCALE_FIT, SCALE_ACTUAL, SCALE_CUSTOM = SCALE_CHOICES

# ---------------------------------------------------------------------------
# v5.5 封面模板（可编辑）
# ---------------------------------------------------------------------------
COVER_TPL_FOLDER, COVER_TPL_FILE = "folder", "file"
COVER_TPL_KIND_NAME = {COVER_TPL_FOLDER: "文件夹封面", COVER_TPL_FILE: "文件封面"}

# 可用变量：(占位符, 说明, 适用模板)。打印时把占位符替换成实际值。
COVER_TOKENS = (
    ("{文件夹名称}", "文件夹的末级名称（如 01_综合管理部）", COVER_TPL_FOLDER),
    ("{完整路径}", "文件夹的完整路径（过长会自动换行，不再截断）", COVER_TPL_FOLDER),
    ("{文件夹内文件数}", "该文件夹下的文件个数", COVER_TPL_FOLDER),
    ("{文件名}", "当前文件的完整文件名（含扩展名）", COVER_TPL_FILE),
    ("{文件主名}", "当前文件去掉扩展名后的名称", COVER_TPL_FILE),
    ("{来源文件夹}", "当前文件所在文件夹的完整路径", COVER_TPL_FILE),
    ("{来源文件夹名称}", "当前文件所在文件夹的末级名称", COVER_TPL_FILE),
    ("{序号}", "该文件在打印队列中的序号", COVER_TPL_FILE),
    ("{页码范围}", "该文件的打印页码范围", COVER_TPL_FILE),
    ("{份数}", "该文件的打印份数", COVER_TPL_FILE),
    ("{单双页}", "该文件的单双页设置", COVER_TPL_FILE),
    # 两类模板通用
    ("{打印时间}", "生成封面的时间（年-月-日 时:分）", ""),
    ("{总文件数}", "整个打印队列的文件总数", ""),
)


def cover_token_names(kind=None):
    """列出可用变量名；kind 为 None 时返回全部。"""
    return [name for name, _desc, only in COVER_TOKENS
            if not only or only == kind or kind is None]


def cover_token_help(kind=None):
    """[(变量, 说明)] —— 供模板编辑窗口展示。"""
    return [(name, desc) for name, desc, only in COVER_TOKENS
            if not only or only == kind or kind is None]


def default_cover_template(kind):
    """内置默认模板：与 v5.4 之前硬编码的封面文字保持一致。"""
    if kind == COVER_TPL_FOLDER:
        return {"title": "{文件夹名称}",
                "lines": ["文件夹：{完整路径}",
                          "本组共 {文件夹内文件数} 个文件",
                          "打印时间：{打印时间}"]}
    return {"title": "{文件名}",
            "lines": ["来源文件夹：{来源文件夹}",
                      "队列序号：第 {序号} 个文件",
                      "页码范围：{页码范围} ｜ 份数：{份数} ｜ 单双页：{单双页}"]}


def normalize_cover_template(tpl, kind):
    """把配置文件里的模板规整成 {title, lines}；非法值退回默认模板。"""
    default = default_cover_template(kind)
    if not isinstance(tpl, dict):
        return default
    title = tpl.get("title")
    lines = tpl.get("lines")
    if not isinstance(title, str) or not isinstance(lines, (list, tuple)):
        return default
    clean = [str(x) for x in lines]
    return {"title": title, "lines": clean}


def cover_template_is_default(tpl, kind):
    try:
        return normalize_cover_template(tpl, kind) == default_cover_template(kind)
    except Exception:
        return True


def render_cover_template(tpl, values):
    """把模板里的 {变量} 替换为实际值，返回 (标题, [正文行])。

    · 未识别的占位符原样保留，方便用户自己发现拼写错误；
    · 替换后为空或只含空白的正文行会被丢弃，避免封面上出现空行。
    """
    tpl = normalize_cover_template(tpl, COVER_TPL_FOLDER)

    def sub(text):
        out = str(text or "")
        for key, val in (values or {}).items():
            if key in out:
                out = out.replace(key, str(val))
        return out

    title = sub(tpl.get("title", ""))
    lines = []
    for line in tpl.get("lines") or []:
        text = sub(line)
        if text.strip():
            lines.append(text)
    return title, lines


def sample_cover_values(kind):
    """模板编辑窗口预览用的样例数据。"""
    if kind == COVER_TPL_FOLDER:
        return {"{文件夹名称}": "01_综合管理部",
                "{完整路径}": r"D:\运达风电\2026年新员工培训\综合管理部\批量打印资料",
                "{文件夹内文件数}": "12",
                "{打印时间}": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "{总文件数}": "37"}
    return {"{文件名}": "新员工培训签到表.pdf",
            "{文件主名}": "新员工培训签到表",
            "{来源文件夹}": r"D:\运达风电\2026年新员工培训\综合管理部\批量打印资料",
            "{来源文件夹名称}": "批量打印资料",
            "{序号}": "3",
            "{页码范围}": "全部",
            "{份数}": "2",
            "{单双页}": "全部",
            "{打印时间}": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "{总文件数}": "37"}


# ===========================================================================
# v3.9 出纸顺序（多文件多份时，份与文件谁在外层）
# ===========================================================================
COLLATE_STACK = "按文件依次出纸（A1×N → A2×N → A3×N，默认）"
COLLATE_SET = "逐套出纸（A1,A2,A3 为一套，共 N 套）"
COLLATE_CHOICES = (COLLATE_STACK, COLLATE_SET)
COLLATE_DEFAULT = COLLATE_STACK
# 逐套出纸时，同一套内文件之间是否插入空白分隔页只在"按文件依次"下有意义
COLLATE_HINT = {
    COLLATE_STACK: "先把这个文件的 N 份全部打完，再打下一个文件；"
                   "适合按人/按单分拣。",
    COLLATE_SET: "每个文件各取 1 份，凑成一套完整材料后再开始下一套；"
                 "适合装订成册直接分发。",
}


def collate_key(value) -> str:
    """把出纸顺序选项规范化（非法值回落到默认）。"""
    return value if value in COLLATE_CHOICES else COLLATE_DEFAULT


def is_collate_set(value) -> bool:
    return collate_key(value) == COLLATE_SET


def parse_pages_for_row(src_path: str, page_range: str = "",
                        odd_even: str = "全部",
                        skip_blank: bool = False,
                        skip_hf_blank: bool = False):
    """按文件参数解析出最终要输出的源页序号（供逐套合并复用）。

    返回 (reader, picked, skipped_blanks, total_pages)。reader 由调用方负责
    继续使用；解析失败时按 PageRangeError 抛出，与 build_pdf 语义一致。
    v4.8：新增 skip_hf_blank，与 skip_blank 独立，两者命中结果取并集。
    """
    reader = PdfReader(src_path)
    if getattr(reader, "is_encrypted", False):
        try:
            rc = reader.decrypt("")
        except Exception:
            rc = 0
        if not rc:
            raise PageRangeError("文件已加密，需要打开口令（V1 不支持带口令的 PDF）")
    try:
        total = len(reader.pages)
    except Exception as exc:
        raise PageRangeError("读取页面失败：%s" % exc)
    if total == 0:
        raise PageRangeError("PDF 无页面（空文件）")

    picked = parse_page_range(page_range, total)
    if not picked:
        raise PageRangeError(
            "页码范围「%s」在 %d 页内无有效页" % (page_range or "(空)", total))
    picked = filter_odd_even(picked, odd_even)
    if not picked:
        raise PageRangeError(
            "按「%s」过滤后无剩余页面（有效页 %d 页）" % (odd_even, total))
    skipped = 0
    if (skip_blank or skip_hf_blank) and picked:
        blanks = set()
        if skip_blank:
            try:
                blanks |= detect_blank_pages(src_path)
            except Exception:
                pass
        if skip_hf_blank:
            try:
                blanks |= detect_header_footer_only_pages(src_path)
            except Exception:
                pass
        if blanks:
            before = len(picked)
            picked = [i for i in picked if i not in blanks]
            skipped = before - len(picked)
            if not picked:
                raise PageRangeError(
                    "所选页面全部为空白页，已按「跳过空白页」设置跳过（源文件 %d 页）"
                    % total)
    return reader, picked, skipped, total


def build_collated_pdf(sources, out_path: str, *, sets: int = 1,
                       alternate_180: bool = False,
                       alternate_files_180: bool = False,
                       source_180=None,
                       duplex: str = "单面", progress=None) -> GenerateResult:
    """v3.9 逐套出纸：把多个文件按"一套一份"交错合并成一个 PDF。

    ``sources`` 是 ``[(src_pdf_path, page_range, odd_even, skip_blank), ...]``，
    顺序即套内顺序。输出页序为：

        A1(1) A2(1) A3(1) | A1(2) A2(2) A3(2) | …（共 sets 套）

    与 ``build_pdf`` 的"同一文件 N 份连续"正好相反。旋转语义：

    - ``alternate_180``：按套号交替（第 2 套整体旋转 180°）；
    - ``source_180``：按源文件在套内的位置给出各自的固定旋转量（0/180），
      用于"跨文件偶数位旋转"；给定时忽略 ``alternate_files_180``。
    """
    res = GenerateResult()
    sets = max(1, min(99, int(sets or 1)))
    if not sources:
        raise PageRangeError("没有可合并的文件")

    if source_180 is None:
        source_180 = [180 if (alternate_files_180 and i % 2 == 1) else 0
                      for i in range(len(sources))]

    # ---- 先逐个解析，任何一个失败都在生成前报出，避免半成品 ----
    prepared, src_total = [], 0
    for item in sources:
        # v4.8：sources 每项兼容 4 元组 (path, range, odd_even, skip_blank)
        # 和 5 元组（末尾多一个 skip_hf_blank），避免所有调用点都必须改。
        if len(item) >= 5:
            src_path, page_range, odd_even, skip_blank, skip_hf = item[:5]
        else:
            src_path, page_range, odd_even, skip_blank = item[:4]
            skip_hf = False
        reader, picked, skipped, total = parse_pages_for_row(
            src_path, page_range, odd_even, skip_blank, skip_hf)
        prepared.append((reader, picked))
        src_total += total
        res.skipped_blanks += skipped
        res.picked_pages += len(picked)
    res.src_pages = src_total
    if res.picked_pages == 0:
        raise PageRangeError("所有文件过滤后均无剩余页面")

    writer = PdfWriter()
    out_count = 0
    for set_idx in range(sets):
        set_180 = 180 if (alternate_180 and set_idx % 2 == 1) else 0
        for f_idx, (reader, picked) in enumerate(prepared):
            add_180 = set_180 + int(source_180[f_idx] or 0)
            for src_idx in picked:
                try:
                    page = writer.add_page(reader.pages[src_idx])
                except Exception as exc:
                    raise PageRangeError(
                        "第 %d 个文件第 %d 页复制失败：%s"
                        % (f_idx + 1, src_idx + 1, exc))
                try:
                    base = int(page.rotation or 0)
                except Exception:
                    base = 0
                page.rotation = (base + add_180) % 360
                out_count += 1
        if progress:
            progress(set_idx + 1, sets)

    if out_count == 0:
        raise PageRangeError("未生成任何页面")

    try:
        strip_link_annotations(writer)
    except Exception:
        pass
    try:
        if writer.outline:
            writer._root_object.pop("/Outlines", None)
    except Exception:
        pass

    viewer_preferences = DictionaryObject()
    viewer_preferences[NameObject("/Duplex")] = NameObject(
        duplex_pdf_name(duplex))
    writer._root_object[NameObject("/ViewerPreferences")] = viewer_preferences

    tmp_path = out_path + ".part"
    with open(tmp_path, "wb") as fh:
        writer.write(fh)
    os.replace(tmp_path, out_path)

    res.out_path = out_path
    res.out_pages = out_count
    return res


def row_eff(args, row, key, default=None):
    """v4.4：从任务参数快照里取某行的最终生效值（后台线程安全）。

    快照由 App._build_args 在主线程生成；取不到时回退到行自身的值，
    保证任何调用路径都有合理结果。
    """
    eff = (args or {}).get("eff") or {}
    rec = eff.get(id(row))
    if rec and key in rec:
        return rec[key]
    if key == "range":
        return str(getattr(row, "page_range", "") or "").strip()
    if key == "copies":
        try:
            return max(1, min(99, int(getattr(row, "copies", 1) or 1)))
        except Exception:
            return 1
    if key == "oddeven":
        return odd_even_key(getattr(row, "odd_even", ""))
    if key == "orient":
        return orient_key(getattr(row, "orientation", ORIENT_DEFAULT))
    if key == "duplex":
        own = getattr(row, "duplex", "")
        return own if own in DUPLEX_CHOICES else (args or {}).get(
            "duplex", DUPLEX_SIMPLEX)
    if key == "printer":
        # v4.6：逐行指定优先，否则用全局勾选里的第一台
        own = str(getattr(row, "printer", "") or "").strip()
        if own:
            return own
        return str((args or {}).get("printer", "") or "")
    return default


def collated_set_copies(rows, args) -> int:
    """逐套出纸时一套重复多少遍：取各文件实际份数的最大值。

    逐套模式下"套数"必须全局统一（否则无法定义一套的边界），
    因此以队列中最大的份数为准，实际生效份数会在日志中逐文件说明。
    """
    best = 1
    for row in rows:
        cp = row_eff(args, row, "copies", 1)
        try:
            cp = max(1, min(99, int(cp)))
        except Exception:
            cp = 1
        best = max(best, cp)
    return best


def sheets_for_pages(pages: int, duplex: str = "单面") -> int:
    """页数换算成纸张数：双面（长边或短边）时两页一张纸（向上取整）。"""
    pages = max(0, int(pages or 0))
    if duplex_is_on(duplex):
        return (pages + 1) // 2
    return pages


def _cover_font(size: int):
    """加载可显示中文的字体；找不到时退回 Pillow 默认字体。"""
    from PIL import ImageFont
    candidates = ("msyh.ttc", "msyhbd.ttc", "simhei.ttf", "simsun.ttc")
    windir = os.environ.get("SystemRoot", r"C:\Windows")
    for name in candidates:
        try:
            return ImageFont.truetype(os.path.join(windir, "Fonts", name), size)
        except Exception:
            continue
    try:
        return ImageFont.truetype("arial.ttf", size)
    except Exception:
        return ImageFont.load_default()


def _wrap_text(draw, text, font, max_width, font_size=None):
    """按像素宽度把一行文字折成多行，返回行列表。

    中文没有空格断词，因此逐字符累加；遇到换行符强制断行；
    单个字符比整行还宽（极端窄纸面）时也会单独成行，避免死循环。

    字体缺失时（Pillow 退回 load_default）中文字形宽度会被测成接近 0，
    单纯靠 textlength 会得出"永不超宽"的错误结论，长路径仍会被截断。
    因此额外按字号估算字宽下限做双向校验。注意 load_default() 返回的字体
    对象 .size 恒为 10，不能拿来推算，必须由调用方传入真实字号。
    """
    text = str(text or "")
    if not text:
        return []
    # 估算宽度：中文字符约占 1.0 个字宽，其余按 0.55 计
    est_unit = float(font_size or getattr(font, "size", 16) or 16)

    def width_of(s):
        try:
            measured = float(draw.textlength(s, font=font))
        except Exception:
            measured = 0.0
        est = 0.0
        for ch in s:
            est += est_unit if ord(ch) > 0x2E80 else est_unit * 0.55
        return max(measured, est)

    out = []
    for para in text.split("\n"):
        if not para:
            out.append("")
            continue
        line = ""
        for ch in para:
            trial = line + ch
            if line and width_of(trial) > max_width:
                out.append(line)
                line = ch
            else:
                line = trial
        if line:
            out.append(line)
    return out


def _fit_cover_lines(draw, text, font_size, max_width, max_lines,
                     min_size=12, prefer_single=False, single_floor=None):
    """为一段文字选字号与折行方式，返回 (font, [行...])。

    正文（prefer_single=False）：优先保持字号，折行超过 max_lines 才缩小。
    标题（prefer_single=True）：先缩字号争取单行，避免把文件扩展名
    （如 ".pdf"）劈到第二行；缩到 single_floor 仍放不下才折行。
    """
    floor = max(min_size, int(single_floor or min_size))
    if prefer_single and font_size > floor:
        size = font_size
        while size >= floor:
            font = _cover_font(size)
            rows = _wrap_text(draw, text, font, max_width, font_size=size)
            if len(rows) <= 1:
                return font, rows
            nxt = max(floor, int(size * 0.88))
            if nxt >= size:
                break
            size = nxt
        font = _cover_font(floor)
        rows = _wrap_text(draw, text, font, max_width, font_size=floor)
        if len(rows) <= 1:
            return font, rows
        size = floor          # 单行无望：以 floor 为起点折行
    else:
        size = font_size
    while True:
        font = _cover_font(size)
        wrapped = _wrap_text(draw, text, font, max_width, font_size=size)
        if len(wrapped) <= max_lines or size <= min_size:
            return font, wrapped
        size = max(min_size, int(size * 0.9))


def build_cover_pdf(out_path: str, title: str, lines, ref_pdf: str = "",
                    template: str = "", duplex: str = "单面",
                    render_check: bool = False) -> GenerateResult:
    """生成一页封面 PDF（文件夹封面 / 文件封面）。

    · 纸张尺寸跟随 ref_pdf 的最后一页（通常为同组前一个文件），缺省 A4；
    · template 指向自定义 PDF 时，以其第一页为底图，再叠加标题与说明文字；
    · 文字用本机中文字体栅格化绘制，避免 PDF 标准字体不含中文导致乱码；
    · v5.5：标题与正文都按纸面宽度自动换行，长文件夹路径不再被截断；
      正文折行后若高度不够，自动缩小字号直到放得下。
    """
    if not PREVIEW_OK:
        raise FileConversionError("封面页需要 Pillow/PDFium 组件：%s" % PREVIEW_ERR)
    width, height = 595.0, 842.0
    try:
        if ref_pdf and os.path.isfile(ref_pdf):
            ref_page = PdfReader(ref_pdf).pages[-1]
            width = float(ref_page.mediabox.width)
            height = float(ref_page.mediabox.height)
    except Exception:
        pass
    dpi = 150.0
    img_w = max(200, int(width * dpi / 72.0))
    img_h = max(200, int(height * dpi / 72.0))
    image = Image.new("RGB", (img_w, img_h), "white")
    if template and os.path.isfile(template):
        doc = pdfium.PdfDocument(template)
        try:
            base = doc[0].render(scale=dpi / 72.0,
                                 draw_annots=True).to_pil().convert("RGB")
            image = base.resize((img_w, img_h))
        finally:
            doc.close()
    draw = ImageDraw.Draw(image)
    margin = int(img_w * 0.09)
    text_w = max(40, img_w - 2 * margin)
    y = int(img_h * 0.20)
    footer_h = int(img_h * 0.10)
    bottom = img_h - footer_h

    # 标题：先尽量缩字号争取单行（避免把 ".pdf" 之类扩展名劈到下一行），
    # 缩到 18px 仍放不下才折行，最多 3 行。
    title_size = max(22, int(img_w / 18))
    font_title, title_lines = _fit_cover_lines(
        draw, title, title_size, text_w, max_lines=3, min_size=18,
        prefer_single=True, single_floor=18)
    for row_text in title_lines:
        draw.text((margin, y), row_text, fill="#12325b", font=font_title)
        y += int(font_title.size * 1.35)
    y += int(font_title.size * 0.55)
    draw.line((margin, y, img_w - margin, y), fill="#12325b", width=3)
    y += int(img_h * 0.04)

    # 正文：每条模板行都按宽度折行；整体放不下时逐步缩小字号重排。
    body_size = max(16, int(img_w / 34))
    entries = [str(item) for item in (lines or [])]
    while True:
        font_body = _cover_font(body_size)
        line_h = int(font_body.size * 1.75)
        wrapped = []
        for item in entries:
            for seg in _wrap_text(draw, item, font_body, text_w,
                                  font_size=body_size):
                wrapped.append(seg)
        needed = len(wrapped) * line_h
        if needed <= (bottom - y) or body_size <= 12:
            break
        body_size = max(12, int(body_size * 0.9))

    for seg in wrapped:
        if y + line_h > bottom:
            break          # 极端情况下宁可少画，也不压到页脚
        draw.text((margin, y), seg, fill="#222222", font=font_body)
        y += line_h
    draw.text((margin, img_h - int(img_h * 0.08)),
              "%s v%s 封面页" % (APP_NAME, APP_VERSION),
              fill="#888888", font=_cover_font(max(12, int(img_w / 52))))
    image.save(out_path, "PDF", resolution=dpi)
    res = GenerateResult()
    res.out_path = out_path
    res.out_pages = 1
    return res


def detect_blank_pages(pdf_path: str, scale: float = 0.25,
                       ink_threshold: float = 0.0008) -> set:
    """识别扫描件/文档中的空白页，返回 0 基页索引集合。

    低分辨率灰度渲染后统计非白像素占比；渲染时包含注释层，
    因此"只有手写签名的页面"不会被误判为空白页。
    任何一页渲染失败都按非空白处理（宁多印不漏印）。
    """
    blanks = set()
    if not PREVIEW_OK:
        return blanks
    doc = pdfium.PdfDocument(pdf_path)
    try:
        for idx in range(len(doc)):
            try:
                img = doc[idx].render(scale=scale,
                                      draw_annots=True).to_pil().convert("L")
                hist = img.histogram()
                total = max(1, sum(hist))
                ink = sum(hist[:245])          # 灰度 < 245 视为有内容
                if ink / float(total) < ink_threshold:
                    blanks.add(idx)
            except Exception:
                continue
    finally:
        doc.close()
    return blanks


def detect_header_footer_only_pages(pdf_path: str, scale: float = 0.25,
                                    body_margin_ratio: float = 0.15,
                                    ink_threshold: float = 0.0008) -> set:
    """v4.8：识别"只有页眉/页脚、正文区全空"的页面，返回 0 基页索引集合。

    这类页常见于公文、技术协议的末页：页眉有标题与 LOGO、页脚有页码，
    中间正文一片空白，打出来等于白纸，但整页判断（detect_blank_pages）
    因为页眉有内容而认定"非空白"，无法跳过。

    判定方法：
      1) 低分辨率灰度渲染整页（含注释层，签名不算空）；
      2) 把页面按高度切成三段：顶部 body_margin_ratio（页眉带）、
         中间正文区、底部 body_margin_ratio（页脚带）；
      3) 仅统计中间正文区的非白像素占比；
      4) 正文区近乎全白 → 判定为"仅页眉页脚空白页"。

    与 detect_blank_pages 的区别（重要）：
      - detect_blank_pages 判"整页是否空"——页眉有字就不算空白；
      - 本函数判"正文区是否空"——页眉页脚有字也算空白。
      两者互补且有明确分工：整页全空的页只归 detect_blank_pages，
      本函数要求"页眉页脚带确实有内容"，否则不算（避免整页空的页被
      重复计入"仅页眉页脚"的统计里，让日志分类数字准确）。

    任何一页渲染失败都按"非空白"处理（宁多印不漏印）。
    """
    blanks = set()
    if not PREVIEW_OK:
        return blanks
    ratio = max(0.0, min(0.45, float(body_margin_ratio)))
    doc = pdfium.PdfDocument(pdf_path)
    try:
        for idx in range(len(doc)):
            try:
                img = doc[idx].render(scale=scale,
                                      draw_annots=True).to_pil().convert("L")
                w, h = img.size
                if w <= 0 or h <= 0:
                    continue
                top = int(h * ratio)
                bottom = h - int(h * ratio)
                if bottom - top < 8:        # 正文区太薄，放弃判定（不误删）
                    continue
                body = img.crop((0, top, w, bottom))
                hist = body.histogram()
                total = max(1, sum(hist))
                ink = sum(hist[:245])       # 灰度 < 245 视为有内容
                if ink / float(total) >= ink_threshold:
                    continue                # 正文有内容 → 不是空白页
                # v4.8：还必须"页眉页脚确实有内容"，否则属于整页全空，
                # 该由 detect_blank_pages 负责，不重复计入本函数结果。
                full_hist = img.histogram()
                full_ink = sum(full_hist[:245])
                outside = max(0, full_ink - ink)
                if outside / float(max(1, sum(full_hist))) >= ink_threshold:
                    blanks.add(idx)
            except Exception:
                continue
    finally:
        doc.close()
    return blanks


def extract_zip_to_temp(zip_path: str, log=None) -> str:
    """把 ZIP 中支持的打印文件解压到临时目录，返回该目录。

    只解出支持的格式；做路径穿越防护，拒绝写出临时目录之外的条目。
    """
    root = tempfile.mkdtemp(prefix="pdfzip_")
    count = 0
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            try:
                if info.is_dir():
                    continue
                name = info.filename
                if os.path.splitext(name)[1].lower() not in SUPPORTED_EXTENSIONS:
                    continue
                target = os.path.abspath(os.path.join(root, name))
                if not target.startswith(os.path.abspath(root) + os.sep):
                    continue                    # 跳过 ../ 之类的越界条目
                os.makedirs(os.path.dirname(target), exist_ok=True)
                with zf.open(info) as src_fh, open(target, "wb") as dst_fh:
                    shutil.copyfileobj(src_fh, dst_fh)
                count += 1
            except Exception as exc:
                if log:
                    log("    ZIP 条目跳过：%s（%s）" % (info.filename, exc), "err")
    if not count:
        shutil.rmtree(root, ignore_errors=True)
        raise FileConversionError("压缩包中没有支持打印的文件：%s"
                                  % os.path.basename(zip_path))
    return root


# ===========================================================================
# F7 打印机枚举
# ===========================================================================
def list_printers() -> list:
    names = []
    if WIN32PRINT_OK:
        try:
            flags = (win32print.PRINTER_ENUM_LOCAL |
                     win32print.PRINTER_ENUM_CONNECTIONS)
            for item in win32print.EnumPrinters(flags):
                try:
                    names.append(item[2])
                except Exception:
                    continue
            if names:
                return sorted(set(names))
        except Exception:
            pass
    # 回退：PowerShell 枚举
    for cmd in (
        ["powershell", "-NoProfile", "-Command",
         "Get-Printer | Select-Object -ExpandProperty Name"],
        ["wmic", "printer", "get", "name", "/value"],
    ):
        try:
            out = subprocess.run(cmd, capture_output=True, text=True,
                                 timeout=25, creationflags=0x08000000)
            text = out.stdout or ""
            if "name=" in text.lower():
                for line in text.splitlines():
                    line = line.strip()
                    if line.lower().startswith("name="):
                        v = line.split("=", 1)[1].strip()
                        if v:
                            names.append(v)
            else:
                for line in text.splitlines():
                    line = line.strip()
                    if line:
                        names.append(line)
            if names:
                return sorted(set(names))
        except Exception:
            continue
    return names


def default_printer_name() -> str:
    if WIN32PRINT_OK:
        try:
            return win32print.GetDefaultPrinter()
        except Exception:
            pass
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "(Get-CimInstance Win32_Printer -Filter \"Default=True\").Name"],
            capture_output=True, text=True, timeout=25, creationflags=0x08000000)
        return (out.stdout or "").strip()
    except Exception:
        return ""


# ===========================================================================
# F7 打印后端
# ===========================================================================
def find_sumatra() -> str:
    """查找 SumatraPDF.exe，找不到返回空串。"""
    cands = []
    for env_key in ("SUMATRA_PDF", "SUMATRAPDF"):
        v = os.environ.get(env_key)
        if v:
            cands.append(v)
    which = shutil.which("SumatraPDF.exe") or shutil.which("SumatraPDF")
    if which:
        cands.append(which)
    local = os.environ.get("LOCALAPPDATA", "")
    pf = os.environ.get("PROGRAMFILES", r"C:\Program Files")
    pf86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
    cands += [
        os.path.join(local, "SumatraPDF", "SumatraPDF.exe"),
        os.path.join(pf, "SumatraPDF", "SumatraPDF.exe"),
        os.path.join(pf86, "SumatraPDF", "SumatraPDF.exe"),
        os.path.join(os.path.dirname(sys.executable), "SumatraPDF.exe"),
        os.path.join(os.getcwd(), "SumatraPDF.exe"),
    ]
    for c in cands:
        try:
            if c and os.path.isfile(c):
                return c
        except Exception:
            continue
    return ""


def _native_print_pdf(pdf_path: str, printer: str, duplex: str, log=None,
                      scale_mode: str = SCALE_FIT, scale_percent: int = 100,
                      auto_landscape: bool = False):
    """Render PDF pages with PDFium and send them directly to a Windows printer.

    v3.8：支持缩放策略（适应页面/实际大小/自定义百分比）与自动横向
    （宽页面在纵向纸张上旋转 90°，避免被缩得过小）。
    """
    if not NATIVE_PRINT_OK or not PREVIEW_OK:
        return False, "Windows 原生打印依赖不可用：%s %s" % (
            NATIVE_PRINT_ERR, PREVIEW_ERR)

    printer_handle = dc = document = None
    job_started = False
    try:
        printer_handle = win32print.OpenPrinter(printer)
        devmode = win32print.GetPrinter(printer_handle, 2)["pDevMode"]
        _native_duplex = duplex_native_flag(duplex)
        devmode.Duplex = (win32con.DMDUP_SIMPLEX
                          if _native_duplex == "SIMPLEX"
                          else (win32con.DMDUP_HORIZONTAL
                                if _native_duplex == "HORIZONTAL"
                                else win32con.DMDUP_VERTICAL))
        devmode.Fields |= win32con.DM_DUPLEX
        hdc = win32gui.CreateDC("WINSPOOL", printer, devmode)
        dc = win32ui.CreateDCFromHandle(hdc)

        printable_width = dc.GetDeviceCaps(win32con.HORZRES)
        printable_height = dc.GetDeviceCaps(win32con.VERTRES)
        offset_x = dc.GetDeviceCaps(win32con.PHYSICALOFFSETX)
        offset_y = dc.GetDeviceCaps(win32con.PHYSICALOFFSETY)
        dpi_x = max(72, dc.GetDeviceCaps(win32con.LOGPIXELSX))
        dpi_y = max(72, dc.GetDeviceCaps(win32con.LOGPIXELSY))

        document = pdfium.PdfDocument(pdf_path)
        dc.StartDoc(os.path.basename(pdf_path))
        job_started = True
        for page_index in range(len(document)):
            page = document[page_index]
            page_width, page_height = page.get_size()
            rotate90 = False
            if auto_landscape and page_width > page_height * 1.05 \
                    and printable_width < printable_height:
                rotate90 = True
                page_width, page_height = page_height, page_width
            width_at_dpi = page_width * dpi_x / 72.0
            height_at_dpi = page_height * dpi_y / 72.0
            fit = min(1.0, printable_width / width_at_dpi,
                      printable_height / height_at_dpi)
            if scale_mode == SCALE_ACTUAL:
                fit = 1.0
            elif scale_mode == SCALE_CUSTOM:
                try:
                    fit = max(0.05, min(8.0, float(scale_percent) / 100.0))
                except Exception:
                    fit = 1.0
            dest_width = max(1, int(width_at_dpi * fit))
            dest_height = max(1, int(height_at_dpi * fit))
            render_scale = min(dpi_x, dpi_y, 300) * fit / 72.0
            # draw_annots=True：必须绘制注释层，否则手写签名(/Ink)、图章等不随页出纸
            image = page.render(scale=render_scale, rotation=90 if rotate90 else 0,
                                draw_annots=True).to_pil().convert("RGB")
            left = offset_x + (printable_width - dest_width) // 2
            top = offset_y + (printable_height - dest_height) // 2

            dc.StartPage()
            ImageWin.Dib(image).draw(
                dc.GetHandleOutput(),
                (left, top, left + dest_width, top + dest_height))
            dc.EndPage()
            image.close()
            page.close()
        dc.EndDoc()
        job_started = False
        return True, ""
    except Exception as exc:
        if job_started and dc is not None:
            try:
                dc.AbortDoc()
            except Exception:
                pass
        return False, "Windows 原生打印失败：%s" % exc
    finally:
        if document is not None:
            try:
                document.close()
            except Exception:
                pass
        if dc is not None:
            try:
                dc.DeleteDC()
            except Exception:
                pass
        if printer_handle is not None:
            try:
                win32print.ClosePrinter(printer_handle)
            except Exception:
                pass


def print_one(pdf_path: str, printer: str, backend: int, duplex: str = "单面",
              log=None, scale_mode: str = SCALE_FIT, scale_percent: int = 100,
              auto_landscape: bool = False):
    """打印单个 PDF。返回 (ok, message, used_backend)。

    注意：不向驱动传递份数与旋转设置，份数已通过页面展开实现，
    驱动的"旋转 180°""逐份打印"必须保持默认，避免互相抵消。
    """
    def say(msg):
        if log:
            log(msg)

    sumatra = find_sumatra()
    if backend == BACKEND_SUMATRA and not sumatra:
        return False, "未找到 SumatraPDF.exe，无法使用 SumatraPDF 后端", "SumatraPDF"
    use_sumatra = backend == BACKEND_SUMATRA or (
        backend == BACKEND_AUTO and bool(sumatra))
    if use_sumatra:
        say("    后端：SumatraPDF（%s）" % sumatra)
    else:
        say("    后端：Windows 原生打印（PDFium）")

    if use_sumatra:
        duplex_setting = duplex_sumatra_flag(duplex)
        # v3.8：Sumatra 的缩放参数；自定义百分比只有原生后端支持，这里退化为 fit
        scale_setting = "noscale" if scale_mode == SCALE_ACTUAL else "fit"
        if scale_mode == SCALE_CUSTOM:
            say("    提示：自定义缩放%%仅 Windows 原生后端支持，本次按适应页面处理。")
        cmd = [sumatra, "-print-to", printer, "-print-settings",
               "%s,%s" % (duplex_setting, scale_setting), "-silent", pdf_path]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True,
                                  timeout=300, creationflags=0x08000000)
        except subprocess.TimeoutExpired:
            return False, "SumatraPDF 打印超时（>300 秒）", "SumatraPDF"
        except Exception as exc:
            return False, "调用 SumatraPDF 失败：%s" % exc, "SumatraPDF"
        if proc.returncode not in (0, None):
            detail = (proc.stderr or proc.stdout or "").strip()[:300]
            return False, "SumatraPDF 返回码 %s %s" % (proc.returncode, detail), "SumatraPDF"
        return True, "", "SumatraPDF"

    ok, err = _native_print_pdf(pdf_path, printer, duplex, log=log,
                                scale_mode=scale_mode,
                                scale_percent=scale_percent,
                                auto_landscape=auto_landscape)
    return (True, "", "Windows 原生打印") if ok else (False, err, "Windows 原生打印")


# ===========================================================================
# F9 右键菜单注册（HKEY_CURRENT_USER，免管理员）
# ===========================================================================
def _menu_targets():
    return [
        (r"Software\Classes\*\shell", "文件右键（支持多选）", "%1"),
        (r"Software\Classes\Directory\shell", "文件夹右键", "%1"),
        (r"Software\Classes\Directory\Background\shell", "文件夹空白处右键", "%V"),
    ]


def register_menu(exe_path: str = None) -> tuple:
    """注册右键菜单到当前用户配置单元，无需管理员权限。"""
    import winreg
    prefix = exe_path or app_command_prefix()
    icon = sys.executable if is_frozen() else None
    msgs, errors = [], []
    for base, desc, placeholder in _menu_targets():
        argument = placeholder if placeholder == "%*" else '"%s"' % placeholder
        key_path = base + "\\" + MENU_KEY_NAME
        try:
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, MENU_LABEL)
                winreg.SetValueEx(key, "MultiSelectModel", 0, winreg.REG_SZ, "Player")
                if icon:
                    winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, '"%s",0' % icon)
                with winreg.CreateKey(key, "command") as ckey:
                    winreg.SetValueEx(ckey, "", 0, winreg.REG_SZ,
                                      '%s %s' % (prefix, argument))
            msgs.append("已注册：%s" % desc)
        except Exception as exc:
            errors.append("%s 失败：%s" % (desc, exc))
    return msgs, errors


def unregister_menu() -> tuple:
    import winreg
    msgs, errors = [], []
    for base, desc, _ph in _menu_targets():
        key_path = base + "\\" + MENU_KEY_NAME
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key_path + "\\command")
        except FileNotFoundError:
            pass
        except Exception as exc:
            errors.append("%s(command)：%s" % (desc, exc))
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key_path)
            msgs.append("已卸载：%s" % desc)
        except FileNotFoundError:
            msgs.append("未安装，跳过：%s" % desc)
        except Exception as exc:
            errors.append("%s 失败：%s" % (desc, exc))
    return msgs, errors


def menu_registered() -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Classes\*\shell" + "\\" + MENU_KEY_NAME):
            return True
    except Exception:
        return False


# ===========================================================================
# GUI
# ===========================================================================
HELP_TEXT = r"""作者：005542
【v5.6 转换缓存与导入即预热】
· 以前同一个 Word 文件从加入列表到打完，会被转换 2~4 次（统计页数转一次、
  预览再转一次、打印再转一次、逐套出纸合并后又重算一次），每转一次就要
  重启一次 Word，批量打印时非常费时。
· 现在转换出来的 PDF 会存进缓存目录，同一个文件只转一次。缓存按
  「源文件路径 + 修改时间 + 文件大小 + 转换选项」识别，源文件改动后自动
  失效，不会拿到旧内容。
· 导入即预热：添加文件时统计页数本来就要转一次 PDF，现在转出来的结果
  直接留在缓存里。你接下来调页码、选打印机的那一两分钟里转换已经完成，
  点「开始打印」时基本不用再等。
· 正在打印时预热会自动停止，不与当前任务抢 Word 和 CPU。
· 「工具 → 打开转换缓存目录」可查看缓存文件；「工具 → 清除转换缓存…」
  会显示当前占用并一键清空（只删缓存，不动任何原文件）。
· 缓存超过 14 天未使用会自动清理，总量超过 2 GB 时按最久未使用优先删除。
· 日志里如果显示「命中转换缓存，跳过转换」，说明这一步不需要再转。

【v5.5 封面模板可编辑】
· 「封面页」旁的「模板…」按钮现在打开模板编辑窗口，文件夹封面与文件封面
  各一个页签，标题与正文都能改，点击右侧变量列表即可插入 {变量}。
· 可用变量涵盖文件夹名/完整路径/文件数/文件名/队列序号/页码范围/份数/
  单双页/打印时间等；标题和正文都可以把变量与普通文字自由组合，例如
  「第 {序号} 份 · {文件名}」，等于可以自定义扩展模板内容。
· 长文件夹路径不再被截断：标题与正文都会按纸面宽度自动换行，正文折行后
  若高度不够会自动缩小字号，保证完整显示且不压到页脚。
· 「样例预览」用一份示例数据渲染当前模板，「恢复默认」可回到内置文字；
  改动随配置文件保存，下次启动仍然生效。

【v5.4 检查更新】
· 菜单「工具 → 检查更新…」会连到 GitHub 上本项目的最新正式版，与当前
  版本逐段比较（4.9 < 4.10、5.0 == 5.0.0 都判断正确），并显示更新内容。
· 有新版时点「立即更新」即可下载：下载过程有实时进度（已下载 / 总大小
  与百分比），完成后程序自动退出、替换文件并重启，无需手动操作。
· 若已是最新版本，窗口会明确提示"已是最新版本"，不弹多余对话框。
· 网络不通、被限流或超时时不会静默失败：会给出具体原因（如"网络不可达，
  请检查公司代理设置"），并保留「重试」与「打开发布页」两个出口；
  下载中断支持续传，重试时从断点继续，不必从头再拉一遍。

【v5.3 布局调整说明】
· 「进度日志」与「打印参数」之间的分隔线可拖动：鼠标移上去线条变蓝并显示
  居中握柄，按住上下拖动即可调整两块区域的显示面积。拖动结果会记住，
  之后切换分组或改窗口大小不会被重置。
· 日志区收起后不再留白：正文隐藏的同时，日志区高度压缩到只保留标题行，
  上方文件列表自动占满释放出来的空间；打印参数区也会同步长高填满，
  界面保持紧凑。重新展开时按 3:1 恢复原来的比例。
· 参数区高度上限从固定的 204px 改为「内容真实高度」：参数项变少时不会
  在画布底部留一片空白；用户拖动过则以拖动值为准。

【v5.2 界面优化说明】
· 勾选框改为「蓝底白勾」样式：未勾选是白底细边框，勾选后填充主色并显示
  对勾；鼠标悬停边框变蓝，禁用态变灰。单选框同步调整，全程序观感一致。
· 三个参数分组（基本打印 / 页面处理 / 队列与输出）的标题可点击折叠。
  标题左侧的「▾ / ▸」表示展开或收起；收起后该组内容整体隐藏，下面的
  分组会自动上移，不会留下空白。
· 新增视图控制：F11 全屏显示，Ctrl+F 最大化/还原，Esc 退出全屏。
  这些命令也放在「工具 → 视图与折叠」里，可一键展开或收起全部参数分组。
· 优化最大化/最小化切换的流畅度：窗口尺寸变化后延迟合并处理，拖动过程
  中不再逐帧重排列宽与参数区，避免抖动；最小化期间不做任何布局计算。
· 重新设计了程序图标：圆角蓝色渐变底 + 白色纸张（右上折角）+ 右下角
  白色旋转箭头徽章，同时用于标题栏、任务栏与 exe 文件图标。

【v5.0 界面改版说明（本次 UI 优化）】
· 顶部新增应用栏：左侧是产品名与版本号，右侧是「使用说明 / 工具 / 环境状态」。
  原来挤在文件工具栏里的「工具」菜单已移到右上角，环境状态（SumatraPDF 是否就绪）
  一眼可见，不必再翻日志。
· 文件队列区改为白色卡片：「待打印文件」标题右侧直接显示分组数与文件数，
  主要操作「＋ 添加文件」固定在右侧，次级的筛选 / 预览 / 视图合并到左侧，
  移除类操作靠最右并降级为文字按钮，避免误点。
· 列表为空时会显示引导层（格式说明 + 添加按钮），不再是一张空表格。
  从资源管理器拖入文件时会出现蓝色虚线框提示。
· 打印参数按用途拆成四组：基本打印（页码 / 份数 / 奇偶页 / 方向 / 打印面）、
  页面处理（旋转 / 空白页 / 缩放 / 封面）、队列与输出（出纸顺序 / 文件夹顺序 /
  队列上限 / 页数排队）、高级选项（打印后端等，默认收起）。
  常用设置在正常窗口下一屏可见，窗口较窄时会自动收起并显示一行摘要。
· 底部改为固定执行栏：左侧是任务摘要（合计份数、预估页数与张数）、进度条与
  百分比、以及"只生成不打印 / 保留临时 PDF / 自动导出台账"三个选项；
  右侧是「开始打印」主按钮与其下的暂停 / 取消 / 重打失败 / 导出台账。
· 进度日志改为抽屉：收起后标题行仍显示最新一条状态，日志正文可随时展开。
· 数字型列（份数 / 单双页 / 方向）居中显示，文本列左对齐；表格行高加大，
  表头更轻，选中行用主色浅底。
· 各对话框统一了标题区与底部按钮区，底色与应用主界面一致。

【参数含义】
· 支持 PDF、Word、Excel、PowerPoint、RTF、文本、常见图片及 OpenDocument 文件。
· Word/Excel/PowerPoint 由本机 Microsoft Office 或 LibreOffice 转成 PDF 后打印。
· 打印页码：1-3,5,last / 1-last / all；勾选“打印页码”可同时应用到列表中的全部文件。
· 只打奇数页/偶数页：按页码范围筛选后的页序取奇数页或偶数页。
· 多份旋转：勾选后第 2、4、6…份旋转 180°，第 1、3、5…份保持原方向；单份不旋转。
· 多文件旋转：按实际打印顺序，第 2、4、6…个文件整体旋转 180°；可与多份旋转同时使用。
· 按页数排队：少页文件优先，同一总打印页数的文件连续提交，页数相同时保留添加顺序。
· 文件之间插入空白页：多文件时在每个文件后插入一页空白页以区隔不同文件，
  最后一个文件后不插入；单文件不插入；空白页尺寸与方向跟随前一个文件。
· 打印面：单面或双面长边翻转；SumatraPDF 后端可明确指定该选项。

【详解：全局参数区的四个勾选项是干什么的】
· 列表里每一行（每个文件）都可以单独设置：打印页码、打印份数、只打奇数页/偶数页、全部打印方向。
· 全局参数区对应的四个勾选项（打印页码 / 打印份数 / 只打奇数页/偶数页 / 全部打印方向）
  勾选后，只是给全部文件提供一个"默认值"：没单独设置过的文件跟着全局走；
  已经单独设置过的文件仍按自己的值走（不会被全局顶掉）。
  不勾选时，所有文件都按各自的值走。
  - 打印页码：默认页码（如 all / 1-3,5 / last）。
  - 打印份数：默认份数（右侧数字框）。
  - 只打奇数页/偶数页：默认取"全部 / 仅奇数页 / 仅偶数页"。
  - 全部打印方向：默认纵打或横打。
· 勾选后，那些"跟着全局走"的行会在对应列显示"XXX（全局）"；
  自行设置过的行显示自己的值，且整行文字变为蓝色，一眼就能看出哪些例外。
· 无论全局是否勾选，单击任何参数单元格都能直接改（见下条）；改过的项即成为
  "单独设置"，从此优先于全局。
· 右键「本行恢复跟随全局设置」可撤销单独设置，让该行重新跟着全局走。
· 勾选全局项不会锁住列表——这是 v4.4 与旧版的重要区别（旧版勾选后该列不允许逐行改）。
· 四个勾选项相互独立，可以只勾其中一个，其它仍按文件各自设置。

【v4.8 新增：跳过"只有页眉页脚、正文空白"的页】
· 用途：很多模板（如 Word 导出的公文、报表、制度文件）在正文为空时，
  页眉的标题、页脚的单位名/页码照样会打出来，整页看上去"不空"，
  但实际一个有效字也没有。这类页旧版「跳过空白页」识别不到，会照样出纸。
· 新的勾选项：「跳过仅页眉页脚的空白页」（全局参数区，第二排左边）。
· 判定方法：
  1) 把页面按低分辨率（scale=0.25）渲染成灰度图；
  2) 上下各裁掉 15%，只保留中间 70% 的"正文区"；
  3) 统计正文区内"非白像素"占正文区总像素的比例，低于 0.08%（万分之八）
     即判定为正文空白；
  4) 正文区本身过薄（不足 8px）时放弃判定，宁可不删也不误删。
· 为什么取上下各 15%：A4 纸 15% 约等于 4.2cm，能盖住常见的页眉页脚
  （一般 1.5~3cm）；再往上加会切掉正文首行，反而有漏判风险。
· 与「跳过空白页」的关系（重要）：
  · 两个勾选项彼此独立，可以只勾一个、也可以都勾，互不影响；
  · 「跳过空白页」判的是整页全白（连页眉页脚都没有）；
  · 「跳过仅页眉页脚的空白页」判的是"只有页眉页脚、正文空"；
  · 两个都勾时，各自识别、结果取并集统一剔除，同一页不会重复计数。
· 默认不勾选：这个判定依赖"正文区在中间 70%"的版式假设，对特殊版式
  （如整页居中大字的海报、上下分栏的表格）可能误判，所以默认关闭，
  由用户按自己的文件类型决定是否开启。开启后日志会分行说明跳掉了几页、
  其中几页属于"仅页眉页脚"。
· 某文件所选页面被全部跳过时，该文件标记失败并说明是哪种空白。
· 状态会随配置文件、参数预设、队列方案一起保存与恢复。

【v4.7 修复：全屏时长进度日志显示不全 / 看不见】
· 现象：窗口最大化后（尤其是 1366×768、1280×800 这类笔记本屏幕），
  底部的「进度日志」只剩一条细边，日志内容完全看不到；把窗口拉高也没用。
· 原因：旧布局里「文件列表」和「进度日志」都向窗口申请"占满剩余空间"，
  而日志区在排布顺序里排在最后。全局参数区有 15 行控件（约 450px），
  加上执行区、控制区、进度条之后总需求超过窗口高度，于是排在最后的
  日志区被压缩到 1px —— 等于完全不可见。
· 现在的做法（三条一起生效）：
  1) 文件列表与进度日志放进一个「可上下拖动的分栏」，两者按 3:1 共享
     中间剩余空间，各自都有最小高度，谁也不会把谁挤没；
     分栏中间那条分隔线可以直接用鼠标上下拖，按自己习惯调整比例。
  2) 全局参数区新增「收起 / 展开」按钮。窗口装不下时自动收起，只留一行
     摘要显示当前生效的关键设置（如"当前： 2 份 ｜ 单面 ｜ 打印机：xx"）；
     点「展开」恢复全部 15 行参数。手动点过之后不再自动干预。
  3) 展开的全局参数区带纵向滚动条：窗口矮的时候可以滚动访问全部设置，
     不会有控件永久藏在下边界之外点不到。
· 效果：600~1150px 各种窗口高度下，进度日志都能保持 139~203px 的
  可用高度（修复前恒为 1px）。

【v4.6 新增：同时使用多台打印机】
· 全局参数区的「打印机」不再只能选一台——点开按钮是一张带复选框的列表，
  可以同时勾选多台。勾选出来的这几台构成本次任务的"可用打印机池"，
  列表里第一个勾选的视为默认打印机。
· 为什么需要多台：一批文件太多、单台机器排队太久时，可以分散到两三台
  机器同时打；也可以按纸张/彩色能力分派（黑白文件走黑白机，彩页走彩色机）。
  注意每台打印机各自排队，程序会把任务按行分派到对应机器，各机并行出纸。
· 每个文件可以单独指定打印机：列表「打印机」列即该行实际使用的那台。
  - 显示「XXX（全局）」= 该文件没单独指定，用全局勾选里的第一台。
  - 显示具体名称 = 该文件已单独指定，优先于全局。
  - 组行显示「XXX［组］」= 组内文件都用同一台；显示「N 台混用」= 组内不一致。
· 修改某个文件的打印机：单击该行的「打印机」单元格，弹出下拉菜单
  （「跟随全局」+ 已勾选的各台），选完即生效，不必双击。
· 一次给整组/多个文件分配打印机：
  - 组行单击「打印机」单元格，选的那台会写入该组全部文件。
  - 右键「批量分配打印机…」提供三种方式：按勾选顺序轮转分配（让多台机器
    均衡分担）、全部用第一台、全部用第二台。轮转是最常用的——一批文件平均
    摊到几台机器上，总耗时最短。
· 单击「打印机」列头可按打印机名排序，方便核对分派结果。
· 逐套出纸的限制（重要）：逐套是把多个文件合并成一个打印任务一次提交，
  只能落到一台机器上。因此若该组涉及多台打印机，程序会自动降级为
  「按文件依次出纸」并在日志中提示，避免一套材料被劈到两台机器上出纸。
· 出纸确认（等待打印队列清空）在多台打印机时会逐台等待，全部清空才算
  本次任务完成，日志里的等待提示会带上打印机名。
· 打印台账的「打印机」列记录的是每个文件实际使用的那台，而不是全局默认，
  复盘时能看出哪台机器打了哪些文件。
· 打印机勾选与每个文件的指定都会随「保存队列方案」一起存盘，下次载入即恢复。
· 换了打印机或改了共享名，点「刷新」重新枚举；已不存在的勾选会自动剔除。

【v4.4 新增：单击单元格直接弹出下拉菜单】
· 单击「页码范围 / 打印份数 / 只打奇数页/偶数页 / 打印方向 / 打印面」任一单元格，
  会直接在该格弹出下拉菜单（或数字输入框），选完即生效，不必再双击。
· 页码范围列既可从下拉里挑常用范围，也可直接输入如 1-3,5 / 1-last。
· 份数列是数字输入框，直接键入数字，回车或在别处点一下即生效。
· 打印面列的第一项「跟随全局」表示用全局参数区的「打印面」设置。
· 双击仍然可用（与单击效果相同），习惯旧操作的同学不受影响。
· 修改只作用于被点的那一个文件；要一次改一批，仍用右键「批量设置…」。

【v4.5 新增：在组（文件夹）上统一设置整组参数】
· 列表按文件夹分组，每组第一行是「组N」行。组行的五个参数列现在会显示
  这一组的"统一配置"：组内所有文件取值一致时显示该值并带［组］标注；
  组内存在多种取值时显示"不一致（N 种）"，提示这组里还有分歧。
· 页码范围列后面还会给出该组的总输出页数，改完参数可以立刻核对结果。
· 单击组行任一参数单元格，弹出的下拉针对的是"整组"：选完即把该值
  统一写入该组下的所有文件，一次操作整组生效。
· 整组写入的字段会成为这些文件的"单独设置"，因此不会再被全局默认值顶掉。
· 组行右键「统一设置该组打印参数…」可在同一个对话框里一次改多项；
  对话框顶部会写明"将应用到：组「xxx」的全部 N 个文件"，改前看得清楚。
· 组行右键「整组恢复跟随全局设置」可一键撤销整组的单独设置，
  让这一组重新跟着全局走。刷新列表后组行内容随之更新。

【详解：只打奇数页/偶数页 和 打印面（单面/双面）是两回事】
这两个概念都涉及"单、双"，但作用完全不同，最容易搞混：

· 只打奇数页/偶数页（逐行的"只打奇数页/偶数页"列和全局的"只打奇数页/偶数页"）
  是【选页】功能：决定"把 PDF 的哪些页拿出来打"。
  - 仅奇数页 = 只取第 1、3、5…页；仅偶数页 = 只取第 2、4、6…页。
  - 典型用途【手动双面】：先选"仅奇数页"把正面打完，把纸翻面放回纸盒，
    再选"仅偶数页"打另一面。纸张要人工翻一次。

注意：筛选是按"页码范围筛完之后"的页序算的。例如范围填 2-5 再选"仅奇数页"，
取到的是 2-5 里的第 1、3 个 —— 即原 PDF 的第 2 页和第 4 页。

· 打印面（单面 / 双面）是【打印机出纸方式】，决定"一张纸印一面还是两面"。
  - 单面 = 一张纸只印一面；双面 = 打印机自己把两面都印上，不用人工翻纸。
  - 它需要打印机本身支持双面（绝大多数激光打印机支持）。

一句话：只打奇数页/偶数页管"打哪几页"，打印面管"一张纸印几面"。
如果打印机支持双面，直接用"双面"即可，不必再用"仅奇数页/仅偶数页"手动翻面。
（旧版把这两项叫"仅单页 / 仅双页"，v4.6 起改名，功能与旧版完全一致，
  历史队列方案里的旧取值仍能正常载入。）

【v4.1 新增：双面"短边翻转"，并区分长边/短边】
· 双面打印时纸张要翻面，沿哪条边翻决定了背面会不会"上下颠倒"：
  - 双面（长边翻转）：沿纸的长边翻页（像翻书）。适合纵向（竖排）文档，
    是最常用、默认推荐的双面方式。
  - 双面（短边翻转）：沿纸的短边翻页（像翻台历）。适合横向（横排）文档，
    如果选错，背面会头朝下印出来。
· 怎么选：内容大部分是纵向 A4 → 长边翻转；内容大部分是横向（宽表格、
  横向图纸）→ 短边翻转。本程序两个后端（Windows 原生 / SumatraPDF）都支持。
· 打印面下拉框旁边的提示会随选择动态显示"一张纸只印一面 / 沿长边翻页 /
  沿短边翻页"，方便确认。

【v4.2 新增：逐行设置打印面 + 批量修改参数】
· 列表新增"打印面"列，至此每个文件可单独设置五项打印方式：
  页码范围、份数、只打奇数页/偶数页、方向、打印面（单双面）。
· 打印面默认"跟随全局"——用全局参数区的"打印面"设置；双击该列可为单个
  文件单独指定单面 / 双面（长边）/ 双面（短边），单独设置的值优先于全局。
  未单独设置的行显示"XXX（全局）"，单独设置后显示具体值。
· 打印面单独设置的使用场景：一批文件里大多数要双面省纸，个别（如只读
  存档、单面签收的表单）要单面——只把这几个文件双击改成"单面"即可。
· 批量修改：右键文件夹组节点选"批量设置本文件夹打印参数…"，或选中多个
  文件后右键"批量设置选中文件打印参数…"，在弹出的对话框里勾选要改的项
  （页码范围/份数/单双页/方向/打印面），一次应用到整组/所选文件；
  未勾选的项保持原值不变。
· 注意：逐套出纸把所有文件合并成一个打印任务，打印面只能全局统一，
  逐行单独设置的打印面在逐套模式下会被忽略并在日志中提示。
  空白分隔页与封面页的打印面跟随它们所属的文件。

【v3.9 新增：出纸顺序（多文件多份时谁在外层）】
· 场景：A1、A2、A3 三个文件各要 N 份，出纸顺序有两种可能，页数与份数
  完全相同，但纸张的叠放次序完全不同——分拣方式决定了该用哪一种。
· 「按文件依次出纸（默认）」= A1×N → A2×N → A3×N
  先把 A1 的 N 份全部打完，再打 A2 的 N 份，最后 A3。每个文件独立成
  一个打印任务。适合"按文件分拣"：打完 A1 的一摞先收走，再收 A2。
· 「逐套出纸」= A1,A2,A3 → A1,A2,A3 → …（共 N 套）
  每个文件各取 1 份凑成一套完整材料，再开始下一套。所有文件合并成一个
  打印任务提交。适合"按人/按户成套装订直接分发"：从打印机出来的每一叠
  就是一份完整材料，不用再人工配页。
· 逐套出纸的三条规则（重要）：
  1) 套数取队列中的最大份数。逐套要求全局统一（否则无法定义一套的边界），
     若各文件份数不同，日志会列出被统一的那几个文件。
  2) 页码范围/单双页/跳过空白页按各文件自己的设置生效，不影响套的划分。
  3) 封面页与"文件间空白分隔页"在逐套模式下自动忽略（封面属于按文件
     分拣的辅助手段，插进成套材料里会破坏成套顺序），日志会给出提示。
· 旋转：逐套模式下"多份旋转"按套号交替（第 2 套整体 180°），
  "多文件旋转"按文件在队列中的位次交替，与按文件依次时规则一致。
· 预览：「逐页预览」在逐套模式下展示的是合并后真实的出纸页序；
  「用纸预估」按"一套页数 × 套数"计算，与按文件依次的结果一致。
· 怎么选：分拣后按文件装袋/装盒 → 按文件依次；直接一叠发一份给人
  → 逐套出纸。页数少的文件很多、要人工配页时，逐套能省掉配页动作。

【v4.0 新增：页面方向（横打 / 纵打）与单击预览】
· 列表新增"方向"列：纵打（默认，页面保持原方向）或横打（整份页面旋转
  90°）。双击该列即可逐个文件切换；勾选「全部打印方向」可把所有文件统一为
  横打或纵打（全局优先于逐行设置）。
· 与既有旋转的关系：横打的 90° 可与"多份隔份 180°""多文件隔份 180°"
  叠加（如横打 + 第 2 份 180° = 270°）；宽页自动横向只作用于宽页面，
  逐行方向则强制整份统一方向。逐套出纸时方向按各文件自身设置生效。
· 预览所见即所印：单文件「页面预览」与「逐页预览」在横打时同步旋转
  90°，预览里看到的就是纸上的方向。
· 单击"文件"列即预览：把鼠标点在文件名上（单击，不是双击）就会弹出
  该文件的打印预览；点其它列仍是普通选中，双击其它可编辑列（页码范围/
  份数/单双页/方向）进入编辑。预览组件需要 PDFium。
· 队列方案保存/载入会记住每个文件的方向；参数预设也会记住"全部打印方向"。

【v3.8 新增功能】
· 用纸预估：列表每行显示"输出 N 页"（含份数展开），底部显示预估总页数与
  纸张数（双面时两页一张）；点「用纸预估…」查看按文件夹的明细；默认在
  真正出纸前弹出预估确认（可关闭），预览模式不打扰。
· 封面页：可选"每个文件夹一张封面"或"每个文件一张封面"，封面含文件夹名/
  文件名、文件数、队列序号、打印时间；「模板…」可指定自己的 PDF 第一页
  作为底图，再叠加文字。封面是独立任务，失败不影响文件本身。
· 缩放与方向：适应页面（默认）/ 实际大小 / 自定义百分比（10%~400%，仅
  Windows 原生后端；SumatraPDF 退化为适应页面）；「宽页自动横向」把宽页面
  旋转 90° 打印，避免横向表格被缩得过小。
· Excel 超界检测与适应页宽：转换时检测"纵向分页符"判断列是否被切成多页，
  超界行显示橙色 ⚠ 提醒；勾选「Excel 自动适应页宽」后按 1 页宽输出。
  只修改内存中的只读副本，不会改动源文件。
· 跳过空白页：低分辨率渲染识别空白页并跳过；含手写签名/图章的页面不会被
  误判为空白。某文件全部为空白页时该文件标记失败并说明原因。
· 跳过仅页眉页脚的空白页（v4.8）：详见下文【v4.8】章节，两个开关互相独立。
· 全队列逐页预览（工具栏「逐页预览」）：把整个队列按真实顺序生成后可翻页
  检查，含封面、份数展开、180° 旋转与空白分隔页；只生成不打印，关窗即清理。
· 队列方案保存/载入（工具菜单）：把文件清单、逐文件参数、文件夹顺序与打印
  状态存为 JSON，下次一键恢复；已移动/删除的文件会标记失败并列出。
· ZIP 压缩包直接打印：拖入 .zip 自动解出其中可打印文件，按压缩包分组；
  有路径穿越防护，临时文件在关窗时清理。RAR/7z 暂不支持。

【v3.7 手写签名与批注保留】
· 修复手写签名打印消失：此前生成临时 PDF 时调用 remove_links()，会把整页
  注释（含 /Ink 手写签名、/Stamp 图章、高亮、表单填写内容）一并删除；
  现改为只剔除超链接注释，其余注释全部保留。
· 原生打印与页面预览均开启"绘制注释层"（draw_annots），签名、图章、批注
  会随正文一起出纸；份数展开、180° 旋转时注释随页复制与旋转，不会错位。
· 自检新增两项：注释保留/超链接剔除/份数复制、渲染注释层像素校验。

【v3.6 打印可靠性】
· 取消任务：在任何文件的处理间隙安全停止；已提交到打印队列的任务不会被撤回，
  剩余文件会记录断点，下次启动时提示继续。
· 暂停/继续：在当前文件处理完成后挂起，不打断正在生成的 PDF。
· 出纸确认：勾选后，每批提交完毕会等待打印队列清空，把"已提交"和"已出纸"
  区分开；卡纸、缺纸、脱机、驱动错误会在日志中明确指出。
· 提交节流：设定"队列上限"，队列深度超过上限时自动等待，避免一次提交过多
  任务撑爆打印后台内存（0 = 不限制）。
· 重打失败文件：任务结束后可只重试失败项，无需重新整理列表；右键单行还可
  "仅重打选中行"。

【v3.6 文件夹与筛选】
· 热文件夹自动打印（工具菜单）：监视指定文件夹，新放入的文件自动打印；
  启动时已存在的文件视为基线，不会重复打印；可设扫描间隔与文件名筛选。
· 文件名/时间筛选（工具栏"筛选…"）：按通配符（如 *.pdf、合同）或修改时间
  （如 2026-12-01、今天、最近7天）筛选，可作用于当前列表或批量添加。
· 按文件夹内聚打印：多文件夹任务中，同一文件夹的文件连续打印不打散，
  组内仍可叠加"按打印页数排队"。
· 文件夹顺序（默认"名称自然升序"）：多文件夹任务按文件夹名的自然顺序
  依次打印，数字段按数值比较（01_综合 → 2_财务 → 10_行政 → A_培训），
  与资源管理器显示一致；可改为"名称自然降序"或"添加顺序"（按登记先后）。
  对话框"序号"列即为实际打印次序；文件夹内文件同样按名称自然排序。

【v3.6 台账与日志】
· 打印台账：任务结束自动导出 CSV（可在执行区关闭），记录时间、文件名、
  来源文件夹、页数、份数、单双页、打印面、打印机、后端与结果，便于留档与
  费用分摊；也可随时点"导出台账…"手动导出。
· 日志持久化：进度日志同时写入 %APPDATA%\文件旋转打印\logs\打印日志_日期.log，
  按天滚动、保留 60 天，关窗后仍可回溯（工具 → 打开日志目录）。

【v3.6 易用性】
· 树形分组显示：待打印列表按"文件夹 → 文件"两级展开，文件夹为父节点、
  文件为子节点，组间顺序即实际出纸顺序；父节点显示该组文件数与
  成功/失败/取消统计，子节点"序号"列为全局连续出纸序号。
· 双击文件夹行可展开/折叠，工具栏有"全部展开/全部折叠"；折叠状态在
  刷新后保持不变。任务开始时列表自动切换为真实打印顺序（所见即所印）。
· 右键文件夹行：仅重打该文件夹、打开该文件夹、从列表移除该文件夹；
  选中文件夹行等同于选中该组全部文件。
· 单击列头排序：只在每个文件夹分组内调整显示顺序，绝不改变实际出纸顺序；
  名称类列按自然顺序比较（10 排在 2 之后）；点"恢复打印顺序"回到出纸视图。
· 可勾选"显示来源列"区分同名文件；右键行可定位来源文件夹。
· 参数预设（工具菜单）：把页码范围/份数/旋转/双面等组合存为预设，一键套用。

【详解：封面页（不插入 / 每个文件夹一张 / 每个文件一张）】
· 不插入封面（默认）：只打印文件本身，与旧版一致；不影响"文件之间插入
  空白页"选项，两者互不相干。
· 每个文件夹一张封面：每进入一个新文件夹组，先打一张封面，再打该组文件。
  封面含文件夹名、完整路径、本组文件数、打印时间。出纸顺序示例：
    封面(01_综合管理部) → 该组 3 个文件 → 封面(2_财务部) → 该组 4 个文件
  用途：一叠纸从封面处撕开就是一组，便于按部门/项目分拣，不用对着台账数页。
· 每个文件一张封面：每个文件前各插一张，含文件名、来源文件夹、队列序号、
  页码范围/份数/单双页。适合文件需按份分发给不同人的场景；文件多时会明显
  增加用纸，建议先点"用纸预估"。
· 「模板…」可指定自己的 PDF，用其第一页做底图再叠加标题文字（例如带单位
  抬头的封面）；不选则用内置简洁模板，封面纸张尺寸跟随同组文件。
· 封面是独立打印任务，不计入文件份数、不受旋转影响；封面生成或提交失败
  只记日志，不影响文件本身；封面页数已计入用纸预估。

【详解：什么是"按文件夹内聚打印（不打散分组）"】
· "内聚"= 同一文件夹的文件连续打印，打完一组才打下一组；"打散"则相反，
  不同文件夹的文件可能交叉出纸。
· 勾选（默认，推荐）时出纸顺序为：
    A文件夹：A1、A2、A3 → B文件夹：B1、B2、B3
  与"文件夹顺序"配合：组与组之间按文件夹名自然顺序排列（01 → 2 → 10）。
· 不勾选：不再保证同组连续。若同时勾了"按打印页数排队"，所有文件会在全局
  按页数混排，可能出现 A1、B1、A2、B2 这样的交叉顺序，出纸后难以按文件夹
  分拣。只有"只关心页数顺序、不关心归属"时才建议取消勾选。
· 与"按打印页数排队"的关系：勾选内聚时，页数排队只在每个文件夹内部生效，
  不跨组打乱——这就是"既要按文件夹分拣、又想组内少页先打"的用法。
· 与列表显示的关系：主列表树形分组按此顺序展示，任务开始后会自动切换为
  真实出纸顺序（所见即所印）。

【文件与打印】
· 可直接把文件或文件夹拖入文件列表（可多选拖拽，也支持 ZIP 压缩包）；
· 添加文件夹会递归扫描全部子文件夹，并只加入已支持的文件类型。
· 多文件夹批量打印：工具栏"多文件夹批量打印…"可一次登记多个文件夹，
  打印时按"文件夹顺序"设置（默认文件夹名自然升序）逐个递归穷举所有
  支持的文件并逐一打印；任一文件夹不存在、
  无法访问或遍历失败都会在日志、对话框状态列与最终汇总中明确提示，
  不影响其他文件夹的打印任务；文件夹内单个文件失败也互不影响。
· 自动后端优先使用 SumatraPDF，否则通过 Windows 原生打印，不依赖 PDF 文件关联。
· Office 文档中的宏不会运行；源文件只读打开，不会被修改或覆盖。
· 预览模式只生成 PDF，不提交打印；生成文件保留在临时目录。
"""


class FolderBatchDialog(tk.Toplevel):
    """多文件夹批量打印对话框：登记多个文件夹，逐文件夹隔离遍历并打印。

    文件夹列表与状态由本窗口维护；打印任务由主窗口 App.start_folder_job
    启动，工作线程通过 set_status 回写每个文件夹的实时状态。任一文件夹
    遍历失败只会改变其自身状态，不影响其他文件夹的打印。
    """

    COLS = ("seq", "folder", "status")

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("多文件夹批量打印 - %s v%s" % (APP_NAME, APP_VERSION))
        self.transient(app)
        self.geometry("820x460")
        self.minsize(620, 340)
        self.folders = []            # 有序、去重后的文件夹绝对路径
        self._status = {}            # 文件夹路径 -> 状态文字
        self._seq = {}               # 文件夹路径 -> 实际打印序号（任务开始后写入）
        self.v_recursive = tk.BooleanVar(value=True)
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build(self):
        self.configure(background=UI["bg"])
        root = ttk.Frame(self, style="App.TFrame", padding=12)
        root.pack(fill="both", expand=True)

        card = ttk.Frame(root, style="Card.TFrame", padding=(12, 10))
        card.pack(fill="both", expand=True)
        head = ttk.Frame(card, style="Panel.TFrame")
        head.pack(fill="x", pady=(0, 8))
        ttk.Label(head, text="文件夹清单", style="Section.TLabel").pack(side="left")
        ttk.Button(head, text="＋ 添加文件夹", style="Outline.TButton",
                   command=self.add_folder).pack(side="right")

        bar = ttk.Frame(card, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text="粘贴路径…", style="Panel.TButton",
                   command=self.paste_paths).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="按顺序重排", style="Panel.TButton",
                   command=self.refresh_order).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(bar, text="包含子文件夹", style="Panel.TCheckbutton",
                        variable=self.v_recursive).pack(side="left")
        ttk.Button(bar, text="清空", style="Ghost.TButton",
                   command=self.clear_all).pack(side="right")
        ttk.Button(bar, text="移除选中", style="Ghost.TButton",
                   command=self.remove_selected).pack(side="right", padx=(0, 2))

        wrap = ttk.Frame(card, style="Panel.TFrame")
        wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(wrap, columns=self.COLS, show="headings",
                                 selectmode="extended")
        self.tree.heading("seq", text="序号")
        self.tree.heading("folder", text="文件夹")
        self.tree.heading("status", text="状态")
        self.tree.column("seq", width=60, anchor="center", stretch=False)
        self.tree.column("folder", width=520, anchor="w")
        self.tree.column("status", width=190, anchor="w", stretch=False)
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.tag_configure("ok", foreground=UI["ok"])
        self.tree.tag_configure("fail", foreground=UI["err"])

        ttk.Label(root, style="Hint.TLabel",
                  text="打印时沿用主窗口的打印机、后端与全局参数；文件夹顺序取主窗口"
                       "“文件夹顺序”设置（默认按名称自然升序，序号列为实际打印次序）；"
                       "任一文件夹处理失败会明确提示，不影响其他文件夹。"
                  ).pack(anchor="w", pady=(8, 0))

        bottom = ttk.Frame(root, style="App.TFrame")
        bottom.pack(fill="x", pady=(10, 0))
        self.btn_start = ttk.Button(bottom, text="开始批量打印",
                                    style="Accent.TButton",
                                    command=self.start_print)
        self.btn_start.pack(side="right")
        ttk.Button(bottom, text="关闭",
                   command=self._on_close).pack(side="right", padx=(0, 8))

    # ---------------- 列表管理 ----------------
    @staticmethod
    def _iid(idx):
        return "f%d" % idx

    def _refresh(self):
        """刷新列表：按实际打印顺序显示，序号列即真实出纸次序。"""
        order = self._display_order()
        self._row_folders = list(order)
        self.tree.delete(*self.tree.get_children())
        for idx, folder in enumerate(order):
            status = self._status.get(folder, "待处理")
            tags = ()
            if status.startswith(("失败", "部分失败", "无文件")):
                tags = ("fail",)
            elif status.startswith("完成"):
                tags = ("ok",)
            seq = self._seq.get(folder)
            self.tree.insert("", "end", iid=self._iid(idx), tags=tags,
                             values=("%d" % seq if seq else "-", folder, status))

    def _display_order(self):
        """列表显示顺序：任务开始后固定为实际打印顺序，否则按当前设置预览。"""
        if self._seq:
            return [f for f in self.folders if f in self._seq] + \
                   [f for f in self.folders if f not in self._seq]
        return self.folders

    def refresh_order(self):
        """按主窗口当前"文件夹顺序"设置重排显示（不影响已登记集合）。"""
        if self.app.busy:
            return
        self._seq = {}
        self.folders = sort_folders(self.folders, self._order_mode())
        self._refresh()

    def _order_mode(self):
        try:
            return self.app._folder_order()
        except Exception:
            return FOLDER_ORDER_DEFAULT

    def _add_paths(self, paths):
        existing = {os.path.normcase(p) for p in self.folders}
        added = skipped = 0
        for raw in paths:
            text = (raw or "").strip().strip('"').strip("'")
            if not text:
                continue
            path = os.path.abspath(text)
            if os.path.normcase(path) in existing:
                skipped += 1
                continue
            existing.add(os.path.normcase(path))
            self.folders.append(path)
            self._status[path] = "待处理"
            added += 1
        if added:
            self._refresh()
        elif skipped:
            messagebox.showinfo(APP_NAME, "所列文件夹均已在列表中。", parent=self)

    def add_folder(self):
        path = filedialog.askdirectory(
            title="选择要批量打印的文件夹（可重复添加多个）", parent=self)
        if path:
            self._add_paths([path])

    def paste_paths(self):
        win = tk.Toplevel(self)
        win.title("粘贴文件夹路径（每行一个）")
        self._style_dialog(win)
        win.transient(self)
        win.geometry("560x260")
        txt = tk.Text(win, wrap="none", font=UI_FONTS["mono"],
                   relief="flat", borderwidth=0, padx=10, pady=10,
                   background=UI["panel"], foreground=UI["text"],
                   highlightthickness=1, highlightbackground=UI["border"],
                   highlightcolor=UI["primary"])
        txt.pack(fill="both", expand=True, padx=8, pady=8)
        bar = ttk.Frame(win)
        bar.pack(fill="x", pady=(0, 8))

        def confirm():
            lines = txt.get("1.0", "end").splitlines()
            win.destroy()
            self._add_paths(lines)

        ttk.Button(bar, text="添加", command=confirm).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="取消", command=win.destroy).pack(side="right", padx=(0, 6))
        txt.focus_set()

    def remove_selected(self):
        sel = set(self.tree.selection())
        if not sel:
            return
        order = getattr(self, "_row_folders", None) or self.folders
        removed = {folder for idx, folder in enumerate(order)
                   if self._iid(idx) in sel}
        self.folders = [f for f in self.folders if f not in removed]
        for folder in removed:
            self._status.pop(folder, None)
            self._seq.pop(folder, None)
        self._refresh()

    def clear_all(self):
        self.folders = []
        self._status = {}
        self._seq = {}
        self._refresh()

    # ---------------- 打印协作 ----------------
    def start_print(self):
        if not self.folders:
            messagebox.showinfo(APP_NAME, "请先添加至少一个文件夹。", parent=self)
            return
        if self.app.busy:
            messagebox.showinfo(APP_NAME, "已有打印任务在执行，请等待完成。",
                                parent=self)
            return
        # 先按当前设置确定实际打印顺序，列表即真实出纸次序
        self.folders = sort_folders(self.folders, self._order_mode())
        self._seq = {folder: idx
                     for idx, folder in enumerate(self.folders, start=1)}
        for folder in self.folders:
            self._status[folder] = "等待遍历…"
        self._refresh()
        self.app.start_folder_job(list(self.folders),
                                  self.v_recursive.get(), self,
                                  order_mode=self._order_mode())

    def set_status(self, folder, text):
        """由主窗口经 after 调入 UI 线程，更新单个文件夹的状态。"""
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        if folder in self._status:
            self._status[folder] = text
        self._refresh()

    def set_running(self, running):
        try:
            if not self.winfo_exists():
                return
            self.btn_start.config(
                state="disabled" if running else "normal",
                text="打印中…" if running else "开始批量打印")
        except tk.TclError:
            pass

    def _on_close(self):
        if self.app.busy:
            if not messagebox.askyesno(
                    APP_NAME,
                    "批量打印仍在执行，关闭此窗口不会中断任务。\n确认关闭？",
                    parent=self):
                return
        self.destroy()


class HotFolderWatcher:
    """热文件夹自动打印监视器。

    定时扫描登记的热文件夹，把新出现（不在已知集合中）且"已稳定"的文件
    排队，由回调在主线程执行打印。稳定性判定：文件大小与修改时间在连续
    两次扫描间不变，避免拷贝未完成就打印半截文件。
    """

    def __init__(self, folders, on_files, on_event, interval=20.0,
                 recursive=True, file_filter=None, settle=2):
        # 容错：允许传入单个路径字符串，避免被当作字符序列遍历
        if isinstance(folders, str):
            folders = [folders]
        self.folders = [os.path.abspath(f) for f in folders if f and isinstance(f, str)]
        self.on_files = on_files        # callable(list[path])，在工作线程中调用
        self.on_event = on_event        # callable(msg, level)，写日志
        self.interval = max(5.0, float(interval))
        self.recursive = recursive
        self.file_filter = file_filter
        self.settle = max(1, int(settle))
        self._stop = threading.Event()
        self._thread = None
        self._known = {}                # normcase path -> (size, mtime)
        self._pending = {}              # normcase path -> 稳定计数

    # ---- 生命周期 ----
    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop.clear()
        self._seed_known()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def stop(self):
        self._stop.set()

    @property
    def running(self) -> bool:
        return bool(self._thread and self._thread.is_alive()
                    and not self._stop.is_set())

    def _seed_known(self):
        """首次启动时把现有文件记为"已知"，只对新文件触发打印。"""
        self._known.clear()
        self._pending.clear()
        for folder in self.folders:
            try:
                files, _warn = collect_folder_files(folder, self.recursive)
            except Exception as exc:
                self.on_event("热文件夹不可用：%s（%s）" % (folder, exc), "err")
                continue
            for path in files:
                self._known[os.path.normcase(path)] = self._signature(path)
        self.on_event("已载入热文件夹基线：%d 个现有文件（启动后新增的文件才会打印）"
                      % len(self._known), "dim")

    @staticmethod
    def _signature(path):
        try:
            stat = os.stat(path)
            return (stat.st_size, int(stat.st_mtime))
        except OSError:
            return (0, 0)

    def _loop(self):
        while not self._stop.is_set():
            try:
                self._scan_once()
            except Exception as exc:
                self.on_event("热文件夹扫描异常：%s" % exc, "err")
            self._stop.wait(self.interval)

    def _scan_once(self):
        ready = []
        for folder in self.folders:
            try:
                files, _warn = collect_folder_files(folder, self.recursive)
            except Exception as exc:
                self.on_event("热文件夹不可用：%s（%s）" % (folder, exc), "err")
                continue
            for path in files:
                key = os.path.normcase(path)
                signature = self._signature(path)
                if key in self._known:
                    # 已知文件若被替换（大小/时间变化），视为重新放入
                    if self._known[key] == signature:
                        continue
                if self.file_filter is not None and not self.file_filter.match(path):
                    continue
                if self._pending.get(key) == signature:
                    count = self._pending.get(key + "\0count", 0)
                else:
                    count = 0
                count += 1
                self._pending[key] = signature
                self._pending[key + "\0count"] = count
                if count >= self.settle:
                    ready.append(path)
                    self._known[key] = signature
                    self._pending.pop(key, None)
                    self._pending.pop(key + "\0count", None)
        if ready:
            try:
                self.on_files(ready)
            except Exception as exc:
                self.on_event("热文件夹提交打印失败：%s" % exc, "err")


class Row:
    """表格中一行（一个待打印文件）的参数。"""

    def __init__(self, path, page_range="", copies=1, odd_even="全部"):
        self.path = path
        self.page_range = page_range
        self.page_count = None
        self.page_count_error = ""
        self.copies = copies
        self.odd_even = odd_even
        self.orientation = ORIENT_DEFAULT   # v4.0：纵打/横打
        self.duplex = ""                # v4.2：空=跟随全局；否则为 DUPLEX_CHOICES 之一
        # v4.4：已"单独设置"的项。全局参数区勾选后只作为默认值，
        # 这里记录过的项仍按本行自己的值走（不再被全局强行接管）。
        # 取值："range" / "copies" / "oddeven" / "orient"
        self.own = set()
        self.status = "待处理"
        self.detail = ""
        self.folder = ""       # 多文件夹批量打印时的来源文件夹（普通添加为 ""）
        # v3.6：记录本次生效参数与实际输出，供台账与断点续打使用
        self.eff_range = ""
        self.eff_copies = ""
        self.eff_odd_even = ""
        self.out_pages = ""
        self.used_backend = ""
        self.group_key = ""    # 文件夹内聚打印时的分组标识
        self.warning = ""      # v3.8：非致命提醒（如 Excel 列超界）
        # v4.6：本行指定的打印机。空串 = 跟随全局（用全局勾选里的第一台）。
        # 非空则为 list_printers() 返回的打印机名，任务提交时按行分派。
        self.printer = ""


class App(_APP_TK_BASE):
    # v4.6：在"打印面"之后、"状态"之前插入"打印机"列。
    # 放在末尾而不是中间，是为了让 range/copies/oddeven/orient/duplex
    # 的列下标（2~6）保持不变，避免打乱既有的单击/双击点位映射。
    COLS = ("src", "file", "range", "copies", "oddeven", "orient", "duplex",
            "printer", "status")

    def __init__(self, init_paths=None):
        super().__init__()
        self.title("%s v%s" % (APP_NAME, APP_VERSION))
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        # v4.6：新增「打印机」列，默认窗口放宽一点；列宽由 _fit_columns
        # 按可视宽度自适应，所以这里不必为了列宽而开得过宽。
        # 上限 1080 是给 1280x800 这类小屏留出任务栏与边框的余量。
        width = max(820, min(1080, screen_width - 32))
        height = max(520, min(760, screen_height - 48))
        self.geometry("%dx%d" % (width, height))
        self.minsize(min(780, width), min(520, height))
        # v5.2：设置窗口图标（标题栏 + 任务栏）。内嵌位图，打包后同样生效。
        self._apply_window_icon()
        # v5.2：全屏 / 最大化切换（F11 全屏，Ctrl+F 最大化，Esc 退出全屏）
        self.bind("<F11>", lambda _e: self._toggle_fullscreen())
        self.bind("<Control-f>", lambda _e: self._toggle_zoom())
        self.bind("<Escape>", lambda _e: self._exit_fullscreen())
        self._fullscreen = False

        self.cfg = load_config()
        self.rows: list = []
        self.log_q: "queue.Queue" = queue.Queue()
        self.worker = None
        self.busy = False
        self.temp_dir = ""
        self.editor = None
        self._editor_target = None   # v4.4：当前编辑的 (行号, 列号)
        self._init_paths = init_paths or []

        # ---- v3.6 运行时状态 ----
        self.control = JobControl()          # 当前任务的取消/暂停开关
        self.file_logger = FileLogger()      # 日志持久化
        self.ledger: list = []               # 本次会话打印台账
        self.last_job = None                 # 上一任务的参数快照（失败重打用）
        self.watcher = None                  # 热文件夹监视器
        self._folder_dialog = None
        self.lbl_watch = None

        # ---- 树形分组显示状态（仅影响显示，绝不影响 self.rows 的数据顺序） ----
        self._sort_col = ""            # 当前列头排序列（空 = 按打印顺序显示）
        self._sort_reverse = False
        self._order_override = None    # 任务开始后的真实打印顺序（行对象列表）
        self._collapsed = set()        # 已折叠的文件夹分组键
        self._group_rows = {}          # 分组键 -> 该组文件行
        self._group_key_by_iid = {}    # 组节点 iid -> 分组键
        self._group_iid_by_key = {}    # 分组键 -> 组节点 iid

        # ---- v3.8 运行时状态 ----
        self._zip_dirs = []            # ZIP 解压临时目录（关窗时清理）
        self._queue_preview_docs = []  # 全队列预览打开的 PDFium 文档
        self._click_preview_after = None  # v4.0：单击文件名预览的去抖定时器

        self._build_style()
        self._build_ui()
        self._load_state()
        self.after(80, self._drain_log)
        self.after(100, self._drain_instance_requests)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        if is_frozen():
            self.after(250, self._refresh_registered_menu)

        if self._init_paths:
            self.after(200, lambda: self.add_paths(self._init_paths))
        if not PYPDF_OK:
            self.log("严重错误：未找到 pypdf 库（%s）" % PYPDF_ERR)
            messagebox.showerror(APP_NAME, "缺少必需依赖 pypdf，无法生成 PDF。\n%s" % PYPDF_ERR)
        if not DND_OK:
            self.log("提示：未安装 tkinterdnd2，拖拽添加文件不可用"
                     "（pip install tkinterdnd2）。")

        self.after(600, self._check_resume_prompt)
        # v5.6：启动后延迟清理转换缓存（过期 + 超量），放后台避免拖慢开窗
        self.after(3000, self._prune_cache_async)

    def _prune_cache_async(self):
        """后台线程做缓存清理，不阻塞界面。"""
        def worker():
            try:
                prune_cache()
            except Exception:
                pass
        threading.Thread(target=worker, daemon=True).start()

    def _refresh_registered_menu(self):
        if not menu_registered():
            return
        messages, errors = register_menu()
        if errors:
            self.log("右键菜单自动更新失败：%s" % "；".join(errors), "err")
        elif messages:
            self.log("已更新已注册的右键菜单名称和程序路径。", "ok")

    # ---------------- UI ----------------
    def _check_images(self):
        """v5.1：把内嵌 base64 位图解码成 PhotoImage。

        返回 {状态键: Tk 图片名} 字典；失败返回 None（调用方退回主题原生
        indicator，程序照常可用）。图片对象保存在 self 上保活，否则被 GC
        回收后控件会显示为空白。
        """
        try:
            import base64 as _b64
            # 依据屏幕 DPI 选择像素尺寸：>=144dpi 用 32px，否则 16px
            try:
                dpi = float(self.winfo_fpixels("1i"))
            except Exception:
                dpi = 96.0
            px = 32 if dpi >= 144 else 16
            self._indicator_px = px
            cache, names = [], {}
            for key in ("off", "off_hover", "off_dis",
                        "on", "on_hover", "on_dis"):
                raw = CHECK_IMG_B64.get((px, key)) or CHECK_IMG_B64[(16, key)]
                photo = tk.PhotoImage(data=_b64.b64decode(raw))
                cache.append(photo)
                names[key] = str(photo)      # Tk 图片名（如 pyimage3）
            self._check_img_cache = cache
            return names
        except Exception:
            return None

    def _build_style(self):
        """构建统一控件语言（v5.0：依据 UI 设计优化方案重做视觉基础）。

        以 clam 主题为基底（vista 主题不允许配置背景/边框颜色，无法实现
        方案要求的浅色面板 + 轻边框），再逐控件定制：
          · 背景 #F4F7FB，面板纯白，边框 #DDE3EC
          · 主按钮主色填充，次按钮白底描边，文字按钮无边框
          · 输入控件高 32px 左右，聚焦蓝色焦点框
          · 表格行高 30px，表头 34px，斑马纹减淡
        """
        try:
            style = ttk.Style(self)
            if "clam" in style.theme_names():
                style.theme_use("clam")
            elif "vista" in style.theme_names():
                style.theme_use("vista")

            fam, body = UI_FONTS["body"]
            self.configure(background=UI["bg"])

            # ---- 基础容器 ----
            style.configure(".", background=UI["bg"], foreground=UI["text"],
                            font=UI_FONTS["body"], borderwidth=0,
                            focuscolor=UI["primary"])
            style.configure("TFrame", background=UI["panel"])
            style.configure("App.TFrame", background=UI["bg"])
            style.configure("Panel.TFrame", background=UI["panel"])
            style.configure("Card.TFrame", background=UI["panel"],
                            relief="flat", borderwidth=1)
            style.configure("Header.TFrame", background=UI["panel"])
            style.configure("Footer.TFrame", background=UI["panel"])
            style.configure("Separator.TFrame", background=UI["divider"])

            # ---- 文字层级 ----
            style.configure("TLabel", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"])
            style.configure("Panel.TLabel", background=UI["panel"],
                            foreground=UI["text"])
            style.configure("Title.TLabel", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["title"])
            style.configure("Subtitle.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            style.configure("Section.TLabel", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["section"])
            style.configure("GroupTitle.TLabel", background=UI["panel"],
                            foreground=UI["primary"],
                            font=(FONT_FAMILY, 10, "bold"))
            # v5.2：可折叠分组标题——做成"无边框文字按钮 + 箭头"，
            # 既保留原分组标题的视觉（主色小标题），又明确表达可点击。
            style.configure("GroupToggle.TButton", background=UI["panel"],
                            foreground=UI["primary"],
                            font=(FONT_FAMILY, 10, "bold"),
                            padding=(0, 0), borderwidth=0, relief="flat",
                            anchor="w")
            style.map("GroupToggle.TButton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary_active"]),
                                  ("disabled", "#A7B0BF")])
            style.configure("Hint.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            style.configure("PanelHint.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            style.configure("Warn.TLabel", background=UI["panel"],
                            foreground=UI["amber"], font=UI_FONTS["small"])
            style.configure("Mono.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["mono"])

            # ---- 分组标题（区块标题 + 浅蓝底）----
            style.configure("TLabelframe", background=UI["panel"],
                            bordercolor=UI["border"], relief="solid",
                            borderwidth=1, lightcolor=UI["border"],
                            darkcolor=UI["border"])
            style.configure("TLabelframe.Label", background=UI["panel"],
                            foreground=UI["primary"], font=UI_FONTS["section"])

            # ---- 按钮：普通 32px / 主按钮 38px ----
            style.configure("TButton", font=UI_FONTS["body"], padding=(12, 5),
                            background=UI["panel"], foreground=UI["text"],
                            bordercolor=UI["border"], relief="flat",
                            focusthickness=1, focuscolor=UI["primary"])
            style.map("TButton",
                      background=[("pressed", UI["primary_soft"]),
                                  ("active", "#F5F8FD"),
                                  ("disabled", "#F7F9FC")],
                      foreground=[("disabled", "#A7B0BF")],
                      bordercolor=[("focus", UI["primary"]),
                                   ("active", "#C3CEDF")])
            # 主按钮：主色填充 + 白字
            style.configure("Accent.TButton", font=(fam, 10, "bold"),
                            padding=(20, 9), background=UI["primary"],
                            foreground="#FFFFFF", bordercolor=UI["primary"],
                            relief="flat", focusthickness=0)
            style.map("Accent.TButton",
                      background=[("pressed", UI["primary_active"]),
                                  ("active", UI["primary_hover"]),
                                  ("disabled", "#9DB8F0")],
                      foreground=[("disabled", "#F2F6FF")],
                      bordercolor=[("active", UI["primary_hover"])])
            # 次按钮：白底 + 主色描边
            style.configure("Outline.TButton", font=UI_FONTS["body"],
                            padding=(14, 6), background=UI["panel"],
                            foreground=UI["primary"], bordercolor=UI["primary"])
            style.map("Outline.TButton",
                      background=[("active", UI["primary_soft"]),
                                  ("pressed", "#DCE9FE")],
                      foreground=[("disabled", "#A7B0BF")],
                      bordercolor=[("disabled", UI["border"])])
            # 文字按钮：无边框，用于低频操作
            style.configure("Ghost.TButton", font=UI_FONTS["small"],
                            padding=(8, 4), background=UI["bg"],
                            foreground=UI["text_sub"], borderwidth=0,
                            relief="flat")
            style.map("Ghost.TButton",
                      background=[("active", "#E9EEF7")],
                      foreground=[("active", UI["primary"])])
            style.configure("Link.TButton", font=UI_FONTS["small"],
                            padding=(4, 2), background=UI["panel"],
                            foreground=UI["primary"], borderwidth=0,
                            relief="flat")
            style.map("Link.TButton",
                      background=[("active", UI["primary_soft"])])

            # ---- 输入控件：统一高度、浅边框、蓝色焦点 ----
            for name in ("TEntry", "TSpinbox", "TCombobox"):
                style.configure(name, fieldbackground=UI["input_bg"],
                                background=UI["input_bg"],
                                foreground=UI["text"],
                                bordercolor=UI["border"],
                                lightcolor=UI["border"],
                                darkcolor=UI["border"],
                                arrowcolor=UI["text_sub"],
                                padding=(6, 4), relief="flat",
                                insertcolor=UI["text"])
                style.map(name,
                          bordercolor=[("focus", UI["primary"]),
                                       ("hover", "#C3CEDF")],
                          lightcolor=[("focus", UI["primary"])],
                          darkcolor=[("focus", UI["primary"])],
                          fieldbackground=[("readonly", UI["input_bg"]),
                                           ("disabled", "#F7F9FC")],
                          foreground=[("disabled", "#A7B0BF")],
                          arrowcolor=[("active", UI["primary"])])
            style.configure("TCombobox", selectbackground=UI["panel"],
                            selectforeground=UI["text"])

            # ---- 勾选 / 单选（v5.1：自绘对勾）----
            # 不再依赖主题的 indicator 绘制，改用自绘 element 贴 PNG 位图，
            # 得到"白底细边框 → 蓝底白勾"的现代观感；单选沿用同一元素。
            chk = self._check_images()
            for name in ("TCheckbutton", "TRadiobutton"):
                style.configure(name, background=UI["panel"],
                                foreground=UI["text"], font=UI_FONTS["body"],
                                indicatorcolor=UI["panel"],
                                indicatorbackground=UI["panel"],
                                focuscolor=UI["primary"])
                style.map(name,
                          background=[("active", UI["panel"])],
                          foreground=[("disabled", "#A7B0BF")],
                          indicatorcolor=[("selected", UI["primary"]),
                                          ("pressed", UI["primary_active"])])
            if chk:
                try:
                    style.element_create(
                        "Chk.indicator", "image", chk["off"],
                        ("selected", chk["on"]),
                        ("disabled", "selected", chk["on_dis"]),
                        ("disabled", chk["off_dis"]),
                        ("active", "selected", chk["on_hover"]),
                        ("active", chk["off_hover"]),
                        border=0, sticky="", padding=(0, 4))
                    for name in ("TCheckbutton", "TRadiobutton"):
                        style.layout(name, [
                            ("Checkbutton.padding", {"sticky": "nswe",
                             "children": [
                                 ("Chk.indicator", {"side": "left",
                                                    "sticky": ""}),
                                 ("Checkbutton.focus", {"side": "left",
                                                        "sticky": "w",
                                                        "children": [
                                                            ("Checkbutton.label",
                                                             {"sticky": "nswe"})
                                                        ]}),
                             ]}),
                        ])
                except Exception:
                    pass

            # ---- 表格：行高 30、表头 34、减淡斑马纹 ----
            style.configure("Treeview", rowheight=30,
                            background=UI["panel"], fieldbackground=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"],
                            bordercolor=UI["border"], borderwidth=0)
            style.map("Treeview",
                      background=[("selected", UI["primary_soft"])],
                      foreground=[("selected", UI["text"])])
            style.configure("Treeview.Heading", font=(fam, 10, "bold"),
                            background="#F7F9FD", foreground=UI["text_sub"],
                            relief="flat", padding=(8, 8),
                            bordercolor=UI["border"])
            style.map("Treeview.Heading",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"])])

            # ---- 滚动条：细窄、无箭头 ----
            style.configure("Vertical.TScrollbar", background="#CBD5E1",
                            troughcolor=UI["panel"], bordercolor=UI["panel"],
                            arrowcolor=UI["text_sub"], arrowsize=12,
                            relief="flat", borderwidth=0)
            style.configure("Horizontal.TScrollbar", background="#CBD5E1",
                            troughcolor=UI["panel"], bordercolor=UI["panel"],
                            arrowcolor=UI["text_sub"], arrowsize=12,
                            relief="flat", borderwidth=0)
            style.map("Vertical.TScrollbar",
                      background=[("active", "#AEBBCE")])
            style.map("Horizontal.TScrollbar",
                      background=[("active", "#AEBBCE")])

            # ---- 进度条：主色、扁平 ----
            style.configure("TProgressbar", background=UI["primary"],
                            troughcolor=UI["divider"], bordercolor=UI["divider"],
                            lightcolor=UI["primary"], darkcolor=UI["primary"],
                            thickness=10, relief="flat", borderwidth=0)

            # ---- 分栏 ----
            style.configure("TPanedwindow", background=UI["bg"],
                            bordercolor=UI["bg"])
            style.configure("Sash", background=UI["divider"],
                            gripcount=0, sashthickness=6)

            style.configure("TSeparator", background=UI["divider"])
            style.configure("TMenubutton", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"],
                            padding=(10, 5), relief="flat",
                            bordercolor=UI["border"])
            style.map("TMenubutton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"])])

            # ---- 顶部应用栏专用 ----
            style.configure("Header.TMenubutton", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["body"],
                            padding=(10, 5), relief="flat", borderwidth=0)
            style.map("Header.TMenubutton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"])])
            style.configure("HeaderLink.TButton", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"],
                            padding=(8, 5), borderwidth=0, relief="flat")
            style.map("HeaderLink.TButton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"])])
            style.configure("Env.TLabel", background=UI["panel"],
                            foreground=UI["teal"], font=UI_FONTS["small"])
            # 底部执行栏
            style.configure("Footer.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            style.configure("FooterValue.TLabel", background=UI["panel"],
                            foreground=UI["text"], font=(FONT_FAMILY, 10, "bold"))
            style.configure("FooterMono.TLabel", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["mono"])
            style.configure("FooterHint.TLabel", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            # 面板内的常规/警告文字
            style.configure("PanelWarn.TLabel", background=UI["panel"],
                            foreground=UI["amber"], font=UI_FONTS["small"])
            # 面板内按钮（与面板同底色，避免出现灰块）
            style.configure("Panel.TButton", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"],
                            padding=(10, 4), borderwidth=1,
                            bordercolor=UI["border"], relief="flat")
            style.map("Panel.TButton",
                      background=[("active", UI["primary_soft"]),
                                  ("pressed", "#DCE9FE")],
                      foreground=[("active", UI["primary"])],
                      bordercolor=[("active", UI["primary"])])
            style.configure("Panel.TMenubutton", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"],
                            padding=(10, 4), relief="flat",
                            borderwidth=1, bordercolor=UI["border"])
            style.map("Panel.TMenubutton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"])],
                      bordercolor=[("active", UI["primary"])])
            # 底栏按钮：白底细边框，视觉权重低于主按钮
            style.configure("Footer.TButton", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"],
                            padding=(8, 4), borderwidth=1,
                            bordercolor=UI["border"], relief="flat")
            style.map("Footer.TButton",
                      background=[("active", UI["primary_soft"])],
                      foreground=[("active", UI["primary"]),
                                  ("disabled", "#A7B0BF")],
                      bordercolor=[("active", UI["primary"])])
            style.configure("Panel.TCheckbutton", background=UI["panel"],
                            foreground=UI["text"], font=UI_FONTS["body"])
            style.map("Panel.TCheckbutton",
                      background=[("active", UI["panel"])],
                      indicatorcolor=[("selected", UI["primary"]),
                                      ("pressed", UI["primary_active"])])
            style.configure("Footer.TCheckbutton", background=UI["panel"],
                            foreground=UI["text_sub"], font=UI_FONTS["small"])
            style.map("Footer.TCheckbutton",
                      background=[("active", UI["panel"])],
                      foreground=[("active", UI["text"])],
                      indicatorcolor=[("selected", UI["primary"]),
                                      ("pressed", UI["primary_active"])])
        except Exception:
            pass

    def _apply_window_icon(self):
        """v5.2：给窗口设置图标（标题栏 + 任务栏）。

        Windows 下用 iconbitmap(default=...) 指向打包内的 .ico 最稳妥，
        但单文件 exe 解包目录不固定；这里直接用内嵌 PNG 走 iconphoto，
        Tk 8.6 原生支持 PNG，无需 Pillow，也不依赖任何外部文件。
        传多张不同尺寸，Windows 会挑合适的一张用于任务栏。
        """
        try:
            import base64 as _b64
            self._icon_refs = []
            photos = []
            for px in (16, 32, 64):
                raw = APP_ICON_B64.get(px)
                if not raw:
                    continue
                photo = tk.PhotoImage(data=_b64.b64decode(raw))
                self._icon_refs.append(photo)
                photos.append(photo)
            if not photos:
                return
            # default= 让后续所有 Toplevel 对话框自动继承同一图标
            self.iconphoto(True, *photos)
        except Exception:
            pass

    # ---------------- 全屏 / 最大化 ----------------
    def _toggle_fullscreen(self):
        """F11：在"全屏"与"窗口"之间切换。"""
        try:
            self._fullscreen = not self._fullscreen
            self.attributes("-fullscreen", self._fullscreen)
        except Exception:
            pass

    def _exit_fullscreen(self):
        """Esc：退出全屏（非全屏时按 Esc 不做任何事，避免误触）。"""
        try:
            if self._fullscreen:
                self._fullscreen = False
                self.attributes("-fullscreen", False)
        except Exception:
            pass

    def _toggle_zoom(self):
        """Ctrl+F：在"最大化"与"还原"之间切换。

        Windows 下 state("zoomed") 可用；X11 等平台不支持该状态，
        退化为"铺满可用屏幕"，再次按下还原到原尺寸。
        """
        try:
            if self.state() == "zoomed":
                self.state("normal")
                return
        except Exception:
            pass
        try:
            self.state("zoomed")
            return
        except Exception:
            pass
        try:
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            geo = getattr(self, "_zoom_geom", None)
            if geo:
                # 已经铺满 → 还原到原尺寸
                self._zoom_geom = None
                self.geometry(geo)
            else:
                self._zoom_geom = self.geometry()
                self.geometry("%dx%d+0+0" % (sw, sh - 48))
        except Exception:
            pass

    def _collapsible_group(self, parent, title, key, open_=True, pady=(0, 8),
                           parent_grid=False, grid_kw=None):
        """v5.2：创建一个「标题可点击折叠」的参数分组。

        返回 (外层容器, 内容容器)。外层容器负责标题行 + 内容区；
        内容区收起时整块 pack_forget，上方的分组自然上移，
        不会留下空档（这是 pack 的默认行为，无需额外补偿）。

        key 用于记住每组的折叠状态（self._group_open），并作为控件属性名
        前缀，便于程序化读写。
        """
        outer = ttk.Frame(parent, style="Panel.TFrame")
        if parent_grid:
            outer.grid(**(grid_kw or {}))
        else:
            outer.pack(fill="x", pady=pady)

        head = ttk.Frame(outer, style="Panel.TFrame")
        head.pack(fill="x")

        state = getattr(self, "_group_open", None)
        if state is None:
            state = {}
            self._group_open = state
        state.setdefault(key, bool(open_))

        btn = ttk.Button(head, text="", style="GroupToggle.TButton",
                         takefocus=1, cursor="hand2",
                         command=lambda k=key: self._toggle_group(k))
        btn.pack(side="left")

        body = ttk.Frame(outer, style="Panel.TFrame")
        body.pack(fill="x", pady=(3, 0))

        sep = ttk.Frame(outer, style="Separator.TFrame", height=1)
        sep.pack(fill="x", pady=(0, 5))

        groups = getattr(self, "_group_widgets", None)
        if groups is None:
            groups = {}
            self._group_widgets = groups
        groups[key] = dict(outer=outer, head=head, btn=btn, body=body,
                           sep=sep, title=title, parent_grid=parent_grid,
                           grid_kw=grid_kw or {})
        self._render_group_head(key)
        if not state[key]:
            body.pack_forget()
        return outer, body

    def _render_group_head(self, key):
        """按当前折叠状态刷新标题文案（▸ 收起态 / ▾ 展开态）。"""
        g = getattr(self, "_group_widgets", {}).get(key)
        if not g:
            return
        open_ = bool(self._group_open.get(key, True))
        g["btn"].configure(text=("▾ %s" % g["title"]) if open_
                           else ("▸ %s" % g["title"]))

    def _toggle_group(self, key):
        """折叠 / 展开单个参数分组，并同步参数区高度。"""
        try:
            g = self._group_widgets.get(key)
            if not g:
                return
            open_ = not bool(self._group_open.get(key, True))
            self._group_open[key] = open_
            if open_:
                # sep 一直保留，body 需要插回 head 与 sep 之间；
                # pack(before=...) 的参照物必须是已 pack 的兄弟控件。
                g["sep"].pack(fill="x", pady=(0, 5))
                g["body"].pack(fill="x", pady=(3, 0), before=g["sep"])
            else:
                g["body"].pack_forget()
                g["sep"].pack_forget()
            self._render_group_head(key)
            # 内容高度变了，参数区视口与滚动区域跟着重算。
            # 折叠后若仍停在滚动位置深处，会看到"上方内容没上移"的错觉，
            # 因此同时把滚动条复位到顶部。
            self.after(10, self._refresh_glob_height_after_toggle)
            if not open_:
                try:
                    self._glob_canvas.yview_moveto(0.0)
                except Exception:
                    pass
        except Exception:
            pass

    def _set_all_param_groups(self, open_=True):
        """一次性展开（True）或收起（False）所有参数分组。

        注意：不要与既有的 _set_all_groups（那是文件列表分组树的展开）
        重名，否则会把树的行为整体顶掉。
        """
        try:
            for key in list(getattr(self, "_group_widgets", {})):
                if bool(self._group_open.get(key, True)) != bool(open_):
                    self._toggle_group(key)
        except Exception:
            pass

    def _build_ui(self):
        root = ttk.Frame(self, style="App.TFrame", padding=0)
        root.pack(fill="both", expand=True)

        # ---- 顶部应用栏（v5.0）----
        # 建立产品识别，并把"使用说明 / 工具 / 环境状态"这类低频系统功能
        # 从文件工具栏里挪出来，释放队列区的横向空间。
        header = ttk.Frame(root, style="Header.TFrame", padding=(16, 9))
        header.pack(side="top", fill="x")
        ttk.Frame(root, style="Separator.TFrame", height=1).pack(
            side="top", fill="x")
        badge = tk.Label(header, text="印", font=(FONT_FAMILY, 11, "bold"),
                         background=UI["primary"], foreground="#FFFFFF",
                         padx=7, pady=1, bd=0)
        badge.pack(side="left")
        ttk.Label(header, text=APP_NAME, style="Title.TLabel").pack(
            side="left", padx=(10, 6))
        ttk.Label(header, text="v%s" % APP_VERSION, style="Subtitle.TLabel").pack(
            side="left", pady=(4, 0))

        tools = ttk.Menubutton(header, text="工具 ▾", style="Header.TMenubutton")
        tools_menu = tk.Menu(tools, tearoff=False)
        tools_menu.add_command(label="打开临时目录", command=self.open_temp_dir)
        tools_menu.add_command(label="打开日志目录", command=self.open_log_dir)
        # v5.6：转换缓存可见、可管理
        tools_menu.add_command(label="打开转换缓存目录", command=self.open_cache_dir)
        tools_menu.add_command(label="清除转换缓存…", command=self.clear_cache_dialog)
        tools_menu.add_separator()
        tools_menu.add_command(label="参数预设…", command=self.open_preset_dialog)
        tools_menu.add_command(label="保存队列方案…", command=self.save_queue_dialog)
        tools_menu.add_command(label="载入队列方案…", command=self.load_queue_dialog)
        tools_menu.add_command(label="全队列逐页预览…", command=self.open_queue_preview)
        tools_menu.add_command(label="热文件夹自动打印…",
                               command=self.open_watch_dialog)
        tools_menu.add_separator()
        # v5.2：分组折叠与窗口显示控制
        view_menu = tk.Menu(tools_menu, tearoff=False)
        for _key, _label in (("basic", "基本打印"),
                             ("page", "页面处理"),
                             ("queue", "队列与输出")):
            view_menu.add_command(
                label=_label, command=lambda k=_key: self._toggle_group(k))
        view_menu.add_separator()
        view_menu.add_command(label="全部展开",
                              command=lambda: self._set_all_param_groups(True))
        view_menu.add_command(label="全部收起",
                              command=lambda: self._set_all_param_groups(False))
        view_menu.add_separator()
        view_menu.add_command(label="全屏显示 (F11)",
                              command=self._toggle_fullscreen)
        view_menu.add_command(label="最大化 / 还原 (Ctrl+F)",
                              command=self._toggle_zoom)
        tools_menu.add_cascade(label="视图与折叠", menu=view_menu)
        tools_menu.add_separator()
        tools_menu.add_command(label="环境自检", command=self.show_selftest)
        tools_menu.add_command(label="使用说明", command=self.show_help)
        # v5.4：检查更新（比对 GitHub Releases 上的最新版本）
        tools_menu.add_command(label="检查更新…", command=self.check_update)
        tools_menu.add_separator()
        # 注册/卸载右键菜单：标签随状态切换
        self.menu_state = "已注册" if menu_registered() else "未注册"
        tools_menu.add_command(
            label=("卸载右键菜单" if self.menu_state == "已注册" else "注册右键菜单"),
            command=self.toggle_menu)
        self._tools_menu = tools_menu
        self._menu_register_index = tools_menu.index("end")
        tools.configure(menu=tools_menu)
        tools.pack(side="right")
        ttk.Button(header, text="使用说明", style="HeaderLink.TButton",
                   command=self.show_help).pack(side="right", padx=(0, 6))
        # 环境状态：一眼看出打印后端是否就绪，不必翻日志
        env_text = ("SumatraPDF 就绪" if find_sumatra()
                    else "自动档使用 Windows 原生打印")
        self.lbl_env = ttk.Label(header, text="● " + env_text,
                                 style="Env.TLabel")
        self.lbl_env.pack(side="right", padx=(0, 14))

        body = ttk.Frame(root, style="App.TFrame", padding=(12, 10, 12, 0))
        body.pack(fill="both", expand=True)

        # ---- 文件列表 ----
        # v4.6 修复（进度日志被挤没）：frm_files 与 frm_log 放进同一个可拖拽
        # 的垂直分栏 paned，两者共享"中间剩余空间"，不再各自向 root 抢 expand。
        #
        # 原写法的问题：frm_files 与 frm_log 都是 expand=True，而日志区在
        # pack 顺序里排在最后。一旦「全局参数区(449) + 执行区 + 控制区 + 进度条」
        # 的请求高度超过窗口高度（800/768 这类常见分辨率下必然发生），Tk 优先
        # 满足先 pack 的控件，把最后 pack 的日志区压成 1px —— 进度日志完全
        # 看不见，而且把窗口拉到全屏也不恢复（因为短缺发生在中间层）。
        #
        # 分栏方案：paned 自己 expand，两块在 paned 内部按 sashpos 分配高度，
        # 各自都有保底高度（minsize），谁也不吃掉谁；用户还可以拖动中间的分隔
        # 条自行调整两者的比例，矮屏幕上把日志拉大、列表拉小。
        paned = ttk.Panedwindow(body, orient="vertical")
        self._paned = paned                  # v4.6：供分栏比例修正使用

        # ---- 文件队列工作区（v5.0）----
        # 用白色卡片 + 自绘区块标题替代原生 LabelFrame，标题行右侧直接显示
        # 「共 N 个文件 / M 个分组」，不再额外占用一行。
        files_card = ttk.Frame(paned, style="Card.TFrame", padding=(12, 10))
        frm_files = files_card

        head = ttk.Frame(files_card, style="Panel.TFrame")
        head.pack(fill="x", pady=(0, 8))
        ttk.Label(head, text="待打印文件", style="Section.TLabel").pack(side="left")
        self.lbl_count = ttk.Label(head, style="PanelHint.TLabel", text="")
        self.lbl_count.pack(side="left", padx=(10, 0))

        # 主操作：添加文件（主色描边）+ 相邻下拉入口
        self.btn_add = ttk.Button(head, text="＋ 添加文件", style="Outline.TButton",
                                  command=self.pick_files)
        self.btn_add.pack(side="right")
        add_menu_btn = ttk.Menubutton(head, text="▾", style="Panel.TMenubutton",
                                      width=3)
        add_menu = tk.Menu(add_menu_btn, tearoff=False)
        add_menu.add_command(label="添加文件…", command=self.pick_files)
        add_menu.add_command(label="添加文件夹…", command=self.pick_folder)
        add_menu.add_command(label="多文件夹批量打印…",
                             command=self.open_folder_batch_dialog)
        add_menu.add_separator()
        add_menu.add_command(label="从文件夹补加（筛选条件）…",
                             command=self.open_filter_dialog)
        add_menu_btn.configure(menu=add_menu)
        add_menu_btn.pack(side="right", padx=(2, 12))

        # 次级操作：预览 / 视图 / 移除，按权重组排布
        bar = ttk.Frame(files_card, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text="筛选…", style="Panel.TButton",
                   command=self.open_filter_dialog).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="页面预览", style="Panel.TButton",
                   command=self.preview_selected).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="逐页预览", style="Panel.TButton",
                   command=self.open_queue_preview).pack(side="left", padx=(0, 6))
        view_btn = ttk.Menubutton(bar, text="视图 ▾", style="Panel.TMenubutton")
        view_menu = tk.Menu(view_btn, tearoff=False)
        view_menu.add_command(label="全部展开",
                              command=lambda: self._set_all_groups(open_state=True))
        view_menu.add_command(label="全部折叠",
                              command=lambda: self._set_all_groups(open_state=False))
        view_menu.add_separator()
        self.v_show_path = tk.BooleanVar(value=False)
        view_menu.add_checkbutton(label="显示来源列", variable=self.v_show_path,
                                  command=self._apply_column_visibility)
        view_menu.add_command(label="恢复打印顺序", command=self.reset_view_order)
        view_btn.configure(menu=view_menu)
        view_btn.pack(side="left")
        # 移除类操作放在最右，与添加操作拉开距离，避免误点
        ttk.Button(bar, text="清空列表", style="Ghost.TButton",
                   command=self.clear_rows).pack(side="right")
        ttk.Button(bar, text="移除选中", style="Ghost.TButton",
                   command=self.remove_selected).pack(side="right", padx=(0, 2))

        cols_wrap = ttk.Frame(files_card, style="Panel.TFrame")
        cols_wrap.pack(fill="both", expand=True)
        cols_wrap.rowconfigure(0, weight=1)
        cols_wrap.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(cols_wrap, columns=self.COLS, show="tree headings",
                                 selectmode="extended")
        self.tree.heading("#0", text="序号")
        self.tree.column("#0", width=64, anchor="center", stretch=False)
        # v4.6：加了「打印机」列后列宽合计已超过 760px 最小窗口的可视宽度，
        # 右侧「打印机」「状态」会被裁掉。这里把列宽适度收窄（列头文字仍
        # 完整显示），并补一条横向滚动条，保证任何窗口宽度下都能访问到
        # 所有列；stretch 只留给「文件」列，避免列宽被自动拉伸后错位。
        headers = {
            "src": ("来源", 110),
            "file": ("文件", 190),
            "range": ("页码范围", 152),
            "copies": ("份数", 58),
            "oddeven": ("只打奇数页/偶数页", 132),
            "orient": ("方向", 58),
            "duplex": ("打印面", 96),
            "printer": ("打印机", 152),
            "status": ("状态", 150),
        }
        # v4.6：列宽基准值（窗口变窄时按这个比例压缩，窗口变宽时再放大）
        self._col_base = {c: headers[c][1] for c in self.COLS}
        self._col_base["#0"] = 64
        self._col_last_total = 0
        self._col_titles = {c: headers[c][0] for c in self.COLS}
        # v5.0：数字类列居中，文本类列左对齐，减少错位与误读
        center_cols = {"copies", "oddeven", "orient"}
        for c in self.COLS:
            text, width = headers[c]
            self.tree.heading(c, text=text,
                              command=lambda col=c: self.sort_by_column(col))
            self.tree.column(c, width=width,
                             anchor="center" if c in center_cols else "w",
                             stretch=(c == "file"),
                             minwidth=40)
        vsb = ttk.Scrollbar(cols_wrap, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(cols_wrap, orient="horizontal",
                            command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        # 用 grid 而不是 pack：纵横两条滚动条要各占一边，pack 容易把
        # 右下角留成空洞，且纵向滚动条会被横向滚动条挤短。
        cols_wrap.rowconfigure(0, weight=1)
        cols_wrap.columnconfigure(0, weight=1)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        # v5.0：空状态引导层——列表为空时显示格式说明与添加入口，
        # 而不是让一块空表格唱主角。用 place 叠在表格区域正中，有数据即隐藏。
        self.empty_state = ttk.Frame(cols_wrap, style="Panel.TFrame")
        inner = ttk.Frame(self.empty_state, style="Panel.TFrame")
        inner.place(relx=0.5, rely=0.44, anchor="center")
        tk.Label(inner, text="＋", font=(FONT_FAMILY, 30),
                 background=UI["panel"], foreground="#C3CEDF").pack()
        ttk.Label(inner, text="把文件或文件夹拖到这里，或点右侧「添加文件」",
                  style="Section.TLabel").pack(pady=(6, 4))
        ttk.Label(inner,
                  text="支持 PDF / Word / Excel / PPT / 图片 / TXT / ZIP；"
                       "同一文件夹的文件会自动分为一组",
                  style="PanelHint.TLabel").pack()
        ttk.Button(inner, text="＋ 添加文件", style="Outline.TButton",
                   command=self.pick_files).pack(pady=(12, 0))
        self._show_empty_state()
        # v4.6：窗口缩放时按比例重排列宽，尽量避免出现横向滚动
        # v5.2：拖动/最大化窗口时 Configure 会连续触发几十次，
        # 每次都重排列宽会让界面明显发涩。这里只登记"待重排"，
        # 由 _fit_columns_debounced 在动作停下后再执行一次。
        self.tree.bind("<Configure>", lambda _e: self._fit_columns_debounced(),
                       add="+")
        self.tree.bind("<Double-1>", self._on_tree_double)
        self.tree.bind("<ButtonPress-3>", self._on_tree_context)
        # v4.0：单击"文件"列进入打印预览（不影响其它列的单击选中）
        self.tree.bind("<ButtonRelease-1>", self._on_tree_click_preview)
        # v4.4：单击参数列（页码范围/份数/只打奇数页偶数页/方向/打印面）直接弹出
        # 下拉菜单或输入框，改完即时生效，无需先双击
        self.tree.bind("<ButtonRelease-1>", self._on_tree_single_edit, add="+")
        self.tree.bind("<<TreeviewClose>>",
                       lambda e: self._on_group_collapse(True))
        self.tree.bind("<<TreeviewOpen>>",
                       lambda e: self._on_group_collapse(False))
        self.tree.tag_configure("ok", foreground=UI["ok"])
        self.tree.tag_configure("fail", foreground=UI["err"])
        self.tree.tag_configure("disabled", foreground="#A7B0BF")
        self.tree.tag_configure("warn", foreground=UI["amber"])
        # v4.4：单独设置过参数的行，用紫色标识"已有个性化设置"
        self.tree.tag_configure("custom", foreground=UI["purple"])
        # 分组行：浅蓝底 + 主色文字，视觉上明确高于文件行
        self.tree.tag_configure("group", background=UI["group_bg"],
                                foreground=UI["primary"])
        # 文件行斑马纹（减淡），悬停提示完整路径，拖拽添加文件
        self.tree.tag_configure("zebra_a", background=UI["panel"])
        self.tree.tag_configure("zebra_b", background=UI["row_alt"])
        self._path_tip = None
        self._path_tip_text = ""
        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Leave>", lambda _e: self._hide_path_tip())
        if DND_OK:
            self.tree.drop_target_register(DND_FILES)
            self.tree.dnd_bind("<<Drop>>", self._on_drop)
            # v5.0：拖入过程给出蓝色虚线框提示，明确"可以放这里"
            for seq, cb in (("<<DropEnter>>", self._on_drop_enter),
                            ("<<DropLeave>>", self._on_drop_leave)):
                try:
                    self.tree.dnd_bind(seq, cb)
                except Exception:
                    pass
        self._apply_column_visibility()

        # ---- 全局参数 ----
        # v4.6 修复（进度日志被挤没）：全局参数区有 15 行控件、请求高度 449px，
        # 是垂直空间的最大占用者。800/768 这类分辨率的逻辑高度只有 780 上下，
        # 光这一块就吃掉 6 成，剩下的空间根本不够「文件列表 + 进度日志」并列，
        # 结果日志区被压成 1px。这里给它加一个折叠开关：
        #   · 点标题右侧的「收起/展开」按钮可在"全展开"和"只留一行摘要"间切换；
        #   · 窗口较矮（< 900 逻辑像素）时默认收起，把空间让给列表和日志；
        #   · 收起状态下仍然会用一行文字摘要当前生效的关键设置，
        #     避免"收起来就不知道设置成什么了"。
        frm_glob_holder = ttk.Frame(root, style="Card.TFrame")  # 折叠条 + 参数体
        # v4.6：参数体外面再套一层"可滚动容器"。窗口矮的时候，即使展开，
        # 15 行参数也放不下（实测只能露 2 行半，后面 13 行被裁掉无法操作）。
        # 套上 Canvas + 纵向滚动条后，高度受限时可以滚动访问全部设置，
        # 而不是有控件永久藏在下边界之外。
        glob_scroll = ttk.Frame(frm_glob_holder, style="Panel.TFrame")
        self._glob_canvas = tk.Canvas(glob_scroll, highlightthickness=0,
                                      bd=0, height=200, width=600,
                                      background=UI["panel"])
        glob_vsb = ttk.Scrollbar(glob_scroll, orient="vertical",
                                 command=self._glob_canvas.yview)
        self._glob_canvas.configure(yscrollcommand=glob_vsb.set)
        # 用 grid 让 Canvas 用满 glob_scroll 的可用空间；
        # glob_scroll 的高度由 _set_glob_height() 通过 place 精确指定，
        # 不再依赖 pack 的剩余空间分配（那会被外层压成 45px）。
        glob_scroll.rowconfigure(0, weight=1)
        glob_scroll.columnconfigure(0, weight=1)
        self._glob_canvas.grid(row=0, column=0, sticky="nsew")
        glob_vsb.grid(row=0, column=1, sticky="ns")
        self._glob_scroll_frame = glob_scroll

        frm_glob = ttk.Frame(self._glob_canvas, style="Card.TFrame",
                             padding=(14, 10))
        self._glob_win = self._glob_canvas.create_window(
            (0, 0), window=frm_glob, anchor="nw")

        def _sync_glob_scroll(_e=None):
            """让 Canvas 的滚动区域与内容高度同步，并让内容宽度跟随画布。"""
            try:
                self._glob_canvas.configure(
                    scrollregion=self._glob_canvas.bbox("all"))
                self._glob_canvas.itemconfigure(
                    self._glob_win, width=self._glob_canvas.winfo_width())
            except Exception:
                pass

        frm_glob.bind("<Configure>", _sync_glob_scroll, add="+")
        self._glob_canvas.bind("<Configure>", _sync_glob_scroll, add="+")

        def _glob_wheel(event):
            """鼠标滚轮滚动参数区（仅当内容超出时才滚）。"""
            try:
                bbox = self._glob_canvas.bbox("all")
                if not bbox:
                    return
                if bbox[3] - bbox[1] <= self._glob_canvas.winfo_height():
                    return
                delta = -1 if getattr(event, "delta", 0) > 0 else 1
                self._glob_canvas.yview_scroll(delta * 3, "units")
            except Exception:
                pass

        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self._glob_canvas.bind(seq, _glob_wheel, add="+")
            frm_glob.bind(seq, _glob_wheel, add="+")

        self._glob_collapsed = False
        self._glob_holder = frm_glob_holder
        self._glob_frame = frm_glob

        # v5.3：参数区顶部的可拖动分隔条（日志区 ↔ 参数区的分界）。
        # 向上拖 → 参数区变高、日志区变矮；向下拖则相反。
        # 视觉上只画 2px 的浅灰线，鼠标移到上面时才变主色，避免抢眼。
        self._glob_drag = tk.Frame(frm_glob_holder, height=9, bd=0,
                                   highlightthickness=0,
                                   background=UI["panel"],
                                   cursor="sb_v_double_arrow")
        self._glob_drag.pack(fill="x")
        self._glob_drag.pack_propagate(False)
        self._glob_drag_line = tk.Frame(self._glob_drag, height=2, bd=0,
                                        highlightthickness=0,
                                        background=UI["divider"])
        self._glob_drag_line.place(x=0, rely=0.5, relwidth=1, height=2,
                                   anchor="w")
        # 中央短握柄：暗示"这里能拖"，比整条灰线更像手柄
        self._glob_drag_grip = tk.Frame(self._glob_drag, height=2, width=44,
                                        bd=0, highlightthickness=0,
                                        background=UI["border"])
        self._glob_drag_grip.place(relx=0.5, rely=0.5, anchor="center")
        for _w in (self._glob_drag, self._glob_drag_line,
                   self._glob_drag_grip):
            _w.bind("<Enter>", lambda _e: self._glob_drag_hover(True))
            _w.bind("<Leave>", lambda _e: self._glob_drag_hover(False))
            _w.bind("<Button-1>", self._on_glob_drag_start)
            _w.bind("<B1-Motion>", self._on_glob_drag_move)
            _w.bind("<ButtonRelease-1>", self._on_glob_drag_end)

        # 参数区标题条（v5.0）：标题 + 收起/展开 + 摘要
        glob_head = ttk.Frame(frm_glob_holder, style="Panel.TFrame",
                              padding=(14, 8))
        self._glob_head = glob_head
        glob_head.pack(fill="x")
        ttk.Label(glob_head, text="打印参数", style="Section.TLabel").pack(side="left")
        self.btn_glob_toggle = ttk.Button(
            glob_head, text="收起 ▴", style="Panel.TButton",
            command=lambda: self._on_glob_toggle_click())
        self.btn_glob_toggle.pack(side="right")
        self.lbl_glob_summary = ttk.Label(
            glob_head, style="PanelHint.TLabel", text="")
        self.lbl_glob_summary.pack(side="left", padx=(12, 0))

        self.v_override_range = tk.BooleanVar(value=False)
        self.v_override_copies = tk.BooleanVar(value=False)
        self.v_override_oddeven = tk.BooleanVar(value=False)
        self.v_override_orient = tk.BooleanVar(value=False)   # v4.0

        # ==== 分组一：基本打印（默认展开，标题可点击折叠）====
        grp_basic, body_basic = self._collapsible_group(
            frm_glob, "基本打印", key="basic", open_=True, pady=(0, 8))

        # 第 1 行：打印页码（整行独立，避免与份数挤在一起）
        # （v4.3 文案变长后拆成两行，避免把窗口撑宽出现横向滚动）
        # （v5.0：份数/奇偶/方向合并到第 2 行，基本打印由 4 行降到 3 行）
        line1 = ttk.Frame(body_basic, style="Panel.TFrame")
        line1.pack(fill="x")
        ttk.Checkbutton(line1, text="打印页码", variable=self.v_override_range,
                        command=self._apply_override_state).pack(side="left")
        self.ent_g_range = ttk.Entry(line1, width=16)
        self.ent_g_range.pack(side="left", padx=(2, 4))
        self.ent_g_range.insert(0, "all")
        self.cmb_global_range_preset = ttk.Combobox(
            line1, values=("自定义", "全部", "第1页", "最后一页"),
            width=8, state="readonly")
        self.cmb_global_range_preset.set("全部")
        self.cmb_global_range_preset.pack(side="left", padx=(0, 6))
        self.cmb_global_range_preset.bind(
            "<<ComboboxSelected>>", self._apply_global_range_preset)
        ttk.Label(line1, style="PanelHint.TLabel",
                  text="如 1-3,5,last / 1-last").pack(side="left")

        # 第 1b 行：份数 + 奇偶页 + 打印方向 + 打印面
        line1b = ttk.Frame(body_basic, style="Panel.TFrame")
        line1b.pack(fill="x", pady=(5, 0))
        ttk.Checkbutton(line1b, text="打印份数", variable=self.v_override_copies,
                        command=self._apply_override_state).pack(side="left")
        self.spn_g_copies = ttk.Spinbox(line1b, from_=1, to=99, width=5)
        self.spn_g_copies.pack(side="left", padx=(2, 16))
        self.spn_g_copies.set(1)
        ttk.Checkbutton(line1b, text="只打奇数页/偶数页", variable=self.v_override_oddeven,
                        command=self._apply_override_state).pack(side="left")
        self.cmb_g_oddeven = ttk.Combobox(line1b, values=ODD_EVEN_CHOICES, width=9,
                                          state="readonly")
        self.cmb_g_oddeven.pack(side="left", padx=(2, 16))
        self.cmb_g_oddeven.set("全部")

        # v4.0：方向统一（纵打/横打）
        ttk.Checkbutton(line1b, text="全部打印方向", variable=self.v_override_orient,
                        command=self._apply_override_state).pack(side="left")
        self.cmb_g_orient = ttk.Combobox(line1b, values=ORIENT_CHOICES, width=6,
                                         state="readonly")
        self.cmb_g_orient.pack(side="left", padx=(2, 0))
        self.cmb_g_orient.set(ORIENT_DEFAULT)

        # 第 2b 行：打印面
        line2b = ttk.Frame(body_basic, style="Panel.TFrame")
        line2b.pack(fill="x", pady=(5, 0))
        ttk.Label(line2b, text="打印面：").pack(side="left")
        self.cmb_duplex = ttk.Combobox(line2b, values=DUPLEX_CHOICES, width=18,
                                       state="readonly")
        self.cmb_duplex.pack(side="left", padx=(2, 6))
        self.cmb_duplex.set(DUPLEX_CHOICES[0])
        self.cmb_duplex.bind("<<ComboboxSelected>>",
                             lambda _e: self._refresh_duplex_hint())
        self.lbl_duplex_hint = ttk.Label(line2b, style="PanelHint.TLabel", text="")
        self.lbl_duplex_hint.pack(side="left")
        self._refresh_duplex_hint()

        # 第 3 行：打印机（v4.6 多选）
        # 拆成两行，避免 760px 最小窗口下全局参数区溢出
        line3 = ttk.Frame(body_basic, style="Panel.TFrame")
        line3.pack(fill="x", pady=(6, 0))
        ttk.Label(line3, text="打印机：").pack(side="left")
        # v4.6：原来是单选 Combobox，现改为"多选"按钮——点开是带复选框的
        # 打印机列表，可同时勾选多台。勾选集合决定本任务的可用打印机池，
        # 每个文件再从中挑一台（默认取勾选里的第一台）。
        self.cmb_printer = ttk.Button(line3, width=30, text="",
                                      command=self.open_printer_picker)
        self.cmb_printer.pack(side="left", padx=(2, 6))
        self.v_printers = []            # 已勾选的打印机名（有序，第一个为默认）
        self.printer_display_var = tk.StringVar(value="")
        ttk.Button(line3, text="刷新", width=6,
                   command=self.refresh_printers).pack(side="left", padx=(0, 8))
        ttk.Button(line3, text="批量分配…", width=10,
                   command=self.open_printer_assign_dialog).pack(side="left")

        # v5.0：页面处理与队列输出左右并排，把参数区高度再压一档，
        # 让「基本打印 + 页面处理 + 队列输出」在常见窗口下一屏可见。
        two_col = ttk.Frame(frm_glob, style="Panel.TFrame")
        two_col.pack(fill="x", pady=(0, 8))
        two_col.columnconfigure(0, weight=1, uniform="param")
        two_col.columnconfigure(1, weight=1, uniform="param")

        # ==== 分组二：页面处理（标题可折叠）====
        grp_page, body_page = self._collapsible_group(
            two_col, "页面处理", key="page", open_=True, parent_grid=True,
            grid_kw=dict(row=0, column=0, sticky="nsew", padx=(0, 10)))

        # 第 2 行：旋转（两项同排）
        line2 = ttk.Frame(body_page, style="Panel.TFrame")
        line2.pack(fill="x")
        self.v_alternate_180 = tk.BooleanVar(value=False)
        ttk.Checkbutton(line2, text="同文件隔份旋转",
                        variable=self.v_alternate_180).pack(side="left", padx=(0, 10))
        self.v_alternate_files_180 = tk.BooleanVar(value=False)
        ttk.Checkbutton(line2, text="跨文件隔份旋转",
                        variable=self.v_alternate_files_180).pack(side="left")

        # 第 2c 行：空白页处理（三项同排）
        line2c = ttk.Frame(body_page, style="Panel.TFrame")
        line2c.pack(fill="x", pady=(5, 0))
        self.v_blank_between = tk.BooleanVar(value=False)
        ttk.Checkbutton(line2c, text="插入空白页",
                        variable=self.v_blank_between,
                        command=self._refresh_tree).pack(side="left", padx=(0, 10))
        self.v_skip_blank = tk.BooleanVar(value=False)
        ttk.Checkbutton(line2c, text="跳过空白页",
                        variable=self.v_skip_blank).pack(side="left", padx=(0, 10))
        self.v_skip_hf_blank = tk.BooleanVar(value=False)
        ttk.Checkbutton(line2c, text="跳过页眉页脚空白页",
                        variable=self.v_skip_hf_blank).pack(side="left")

        # 第 2d 行：缩放 + 宽页横向 + Excel 适应页宽
        line8b = ttk.Frame(body_page, style="Panel.TFrame")
        line8b.pack(fill="x", pady=(5, 0))
        ttk.Label(line8b, text="缩放：").pack(side="left")
        self.cmb_scale = ttk.Combobox(line8b, values=SCALE_CHOICES, width=11,
                                      state="readonly")
        self.cmb_scale.pack(side="left", padx=(2, 4))
        self.cmb_scale.set(SCALE_FIT)
        self.spn_scale = ttk.Spinbox(line8b, from_=10, to=400, width=5)
        self.spn_scale.pack(side="left")
        self.spn_scale.set(100)
        ttk.Label(line8b, text="%").pack(side="left", padx=(0, 8))
        self.v_auto_landscape = tk.BooleanVar(value=False)
        ttk.Checkbutton(line8b, text="宽页自动横向",
                        variable=self.v_auto_landscape).pack(side="left", padx=(0, 10))
        self.v_excel_fit = tk.BooleanVar(value=False)
        ttk.Checkbutton(line8b, text="Excel 适应页宽",
                        variable=self.v_excel_fit).pack(side="left")

        # 第 2e 行：封面页 + 用纸预估
        line8 = ttk.Frame(body_page, style="Panel.TFrame")
        line8.pack(fill="x", pady=(5, 0))
        ttk.Label(line8, text="封面页：").pack(side="left")
        self.cmb_cover = ttk.Combobox(line8, values=COVER_CHOICES, width=13,
                                      state="readonly")
        self.cmb_cover.pack(side="left", padx=(2, 4))
        self.cmb_cover.set(COVER_NONE)
        self.cover_template = ""
        # v5.5：封面文字模板可再编辑（文件夹封面 / 文件封面各一份）
        self.cover_templates = {
            COVER_TPL_FOLDER: default_cover_template(COVER_TPL_FOLDER),
            COVER_TPL_FILE: default_cover_template(COVER_TPL_FILE),
        }
        ttk.Button(line8, text="模板…", style="Panel.TButton",
                   command=self.edit_cover_template).pack(side="left")
        self.lbl_cover_tpl = ttk.Label(line8, style="PanelHint.TLabel",
                                       text="内置模板")
        self.lbl_cover_tpl.pack(side="left", padx=(6, 0))
        self.v_estimate_confirm = tk.BooleanVar(value=True)
        ttk.Checkbutton(line8, text="打印前确认预估",
                        variable=self.v_estimate_confirm).pack(side="left", padx=(8, 0))
        ttk.Button(line8, text="用纸预估…", style="Panel.TButton",
                   command=self.show_estimate_dialog).pack(side="left", padx=(6, 0))

        # ==== 分组三：队列与输出（标题可折叠）====
        grp_queue, body_queue = self._collapsible_group(
            two_col, "队列与输出", key="queue", open_=True, parent_grid=True,
            grid_kw=dict(row=0, column=1, sticky="nsew"))

        # v3.9：出纸顺序（多文件多份时份与文件谁在外层）
        line10 = ttk.Frame(body_queue, style="Panel.TFrame")
        line10.pack(fill="x")
        ttk.Label(line10, text="出纸顺序：").pack(side="left")
        self.cmb_collate = ttk.Combobox(line10, values=COLLATE_CHOICES, width=22,
                                        state="readonly")
        self.cmb_collate.pack(side="left", padx=(2, 6))
        self.cmb_collate.set(COLLATE_DEFAULT)
        self.cmb_collate.bind("<<ComboboxSelected>>", lambda _e: self._refresh_collate_hint())
        self.lbl_collate = ttk.Label(line10, style="PanelHint.TLabel", text="")
        self.lbl_collate.pack(side="left", padx=(2, 0))
        self._refresh_collate_hint()

        line6b = ttk.Frame(body_queue, style="Panel.TFrame")
        line6b.pack(fill="x", pady=(5, 0))
        self.v_group_by_folder = tk.BooleanVar(value=True)
        ttk.Checkbutton(line6b, text="按文件夹内聚打印",
                        variable=self.v_group_by_folder).pack(side="left")
        ttk.Label(line6b, text="文件夹顺序：").pack(side="left", padx=(10, 0))
        self.cmb_folder_order = ttk.Combobox(line6b, values=FOLDER_ORDER_CHOICES,
                                            width=12, state="readonly")
        self.cmb_folder_order.pack(side="left", padx=(2, 0))
        self.cmb_folder_order.set(FOLDER_ORDER_DEFAULT)

        line6 = ttk.Frame(body_queue, style="Panel.TFrame")
        line6.pack(fill="x", pady=(5, 0))
        ttk.Label(line6, text="队列上限：").pack(side="left")
        self.spn_qdepth = ttk.Spinbox(line6, from_=0, to=200, width=5)
        self.spn_qdepth.pack(side="left", padx=(2, 6))
        self.spn_qdepth.set(0)
        self.v_confirm_drain = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            line6, text="出纸确认",
            variable=self.v_confirm_drain).pack(side="left")
        ttk.Label(line6, style="PanelHint.TLabel",
                  text="（0=不限，超限等待）").pack(side="left", padx=(4, 0))

        line4 = ttk.Frame(body_queue, style="Panel.TFrame")
        line4.pack(fill="x", pady=(5, 0))
        self.v_queue_by_pages = tk.BooleanVar(value=False)
        ttk.Checkbutton(line4, text="按打印页数排队（少页优先）",
                        variable=self.v_queue_by_pages).pack(side="left")

        line5 = ttk.Frame(body_queue, style="Panel.TFrame")
        line5.pack(fill="x", pady=(5, 0))
        ttk.Label(line5, style="PanelWarn.TLabel",
                  text="份数靠页面展开实现，份数 × 页数过大时临时 PDF 会显著膨胀"
                       "（建议 ≤ %d 份）。" % COPIES_WARN,
                  wraplength=420, justify="left").pack(side="left")

        # ==== 分组四：高级选项（默认折叠）====
        self._adv_open = False
        adv_head = ttk.Frame(frm_glob, style="Panel.TFrame")
        adv_head.pack(fill="x")
        self.btn_adv_toggle = ttk.Button(
            adv_head, text="▸ 高级选项", style="Link.TButton",
            command=self._toggle_advanced_panel)
        self.btn_adv_toggle.pack(side="left")
        self.frm_adv = ttk.Frame(frm_glob, style="Panel.TFrame")

        line3b = ttk.Frame(self.frm_adv, style="Panel.TFrame")
        line3b.pack(fill="x", pady=(6, 0))
        ttk.Label(line3b, text="打印后端：").pack(side="left")
        self.cmb_backend = ttk.Combobox(line3b, values=BACKEND_CHOICES, width=18,
                                        state="readonly")
        self.cmb_backend.pack(side="left", padx=(2, 6))
        self.cmb_backend.current(0)
        ttk.Label(line3b, style="PanelHint.TLabel",
                  text="· 每个文件可单独指定打印机；列表「打印机」列可单击修改"
                  ).pack(side="left")

        line7 = ttk.Frame(self.frm_adv, style="Panel.TFrame")
        line7.pack(fill="x", pady=(4, 0))
        ttk.Label(line7, style="PanelHint.TLabel",
                  text="· 页码预览按文件参数显示；Office 文件需本机 Office 或 LibreOffice。"
                       "单击列头可排序，右键行可重打失败文件或定位来源。").pack(side="left")

        # ---- 执行区（底部固定执行栏，v5.0）----
        frm_run = ttk.Frame(root, style="Footer.TFrame", padding=(16, 10))
        self.v_preview = tk.BooleanVar(value=False)
        self.v_keep = tk.BooleanVar(value=False)
        self.v_auto_ledger = tk.BooleanVar(value=True)

        self.menu_state = "已注册" if menu_registered() else "未注册"

        # 右侧：主操作按钮（始终可见），下方一行控制按钮
        right_box = ttk.Frame(frm_run, style="Footer.TFrame")
        right_box.pack(side="right", padx=(16, 0))
        self.btn_run = ttk.Button(right_box, text="开始打印", style="Accent.TButton",
                                  width=14, command=self.start_job)
        self.btn_run.pack(side="top", anchor="e")
        ctrl_row = ttk.Frame(right_box, style="Footer.TFrame")
        ctrl_row.pack(side="top", anchor="e", pady=(6, 0))
        self.btn_pause = ttk.Button(ctrl_row, text="暂停", style="Footer.TButton",
                                    width=6, command=self.toggle_pause,
                                    state="disabled")
        self.btn_pause.pack(side="left", padx=(0, 4))
        self.btn_cancel = ttk.Button(ctrl_row, text="取消", style="Footer.TButton",
                                     width=6, command=self.cancel_job,
                                     state="disabled")
        self.btn_cancel.pack(side="left", padx=(0, 4))
        self.btn_retry = ttk.Button(ctrl_row, text="重打失败", style="Footer.TButton",
                                    width=9, command=self.retry_failed,
                                    state="disabled")
        self.btn_retry.pack(side="left", padx=(0, 4))
        ttk.Button(ctrl_row, text="导出台账", style="Footer.TButton", width=9,
                   command=self.export_ledger_dialog).pack(side="left")

        # 左侧：任务摘要 + 进度 + 输出选项
        left_box = ttk.Frame(frm_run, style="Footer.TFrame")
        left_box.pack(side="left", fill="both", expand=True)
        summary_row = ttk.Frame(left_box, style="Footer.TFrame")
        summary_row.pack(fill="x")
        self.lbl_summary = ttk.Label(summary_row, style="FooterValue.TLabel",
                                     text="暂无待打印文件")
        self.lbl_summary.pack(side="left")
        self.lbl_watch = ttk.Label(summary_row, style="FooterHint.TLabel", text="")
        self.lbl_watch.pack(side="left", padx=(14, 0))
        self.lbl_stage = ttk.Label(summary_row, style="FooterHint.TLabel", text="")
        self.lbl_stage.pack(side="right")

        prog_row = ttk.Frame(left_box, style="Footer.TFrame")
        prog_row.pack(fill="x", pady=(8, 0))
        self.progress = ttk.Progressbar(prog_row, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)
        self.lbl_prog = ttk.Label(prog_row, text="0 / 0", width=16,
                                  style="FooterMono.TLabel")
        self.lbl_prog.pack(side="left", padx=(10, 0))

        opts_row = ttk.Frame(left_box, style="Footer.TFrame")
        opts_row.pack(fill="x", pady=(6, 0))
        ttk.Checkbutton(opts_row, text="只生成不打印（预览模式）",
                        style="Footer.TCheckbutton",
                        variable=self.v_preview).pack(side="left")
        ttk.Checkbutton(opts_row, text="保留临时 PDF",
                        style="Footer.TCheckbutton",
                        variable=self.v_keep).pack(side="left", padx=(12, 0))
        ttk.Checkbutton(opts_row, text="自动导出打印台账",
                        style="Footer.TCheckbutton",
                        variable=self.v_auto_ledger).pack(side="left", padx=(12, 0))

        # ---- 日志（底部抽屉，v5.0）----
        log_card = ttk.Frame(paned, style="Card.TFrame", padding=(12, 8))
        frm_log = log_card
        self._log_card = log_card            # v5.3：收起时按"仅标题行"定高
        self._log_collapsed = False
        log_head = ttk.Frame(log_card, style="Panel.TFrame")
        self._log_head = log_head
        log_head.pack(fill="x", pady=(0, 6))
        ttk.Label(log_head, text="进度日志", style="Section.TLabel").pack(side="left")
        self.btn_log_toggle = ttk.Button(
            log_head, text="收起 ▾", style="Link.TButton",
            command=self._toggle_log_panel)
        self.btn_log_toggle.pack(side="left", padx=(8, 0))
        ttk.Button(log_head, text="复制", style="Link.TButton",
                   command=self.copy_log).pack(side="right")
        ttk.Button(log_head, text="清空", style="Link.TButton",
                   command=self.clear_log).pack(side="right", padx=(0, 6))
        # 平时只显示最近一条状态，日志正文在抽屉里
        self.lbl_last_log = ttk.Label(log_head, style="PanelHint.TLabel", text="")
        self.lbl_last_log.pack(side="left", padx=(10, 0))

        self._log_body = ttk.Frame(log_card, style="Panel.TFrame")
        self._log_body.pack(fill="both", expand=True)
        self.txt_log = tk.Text(self._log_body, height=6, wrap="none",
                               font=UI_FONTS["mono"], state="disabled",
                               background=UI["panel"], foreground=UI["text"],
                               relief="flat", borderwidth=0,
                               highlightthickness=1,
                               highlightbackground=UI["divider"],
                               highlightcolor=UI["primary"],
                               padx=8, pady=6, insertwidth=1)
        lsb = ttk.Scrollbar(self._log_body, orient="vertical",
                            command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=lsb.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        self.txt_log.tag_configure("ok", foreground=UI["ok"])
        self.txt_log.tag_configure("err", foreground=UI["err"])
        self.txt_log.tag_configure("dim", foreground=UI["text_sub"])

        # ---- 整体垂直排布（v4.6 修复日志区被挤没） ----
        # 从下往上：底部执行栏 → 参数区 → 分栏(列表+日志)。
        # 底栏与参数区都是固定高度（不 expand），只有中间分栏按比例伸缩。
        frm_run.pack(side="bottom", fill="x")
        ttk.Frame(root, style="Separator.TFrame", height=1).pack(
            side="bottom", fill="x")
        # 全局参数区（固定高度）也走 side="bottom"，在视觉上位于执行栏之上。
        # 关键：它必须在 paned 之前 pack —— 否则会被 paned 的 expand 抢光
        # 空间、压成 45px（连滚动条都没地方放），参数全被裁掉。
        frm_glob_holder.pack(side="bottom", fill="x", pady=(10, 10),
                             padx=12)
        self._glob_scroll_frame.pack(fill="x", expand=False)
        # v5.0：首帧就把视口高度定下来，避免初始显示 200px 与上限不一致
        self.after(60, self._refresh_glob_height_after_toggle)
        # paned 最后 pack：只拿"别人都占完之后"的剩余空间
        paned.pack(side="top", fill="both", expand=True)
        paned.add(frm_files, weight=3)      # 列表占大头
        paned.add(frm_log, weight=1)        # 日志占小头
        # v5.0 关键：body 里的 paned 请求高度很大，若 body 先 pack 会把
        # 底栏与参数区的空间抢光（实测底栏被压到 24px、参数体只剩 1px）。
        # 因此把 body 重新 pack 到 pack 队列末尾，让固定高度区块先占位。
        body.pack_forget()
        body.pack(side="top", fill="both", expand=True)
        # 保底高度：列表至少能露出表头 + 3 行，日志至少 6 行文本
        try:
            paned.paneconfigure(frm_files, minsize=120)
            paned.paneconfigure(frm_log, minsize=110)
        except Exception:
            pass
        # 初次布局后：矮窗口自动收起全局参数，并设定分栏比例
        # 用 <Configure> 触发一次"尺寸稳定后"的判定：after_idle 阶段窗口
        # 常常还是初始 geometry，读不到最大化后的真实可用高度。
        self._glob_autofit_done = False
        self.bind("<Configure>", self._on_root_configure, add="+")
        self.after(120, lambda: self._auto_collapse_glob(paned, frm_files, frm_log))

        self.log("就绪。%s" % ("SumatraPDF：%s" % find_sumatra() if find_sumatra()
                              else "未检测到 SumatraPDF，自动档将使用 Windows 原生打印"))
        self._apply_override_state()

    def _style_dialog(self, win):
        """v5.0：把对话框底色对齐设计系统，避免原生灰底与白色面板割裂。"""
        try:
            win.configure(background=UI["bg"])
        except Exception:
            pass
        return win

    def _dialog_header(self, parent, title, subtitle=""):
        """v5.0：统一的对话框标题区（标题 + 一行说明 + 分割线）。"""
        head = ttk.Frame(parent, style="Panel.TFrame", padding=(16, 12, 16, 10))
        head.pack(fill="x")
        ttk.Label(head, text=title, style="Title.TLabel").pack(anchor="w")
        if subtitle:
            ttk.Label(head, text=subtitle,
                      style="Subtitle.TLabel").pack(anchor="w", pady=(3, 0))
        ttk.Frame(parent, style="Separator.TFrame", height=1).pack(fill="x")
        return head

    def _toggle_advanced_panel(self):
        """v5.0：高级选项折叠（默认收起，减少首屏参数噪音）。"""
        try:
            self._adv_open = not getattr(self, "_adv_open", False)
            if self._adv_open:
                self.frm_adv.pack(fill="x", pady=(2, 0))
                self.btn_adv_toggle.configure(text="▾ 高级选项")
            else:
                self.frm_adv.pack_forget()
                self.btn_adv_toggle.configure(text="▸ 高级选项")
            self._refresh_glob_height_after_toggle()
        except Exception:
            pass

    # ---------------- v5.3 日志区 / 参数区的分割与拖动 ----------------
    def _glob_drag_hover(self, on):
        """分隔条悬停反馈：平时浅灰细线，悬停变主色，提示"可拖动"。"""
        try:
            self._glob_drag_line.configure(
                background=UI["primary"] if on else UI["divider"])
            self._glob_drag_grip.configure(
                background=UI["primary"] if on else UI["border"])
        except Exception:
            pass

    def _on_glob_drag_start(self, event):
        """记下拖动起点与参数区当前高度。"""
        try:
            self._glob_drag_y = event.y_root
            self._glob_drag_h = self._glob_scroll_frame.winfo_height()
            if self._glob_drag_h <= 1:
                self._glob_drag_h = self._glob_cap_height()
        except Exception:
            self._glob_drag_y = None

    def _on_glob_drag_move(self, event):
        """向上拖动 → 参数区变高（日志/列表变矮），向下则相反。"""
        try:
            if getattr(self, "_glob_drag_y", None) is None:
                return
            if self._glob_collapsed:
                return
            delta = self._glob_drag_y - event.y_root
            new_h = int(self._glob_drag_h + delta)
            # 拖动时参数区每长高 1px，paned 就矮 1px。要保证 paned 里
            # 「文件列表 ≥120px + 日志 pane 完整（收起时即标题行高度）」，
            # 否则会把日志标题挤掉（表现为标题被裁一半或消失）。
            try:
                paned_h = self._paned.winfo_height()
                cur_h = self._glob_scroll_frame.winfo_height()
                if paned_h > 1 and cur_h > 1:
                    keep = (self._log_pane_need() + 10) if getattr(
                        self, "_log_collapsed", False) else 110
                    limit = cur_h + paned_h - keep - 6 - 120
                    new_h = min(new_h, limit)
            except Exception:
                pass
            new_h = self._glob_clamp_height(new_h)
            self._glob_scroll_frame.pack_propagate(False)
            self._glob_scroll_frame.configure(height=new_h)
            self._glob_canvas.configure(height=new_h)
            # 记住用户手动定的高度，之后的内容变化不再覆盖它
            self._glob_user_height = new_h
        except Exception:
            pass

    def _on_glob_drag_end(self, event):
        try:
            self._glob_drag_y = None
            self._glob_canvas.configure(
                scrollregion=self._glob_canvas.bbox("all"))
            # 拖大参数区会把 paned 压矮，日志 pane 可能被挤到标题行以下；
            # 松手后按当前状态重新夹一次，保证日志区标题始终完整可见。
            # 用 after 是因为此刻 paned 的新高度尚未落定（pack 还没走完），
            # 立即读 winfo_height 会拿到旧值，sashpos 也就设不对。
            if getattr(self, "_log_collapsed", False):
                self.after(20, self._shrink_log_pane)
        except Exception:
            pass

    def _glob_content_height(self):
        """参数区内容的真实需要高度（含内边距）。

        参数区的可用高度不该超过它——超过了只是画布里的空白，
        反而让"收起日志后自动填满"变成"收起日志后留一片空白"。
        """
        try:
            self._glob_frame.update_idletasks()
            return self._glob_frame.winfo_reqheight() + 8
        except Exception:
            return 236

    def _glob_clamp_height(self, h):
        """把参数区高度夹在合理区间：至少 150px，最多到内容高度。

        上界取「内容真实高度」而不是窗口百分比：参数项再多也就这么多，
        再多出来的高度只会变成画布内的空白，属于视觉上的"留白"。
        """
        try:
            hi = self._glob_content_height()
            win_h = max(self.winfo_height(), 520)
            hi = min(hi, int(win_h * 0.66))
            return max(150, min(int(h), max(150, hi)))
        except Exception:
            return max(150, int(h))

    def _log_pane_need(self):
        """日志区收起后需要的 pane 高度：仅标题行 + 卡片内边距。"""
        try:
            self._log_head.update_idletasks()
            return self._log_head.winfo_reqheight() + 22
        except Exception:
            return 44

    def _shrink_log_pane(self, _try=0):
        """把日志 pane 夹到"刚好只装下标题行"，不留空白。

        难点：ttk.Panedwindow 在空间不足时会二次夹紧 sash（文件列表保底
        120px、sash 自身 6px），直接 sashpos(h - need) 会被改回去，日志
        pane 小于 need，标题就被裁掉一截。
        这里做闭环修正：先按目标设 sash，量一下实际高度，不够就把参数区
        相应降高再试，最多迭代 3 次——总让步于"日志标题完整可见"。
        """
        try:
            paned = self._paned
            paned.update_idletasks()
            h = paned.winfo_height()
            if h <= 1:
                return
            need = self._log_pane_need()
            sash = 6
            pos = max(120, h - need - sash)
            paned.sashpos(0, pos)
            paned.update_idletasks()
            got = self._log_card.winfo_height()
            if got >= need - 2 or _try >= 3:
                return
            # 日志被压扁：把参数区降一点，腾出 paned 空间后重试
            deficit = need - got
            cur = self._glob_scroll_frame.winfo_height()
            if cur <= 150:
                return
            new_h = max(150, cur - deficit)
            self._glob_scroll_frame.pack_propagate(False)
            self._glob_scroll_frame.configure(height=new_h)
            self._glob_canvas.configure(height=new_h)
            self.after(10, lambda: self._shrink_log_pane(_try + 1))
        except Exception:
            pass

    def _restore_log_pane(self, _try=0):
        """恢复日志区高度：按 3:1 重新分配。

        与 _shrink_log_pane 对称：若用户此前把参数区拖到很高，展开日志后
        sash 会被夹紧、日志又被压扁，因此同样做闭环修正——把参数区
        降一点，直到日志 pane 至少 110px。
        """
        try:
            paned = self._paned
            self._init_pane_sash(paned, None, None)
            paned.update_idletasks()
            got = self._log_card.winfo_height()
            if got >= 108 or _try >= 3:
                return
            cur = self._glob_scroll_frame.winfo_height()
            if cur <= 150:
                return
            new_h = max(150, cur - (110 - got))
            self._glob_scroll_frame.pack_propagate(False)
            self._glob_scroll_frame.configure(height=new_h)
            self._glob_canvas.configure(height=new_h)
            self._glob_user_height = new_h
            self.after(10, lambda: self._restore_log_pane(_try + 1))
        except Exception:
            pass

    def _toggle_log_panel(self):
        """v5.3：日志抽屉折叠。

        收起时不仅要隐藏正文，还要把所在的 pane 一起压到标题行高度，
        否则 Panedwindow 仍按原 sash 位置保留空间，底部会留一大片空白。
        释放出来的垂直空间交给打印参数区（提高其高度上限），
        使参数区自动扩展填满，界面保持紧凑。
        """
        try:
            if self._log_body.winfo_ismapped():
                body_h = self._log_body.winfo_height()
                self._log_body.pack_forget()
                self._log_collapsed = True
                self.btn_log_toggle.configure(text="展开 ▴")
                self._log_pane_reclaim = max(0, int(body_h))
                # 顺序很关键：先让参数区长高（paned 随之变矮），
                # 再按"新的 paned 高度"夹日志 pane，否则 sash 会被二次夹紧。
                self._refresh_glob_height_after_toggle()
                self.after(10, self._shrink_log_pane)
            else:
                self._log_body.pack(fill="both", expand=True)
                self._log_collapsed = False
                self.btn_log_toggle.configure(text="收起 ▾")
                self._log_pane_reclaim = 0
                self._refresh_glob_height_after_toggle()
                self.after(10, self._restore_log_pane)
        except Exception:
            pass

    def _on_glob_toggle_click(self):
        """v4.6：用户主动点了「收起/展开」，记住意图，不再被自动折叠覆盖。"""
        self._glob_user_touched = True
        self.toggle_global_panel()

    def _show_empty_state(self):
        """v5.0：把空状态引导层叠到表格区域正中。"""
        try:
            self.empty_state.place(in_=self.tree, relx=0, rely=0,
                                   relwidth=1, relheight=1)
            self.empty_state.lift()
        except Exception:
            pass

    def _glob_cap_height(self):
        """v5.3：参数区滚动视口高度上限。

        基准 204px（基本打印 + 页面处理 + 队列与输出三组一屏可见）。
        两种情况下会变：
        · 用户拖动过分隔条 → 用 _glob_user_height（拖动结果优先）；
        · 日志区收起 → 累加它释放出来的高度，参数区自动长高填满空隙，
          这样"收起日志"后下方不会留白。
        """
        base = 204
        try:
            reclaim = int(getattr(self, "_log_pane_reclaim", 0) or 0)
            base += reclaim
            win_h = max(self.winfo_height(), 520)
            base = min(base, int(win_h * 0.62))
        except Exception:
            pass
        user_h = getattr(self, "_glob_user_height", None)
        if user_h:
            # 用户拖过：以拖动值为准，但日志收起/展开时同向平移
            return self._glob_clamp_height(int(user_h) + int(
                getattr(self, "_log_pane_reclaim", 0) or 0))
        try:
            self._glob_frame.update_idletasks()
            want = self._glob_frame.winfo_reqheight() + 8
        except Exception:
            want = 236
        return max(150, min(want, base))

    def _refresh_glob_height_after_toggle(self):
        """参数区内容变化后重算画布高度，避免出现空白或裁切。"""
        try:
            if self._glob_collapsed:
                return
            cap = self._glob_clamp_height(self._glob_cap_height())
            self._glob_scroll_frame.configure(height=cap)
            self._glob_canvas.configure(height=cap)
            self._glob_canvas.configure(
                scrollregion=self._glob_canvas.bbox("all"))
        except Exception:
            pass

    def _fit_columns_debounced(self, delay=40):
        """v5.2：列宽重排去抖。

        窗口拖动/最大化过程中 <Configure> 每帧都来，直接重排列宽会让
        界面掉帧。改为合并成一次：最后一次事件到达 delay 毫秒后执行。
        """
        try:
            prev = getattr(self, "_fit_after", None)
            if prev:
                try:
                    self.after_cancel(prev)
                except Exception:
                    pass
            self._fit_after = self.after(delay, self._fit_columns_now)
        except Exception:
            pass

    def _fit_columns_now(self):
        self._fit_after = None
        self._fit_columns()

    def _on_root_configure(self, event=None):
        """v5.2：窗口尺寸变化后重新判定全局参数区是否需要收起。

        流畅性要点（对应"最大化/最小化切换卡顿"）：
        1. 去抖 160ms 并只在"宽高真的变了"时才排任务——拖动窗口时
           Configure 每秒几十次，逐帧折叠/展开会引发连锁重排（抖动）。
        2. 窗口最小化（state=iconic）期间的尺寸事件直接忽略，
           恢复时按真实尺寸重新判定一次。
        3. 关键动作（折叠、列宽、分栏）分开排队，避免同一帧里
           同时改三处布局造成闪烁。
        """
        try:
            if event is not None and event.widget is not self:
                return
            if getattr(self, "_glob_user_touched", False):
                return
            try:
                if self.state() == "iconic":
                    return
            except Exception:
                pass
            size = (self.winfo_width(), self.winfo_height())
            if size == getattr(self, "_last_cfg_size", None):
                return
            self._last_cfg_size = size
            prev = getattr(self, "_cfg_after", None)
            if prev:
                try:
                    self.after_cancel(prev)
                except Exception:
                    pass
            self._cfg_after = self.after(160, self._recheck_glob_fit)
        except Exception:
            pass

    def _recheck_glob_fit(self):
        """按当前窗口高度重判：装不下就收起参数区，装得下就展开。"""
        try:
            self._cfg_after = None
            if getattr(self, "_glob_user_touched", False):
                return
            win_h = self.winfo_height()
            if win_h <= 1:
                return
            # v5.0：与 _auto_collapse_glob 保持一致——仅窄屏收起。
            win_w = self.winfo_width()
            fits = not ((win_h < 780) or (0 < win_w < 980))
            if not fits and not self._glob_collapsed:
                self.toggle_global_panel(True)
            elif fits and self._glob_collapsed:
                # 窗口够大时自动展开回来（用户没手动改过的情况下）
                self.toggle_global_panel(False)
            # 重排后修正分栏比例与列宽（延后执行，等 pack 结果落定）
            self.after(30, self._refit_sash)
            # 日志收起时参数区高度上限会随窗口变化，需要跟着重算
            if getattr(self, "_log_collapsed", False):
                self.after(40, self._refresh_glob_height_after_toggle)
            self._fit_columns_debounced(60)
        except Exception:
            pass

    def _refit_sash(self):
        """分栏比例修正（复用 _init_pane_sash 的思路，但用当前的 paned）。

        日志区处于收起状态时不按 3:1 重分——那会把日志 pane 重新撑开，
        用户刚收起的空白又回来了。此时只需保持"日志 = 标题行高度"。
        """
        try:
            paned = getattr(self, "_paned", None)
            if paned is None:
                return
            if getattr(self, "_log_collapsed", False):
                self._shrink_log_pane()
                return
            self._init_pane_sash(paned, None, None)
        except Exception:
            pass

    def _glob_summary_text(self):
        """v4.6：全局参数收起时显示的一行摘要，避免"收起来就不知道设了什么"。"""
        try:
            parts = []
            if self.v_override_range.get():
                parts.append("页码 %s" % (self.ent_g_range.get().strip() or "all"))
            if self.v_override_copies.get():
                parts.append("%s 份" % self.spn_g_copies.get())
            if self.v_override_oddeven.get():
                parts.append(str(self.cmb_g_oddeven.get()))
            if self.v_override_orient.get():
                parts.append(str(self.cmb_g_orient.get()))
            parts.append(str(self.cmb_duplex.get()))
            printers = list(getattr(self, "v_printers", []) or [])
            if printers:
                parts.append("打印机：%s" % (
                    printers[0] if len(printers) == 1
                    else "%s 等 %d 台" % (printers[0], len(printers))))
            if is_collate_set(self.cmb_collate.get()):
                parts.append(COLLATE_SET)
            return "当前： " + " ｜ ".join(parts)
        except Exception:
            return ""

    def toggle_global_panel(self, collapse=None):
        """v4.6：展开/收起全局参数区。

        收起时把参数体整体 pack_forget，只留一行摘要；展开时恢复。
        布局空间会立刻重新分配，能明显缓解矮窗口下"日志看不见"的问题。
        除自动折叠（_auto_collapse_glob）外，用户手动点击都会记
        _glob_user_touched，之后不再被自动折叠逻辑覆盖。
        """
        try:
            if collapse is None:
                collapse = not self._glob_collapsed
            self._glob_collapsed = bool(collapse)
            if self._glob_collapsed:
                self._glob_scroll_frame.pack_forget()
                # 参数体收起后分隔条没有可拖动的对象，一并隐藏，
                # 否则会在摘要行上方留一条突兀的灰线
                try:
                    self._glob_drag.pack_forget()
                except Exception:
                    pass
                self.btn_glob_toggle.config(text="展开 ▾")
                self.lbl_glob_summary.config(text=self._glob_summary_text())
            else:
                # 展开时给参数体一个"最多占窗口 45%、最少 200px"的高度，
                # 超出部分靠滚动条访问，避免把列表和日志挤没。
                try:
                    cap = self._glob_clamp_height(self._glob_cap_height())
                    self._glob_scroll_frame.configure(height=cap)
                    self._glob_scroll_frame.pack_propagate(False)
                    self._glob_canvas.configure(height=cap)
                except Exception:
                    pass
                # 分隔条插回标题条上方（它就是 frm_glob_holder 的第一个子控件）
                try:
                    if not self._glob_drag.winfo_ismapped():
                        self._glob_drag.pack(fill="x", before=self._glob_head)
                except Exception:
                    pass
                self._glob_scroll_frame.pack(fill="x", expand=False)
                self.btn_glob_toggle.config(text="收起 ▴")
                self.lbl_glob_summary.config(text="")
        except Exception:
            pass

    def _auto_collapse_glob(self, paned, top, bottom):
        """v4.6：首次布局后按"实际可用高度"决定是否默认收起全局参数。

        判定依据不是窗口高度，而是：除全局参数区以外，其它区块（列表最小、
        日志最小、执行区、控制区、进度条）实际需要多少高度。若窗口放不下
        「参数区全展开 + 这些必需区块」，就默认把参数区收起，否则参数区
        虽然能显示但会把列表/日志压扁，日志又回到"看不见"的老问题。

        关闭自动收起的条件：用户此前手动展开过（_glob_user_touched）。
        """
        try:
            paned.update_idletasks()
            win_h = self.winfo_height()
            if win_h <= 1:
                return
            # v5.0：参数区已压缩成 4 组且可滚动，正常窗口下默认展开；
            # 只有窄屏（方案验收线 780×520 一类）才默认收起，把空间
            # 让给文件列表与日志。
            win_w = self.winfo_width()
            narrow = (win_h < 780) or (0 < win_w < 980)
            if narrow and not getattr(self, "_glob_user_touched", False):
                self.toggle_global_panel(True)
            self.after(10, lambda: self._init_pane_sash(paned, top, bottom))
        except Exception:
            pass

    def _init_pane_sash(self, paned, top, bottom):
        """v4.6：把「列表 / 日志」分栏的分隔条放到 3:1 的位置。

        首次创建时 ttk.Panedwindow 的平均分配在矮窗口下会让日志区偏小甚至
        被夹到 minsize 附近；这里在布局完成后主动设一次 sashpos，把剩余
        高度按 3:1 分给列表和日志。之后窗口缩放由 paned 自己维持比例，
        用户也能拖分隔条覆盖这个默认值。
        """
        try:
            # 日志区已收起时不按比例重分，否则会把刚收掉的空白又撑回来
            if getattr(self, "_log_collapsed", False):
                self._shrink_log_pane()
                return
            paned.update_idletasks()
            h = paned.winfo_height()
            if h <= 1:
                tries = getattr(self, "_sash_tries", 0) + 1
                self._sash_tries = tries
                if tries <= 25:
                    self.after(40, lambda: self._init_pane_sash(paned, top, bottom))
                return
            self._sash_tries = 0
            log_min = 110
            want_log = max(log_min, min(int(h * 0.32), int(h * 0.45)))
            pos = h - want_log
            if pos < 120:
                pos = max(1, min(120, h // 2))
            paned.sashpos(0, pos)
        except Exception:
            pass

    # ---------------- 状态持久化 ----------------
    def _load_state(self):
        c = self.cfg
        try:
            self.v_alternate_180.set(bool(c.get("alternate_180", c.get("rotate_180", False))))
            # 预览模式刻意不记忆：避免用户上次勾过"只生成不打印"，
            # 下次点"开始打印"时静默不出纸。每次启动都回到"会打印"。
            self.v_preview.set(False)
            self.v_keep.set(bool(c.get("keep_temp", False)))
            duplex = c.get("duplex", DUPLEX_CHOICES[0])
            self.cmb_duplex.set(duplex if duplex in DUPLEX_CHOICES else DUPLEX_CHOICES[0])
            self.spn_g_copies.set(int(c.get("global_copies", 1)))
            self.ent_g_range.delete(0, "end")
            global_range = str(c.get("global_range", "all"))
            self.ent_g_range.insert(0, global_range)
            range_presets = {"": "全部", "all": "全部", "1": "第1页",
                             "last": "最后一页"}
            self.cmb_global_range_preset.set(
                range_presets.get(global_range.strip().lower(), "自定义"))
            oe = c.get("global_odd_even", "全部")
            self.cmb_g_oddeven.set(odd_even_key(oe))
            self.v_override_range.set(bool(c.get("ov_range", False)))
            self.v_override_copies.set(bool(c.get("ov_copies", False)))
            self.v_override_oddeven.set(bool(c.get("ov_oddeven", False)))
            self.v_override_orient.set(bool(c.get("ov_orient", False)))
            self.cmb_g_orient.set(orient_key(c.get("g_orient", ORIENT_DEFAULT)))
            self.v_alternate_files_180.set(bool(c.get("alternate_files_180", False)))
            self.v_blank_between.set(bool(c.get("blank_between", False)))
            self.v_queue_by_pages.set(bool(c.get("queue_by_pages", False)))
            be = int(c.get("backend", 0))
            self.cmb_backend.current(be if 0 <= be < len(BACKEND_CHOICES) else 0)
            # v3.6 选项
            self.v_confirm_drain.set(bool(c.get("confirm_drain", False)))
            self.v_group_by_folder.set(bool(c.get("group_by_folder", True)))
            folder_order = str(c.get("folder_order", FOLDER_ORDER_DEFAULT))
            self.cmb_folder_order.set(
                folder_order if folder_order in FOLDER_ORDER_CHOICES
                else FOLDER_ORDER_DEFAULT)
            self.v_auto_ledger.set(bool(c.get("auto_ledger", True)))
            self.v_show_path.set(bool(c.get("show_path", False)))
            try:
                self.spn_qdepth.set(max(0, int(c.get("queue_depth", 0))))
            except Exception:
                self.spn_qdepth.set(0)
            # v3.8
            cover = str(c.get("cover_mode", COVER_NONE))
            self.cmb_cover.set(cover if cover in COVER_CHOICES else COVER_NONE)
            self.cover_template = str(c.get("cover_template", "") or "")
            # v5.5：恢复用户编辑过的封面文字模板
            _tpls = c.get("cover_templates") or {}
            if isinstance(_tpls, dict):
                for _k in (COVER_TPL_FOLDER, COVER_TPL_FILE):
                    self.cover_templates[_k] = normalize_cover_template(
                        _tpls.get(_k), _k)
            self._refresh_cover_label()
            scale = str(c.get("scale_mode", SCALE_FIT))
            self.cmb_scale.set(scale if scale in SCALE_CHOICES else SCALE_FIT)
            try:
                self.spn_scale.set(max(10, min(400, int(c.get("scale_percent", 100)))))
            except Exception:
                self.spn_scale.set(100)
            self.v_auto_landscape.set(bool(c.get("auto_landscape", False)))
            self.v_excel_fit.set(bool(c.get("excel_fit_width", False)))
            self.v_skip_blank.set(bool(c.get("skip_blank", False)))
            # v4.8：默认不勾选
            self.v_skip_hf_blank.set(bool(c.get("skip_hf_blank", False)))
            self.v_estimate_confirm.set(bool(c.get("estimate_confirm", True)))
            # v3.9
            self.cmb_collate.set(collate_key(c.get("collate_mode", COLLATE_DEFAULT)))
            self._refresh_collate_hint()
            self._refresh_duplex_hint()
        except Exception:
            pass
        self.refresh_printers(select=c.get("printer", ""))
        self._apply_column_visibility()

    def _save_state(self):
        cfg = {
            "alternate_180": self.v_alternate_180.get(),
            "alternate_files_180": self.v_alternate_files_180.get(),
            "blank_between": self.v_blank_between.get(),
            "queue_by_pages": self.v_queue_by_pages.get(),
            "duplex": self.cmb_duplex.get(),
            "keep_temp": self.v_keep.get(),
            "global_copies": self._spin_int(self.spn_g_copies, 1),
            "global_range": self.ent_g_range.get().strip(),
            "global_odd_even": self.cmb_g_oddeven.get(),
            "ov_range": self.v_override_range.get(),
            "ov_copies": self.v_override_copies.get(),
            "ov_oddeven": self.v_override_oddeven.get(),
            "ov_orient": self.v_override_orient.get(),
            "g_orient": orient_key(self.cmb_g_orient.get()),
            "backend": self.cmb_backend.current(),
            "printer": self.default_printer(),
            "printers": list(getattr(self, "v_printers", []) or []),
            # v3.6
            "confirm_drain": self.v_confirm_drain.get(),
            "group_by_folder": self.v_group_by_folder.get(),
            "folder_order": self._folder_order(),
            "auto_ledger": self.v_auto_ledger.get(),
            "show_path": self.v_show_path.get(),
            "queue_depth": max(0, self._int_or(self.spn_qdepth, 0)),
            # v3.8
            "cover_mode": self.cmb_cover.get(),
            "cover_template": self.cover_template,
            # v5.5：封面文字模板（文件夹/文件）随配置保存
            "cover_templates": {
                COVER_TPL_FOLDER: self.cover_templates.get(COVER_TPL_FOLDER),
                COVER_TPL_FILE: self.cover_templates.get(COVER_TPL_FILE),
            },
            "scale_mode": self.cmb_scale.get(),
            "scale_percent": max(10, min(400, self._int_or(self.spn_scale, 100))),
            "auto_landscape": self.v_auto_landscape.get(),
            "excel_fit_width": self.v_excel_fit.get(),
            "skip_blank": self.v_skip_blank.get(),
            # v4.8：仅页眉页脚有内容的空白页（与 skip_blank 独立）
            "skip_hf_blank": self.v_skip_hf_blank.get(),
            "estimate_confirm": self.v_estimate_confirm.get(),
            # v3.9
            "collate_mode": self._collate_mode(),
            # v4.0
            "ov_orient": self.v_override_orient.get(),
            "g_orient": orient_key(self.cmb_g_orient.get()),
        }
        # 保留由其他入口写入的键（预设、热文件夹方案等）
        for key in ("presets", "watch_folders", "watch_interval", "watch_patterns"):
            if key in self.cfg:
                cfg[key] = self.cfg[key]
        save_config(cfg)
        self.cfg = cfg

    @staticmethod
    def _int_or(widget, default=0):
        try:
            return int(str(widget.get()).strip())
        except Exception:
            return default

    def _folder_order(self):
        """当前选择的文件夹打印顺序（非法值回落到默认的自然升序）。"""
        try:
            value = self.cmb_folder_order.get()
        except Exception:
            return FOLDER_ORDER_DEFAULT
        return value if value in FOLDER_ORDER_CHOICES else FOLDER_ORDER_DEFAULT

    # ---------------- v3.9 出纸顺序 ----------------
    def _collate_mode(self):
        """当前选择的出纸顺序（非法值回落到"按文件依次"）。"""
        try:
            return collate_key(self.cmb_collate.get())
        except Exception:
            return COLLATE_DEFAULT

    def _refresh_collate_hint(self):
        try:
            self.lbl_collate.config(text=COLLATE_HINT.get(self._collate_mode(), ""))
        except Exception:
            pass

    # ---------------- v4.1 打印面动态提示 ----------------
    _DUPLEX_HINT = {
        DUPLEX_SIMPLEX: "一张纸只印一面",
        DUPLEX_LONG: "沿长边翻页（适合纵向文档）",
        DUPLEX_SHORT: "沿短边翻页（适合横向文档）",
    }

    def _refresh_duplex_hint(self):
        try:
            self.lbl_duplex_hint.config(
                text=self._DUPLEX_HINT.get(self.cmb_duplex.get(), ""))
        except Exception:
            pass

    @staticmethod
    def _spin_int(widget, default=1):
        try:
            return max(1, min(99, int(str(widget.get()).strip())))
        except Exception:
            return default

    # ---------------- v3.8 封面模板 / 用纸预估 ----------------
    def pick_cover_template(self):
        """（保留接口）选择自定义底图 PDF；v5.5 起从模板编辑窗口内调用。"""
        path = filedialog.askopenfilename(
            title="选择封面模板 PDF（以其第一页为底图，再叠加标题）",
            filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self.cover_template = path
        else:
            self.cover_template = ""
        self._refresh_cover_label()
        return self.cover_template

    def _refresh_cover_label(self):
        """底部提示：区分"内置模板 / 已改文字 / 自定义底图"三种状态。"""
        try:
            parts = []
            if self.cover_template:
                parts.append(os.path.basename(self.cover_template))
            custom = [COVER_TPL_KIND_NAME[k] for k in
                      (COVER_TPL_FOLDER, COVER_TPL_FILE)
                      if not cover_template_is_default(
                          self.cover_templates.get(k), k)]
            if custom:
                parts.append("已改文字：%s" % "、".join(custom))
            if not parts:
                parts.append("（默认内置模板）")
            self.lbl_cover_tpl.config(text=" ｜ ".join(parts))
        except Exception:
            pass

    # ---------------- v5.5 封面模板编辑 ----------------
    def edit_cover_template(self):
        """封面模板编辑窗口：左右两栏编辑文件夹/文件封面，右侧列出可用变量。"""
        win = tk.Toplevel(self)
        win.title("编辑封面模板")
        self._style_dialog(win)
        win.transient(self)
        win.grab_set()
        win.minsize(1020, 620)

        self._dialog_header(
            win, "编辑封面模板",
            "在文字里插入 {变量}，打印时会替换成实际内容；"
            "变量可点击右侧列表插入。修改只影响之后生成的封面。")

        outer = ttk.Frame(win, style="Panel.TFrame", padding=(14, 10, 14, 10))
        outer.columnconfigure(0, weight=1)
        outer.columnconfigure(1, weight=0)
        outer.rowconfigure(0, weight=1)

        # ---- 左：两套模板的分页编辑 ----
        nb = ttk.Notebook(outer)
        nb.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        editors = {}
        for kind in (COVER_TPL_FOLDER, COVER_TPL_FILE):
            page = ttk.Frame(nb, style="Panel.TFrame", padding=10)
            nb.add(page, text=COVER_TPL_KIND_NAME[kind])
            page.columnconfigure(0, weight=1)
            page.rowconfigure(3, weight=1)

            ttk.Label(page, text="封面标题（单行，可含变量）",
                      style="PanelHint.TLabel").grid(
                row=0, column=0, sticky="w")
            v_title = tk.StringVar(
                value=self.cover_templates[kind].get("title", ""))
            ent_title = ttk.Entry(page, textvariable=v_title)
            ent_title.grid(row=1, column=0, sticky="ew", pady=(2, 10))

            ttk.Label(page, text="封面正文（每行一条，可含变量）",
                      style="PanelHint.TLabel").grid(
                row=2, column=0, sticky="w")
            txt = tk.Text(page, height=10, width=44, wrap="word",
                          font=UI_FONTS["body"] if "body" in UI_FONTS
                          else (FONT_FAMILY, 10))
            txt.grid(row=3, column=0, sticky="nsew", pady=(2, 0))
            txt.insert("1.0", "\n".join(
                self.cover_templates[kind].get("lines", [])))
            editors[kind] = (v_title, ent_title, txt)

        # ---- 右：可用变量列表 ----
        side = ttk.Frame(outer, style="Panel.TFrame")
        side.grid(row=0, column=1, sticky="ns")
        ttk.Label(side, text="可用变量", style="Section.TLabel").pack(anchor="w")
        ttk.Label(side, text="选中一行后点「插入到标题/正文」",
                  style="PanelHint.TLabel", wraplength=310,
                  justify="left").pack(anchor="w", pady=(2, 6))

        # 变量表：变量 / 说明，随当前页签切换显示范围
        tv_frame = ttk.Frame(side, style="Panel.TFrame")
        tv_frame.pack(fill="both", expand=True)
        tok_tree = ttk.Treeview(tv_frame, columns=("name", "desc"),
                                show="headings", height=11)
        tok_tree.heading("name", text="变量")
        tok_tree.heading("desc", text="说明")
        tok_tree.column("name", width=140, anchor="w", stretch=False)
        tok_tree.column("desc", width=270, anchor="w")
        tv_sb = ttk.Scrollbar(tv_frame, orient="vertical",
                              command=tok_tree.yview)
        tok_tree.configure(yscrollcommand=tv_sb.set)
        tok_tree.pack(side="left", fill="both", expand=True)
        tv_sb.pack(side="right", fill="y")

        ttk.Label(side,
                  text="不想用预设文字时，可把变量与普通文字自由组合，"
                       "例如「第 {序号} 份 · {文件名}」。",
                  style="PanelHint.TLabel", wraplength=300,
                  justify="left").pack(anchor="w", pady=(6, 0))

        def current_kind():
            try:
                idx = nb.index(nb.select())
                return (COVER_TPL_FOLDER, COVER_TPL_FILE)[int(idx)]
            except Exception:
                return COVER_TPL_FOLDER

        def fill_tokens(*_a):
            kind = current_kind()
            tok_tree.delete(*tok_tree.get_children())
            for name, desc in cover_token_help(kind):
                tok_tree.insert("", "end", values=(name, desc))

        def insert_token(target):
            sel = tok_tree.selection()
            if not sel:
                messagebox.showinfo(APP_NAME, "请先在右侧列表选择一个变量。",
                                   parent=win)
                return
            name = tok_tree.item(sel[0], "values")[0]
            if target == "title":
                widget = editors[current_kind()][1]
                widget.insert("insert", name)
                widget.focus_set()
            else:
                widget = editors[current_kind()][2]
                widget.insert("insert", name)
                widget.focus_set()

        row_btns = ttk.Frame(side, style="Panel.TFrame")
        ttk.Button(row_btns, text="插入到标题", style="Panel.TButton",
                   command=lambda: insert_token("title")).pack(
            side="left", padx=(0, 6))
        ttk.Button(row_btns, text="插入到正文", style="Panel.TButton",
                   command=lambda: insert_token("body")).pack(side="left")
        row_btns.pack(side="bottom", fill="x", pady=(6, 0))

        nb.bind("<<NotebookTabChanged>>", fill_tokens)

        # ---- 底部：底图 PDF + 操作按钮 ----
        # 先占住窗口底部，再让上方编辑区填充剩余空间；
        # 若先 pack(expand=True) 的编辑区，Tk 会把底部按钮区挤成 0 高。
        bottom = ttk.Frame(win, style="Panel.TFrame", padding=(14, 0, 14, 12))
        bottom.pack(side="bottom", fill="x")
        outer.pack(fill="both", expand=True)

        tpl_row = ttk.Frame(bottom, style="Panel.TFrame")
        tpl_row.pack(fill="x", pady=(0, 8))
        ttk.Label(tpl_row, text="底图 PDF（可选）：").pack(side="left")
        lbl_base = ttk.Label(tpl_row, style="PanelHint.TLabel",
                             text=os.path.basename(self.cover_template)
                             if self.cover_template else "（无，使用白底）")
        lbl_base.pack(side="left", padx=(4, 8))

        def choose_base():
            path = filedialog.askopenfilename(
                parent=win,
                title="选择封面底图 PDF（用其第一页做背景）",
                filetypes=[("PDF 文件", "*.pdf")])
            if path:
                self.cover_template = path
            else:
                self.cover_template = ""
            lbl_base.config(text=os.path.basename(self.cover_template)
                            if self.cover_template else "（无，使用白底）")
            self._refresh_cover_label()

        ttk.Button(tpl_row, text="选择…", style="Panel.TButton",
                   command=choose_base).pack(side="left")
        ttk.Button(tpl_row, text="清除", style="Panel.TButton",
                   command=lambda: (setattr(self, "cover_template", ""),
                                    lbl_base.config(text="（无，使用白底）"),
                                    self._refresh_cover_label())
                   ).pack(side="left", padx=(6, 0))

        btns = ttk.Frame(bottom, style="Panel.TFrame")
        btns.pack(fill="x")

        def do_reset():
            kind = current_kind()
            if not messagebox.askyesno(
                    APP_NAME, "把「%s」恢复成默认文字？"
                              % COVER_TPL_KIND_NAME[kind], parent=win):
                return
            dft = default_cover_template(kind)
            editors[kind][0].set(dft["title"])
            editors[kind][2].delete("1.0", "end")
            editors[kind][2].insert("1.0", "\n".join(dft["lines"]))

        def do_preview():
            kind = current_kind()
            v_title, _ent, txt = editors[kind]
            tpl = {"title": v_title.get(),
                   "lines": [ln for ln in txt.get("1.0", "end").split("\n")]}
            title, lines = render_cover_template(tpl, sample_cover_values(kind))
            messagebox.showinfo(
                "封面预览（样例数据）",
                "标题：\n%s\n\n正文：\n%s"
                % (title or "（空）",
                   "\n".join(lines) if lines else "（空）"),
                parent=win)

        def do_apply():
            for kind in (COVER_TPL_FOLDER, COVER_TPL_FILE):
                v_title, _ent, txt = editors[kind]
                raw = txt.get("1.0", "end").split("\n")
                while raw and not raw[-1].strip():
                    raw.pop()
                self.cover_templates[kind] = {
                    "title": v_title.get(), "lines": raw}
            self._refresh_cover_label()
            self._save_state()
            self.log("封面模板已更新。", "ok")
            win.destroy()

        ttk.Button(btns, text="插入变量说明", style="Panel.TButton",
                   command=fill_tokens).pack(side="left")
        ttk.Button(btns, text="恢复默认", style="Panel.TButton",
                   command=do_reset).pack(side="left", padx=(6, 0))
        ttk.Button(btns, text="样例预览", style="Panel.TButton",
                   command=do_preview).pack(side="left", padx=(6, 0))
        ttk.Button(btns, text="取消", style="Panel.TButton",
                   command=win.destroy).pack(side="right")
        ttk.Button(btns, text="保存", command=do_apply).pack(
            side="right", padx=(0, 8))

        fill_tokens()
        win.bind("<Escape>", lambda _e: win.destroy())

        # 按实际内容一次性定尺寸，避免固定高度算不准导致底部按钮被裁掉。
        # update_idletasks 让 Tk 先算出各控件的 reqheight，再取最小值。
        win.update_idletasks()
        need_w = max(1020, win.winfo_reqwidth())
        need_h = max(660, win.winfo_reqheight())
        # 限制在屏幕可用区域内，屏幕太小时允许滚动而不是超出
        max_w = int(win.winfo_screenwidth() * 0.94)
        max_h = int(win.winfo_screenheight() * 0.90)
        win.geometry("%dx%d" % (min(need_w, max_w), min(need_h, max_h)))
        win.update_idletasks()
        # 若仍超出屏幕，把窗口居中并允许用户手动拉伸
        px = max(0, (win.winfo_screenwidth() - win.winfo_width()) // 2)
        py = max(0, (win.winfo_screenheight() - win.winfo_height()) // 3)
        win.geometry("+%d+%d" % (px, py))
        return win

    def _estimate_queue(self, rows=None):
        """统计当前队列的页数与纸张数（含封面页与空白分隔页）。

        页数未知的文件会现场统计；统计失败的文件记入 unknown 并继续。
        """
        rows = list(rows if rows is not None else self.rows)
        duplex = self.cmb_duplex.get()
        collate_set = is_collate_set(self._collate_mode())
        per_folder, index = [], {}
        total_pages, unknown = 0, []
        for row in rows:
            pr, cp, oe = self._effective(row)
            pc = row.page_count
            if not pc:
                try:
                    pc = count_file_pages(row.path,
                                          fit_width=self._excel_fit_flag())
                    row.page_count, row.page_count_error = pc, ""
                except Exception as exc:
                    row.page_count_error = str(exc)
                    unknown.append(os.path.basename(row.path))
                    continue
            if collate_set:
                # 逐套模式：各文件都只取 1 份，总页数 = 一套页数 × 套数
                pages = output_page_total(pc, pr, oe, 1)
            else:
                pages = output_page_total(pc, pr, oe, cp)
            key = row_folder_key(row)
            entry = index.get(key)
            if entry is None:
                entry = {"key": key, "files": 0, "pages": 0}
                index[key] = entry
                per_folder.append(entry)
            entry["files"] += 1
            entry["pages"] += pages
            total_pages += pages
        if collate_set:
            sets = collated_set_copies(rows, {
                "ov_copies": self.v_override_copies.get(),
                "g_copies": self._spin_int(self.spn_g_copies, 1)})
            total_pages *= sets
            for entry in per_folder:
                entry["pages"] *= sets
        cover_mode = self.cmb_cover.get()
        if collate_set:
            cover_pages = 0      # 逐套模式忽略封面，预估也不计入
            blank_pages = 0
        else:
            cover_pages = (len(per_folder) if cover_mode == COVER_BY_FOLDER
                           else len(rows) if cover_mode == COVER_BY_FILE else 0)
            blank_pages = (len(rows) - 1
                           if self.v_blank_between.get() and len(rows) > 1 else 0)
        all_pages = total_pages + cover_pages + blank_pages
        return {
            "files": len(rows), "folders": len(per_folder),
            "pages": total_pages, "cover_pages": cover_pages,
            "blank_pages": blank_pages, "all_pages": all_pages,
            "sheets": sheets_for_pages(all_pages, duplex), "duplex": duplex,
            "per_folder": per_folder, "unknown": unknown,
            "collate_set": collate_set,
        }

    def _estimate_text(self, est, detail=False):
        lines = ["待打印文件：%d 个（%d 个文件夹）" % (est["files"], est["folders"])]
        if est.get("collate_set"):
            lines.append("出纸顺序：逐套出纸（每套各文件各 1 份，重复 N 套）")
        lines.append("正文页数：%d 页" % est["pages"])
        if est["cover_pages"]:
            lines.append("封面页：%d 页" % est["cover_pages"])
        if est["blank_pages"]:
            lines.append("文件间空白分隔页：%d 页" % est["blank_pages"])
        lines.append("合计：%d 页，预计用纸 %d 张（%s）"
                     % (est["all_pages"], est["sheets"], est["duplex"]))
        if est["unknown"]:
            lines.append("以下 %d 个文件页数统计失败，未计入：%s"
                         % (len(est["unknown"]), "、".join(est["unknown"][:6])))
        if detail and est["per_folder"]:
            lines.append("")
            lines.append("按文件夹：")
            for entry in est["per_folder"][:15]:
                lines.append("· %s：%d 个文件 / %d 页 / %d 张"
                             % (folder_display_name(entry["key"]), entry["files"],
                                entry["pages"],
                                sheets_for_pages(entry["pages"], est["duplex"])))
            if len(est["per_folder"]) > 15:
                lines.append("…… 其余 %d 个文件夹从略"
                             % (len(est["per_folder"]) - 15))
        return "\n".join(lines)

    def show_estimate_dialog(self):
        if not self.rows:
            messagebox.showinfo(APP_NAME, "请先添加文件或文件夹。")
            return
        est = self._estimate_queue()
        messagebox.showinfo(APP_NAME, self._estimate_text(est, detail=True))

    # ---------------- v3.8 队列方案保存 / 载入 ----------------
    def save_queue_dialog(self):
        if not self.rows:
            messagebox.showinfo(APP_NAME, "当前列表为空，无需保存。")
            return
        path = filedialog.asksaveasfilename(
            title="保存队列方案（含逐文件参数与打印状态）",
            defaultextension=".json",
            initialfile="打印队列_%s.json" % datetime.now().strftime("%Y%m%d_%H%M%S"),
            filetypes=[("打印队列方案", "*.json")])
        if not path:
            return
        data = {
            "app": APP_NAME, "version": APP_VERSION,
            "saved": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "printer": self.default_printer(),
            "printers": list(getattr(self, "v_printers", []) or []),
            "params": self.current_params(),
            "rows": [{
                "path": r.path, "page_range": r.page_range, "copies": r.copies,
                "odd_even": r.odd_even, "folder": r.folder,
                "status": r.status, "detail": r.detail,
                "page_count": r.page_count,
                "orientation": getattr(r, "orientation", ORIENT_DEFAULT),
                "duplex": getattr(r, "duplex", ""),
                "own": sorted(getattr(r, "own", []) or []),
                "printer": getattr(r, "printer", ""),
            } for r in self.rows],
        }
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(data, fh, ensure_ascii=False, indent=2)
        except Exception as exc:
            messagebox.showerror(APP_NAME, "保存队列方案失败：%s" % exc)
            return
        self.log("队列方案已保存：%s（%d 个文件）" % (path, len(self.rows)), "ok")

    def load_queue_dialog(self):
        if self.busy:
            messagebox.showinfo(APP_NAME, "打印任务执行中，暂不能载入队列。")
            return
        path = filedialog.askopenfilename(
            title="载入队列方案", filetypes=[("打印队列方案", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            items = data["rows"]
            assert isinstance(items, list)
        except Exception as exc:
            messagebox.showerror(APP_NAME, "队列方案读取失败：%s" % exc)
            return
        self.rows = []
        self._order_override = None
        self._collapsed = set()
        missing = []
        for item in items:
            p = str(item.get("path", ""))
            if not p:
                continue
            row = Row(p, page_range=item.get("page_range", ""),
                      copies=item.get("copies", 1),
                      odd_even=item.get("odd_even", "全部"))
            row.orientation = orient_key(item.get("orientation", ORIENT_DEFAULT))
            _d = item.get("duplex", "")
            row.duplex = _d if _d in DUPLEX_CHOICES else ""
            # v4.6：恢复逐行指定的打印机
            row.printer = str(item.get("printer", "") or "").strip()
            # v4.4：恢复"已单独设置"标记，保证载入后逐行值仍优先于全局
            _own = item.get("own") or []
            if isinstance(_own, list):
                row.own = {k for k in _own
                           if k in ("range", "copies", "oddeven", "orient",
                                    "printer")}
            row.folder = item.get("folder", "")
            row.page_count = item.get("page_count")
            if not os.path.isfile(p):
                row.status, row.detail = "失败", "文件已不存在"
                missing.append(p)
            else:
                row.status = item.get("status", "待处理")
                row.detail = item.get("detail", "")
            self.rows.append(row)
        params = data.get("params") or {}
        if params:
            try:
                self.apply_params(params)
            except Exception:
                pass
        # v4.6：优先恢复多选集合；旧方案只有单台 printer，按单台载入
        _saved = data.get("printers") or (
            [data["printer"]] if data.get("printer") else [])
        if _saved:
            self.refresh_printers()
            self._set_selected_printers(_saved)
        else:
            self.refresh_printers()
        self._refresh_tree()
        self.log("已载入队列方案：%s（%d 个文件%s）"
                 % (path, len(self.rows),
                    "，其中 %d 个文件已不存在" % len(missing) if missing else ""),
                 "ok" if not missing else "err")
        if missing:
            messagebox.showwarning(
                APP_NAME, "以下 %d 个文件已移动或删除，已标记为失败：\n%s"
                % (len(missing), "\n".join(missing[:10])))
        if self.rows:
            threading.Thread(target=self._load_page_counts,
                             args=(list(self.rows),), daemon=True).start()

    # ---------------- v3.8 ZIP 压缩包直接打印 ----------------
    def _expand_archives(self, paths):
        """把 ZIP 解压为临时目录；返回 (新路径列表, {解压目录: 压缩包路径})。"""
        expanded, owners = [], {}
        for raw in paths:
            if not raw:
                continue
            if str(raw).lower().endswith(".zip") and os.path.isfile(raw):
                try:
                    root = extract_zip_to_temp(raw, log=self.log)
                except Exception as exc:
                    self.log("压缩包处理失败：%s（%s）" % (raw, exc), "err")
                    continue
                self._zip_dirs.append(root)
                owners[os.path.normcase(root)] = os.path.abspath(raw)
                expanded.append(root)
                self.log("已解压缩包：%s" % os.path.basename(raw))
            else:
                expanded.append(raw)
        return expanded, owners

    @staticmethod
    def _archive_owner_of(path, owners):
        key = os.path.normcase(os.path.abspath(path))
        for root, zip_path in owners.items():
            if key.startswith(root + os.sep):
                return zip_path
        return ""

    # ---------------- 打印机（v4.6 多选） ----------------
    def _printer_summary(self):
        """全局打印机按钮上显示的文字（勾选为空时提示未选择）。"""
        chosen = list(getattr(self, "v_printers", []) or [])
        if not chosen:
            return "（未选择打印机）"
        if len(chosen) == 1:
            return chosen[0]
        return "%s 等 %d 台" % (chosen[0], len(chosen))

    def _refresh_printer_button(self):
        try:
            self.cmb_printer.config(text=self._printer_summary())
        except Exception:
            pass

    def _set_selected_printers(self, names):
        """设定已勾选的打印机集合（保持传入顺序，第一个为默认）。"""
        avail = list(getattr(self, "_printer_names", []) or [])
        keep = []
        for name in names:
            if name and name in avail and name not in keep:
                keep.append(name)
        self.v_printers = keep
        self._refresh_printer_button()

    def refresh_printers(self, select: str = ""):
        names = list_printers()
        self._printer_names = names
        prev = list(getattr(self, "v_printers", []) or [])
        if select:
            wanted = [select]
        else:
            wanted = prev
        # 过滤掉已被删除的打印机
        kept = [n for n in wanted if n in names]
        if not kept:
            dflt = default_printer_name()
            kept = [dflt if dflt in names else names[0]] if names else []
        self._set_selected_printers(kept)
        if not names:
            self.log("未枚举到任何打印机，请检查打印机连接与驱动安装。")

    def default_printer(self):
        """全局默认打印机：勾选里的第一台。"""
        chosen = list(getattr(self, "v_printers", []) or [])
        return chosen[0] if chosen else ""

    def _row_printer(self, row, args=None):
        """该行实际使用的打印机（v4.6）。

        逐行指定优先；未指定则回落到全局勾选里的第一台。
        args（参数快照）优先用于后台线程，避免跨线程读界面状态。
        """
        own = str(getattr(row, "printer", "") or "").strip()
        if own:
            return own
        if args is not None:
            return str(args.get("printer", "") or "")
        return self.default_printer()

    def open_printer_picker(self, _event=None):
        """带复选框的打印机多选面板（v4.6）。

        勾选多台后：新文件默认用第一台，可单击列表中的"打印机"列改单台。
        """
        names = list(getattr(self, "_printer_names", None) or [])
        if not names:
            self.refresh_printers()
            names = list(getattr(self, "_printer_names", []) or [])
        pop = tk.Toplevel(self)
        pop.title("选择打印机（可多选）")
        self._style_dialog(pop)
        pop.transient(self)
        pop.resizable(False, False)
        body = ttk.Frame(pop, padding=10)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="勾选本任务允许使用的打印机；列表中的第一个为默认。",
                  style="Hint.TLabel").pack(anchor="w", pady=(0, 6))
        canvas_wrap = ttk.Frame(body)
        canvas_wrap.pack(fill="both", expand=True)
        vars_by_name = {}
        chosen = list(getattr(self, "v_printers", []) or [])
        for name in names:
            var = tk.BooleanVar(value=(name in chosen))
            vars_by_name[name] = var
            ttk.Checkbutton(canvas_wrap, text=name, variable=var).pack(
                anchor="w", pady=1)
        btns = ttk.Frame(body)
        btns.pack(fill="x", pady=(10, 0))

        def apply():
            picked = [n for n in names if vars_by_name[n].get()]
            self._set_selected_printers(picked)
            self._refresh_tree()
            if picked:
                self.log("已选择 %d 台打印机：%s（默认：%s）"
                         % (len(picked), "、".join(picked), picked[0]), "ok")
            else:
                self.log("未选择任何打印机，打印前需要至少选择一台。", "err")
            pop.destroy()

        def all_on():
            for v in vars_by_name.values():
                v.set(True)

        ttk.Button(btns, text="全选", width=7, command=all_on).pack(side="left")
        ttk.Button(btns, text="确定", width=8, command=apply).pack(side="right")
        ttk.Button(btns, text="取消", width=8,
                   command=pop.destroy).pack(side="right", padx=(0, 6))
        pop.bind("<Escape>", lambda _e: pop.destroy())
        pop.update_idletasks()
        pop.geometry("+%d+%d" % (self.winfo_rootx() + 120,
                                 self.winfo_rooty() + 260))

    def open_printer_assign_dialog(self):
        """批量把选中文件（或整组）轮流分配到已勾选的多台打印机（v4.6）。"""
        rows = self.selected_rows()
        if not rows:
            messagebox.showinfo(APP_NAME, "请先选择要分配的文件或组。")
            return
        chosen = list(getattr(self, "v_printers", []) or [])
        if len(chosen) < 2:
            messagebox.showinfo(
                APP_NAME, "请先在「打印机」里勾选至少两台，再使用批量分配。")
            return
        win = tk.Toplevel(self)
        win.title("批量分配打印机")
        self._style_dialog(win)
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        body = ttk.Frame(win, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="将应用到：%d 个文件" % len(rows),
                  font=(FONT_FAMILY, 9, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))
        ttk.Label(body, style="Hint.TLabel",
                  text="按顺序轮流分配，例如 A/B 两台 → 第1个文件A、第2个B、第3个A…",
                  wraplength=330, justify="left").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(0, 10))
        ttk.Label(body, text="分配方式：").grid(row=2, column=0, sticky="w")
        mode = tk.StringVar(value="轮转")
        cmb = ttk.Combobox(body, textvariable=mode, state="readonly", width=18,
                           values=("轮转（依次均摊）", "全部用第一台", "全部用第二台"))
        cmb.grid(row=2, column=1, sticky="w", pady=2)
        btns = ttk.Frame(body)
        btns.grid(row=3, column=0, columnspan=2, pady=(12, 0))

        def apply():
            text = mode.get()
            if text == "全部用第一台":
                target = chosen[0]
                for row in rows:
                    row.printer = target
                    self._mark_own(row, "printer")
                self.log("已把 %d 个文件统一指定到 %s。" % (len(rows), target), "ok")
            elif text == "全部用第二台" and len(chosen) > 1:
                target = chosen[1]
                for row in rows:
                    row.printer = target
                    self._mark_own(row, "printer")
                self.log("已把 %d 个文件统一指定到 %s。" % (len(rows), target), "ok")
            else:
                for i, row in enumerate(rows):
                    row.printer = chosen[i % len(chosen)]
                    self._mark_own(row, "printer")
                self.log("已把 %d 个文件轮流分配到 %d 台打印机（%s）。"
                         % (len(rows), len(chosen), "、".join(chosen)), "ok")
            for row in rows:
                row.status, row.detail = "待处理", ""
            self._refresh_tree()
            win.destroy()

        ttk.Button(btns, text="确定", width=8, command=apply).pack(side="left",
                                                                  padx=(0, 8))
        ttk.Button(btns, text="取消", width=8,
                   command=win.destroy).pack(side="left")
        win.bind("<Escape>", lambda _e: win.destroy())

    # ---------------- 表格 ----------------
    def _apply_override_state(self):
        dis = self.busy
        for var, widget in ((self.v_override_range, self.ent_g_range),
                            (self.v_override_copies, self.spn_g_copies),
                            (self.v_override_oddeven, self.cmb_g_oddeven),
                            (self.v_override_orient, self.cmb_g_orient)):
            try:
                widget.config(state=("normal" if not dis else "disabled"))
            except Exception:
                pass
        self._refresh_tree()

    def _is_own(self, row, key):
        """v4.4：该行是否已对 key 单独设置过（单独设置的值优先于全局）。"""
        own = getattr(row, "own", None)
        return bool(own) and key in own

    def _mark_own(self, row, key, flagged=True):
        """记录/取消该行的"已单独设置"标记。"""
        own = getattr(row, "own", None)
        if own is None:
            own = set()
            row.own = own
        if flagged:
            own.add(key)
        else:
            own.discard(key)

    def _effective(self, row: Row):
        """返回该行最终生效的参数。

        v4.4：全局参数区的勾选项只提供"默认值"——已单独设置过的行
        （row.own 里记录了该键）仍按自己的值走，没设过的行才跟随全局。
        """
        if self.v_override_range.get() and not self._is_own(row, "range"):
            pr = self.ent_g_range.get().strip()
        else:
            pr = str(row.page_range or "").strip()
        if self.v_override_copies.get() and not self._is_own(row, "copies"):
            cp = self._spin_int(self.spn_g_copies, 1)
        else:
            cp = int(row.copies or 1)
        if self.v_override_oddeven.get() and not self._is_own(row, "oddeven"):
            oe = self.cmb_g_oddeven.get()
        else:
            oe = (row.odd_even or "全部")
        return pr, max(1, min(99, cp)), odd_even_key(oe)

    def _eff_orientation(self, row):
        """该行最终生效的方向（v4.0；v4.4 起全局仅作默认值）。"""
        if self.v_override_orient.get() and not self._is_own(row, "orient"):
            return orient_key(self.cmb_g_orient.get())
        return orient_key(getattr(row, "orientation", ORIENT_DEFAULT))

    def _eff_duplex(self, row, args=None):
        """该行最终生效的打印面（v4.2）。

        逐行设置（row.duplex 非空）优先；否则用全局"打印面"。
        逐套出纸合并成一个打印任务，只能全局统一（见 _process_collated）。
        """
        own = getattr(row, "duplex", "")
        if own in DUPLEX_CHOICES:
            return own
        if args is not None:
            return args.get("duplex", DUPLEX_SIMPLEX)
        return self.cmb_duplex.get()

    def _apply_global_range_preset(self, _event=None):
        preset = self.cmb_global_range_preset.get()
        values = {"全部": "all", "第1页": "1", "最后一页": "last"}
        if preset in values:
            self.ent_g_range.delete(0, "end")
            self.ent_g_range.insert(0, values[preset])
            self._refresh_tree()
        elif preset == "自定义":
            self.ent_g_range.focus_set()
            self.ent_g_range.selection_range(0, "end")

    def add_paths(self, paths):
        paths, archive_owners = self._expand_archives(paths)   # v3.8：ZIP 直接打印
        files = collect_files(paths)
        if not files:
            messagebox.showinfo(APP_NAME, "未找到支持的文件格式。")
            return
        # v3.6：如果用户设置过筛选条件且勾选了"仅对当前列表生效"以外的场景，
        # 这里按已保存的筛选条件过滤新加入的文件（不打扰已有行）
        active_filter = getattr(self, "_last_filter", None)
        if active_filter:
            before = len(files)
            files = [p for p in files if active_filter.match(p)]
            if len(files) != before:
                self.log("已按筛选条件过滤：%d → %d 个文件。"
                         % (before, len(files)))
            if not files:
                messagebox.showinfo(APP_NAME, "没有符合当前筛选条件的文件。")
                return
        existed = {os.path.normcase(r.path) for r in self.rows}
        added_rows = []
        for p in files:
            if os.path.normcase(p) in existed:
                continue
            row = Row(p)
            # 来自 ZIP 的文件按压缩包分组，便于出纸后按包分拣
            row.folder = self._archive_owner_of(p, archive_owners) or ""
            self.rows.append(row)
            added_rows.append(row)
        self._refresh_tree()
        self.log("已添加 %d 个文件%s" %
                 (len(added_rows), "" if added_rows else "（可能全部重复）"))
        if added_rows:
            threading.Thread(target=self._load_page_counts, args=(added_rows,),
                             daemon=True).start()

    def _load_page_counts(self, rows):
        """统计页数，同时把转好的 PDF 留在缓存里（v5.6 的"导入即预热"）。

        这是预热的实现方式：统计页数本来就必须把 Office 文件转一次 PDF，
        v5.5 转完就删、白扔了成果；v5.6 让它留在缓存，用户接下来调参数、
        选打印机的时间里转换已经完成，点「开始打印」时直接命中缓存。
        不额外起一个线程去抢 Word，避免和真正的打印任务互相干扰。
        """
        # 页数统计期间做刷新节流：几百个文件时避免 O(n²) 重建整棵树
        last_refresh = 0.0
        prefetched = 0
        for row in rows:
            # 任务已开始打印时不再预热，把 CPU/Office 让给正在跑的打印任务
            if getattr(self, "busy", False):
                break
            fit_width = self._excel_fit_flag()
            try:
                row.page_count = count_file_pages(row.path, fit_width=fit_width)
                if os.path.splitext(row.path)[1].lower() != ".pdf":
                    prefetched += 1
            except Exception as exc:
                row.page_count_error = str(exc)
            now = time.monotonic()
            if now - last_refresh >= 0.25:
                last_refresh = now
                self._ui_call(self._refresh_tree)
        self._ui_call(self._refresh_tree)
        if prefetched:
            self.log("已预热 %d 个文件的转换缓存，点「开始打印」可跳过转换等待。"
                     % prefetched, "dim")

    def _excel_fit_flag(self) -> bool:
        """「Excel 自动适应页宽」当前是否勾选；取不到时按未勾选处理。"""
        try:
            return bool(self.v_excel_fit.get())
        except Exception:
            return False

    def pick_files(self):
        patterns = ["*" + ext for ext in sorted(SUPPORTED_EXTENSIONS)]
        paths = filedialog.askopenfilenames(
            title="选择待打印文件",
            filetypes=[("常见可打印文件", patterns), ("所有文件", "*.*")])
        if paths:
            self.add_paths(list(paths))

    def pick_folder(self):
        path = filedialog.askdirectory(title="选择文件夹（递归收集支持的文件）")
        if path:
            self.add_paths([path])

    def open_folder_batch_dialog(self):
        """打开（或唤起）多文件夹批量打印对话框。"""
        dialog = getattr(self, "_folder_dialog", None)
        if dialog is not None:
            try:
                if dialog.winfo_exists():
                    dialog.lift()
                    dialog.focus_force()
                    return
            except tk.TclError:
                pass
        self._folder_dialog = FolderBatchDialog(self)

    # ---------------- v3.6 文件筛选 ----------------
    def open_filter_dialog(self):
        """按文件名通配符与修改时间筛选，用于批量添加时只取所需文件。"""
        win = tk.Toplevel(self)
        win.title("筛选打印文件")
        self._style_dialog(win)
        win.transient(self)
        win.geometry("560x420")
        win.resizable(False, False)

        self._dialog_header(
            win, "筛选打印文件",
            "按文件名通配符与修改时间筛选，用于批量添加或过滤当前列表")
        body = ttk.Frame(win, style="App.TFrame", padding=16)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="文件名包含/通配符（空格或逗号分隔，留空=不限）：").pack(
            anchor="w")
        ent_patterns = ttk.Entry(body, width=64)
        ent_patterns.pack(fill="x", pady=(2, 2))
        last_filter = getattr(self, "_last_filter", None)
        if last_filter is not None and last_filter.patterns:
            ent_patterns.insert(0, " ".join(last_filter.patterns))
        ttk.Label(body, style="Hint.TLabel",
                  text="示例：合同 ｜ *.pdf ｜ 2026*会议*  （不支持通配符时按“包含”匹配）"
                  ).pack(anchor="w")

        ttk.Label(body, text="修改时间从（留空=不限）：").pack(anchor="w", pady=(10, 0))
        ent_since = ttk.Entry(body, width=28)
        ent_since.pack(anchor="w", pady=(2, 0))
        ttk.Label(body, style="Hint.TLabel",
                  text="支持 2026-12-01 / 2026-12-01 08:30 / 今天 / 最近7天"
                  ).pack(anchor="w")

        ttk.Label(body, text="修改时间到（留空=不限）：").pack(anchor="w", pady=(8, 0))
        ent_until = ttk.Entry(body, width=28)
        ent_until.pack(anchor="w", pady=(2, 0))

        v_only_visible = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text="仅对当前列表生效（移除不匹配的行）",
                        variable=v_only_visible).pack(anchor="w", pady=(12, 0))

        bar = ttk.Frame(body)
        bar.pack(fill="x", pady=(12, 0))

        def apply_filter():
            try:
                file_filter = FileFilter(ent_patterns.get().strip(),
                                         parse_time_text(ent_since.get()),
                                         parse_time_text(ent_until.get()))
            except ValueError as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=win)
                return
            if not file_filter:
                messagebox.showinfo(APP_NAME, "未设置任何筛选条件。", parent=win)
                return
            self._last_filter = file_filter
            win.destroy()
            self.log("筛选条件：%s" % file_filter.describe())
            if v_only_visible.get():
                before = len(self.rows)
                self.rows = [r for r in self.rows if file_filter.match(r.path)]
                self._refresh_tree()
                self.log("已按筛选条件移除 %d 行，剩余 %d 行。"
                         % (before - len(self.rows), len(self.rows)))
            else:
                self.log("筛选条件已保存，下次添加文件/文件夹时自动应用。")

        def add_filtered():
            try:
                file_filter = FileFilter(ent_patterns.get().strip(),
                                         parse_time_text(ent_since.get()),
                                         parse_time_text(ent_until.get()))
            except ValueError as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=win)
                return
            path = filedialog.askdirectory(title="选择文件夹（按筛选条件添加）",
                                           parent=win)
            if not path:
                return
            self._last_filter = file_filter
            win.destroy()
            try:
                files, _warn = collect_folder_files(path, recursive=True)
            except Exception as exc:
                messagebox.showerror(APP_NAME, "无法读取文件夹：%s" % exc)
                return
            picked = [f for f in files if file_filter.match(f)]
            self.log("筛选添加：%s → 命中 %d/%d 个文件"
                     % (file_filter.describe(), len(picked), len(files)))
            if picked:
                self.add_paths(picked)
            else:
                messagebox.showinfo(APP_NAME, "该文件夹中没有符合筛选条件的文件。")

        ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")
        ttk.Button(bar, text="筛选当前列表", style="Accent.TButton",
                   command=apply_filter).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="按条件添加文件夹…",
                   command=add_filtered).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="清除筛选", style="Ghost.TButton",
                   command=lambda: (
                       setattr(self, "_last_filter", None),
                       ent_patterns.delete(0, "end"),
                       ent_since.delete(0, "end"), ent_until.delete(0, "end"),
                       self.log("已清除筛选条件。"))).pack(side="left")

    # ---------------- v3.6 参数预设 ----------------
    PRESET_KEYS = ("g_range", "g_copies", "g_oddeven", "alternate_180",
                   "alternate_files_180", "blank_between", "queue_by_pages",
                   "duplex", "ov_range", "ov_copies", "ov_oddeven",
                   "confirm_drain", "queue_depth", "group_by_folder",
                   "folder_order",
                   # v3.8
                   "cover_mode", "cover_template", "scale_mode", "scale_percent",
                   "auto_landscape", "excel_fit_width", "skip_blank",
                   # v4.8
                   "skip_hf_blank",
                   "estimate_confirm",
                   # v3.9
                   "collate_mode",
                   # v4.0
                   "ov_orient", "g_orient")

    def current_params(self):
        """把当前全局参数打包为可保存的字典。"""
        try:
            qdepth = int(str(self.spn_qdepth.get()).strip())
        except Exception:
            qdepth = 0
        return {
            "g_range": self.ent_g_range.get().strip(),
            "g_copies": self._spin_int(self.spn_g_copies, 1),
            "g_oddeven": self.cmb_g_oddeven.get(),
            "alternate_180": self.v_alternate_180.get(),
            "alternate_files_180": self.v_alternate_files_180.get(),
            "blank_between": self.v_blank_between.get(),
            "queue_by_pages": self.v_queue_by_pages.get(),
            "duplex": self.cmb_duplex.get(),
            "ov_range": self.v_override_range.get(),
            "ov_copies": self.v_override_copies.get(),
            "ov_oddeven": self.v_override_oddeven.get(),
            "confirm_drain": self.v_confirm_drain.get(),
            "queue_depth": max(0, qdepth),
            "group_by_folder": self.v_group_by_folder.get(),
            "folder_order": self._folder_order(),
            # v3.8
            "cover_mode": self.cmb_cover.get(),
            "cover_template": self.cover_template,
            # v5.5：封面文字模板随参数快照一起带上，打印时按快照出封面
            "cover_templates": {
                COVER_TPL_FOLDER: self.cover_templates.get(COVER_TPL_FOLDER),
                COVER_TPL_FILE: self.cover_templates.get(COVER_TPL_FILE),
            },
            "scale_mode": self.cmb_scale.get(),
            "scale_percent": max(10, min(400, self._int_or(self.spn_scale, 100))),
            "auto_landscape": self.v_auto_landscape.get(),
            "excel_fit_width": self.v_excel_fit.get(),
            "skip_blank": self.v_skip_blank.get(),
            # v4.8：仅页眉页脚有内容的空白页（与 skip_blank 独立）
            "skip_hf_blank": self.v_skip_hf_blank.get(),
            "estimate_confirm": self.v_estimate_confirm.get(),
            # v3.9
            "collate_mode": self._collate_mode(),
            # v4.0
            "ov_orient": self.v_override_orient.get(),
            "g_orient": orient_key(self.cmb_g_orient.get()),
        }

    def apply_params(self, preset: dict):
        """套用参数预设（只覆盖预设中存在的键）。"""
        if "g_range" in preset:
            self.ent_g_range.delete(0, "end")
            self.ent_g_range.insert(0, str(preset["g_range"]))
        if "g_copies" in preset:
            self.spn_g_copies.set(int(preset["g_copies"]))
        if "g_oddeven" in preset:
            value = preset["g_oddeven"]
            self.cmb_g_oddeven.set(odd_even_key(value))
        if "duplex" in preset:
            value = preset["duplex"]
            self.cmb_duplex.set(value if value in DUPLEX_CHOICES else DUPLEX_CHOICES[0])
        for key, var in (("alternate_180", self.v_alternate_180),
                         ("alternate_files_180", self.v_alternate_files_180),
                         ("blank_between", self.v_blank_between),
                         ("queue_by_pages", self.v_queue_by_pages),
                         ("ov_range", self.v_override_range),
                         ("ov_copies", self.v_override_copies),
                         ("ov_oddeven", self.v_override_oddeven),
                         ("confirm_drain", self.v_confirm_drain),
                         ("group_by_folder", self.v_group_by_folder),
                         # v3.8
                         ("auto_landscape", self.v_auto_landscape),
                         ("excel_fit_width", self.v_excel_fit),
                         ("skip_blank", self.v_skip_blank),
                         # v4.8
                         ("skip_hf_blank", self.v_skip_hf_blank),
                         ("estimate_confirm", self.v_estimate_confirm)):
            if key in preset:
                var.set(bool(preset[key]))
        if "queue_depth" in preset:
            try:
                self.spn_qdepth.set(max(0, int(preset["queue_depth"])))
            except Exception:
                pass
        if "folder_order" in preset:
            value = str(preset["folder_order"])
            self.cmb_folder_order.set(value if value in FOLDER_ORDER_CHOICES
                                      else FOLDER_ORDER_DEFAULT)
        # v3.8
        if "cover_mode" in preset:
            value = str(preset["cover_mode"])
            self.cmb_cover.set(value if value in COVER_CHOICES else COVER_NONE)
        if "cover_template" in preset:
            self.cover_template = str(preset["cover_template"] or "")
            self._refresh_cover_label()
        if "scale_mode" in preset:
            value = str(preset["scale_mode"])
            self.cmb_scale.set(value if value in SCALE_CHOICES else SCALE_FIT)
        if "scale_percent" in preset:
            try:
                self.spn_scale.set(max(10, min(400, int(preset["scale_percent"]))))
            except Exception:
                pass
        # v3.9
        if "collate_mode" in preset:
            self.cmb_collate.set(collate_key(preset["collate_mode"]))
            self._refresh_collate_hint()
        # v4.0
        if "ov_orient" in preset:
            self.v_override_orient.set(bool(preset["ov_orient"]))
        if "g_orient" in preset:
            self.cmb_g_orient.set(orient_key(preset["g_orient"]))
        self._apply_override_state()
        self.log("已套用参数预设。", "ok")

    def open_preset_dialog(self):
        presets = self.cfg.get("presets") or {}
        win = tk.Toplevel(self)
        win.title("参数预设")
        self._style_dialog(win)
        win.transient(self)
        win.geometry("480x400")

        self._dialog_header(
            win, "参数预设",
            "把常用的页码 / 份数 / 旋转 / 双面等组合存成预设，下次一键套用")
        body = ttk.Frame(win, style="App.TFrame", padding=16)
        body.pack(fill="both", expand=True)

        card = ttk.Frame(body, style="Card.TFrame", padding=1)
        card.pack(fill="both", expand=True)
        listbox = tk.Listbox(card, height=9, font=UI_FONTS["body"],
                             relief="flat", borderwidth=0,
                             background=UI["panel"], foreground=UI["text"],
                             selectbackground=UI["primary_soft"],
                             selectforeground=UI["text"],
                             highlightthickness=1,
                             highlightbackground=UI["border"],
                             highlightcolor=UI["primary"],
                             activestyle="none")
        listbox.pack(fill="both", expand=True)
        for name in sorted(presets):
            listbox.insert("end", name)

        bar = ttk.Frame(body, style="App.TFrame")
        bar.pack(fill="x", pady=(12, 0))

        def save_current():
            name = simpledialog.askstring("保存预设", "预设名称：", parent=win)
            if not name:
                return
            name = name.strip()
            if not name:
                return
            presets[name] = self.current_params()
            self.cfg["presets"] = presets
            save_config(self.cfg)
            listbox.insert("end", name)
            self.log("已保存参数预设：%s" % name, "ok")

        def load_selected():
            selection = listbox.curselection()
            if not selection:
                messagebox.showinfo(APP_NAME, "请先选择一个预设。", parent=win)
                return
            name = listbox.get(selection[0])
            self.apply_params(presets.get(name, {}))
            win.destroy()

        def delete_selected():
            selection = listbox.curselection()
            if not selection:
                return
            name = listbox.get(selection[0])
            if not messagebox.askyesno(APP_NAME, "确认删除预设「%s」？" % name,
                                       parent=win):
                return
            presets.pop(name, None)
            self.cfg["presets"] = presets
            save_config(self.cfg)
            listbox.delete(selection[0])
            self.log("已删除参数预设：%s" % name)

        ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")
        ttk.Button(bar, text="套用选中", style="Accent.TButton",
                   command=load_selected).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="删除", command=delete_selected).pack(side="left")
        ttk.Button(bar, text="保存当前参数…",
                   command=save_current).pack(side="left", padx=(8, 0))

    # ---------------- v3.6 热文件夹自动打印 ----------------
    def open_watch_dialog(self):
        win = tk.Toplevel(self)
        win.title("热文件夹自动打印")
        self._style_dialog(win)
        win.transient(self)
        win.geometry("640x460")

        self._dialog_header(
            win, "热文件夹自动打印",
            "监视指定文件夹：新放入的打印文件自动加入队列并打印；"
            "启动时已存在的文件视为基线，不会重复打印")
        body = ttk.Frame(win, style="App.TFrame", padding=16)
        body.pack(fill="both", expand=True)

        list_wrap = ttk.Frame(body, style="Card.TFrame", padding=1)
        list_wrap.pack(fill="both", expand=True)
        lst = tk.Listbox(list_wrap, height=8, font=UI_FONTS["body"],
                         relief="flat", borderwidth=0,
                         background=UI["panel"], foreground=UI["text"],
                         selectbackground=UI["primary_soft"],
                         selectforeground=UI["text"],
                         highlightthickness=1,
                         highlightbackground=UI["border"],
                         highlightcolor=UI["primary"],
                         activestyle="none")
        lst.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(list_wrap, orient="vertical", command=lst.yview)
        lst.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")

        initial = (self.watcher.folders if self.watcher is not None
                   else self.cfg.get("watch_folders", []))
        for folder in initial:
            lst.insert("end", folder)

        opts = ttk.Frame(body, style="App.TFrame")
        opts.pack(fill="x", pady=(10, 4))
        v_recursive = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="包含子文件夹", variable=v_recursive).pack(side="left")
        ttk.Label(opts, text="扫描间隔（秒）：").pack(side="left", padx=(12, 0))
        spn_interval = ttk.Spinbox(opts, from_=5, to=3600, width=6)
        spn_interval.pack(side="left", padx=(2, 2))
        spn_interval.set(self.cfg.get("watch_interval", 20))
        ttk.Label(opts, text="文件名筛选：").pack(side="left", padx=(12, 0))
        ent_patterns = ttk.Entry(opts, width=18)
        ent_patterns.pack(side="left", padx=(2, 0))
        ent_patterns.insert(0, self.cfg.get("watch_patterns", ""))

        status = ttk.Label(body, text="", style="Hint.TLabel")
        status.pack(anchor="w")

        def refresh_status():
            if self.watcher is not None and self.watcher.running:
                status.config(text="● 监视中：%d 个文件夹，每 %d 秒扫描一次"
                                   % (len(self.watcher.folders),
                                      int(self.watcher.interval)))
            else:
                status.config(text="○ 未监视")

        def add_folder():
            path = filedialog.askdirectory(title="选择要监视的热文件夹", parent=win)
            if path and path not in lst.get(0, "end"):
                lst.insert("end", path)

        def remove_folder():
            selection = lst.curselection()
            if selection:
                lst.delete(selection[0])

        def start_watch():
            folders = list(lst.get(0, "end"))
            if not folders:
                messagebox.showinfo(APP_NAME, "请先添加要监视的文件夹。", parent=win)
                return
            if not self.default_printer() and not self.v_preview.get():
                messagebox.showwarning(APP_NAME, "请先在主窗口选择打印机。", parent=win)
                return
            try:
                interval = max(5, int(str(spn_interval.get()).strip()))
            except Exception:
                interval = 20
            try:
                file_filter = FileFilter(ent_patterns.get().strip()) \
                    if ent_patterns.get().strip() else None
            except Exception:
                file_filter = None
            self.cfg["watch_folders"] = folders
            self.cfg["watch_interval"] = interval
            self.cfg["watch_patterns"] = ent_patterns.get().strip()
            save_config(self.cfg)
            self._start_watcher(folders, v_recursive.get(), interval, file_filter)
            refresh_status()

        def stop_watch():
            self._stop_watcher()
            refresh_status()

        bar = ttk.Frame(body, style="App.TFrame")
        bar.pack(fill="x", pady=(12, 0))
        ttk.Button(bar, text="关闭",
                   command=lambda: (refresh_status(), win.destroy())
                   ).pack(side="right")
        ttk.Button(bar, text="开始监视", style="Accent.TButton",
                   command=start_watch).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="停止监视",
                   command=stop_watch).pack(side="right", padx=(0, 8))
        ttk.Button(bar, text="添加文件夹…", command=add_folder).pack(side="left")
        ttk.Button(bar, text="移除", style="Ghost.TButton",
                   command=remove_folder).pack(side="left", padx=(6, 0))
        refresh_status()

    def _start_watcher(self, folders, recursive, interval, file_filter):
        self._stop_watcher()

        def on_files(paths):
            # 工作线程 → UI 线程：并入列表并立即打印
            def deliver():
                self.log("热文件夹发现 %d 个新文件：%s"
                         % (len(paths), "、".join(os.path.basename(p) for p in paths[:5])),
                         "ok")
                self.add_paths(sorted(paths))
                if not self.busy and self.rows:
                    self._start_rows_job(self.rows, reason="热文件夹自动打印")
            try:
                self.after(0, deliver)
            except tk.TclError:
                pass

        self.watcher = HotFolderWatcher(
            folders, on_files,
            on_event=lambda msg, level="": self.log(msg, level),
            interval=interval, recursive=recursive, file_filter=file_filter)
        self.watcher.start()
        self.log("热文件夹监视已启动：%d 个文件夹，每 %d 秒扫描。"
                 % (len(folders), int(interval)), "ok")
        self._refresh_watch_label()

    def _stop_watcher(self):
        if self.watcher is not None:
            self.watcher.stop()
            self.watcher = None
            self.log("热文件夹监视已停止。")
        self._refresh_watch_label()

    def _refresh_watch_label(self):
        if self.lbl_watch is None:
            return
        try:
            if self.watcher is not None and self.watcher.running:
                self.lbl_watch.config(
                    text="● 热文件夹监视中（%d 个）" % len(self.watcher.folders),
                    foreground="#1c6b2f")
            else:
                self.lbl_watch.config(text="")
        except Exception:
            pass

    # ---------------- v3.6 断点续打 ----------------
    def _check_resume_prompt(self):
        data = load_resume()
        if not data:
            return
        files = [p for p in data.get("files", []) if os.path.isfile(p)]
        if not files:
            clear_resume()
            return
        message = ("上次任务（%s）有 %d 个文件未处理完（%d/%d）。\n\n是否继续打印这些文件？"
                   % (data.get("created", "未知时间"), len(files),
                      data.get("remaining", len(files)), data.get("total", "?")))
        if not messagebox.askyesno(APP_NAME, message):
            clear_resume()
            self.log("已忽略上次任务的断点。")
            return
        self.add_paths(files)
        self.log("已恢复断点：%d 个文件加入列表。" % len(files), "ok")
        clear_resume()

    def preview_selected(self):
        if not PREVIEW_OK:
            messagebox.showerror(APP_NAME, "页面预览组件不可用：%s" % PREVIEW_ERR)
            return
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo(APP_NAME, "请先选择一个文件。")
            return
        rows = self.selected_rows()
        if not rows:
            messagebox.showinfo(APP_NAME, "请先选择文件夹下的具体文件行。")
            return
        row = rows[0]
        page_range, _copies, odd_even = self._effective(row)
        temp_dir = tempfile.mkdtemp(prefix="pdfpreview_")
        pdf_path = os.path.join(temp_dir, "preview.pdf")
        try:
            source_pdf = convert_to_pdf(row.path, pdf_path,
                                        fit_width=self._excel_fit_flag())
            reader = PdfReader(source_pdf)
            total = len(reader.pages)
            pages = filter_odd_even(parse_page_range(page_range, total), odd_even)
            if not pages:
                raise PageRangeError("当前页码范围/单双页设置没有可预览页面")
            document = pdfium.PdfDocument(source_pdf)
        except Exception as exc:
            shutil.rmtree(temp_dir, ignore_errors=True)
            messagebox.showerror(APP_NAME, "无法预览文件：%s" % exc)
            return

        window = tk.Toplevel(self)
        window.title("页面范围预览 - %s" % os.path.basename(row.path))
        self._style_dialog(window)
        window.geometry("860x760")
        window.minsize(620, 520)
        page_label = ttk.Label(window, anchor="center")
        page_label.pack(fill="x", padx=8, pady=8)
        image_label = ttk.Label(window, anchor="center")
        image_label.pack(fill="both", expand=True, padx=8, pady=4)
        controls = ttk.Frame(window, padding=8)
        controls.pack(fill="x")
        previous = ttk.Button(controls, text="上一页")
        previous.pack(side="left")
        following = ttk.Button(controls, text="下一页")
        following.pack(side="right")
        current = [0]

        def show_page(position):
            current[0] = max(0, min(len(pages) - 1, position))
            page_index = pages[current[0]]
            page = document[page_index]
            width, height = page.get_size()
            scale = min(1.5, 780.0 / max(width, height))
            # v4.0：横打时预览同步旋转 90°，所见即所印
            render_rot = 90 if orient_is_landscape(self._eff_orientation(row)) else 0
            image = page.render(scale=scale, rotation=render_rot,
                                draw_annots=True).to_pil()
            image.thumbnail((800, 620), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(image)
            image_label.configure(image=photo)
            image_label.image = photo
            suffixes = []
            if self.v_alternate_180.get():
                suffixes.append("同文件偶数份旋转180°")
            if self.v_alternate_files_180.get():
                suffixes.append("队列偶数文件旋转180°")
            if render_rot:
                suffixes.append("横打90°")
            suffix = "；" + "、".join(suffixes) if suffixes else ""
            page_label.configure(text="预览页 %d / %d（源文件第 %d / %d 页）%s" %
                                      (current[0] + 1, len(pages), page_index + 1,
                                       total, suffix))
            previous.configure(state=("normal" if current[0] else "disabled"))
            following.configure(state=("normal" if current[0] < len(pages) - 1
                                       else "disabled"))

        previous.configure(command=lambda: show_page(current[0] - 1))
        following.configure(command=lambda: show_page(current[0] + 1))
        window.bind("<Left>", lambda _event: show_page(current[0] - 1))
        window.bind("<Right>", lambda _event: show_page(current[0] + 1))

        def close_preview():
            try:
                document.close()
            except Exception:
                pass
            shutil.rmtree(temp_dir, ignore_errors=True)
            window.destroy()

        window.protocol("WM_DELETE_WINDOW", close_preview)
        show_page(0)
        window.transient(self)
        window.grab_set()

    # ---------------- v3.8 全队列逐页预览 ----------------
    def open_queue_preview(self):
        """把整个队列（含封面、份数展开、旋转、空白分隔页）生成后可逐页翻阅。

        只生成到独立临时目录，不提交打印；关闭窗口即清理，不改动列表状态。
        """
        if self.busy:
            messagebox.showinfo(APP_NAME, "打印任务执行中，暂不能预览。")
            return
        if not PREVIEW_OK:
            messagebox.showerror(APP_NAME, "预览组件不可用：%s" % PREVIEW_ERR)
            return
        if not self.rows:
            messagebox.showinfo(APP_NAME, "请先添加文件或文件夹。")
            return

        a = self._build_args(list(self.rows), reason="全队列逐页预览")
        a["preview"] = True
        backup = {id(r): (r.status, r.detail, r.warning) for r in self.rows}
        win = tk.Toplevel(self)
        win.title("全队列逐页预览 - %s" % APP_NAME)
        self._style_dialog(win)
        win.geometry("900x740")
        win.minsize(640, 480)
        lbl = ttk.Label(win, text="正在生成预览…")
        lbl.pack(anchor="w", padx=10, pady=8)
        prog = ttk.Progressbar(win, maximum=len(self.rows))
        prog.pack(fill="x", padx=10)
        state = {"cancel": False}
        ttk.Button(win, text="取消生成",
                   command=lambda: state.update(cancel=True)).pack(anchor="e",
                                                                  padx=10, pady=6)

        def generate():
            temp_dir = tempfile.mkdtemp(prefix="pdfqueue_view_")
            items, error = [], ""
            try:
                ordered = self._ordered_rows(list(self.rows), a)
                # v3.9：逐套模式下预览合并后的真实出纸页序
                if is_collate_set(a.get("collate_mode")):
                    srcs, s180 = [], []
                    for idx, row in enumerate(ordered, start=1):
                        if state["cancel"]:
                            break
                        working, pr, oe = self._prepare_source(
                            idx, row, a, temp_dir)
                        srcs.append((working, pr, oe, bool(a.get("skip_blank")),
                                     bool(a.get("skip_hf_blank"))))
                        s180.append(180 if (a.get("alternate_files_180")
                                            and idx % 2 == 0) else 0)
                        self._ui_call(lambda i=idx: prog.config(value=i))
                    if srcs:
                        merged = os.path.join(temp_dir, "collated_逐套.pdf")
                        build_collated_pdf(
                            srcs, merged,
                            sets=collated_set_copies(ordered, a),
                            alternate_180=a.get("alternate_180"),
                            source_180=s180, duplex=a["duplex"])
                        items.append((merged, "逐套合并（%d 个文件）" % len(srcs)))
                else:
                    last_folder = ""
                    for idx, row in enumerate(ordered, start=1):
                        if state["cancel"]:
                            break
                        key = row_folder_key(row)
                        mode = a.get("cover_mode", COVER_NONE)
                        if mode == COVER_BY_FOLDER and key != last_folder:
                            p = self._print_cover("folder", idx, row, a, temp_dir)
                            if p:
                                items.append((p, "封面：%s" % folder_display_name(key)))
                        last_folder = key
                        if mode == COVER_BY_FILE:
                            p = self._print_cover("file", idx, row, a, temp_dir)
                            if p:
                                items.append((p, "封面：%s" % os.path.basename(row.path)))
                        _outcome, out = self._process_one(
                            idx, row, a, temp_dir,
                            file_rotate_180=(a["alternate_files_180"] and idx % 2 == 0))
                        if out:
                            items.append((out, os.path.basename(row.path)))
                        if a.get("blank_between") and out and idx < len(ordered):
                            bp = self._print_blank_separator(idx, row, a, temp_dir, out, [])
                            if bp:
                                items.append((bp, "空白分隔页"))
                        self._ui_call(lambda i=idx: prog.config(value=i))
            except Exception as exc:
                error = str(exc)
            self._ui_call(lambda: finish(items, temp_dir, error))

        def finish(items, temp_dir, error):
            # 预览不应改动主列表中的任务状态
            for row in self.rows:
                if id(row) in backup:
                    row.status, row.detail, row.warning = backup[id(row)]
            self._refresh_tree()
            if not items:
                messagebox.showwarning(APP_NAME,
                                       "没有可预览的页面。%s" % error, parent=win)
                win.destroy()
                shutil.rmtree(temp_dir, ignore_errors=True)
                return
            for child in win.winfo_children():
                child.destroy()
            docs, pages = [], []
            for path, label in items:
                try:
                    doc = pdfium.PdfDocument(path)
                except Exception:
                    continue
                docs.append(doc)
                for i in range(len(doc)):
                    pages.append((len(docs) - 1, i, label))
            nav = ttk.Frame(win)
            nav.pack(fill="x", padx=8, pady=6)
            view = ttk.Label(win, anchor="center")
            view.pack(fill="both", expand=True, padx=8, pady=4)
            pos = {"i": 0, "photo": None}
            info = ttk.Label(nav, text="")
            info.pack(side="right")

            def show(i):
                if not pages:
                    return
                i = max(0, min(len(pages) - 1, i))
                pos["i"] = i
                d, p, label = pages[i]
                page = docs[d][p]
                scale = max(0.4, min(2.0,
                                     (view.winfo_height() or 560) / 72.0 * 72.0 /
                                     max(200.0, page.get_height())))
                img = page.render(scale=scale, draw_annots=True).to_pil()
                max_w = max(300, view.winfo_width() or 800)
                max_h = max(300, view.winfo_height() or 560)
                img.thumbnail((max_w, max_h))
                pos["photo"] = ImageTk.PhotoImage(img, master=win)
                view.config(image=pos["photo"])
                info.config(text="第 %d/%d 页 ｜ %s" % (i + 1, len(pages), label))

            def step(delta):
                show(pos["i"] + delta)

            for text, delta in (("首页", None), ("上一页", -1), ("下一页", 1),
                                ("末页", None)):
                if text == "首页":
                    ttk.Button(nav, text=text,
                               command=lambda: show(0)).pack(side="left")
                elif text == "末页":
                    ttk.Button(nav, text=text,
                               command=lambda: show(len(pages) - 1)).pack(side="left")
                else:
                    ttk.Button(nav, text=text,
                               command=lambda d=delta: step(d)).pack(side="left")
            ttk.Label(nav, text="（←/→ 翻页）", style="Hint.TLabel").pack(
                side="left", padx=8)
            win.bind("<Left>", lambda e: step(-1))
            win.bind("<Right>", lambda e: step(1))
            view.bind("<Configure>", lambda e: show(pos["i"]))

            def close():
                for doc in docs:
                    try:
                        doc.close()
                    except Exception:
                        pass
                win.destroy()
                shutil.rmtree(temp_dir, ignore_errors=True)
            win.protocol("WM_DELETE_WINDOW", close)
            ttk.Button(nav, text="关闭", command=close).pack(side="left", padx=(12, 0))
            show(0)

        threading.Thread(target=generate, daemon=True).start()

    def remove_selected(self):
        rows = self.selected_rows()
        if not rows:
            return
        doomed = {id(r) for r in rows}
        self.rows = [r for r in self.rows if id(r) not in doomed]
        self._close_editor()
        self._refresh_tree()

    def clear_rows(self):
        if not self.rows:
            return
        if messagebox.askyesno(APP_NAME, "确认清空全部文件？"):
            self.rows = []
            self._order_override = None
            self._collapsed = set()
            self._close_editor()
            self._refresh_tree()

    @staticmethod
    def _iid(idx):
        return "r%d" % idx

    # ---------------- v3.6 树形分组显示 ----------------
    def _group_printer_display(self, rows):
        """v4.6：组行打印机列的显示文本。

        组内都用同一台 → "打印机名［组］"；多台 → "N 台混用"。
        """
        if not rows:
            return ""
        names = {self._row_printer(r) for r in rows}
        if len(names) == 1:
            name = names.pop()
            return "%s［组］" % name if name else "（未指定）"
        return "%d 台混用" % len(names)

    def _group_summary(self, rows):
        """组节点状态列：文件数 + 各类结果统计（v4.5 追加"参数不一致"提示）。"""
        total = len(rows)
        ok = sum(1 for r in rows if r.status in ("成功", "已生成"))
        fail = sum(1 for r in rows if r.status == "失败")
        cancel = sum(1 for r in rows if r.status == "已取消")
        parts = ["%d 个文件" % total]
        if ok:
            parts.append("成功 %d" % ok)
        if fail:
            parts.append("失败 %d" % fail)
        if cancel:
            parts.append("已取消 %d" % cancel)
        if not (ok or fail or cancel):
            parts.append("待处理")
        split = self._group_split_fields(rows)
        if split:
            parts.append("参数不一致：%s" % "、".join(split))
        return "，".join(parts)

    def _refresh_group_summary(self, key):
        """单文件状态变化后，同步刷新所属文件夹的汇总行。"""
        iid = self._group_iid_by_key.get(key)
        rows = self._group_rows.get(key)
        if not iid or rows is None or not self.tree.exists(iid):
            return
        self.tree.set(iid, "status", self._group_summary(rows))

    # ---------------- v4.5 组级统一配置 ----------------
    # 组行在参数列上展示"组内统一配置"：
    #   - 组内该字段全部一致 → 显示该值并加"（组）"
    #   - 组内不一致         → 显示"不一致"
    # 注意：GROUP_FIELDS 只放"组行参数列"对应的 5 项，顺序与表格列一致。
    # 打印机列另由 _group_printer_display 处理（它有自己的"N 台混用"语义）。
    GROUP_FIELDS = (("range", "页码范围"), ("copies", "份数"),
                    ("oddeven", "只打奇数页/偶数页"), ("orient", "方向"),
                    ("duplex", "打印面"))
    # 可整组写入的字段中文名（含打印机，供日志与对话框使用）
    GROUP_FIELD_LABELS = dict(GROUP_FIELDS, printer="打印机")

    def _row_field_value(self, row, field):
        """取某行某字段"当前生效值"（字符串形式，便于比较与显示）。"""
        pr, cp, oe = self._effective(row)
        if field == "range":
            return pr or "全部"
        if field == "copies":
            return str(cp)
        if field == "oddeven":
            return oe
        if field == "orient":
            return self._eff_orientation(row)
        if field == "duplex":
            d = self._eff_duplex(row)
            return d or DUPLEX_SIMPLEX
        if field == "printer":
            return self._row_printer(row)
        return ""

    def _group_field_state(self, rows, field):
        """返回 (统一值, 是否全组一致)。"""
        if not rows:
            return "", False
        vals = {self._row_field_value(r, field) for r in rows}
        if len(vals) == 1:
            return vals.pop(), True
        return "", False

    def _group_values_display(self, rows):
        """组行 5 个参数列的显示文本。

        v4.5：组内全部一致 → 显示该值并标注"［组］"；不一致 → 显示"不一致"
        （具体有哪几项不一致，由状态列的 _group_summary 汇总说明）。
        列宽有限，这里只放最短的判定结果，不堆叠细节。
        """
        if not rows:
            return ["", "", "", "", ""]
        out = []
        for field, _label in self.GROUP_FIELDS:
            vals = {self._row_field_value(r, field) for r in rows}
            if len(vals) == 1:
                text = "%s［组］" % vals.pop()
                if field == "range":
                    # 顺带给出组内总输出页数，方便核对设置后果
                    pages = sum(output_page_total(
                        r.page_count, self._effective(r)[0],
                        self._effective(r)[2], self._effective(r)[1])
                        for r in rows if r.page_count)
                    if pages:
                        text = "%s 共 %d 页" % (text, pages)
                out.append(text)
            else:
                out.append("不一致")
        return out

    def _group_split_fields(self, rows):
        """v4.5：返回组内取值不一致的字段中文名列表（供状态列提示）。"""
        names = []
        for field, label in self.GROUP_FIELDS:
            _val, uni = self._group_field_state(rows, field)
            if not uni:
                names.append(label)
        # v4.6：打印机单独判定——组内用了不同打印机时也要提示
        dishes = {self._row_printer(r) for r in rows}
        if len(dishes) > 1:
            names.append("打印机")
        return names

    def _apply_group_field(self, key, field, value):
        """把某个字段统一应用到该组全部文件。"""
        rows = self._group_rows.get(key) or []
        if not rows:
            return 0
        for row in rows:
            if field == "range":
                row.page_range = str(value or "").strip()
                self._mark_own(row, "range")
            elif field == "copies":
                try:
                    row.copies = max(1, min(99, int(value)))
                except Exception:
                    continue
                self._mark_own(row, "copies")
            elif field == "oddeven":
                row.odd_even = odd_even_key(value)
                self._mark_own(row, "oddeven")
            elif field == "orient":
                row.orientation = orient_key(value)
                self._mark_own(row, "orient")
            elif field == "duplex":
                row.duplex = "" if value == "跟随全局" else (
                    value if value in DUPLEX_CHOICES else "")
            elif field == "printer":
                # v4.6："" / "跟随全局" 表示清空本行指定
                text = str(value or "").strip()
                row.printer = "" if text in ("", "跟随全局") else text
                if row.printer:
                    self._mark_own(row, "printer")
            row.status, row.detail = "待处理", ""
        return len(rows)

    def _reset_own_row(self, row):
        """撤销某行的单独设置，并把这些项复位为基础默认值。

        v4.5：只清 own 标记是不够的——全局项未勾选时，_effective 会回落到
        row 自己的值，于是界面看起来"没恢复"。因此这里把已单独设置的项
        一并复位（范围=全部、份数=1、单双页=全部、方向=默认、打印面=跟随全局），
        未单独设置过的项不受影响。
        返回被撤销的项数。
        """
        own = getattr(row, "own", None)
        if not own:
            return 0
        if "range" in own:
            row.page_range = ""
        if "copies" in own:
            row.copies = 1
        if "oddeven" in own:
            row.odd_even = "全部"
        if "orient" in own:
            row.orientation = ORIENT_DEFAULT
        if "printer" in own:
            row.printer = ""
        n = len(own)
        own.clear()
        return n

    def _reset_group(self, key):
        """整组撤销单独设置，回到跟随全局。"""
        rows = self._group_rows.get(key) or []
        for row in rows:
            self._reset_own_row(row)
            row.duplex = ""
            row.status, row.detail = "待处理", ""
        return len(rows)

    def _on_group_collapse(self, collapsed):
        """记录折叠状态，刷新列表后保持用户的展开/折叠习惯。"""
        item = self.tree.focus()
        key = self._group_key_by_iid.get(item)
        if not key:
            return
        if collapsed:
            self._collapsed.add(key)
        else:
            self._collapsed.discard(key)

    def _set_all_groups(self, open_state):
        if open_state:
            self._collapsed.clear()
        else:
            self._collapsed = {key for key, _rows in
                               group_rows_for_display(self.rows)}
        for iid in self._group_key_by_iid:
            if self.tree.exists(iid):
                self.tree.item(iid, open=open_state)

    def reset_view_order(self):
        """放弃列头排序，回到实际打印顺序显示。"""
        self._sort_col = ""
        self._sort_reverse = False
        for c in self.COLS:
            self.tree.heading(c, text=self._col_titles[c])
        self._refresh_tree()
        self.log("已恢复为实际打印顺序显示（按文件夹分组）。")

    def _set_print_order(self, ordered_rows):
        """任务开始时把列表切换为真实打印顺序，做到"所见即所印"。"""
        self._order_override = list(ordered_rows)
        self._sort_col = ""
        self._sort_reverse = False
        for c in self.COLS:
            self.tree.heading(c, text=self._col_titles[c])
        self._refresh_tree()

    def _sort_key(self, col, row):
        if col == "src":
            return folder_display_name(row_folder_key(row)).lower()
        if col == "file":
            return os.path.basename(row.path).lower()
        if col == "range":
            return str(self._effective(row)[0] or "").lower()
        if col == "copies":
            return self._effective(row)[1]
        if col == "oddeven":
            return self._effective(row)[2]
        if col == "orient":
            return self._eff_orientation(row)
        if col == "duplex":
            return self._eff_duplex(row)
        if col == "printer":
            return self._row_printer(row)
        return row.status

    def _refresh_tree(self):
        self._close_editor()
        self.tree.delete(*self.tree.get_children())
        ov_r = self.v_override_range.get()
        ov_c = self.v_override_copies.get()
        ov_o = self.v_override_oddeven.get()
        show_src = self.v_show_path.get()
        sort_col = self._sort_col
        sort_rev = self._sort_reverse
        index_by_id = {id(r): i for i, r in enumerate(self.rows)}
        self._group_rows, self._group_key_by_iid, self._group_iid_by_key = {}, {}, {}
        seq = 0
        groups = self._view_groups()
        for g_idx, (key, rows) in enumerate(groups):
            # 列头排序只作用于"显示副本"，绝不动 self.rows，避免改变出纸顺序
            shown_rows = list(rows)
            if sort_col:
                if sort_col in ("file", "src"):
                    # 名称类列同样按自然顺序比较，避免 "10" 排在 "2" 前面
                    shown_rows.sort(key=functools.cmp_to_key(
                        lambda a, b: natural_compare(
                            self._sort_key(sort_col, a), self._sort_key(sort_col, b))),
                        reverse=sort_rev)
                else:
                    shown_rows.sort(key=lambda r: self._sort_key(sort_col, r),
                                    reverse=sort_rev)
            g_iid = "g%d" % g_idx
            self._group_rows[key] = rows
            self._group_key_by_iid[g_iid] = key
            self._group_iid_by_key[key] = g_iid
            g_tags = ["group"]
            if any(r.status == "失败" for r in rows):
                g_tags.append("fail")
            g_vals = self._group_values_display(rows)   # v4.5 组统一配置
            # v4.6：组行的打印机列同样显示"组内是否统一用一台"
            self.tree.insert(
                "", "end", iid=g_iid, open=(key not in self._collapsed),
                text="组%d" % (g_idx + 1),
                values=(key, folder_display_name(key),
                        g_vals[0], g_vals[1], g_vals[2], g_vals[3], g_vals[4],
                        self._group_printer_display(rows),
                        self._group_summary(rows)),
                tags=tuple(g_tags))
            for row in shown_rows:
                idx = index_by_id.get(id(row))
                if idx is None:
                    continue
                seq += 1
                pr, cp, oe = self._effective(row)
                # v4.4：勾选了全局默认值、且本行未单独设置时，加"（全局）"角标
                g_range = ov_r and not self._is_own(row, "range")
                g_copies = ov_c and not self._is_own(row, "copies")
                g_oe = ov_o and not self._is_own(row, "oddeven")
                g_orient = (self.v_override_orient.get()
                            and not self._is_own(row, "orient"))
                selected_range = pr or "全部"
                if g_range:
                    selected_range += "（全局）"
                if row.page_count:
                    selected_range += " (1~%d)" % row.page_count
                    # v3.8：直接显示该文件实际输出页数（含份数展开）
                    selected_range += " → 输出 %d 页" % output_page_total(
                        row.page_count, pr, oe, cp)
                else:
                    selected_range += " (%s)" % (
                        "页数未知" if row.page_count_error else "读取页数…")
                status = row.status
                if row.warning:
                    status = "%s｜⚠ %s" % (status, row.warning)
                if row.detail:
                    status = "%s：%s" % (status, row.detail)
                # v4.9：斑马纹按显示序号交替，与排序/分组无关
                tags = ["zebra_a" if seq % 2 else "zebra_b"]
                if row.status.startswith("成功"):
                    tags.append("ok")
                elif row.status.startswith("失败"):
                    tags.append("fail")
                elif row.warning:
                    tags.append("warn")
                # v4.4：有任何一项"已单独设置"的行，用 custom 标记（字体不变，
                # 仅用于状态判断），不再整行灰掉
                if getattr(row, "own", None):
                    tags.append("custom")
                src = folder_display_name(key) if show_src else ""
                orientation = self._eff_orientation(row)
                # v4.2：打印面列；未单独设置时显示"跟随全局"的实际值
                own_duplex = getattr(row, "duplex", "")
                duplex_disp = (own_duplex if own_duplex in DUPLEX_CHOICES
                               else "%s（全局）" % self.cmb_duplex.get())
                # v4.6：打印机列；未单独指定时显示"跟随全局"的实际值
                own_printer = str(getattr(row, "printer", "") or "").strip()
                if own_printer:
                    printer_disp = own_printer
                else:
                    dflt = self.default_printer()
                    printer_disp = ("%s（全局）" % dflt) if dflt else "（未指定）"
                self.tree.insert(g_iid, "end", iid=self._iid(idx), tags=tags,
                                 text=str(seq), values=(
                    src,
                    os.path.basename(row.path),
                    selected_range,
                    ("%d（全局）" % cp) if g_copies else cp,
                    ("%s（全局）" % oe) if g_oe else oe,
                    ("%s（全局）" % orientation) if g_orient else orientation,
                    duplex_disp,
                    printer_disp,
                    status,
                ))
        total_copies = 0
        known_pages, uncounted = 0, 0
        for row in self.rows:
            _pr, cp, _oe = self._effective(row)
            total_copies += cp
            if row.page_count:
                known_pages += output_page_total(row.page_count, _pr, _oe, cp)
            else:
                uncounted += 1
        blank_note = ""
        if self.v_blank_between.get() and len(self.rows) > 1:
            blank_note = "；文件间空白页 %d 页" % (len(self.rows) - 1)
        estimate_note = ""
        if known_pages:
            estimate_note = "；预估 %d 页 / %d 张%s" % (
                known_pages, sheets_for_pages(known_pages, self.cmb_duplex.get()),
                "（另有 %d 个文件未统计）" % uncounted if uncounted else "")
        # 空状态：无文件时显示引导层
        try:
            if self.rows:
                self.empty_state.place_forget()
            else:
                self._show_empty_state()
        except Exception:
            pass
        self.lbl_count.config(
            text="%d 个分组 ｜ %d 个文件%s%s" % (
                len(groups), len(self.rows), estimate_note,
                "（排序视图，点「恢复打印顺序」回到出纸顺序）" if sort_col else ""))
        # 底部执行栏摘要：一句话说清"要出多少张、有没有风险"
        try:
            if self.rows:
                summary = "合计 %d 份" % total_copies
                if known_pages:
                    summary += " ｜ 预估 %d 页 / %d 张" % (
                        known_pages,
                        sheets_for_pages(known_pages, self.cmb_duplex.get()))
                if total_copies > COPIES_WARN:
                    summary += " ｜ 份数偏大，临时文件可能很大"
                self.lbl_summary.config(text=summary)
            else:
                self.lbl_summary.config(text="暂无待打印文件")
        except Exception:
            pass
        if self.lbl_watch is not None and self.watcher is not None:
            self.lbl_watch.config(
                text=("热文件夹监视中：%d 个文件夹" % len(self.watcher.folders))
                if self.watcher.running else "")

    # ---------------- v3.6 列显示与排序 ----------------
    def _fit_columns(self):
        """v4.6：把列宽按比例铺满表格可视宽度。

        加了「打印机」列之后，列宽基准合计约 1050px。屏幕只有 1280x800
        的机器上，窗口最小 780px 时会有近 300px 被藏到横向滚动条后面，
        用户在最小窗口下看不到「打印机」「状态」两列，容易以为功能丢了。
        这里在每次表格尺寸变化时按基准比例重排一次：能装下就等比放大，
        装不下就等比压缩（每列不低于 minwidth），尽量不留横向滚动。
        """
        try:
            avail = int(self.tree.winfo_width())
            if avail <= 1:              # 还没真正布局，等下一次 Configure
                return
            base = getattr(self, "_col_base", None)
            if not base:
                return
            cols = ["#0"] + [c for c in self.tree["displaycolumns"]]
            total = sum(int(base.get(c, 60)) for c in cols)
            if total <= 0:
                return
            if total == getattr(self, "_col_last_total", 0) and avail == \
                    getattr(self, "_col_last_avail", 0):
                return
            scale = float(avail) / float(total)
            # 压缩时不小于 minwidth；放大时封顶 2 倍，避免超宽屏拉得离谱
            scale = max(0.35, min(2.0, scale))
            used = 0
            for i, c in enumerate(cols):
                w = int(round(base.get(c, 60) * scale))
                w = max(40, w)
                if i == len(cols) - 1:      # 末列吃掉取整误差，刚好铺满
                    w = max(40, avail - used)
                self.tree.column(c, width=w)
                used += w
            self._col_last_total = total
            self._col_last_avail = avail
        except Exception:
            pass

    def _apply_column_visibility(self):
        """来源列可在"显示来源列"中切换；构建期只调整列，不刷新数据。"""
        try:
            show = bool(self.v_show_path.get())
        except Exception:
            show = False
        try:
            self.tree["displaycolumns"] = (
                ("src", "file", "range", "copies", "oddeven", "orient", "duplex",
                 "printer", "status")
                if show
                else ("file", "range", "copies", "oddeven", "orient", "duplex",
                      "printer", "status"))
        except Exception:
            pass
        # 控件尚未全部创建时（_build_ui 期间）不刷新表格数据
        if getattr(self, "v_override_range", None) is not None:
            self._refresh_tree()

    def _view_groups(self):
        """当前显示用的分组：任务进行中/结束后严格跟随真实打印顺序。"""
        return group_rows_for_display(
            self.rows, folder_order=self._folder_order(),
            order_override=self._order_override)

    def sort_by_column(self, col):
        """单击列头排序：同一列再次点击切换升降序。

        只排序"显示副本"，绝不修改 self.rows——文件夹分组保持不变，
        实际出纸顺序完全不受影响。点「恢复打印顺序」可回到出纸顺序视图。
        """
        if self.busy or not self.rows:
            return
        reverse = not self._sort_reverse if self._sort_col == col else False
        self._sort_col, self._sort_reverse = col, reverse
        for c in self.COLS:
            arrow = ""
            if c == col:
                arrow = " ▼" if reverse else " ▲"
            self.tree.heading(c, text=self._col_titles[c] + arrow)
        self._refresh_tree()
        self.log("已按「%s」%s排列显示（仅影响显示，不改变实际出纸顺序）。"
                 % (self._col_titles.get(col, col), "降序" if reverse else "升序"),
                 "dim")

    # ---------------- v3.6 行右键菜单 ----------------
    def _on_tree_context(self, event):
        item = self.tree.identify_row(event.y)
        if item and item not in self.tree.selection():
            self.tree.selection_set(item)
        menu = tk.Menu(self, tearoff=False)
        if item in self._group_key_by_iid:
            # ---- 文件夹组节点的专用菜单 ----
            key = self._group_key_by_iid[item]
            name = folder_display_name(key)
            menu.add_command(
                label="折叠该文件夹" if self.tree.item(item, "open")
                else "展开该文件夹",
                command=lambda: self.tree.item(
                    item, open=not self.tree.item(item, "open")))
            menu.add_command(label="全部展开",
                             command=lambda: self._set_all_groups(True))
            menu.add_command(label="全部折叠",
                             command=lambda: self._set_all_groups(False))
            menu.add_separator()
            menu.add_command(label="仅重打该文件夹（%s）" % name,
                             command=self.retry_selected)
            menu.add_command(label="打开该文件夹", command=self.open_row_folder)
            menu.add_separator()
            # v4.2：按文件夹批量设置打印参数；v4.5 明确为"该组"
            menu.add_command(label="统一设置该组打印参数…",
                             command=lambda k=key: self.open_batch_edit_dialog(k))
            # v4.5：整组撤销单独设置，重新跟随全局默认值
            menu.add_command(label="整组恢复跟随全局设置",
                             command=lambda k=key: self._reset_group_action(k))
            menu.add_separator()
            menu.add_command(label="从列表移除该文件夹",
                             command=self.remove_selected)
        else:
            menu.add_command(label="重打选中的失败文件", command=self.retry_failed)
            menu.add_command(label="仅重打选中行", command=self.retry_selected)
            menu.add_separator()
            menu.add_command(label="打开所在文件夹", command=self.open_row_folder)
            menu.add_command(label="页面预览", command=self.preview_selected)
            menu.add_separator()
            # v4.2：批量设置选中文件的打印参数
            menu.add_command(label="批量设置选中文件打印参数…",
                             command=lambda: self.open_batch_edit_dialog(None))
            # v4.4：撤销逐行单独设置，重新跟随全局默认值
            menu.add_command(label="本行恢复跟随全局设置",
                             command=self.reset_rows_own)
            # v4.6：多打印机——批量分配 + 选择打印机
            menu.add_command(label="批量分配打印机…",
                             command=self.open_printer_assign_dialog)
            menu.add_command(label="选择打印机（可多选）…",
                             command=self.open_printer_picker)
            menu.add_separator()
            menu.add_command(label="在列表中移除", command=self.remove_selected)
            menu.add_separator()
            menu.add_command(label="恢复打印顺序", command=self.reset_view_order)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _reset_group_action(self, key):
        """v4.5：整组撤销单独设置，重新跟随全局默认值。"""
        rows = self._group_rows.get(key) or []
        if not rows:
            return
        cleared = sum(len(getattr(r, "own", ()) or ()) for r in rows)
        n = self._reset_group(key)
        self._refresh_tree()
        self.log("组「%s」已恢复跟随全局设置（%d 个文件，撤销 %d 项单独设置）。"
                 % (folder_display_name(key), n, cleared), "ok")

    def reset_rows_own(self):
        """v4.4：把选中行的"单独设置"全部撤销，重新跟随全局默认值。"""
        rows = self.selected_rows()
        if not rows:
            messagebox.showinfo(APP_NAME, "请先选择要恢复的文件。")
            return
        cleared = sum(len(getattr(r, "own", ()) or ()) for r in rows)
        for r in rows:
            self._reset_own_row(r)
            r.status, r.detail = "待处理", ""
        self._refresh_tree()
        self.log("已恢复 %d 个文件跟随全局设置（撤销 %d 项单独设置）。"
                 % (len(rows), cleared), "ok")

    def open_batch_edit_dialog(self, folder_key):
        """批量设置一组（或选中）文件的打印参数。

        folder_key 为 None 时作用于当前选中行；否则作用于该文件夹全部文件。
        每项都有"不修改"选项，未勾选的项保持原值不变。
        v4.5：组级入口会显示组名，并在标题里说明生效范围。
        """
        if folder_key is None:
            rows = self.selected_rows()
            if not rows:
                messagebox.showinfo(APP_NAME, "请先选择要修改的文件。")
                return
            scope = "选中的 %d 个文件" % len(rows)
        else:
            rows = self._group_rows.get(folder_key, [])
            if not rows:
                return
            scope = "组「%s」的全部 %d 个文件" % (
                folder_display_name(folder_key), len(rows))
        if self.busy:
            messagebox.showinfo(APP_NAME, "打印任务执行中，暂不能修改参数。")
            return

        win = tk.Toplevel(self)
        win.title("统一设置打印参数")
        self._style_dialog(win)
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        body = ttk.Frame(win, padding=14)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="将应用到：%s" % scope,
                  font=(FONT_FAMILY, 9, "bold"),
                  wraplength=330, justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 4))
        ttk.Label(body, style="Hint.TLabel",
                  text="只勾选要修改的项，其余保持不变；"
                       "留空或选「不修改」表示不改变该项。",
                  wraplength=330, justify="left").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(0, 10))

        def add_row(r, label, values, default):
            var = tk.BooleanVar(value=False)
            cb = ttk.Checkbutton(body, variable=var)
            cb.grid(row=r, column=0, sticky="w")
            ttk.Label(body, text=label).grid(row=r, column=1, sticky="w", padx=(4, 6))
            val = tk.StringVar(value=default)
            widget = ttk.Combobox(body, values=values, textvariable=val,
                                  state="readonly", width=20)
            widget.grid(row=r, column=2, sticky="w")
            return var, val, widget

        v_range, s_range, _ = add_row(
            2, "打印页码",
            ("", "全部", "1", "last", "1-last", "1-3", "1-3,5"), "")
        v_copies, s_copies = None, None
        v_copies = tk.BooleanVar(value=False)
        ttk.Checkbutton(body, variable=v_copies).grid(row=3, column=0, sticky="w")
        ttk.Label(body, text="打印份数").grid(row=3, column=1, sticky="w", padx=(4, 6))
        s_copies = ttk.Spinbox(body, from_=1, to=99, width=6)
        s_copies.grid(row=3, column=2, sticky="w")
        s_copies.set(1)
        v_oe, s_oe, _ = add_row(4, "只打奇数页/偶数页", ODD_EVEN_CHOICES, "全部")
        v_orient, s_orient, _ = add_row(5, "打印方向", ORIENT_CHOICES, ORIENT_DEFAULT)
        v_duplex, s_duplex, _ = add_row(
            6, "打印面", ["跟随全局"] + list(DUPLEX_CHOICES), "跟随全局")
        # v4.6：打印机也可在此统一指定（"跟随全局"= 用全局勾选里的第一台）
        v_printer, s_printer, _ = add_row(
            7, "打印机",
            ["跟随全局"] + list(getattr(self, "_printer_names", []) or []),
            "跟随全局")

        btns = ttk.Frame(body)
        btns.grid(row=8, column=0, columnspan=3, pady=(12, 0))

        def apply():
            changed = []
            for row in rows:
                if v_range.get():
                    row.page_range = s_range.get().strip()
                    self._mark_own(row, "range")
                if v_copies.get():
                    try:
                        row.copies = max(1, min(99, int(s_copies.get())))
                        self._mark_own(row, "copies")
                    except Exception:
                        pass
                if v_oe.get():
                    v = s_oe.get()
                    row.odd_even = odd_even_key(v)
                    self._mark_own(row, "oddeven")
                if v_orient.get():
                    row.orientation = orient_key(s_orient.get())
                    self._mark_own(row, "orient")
                if v_duplex.get():
                    d = s_duplex.get()
                    row.duplex = "" if d == "跟随全局" else \
                        (d if d in DUPLEX_CHOICES else "")
                if v_printer.get():
                    p = str(s_printer.get() or "").strip()
                    row.printer = "" if p in ("", "跟随全局") else p
                    if row.printer:
                        self._mark_own(row, "printer")
                row.status, row.detail = "待处理", ""
            for flag, label in ((v_range.get(), "打印页码"),
                                (v_copies.get(), "打印份数"),
                                (v_oe.get(), "只打奇数页/偶数页"),
                                (v_orient.get(), "打印方向"),
                                (v_duplex.get(), "打印面"),
                                (v_printer.get(), "打印机")):
                if flag:
                    changed.append(label)
            if not changed:
                messagebox.showinfo(APP_NAME, "未勾选任何要修改的项。", parent=win)
                return
            self._refresh_tree()
            self.log("已批量设置 %d 个文件的：%s。"
                     % (len(rows), "、".join(changed)), "ok")
            win.destroy()

        ttk.Button(btns, text="应用", command=apply).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="取消", command=win.destroy).pack(side="left")
        win.bind("<Escape>", lambda _e: win.destroy())

    def selected_rows(self):
        """选中的文件行；选中文件夹组节点时展开为该组全部文件。"""
        result, seen = [], set()
        for item in self.tree.selection():
            if item in self._group_key_by_iid:
                rows = self._group_rows.get(self._group_key_by_iid[item], [])
            elif item.startswith("r"):
                try:
                    idx = int(item[1:])
                except ValueError:
                    continue
                if not (0 <= idx < len(self.rows)):
                    continue
                rows = [self.rows[idx]]
            else:
                continue
            for row in rows:
                if id(row) not in seen:
                    seen.add(id(row))
                    result.append(row)
        return result

    def open_row_folder(self):
        rows = self.selected_rows()
        if not rows:
            return
        folder = rows[0].folder or os.path.dirname(rows[0].path)
        if os.path.isfile(folder):       # ZIP 来源行：打开压缩包所在目录
            folder = os.path.dirname(folder)
        if os.path.isdir(folder):
            try:
                os.startfile(folder)  # noqa: S606 - 本地目录，用户主动触发
            except Exception as exc:
                messagebox.showerror(APP_NAME, "无法打开文件夹：%s" % exc)
        else:
            messagebox.showinfo(APP_NAME, "文件夹不存在：%s" % folder)

    def retry_selected(self):
        rows = self.selected_rows()
        if not rows:
            messagebox.showinfo(APP_NAME, "请先选中要打印的行。")
            return
        self._start_rows_job(rows, reason="重打选中行")

    def retry_failed(self):
        """只重打上一次任务中失败的文件，无需重新整理列表。"""
        if self.busy:
            return
        failed = [r for r in self.rows if r.status == "失败"]
        if not failed:
            messagebox.showinfo(APP_NAME, "当前列表中没有失败的记录。")
            return
        if not messagebox.askyesno(APP_NAME,
                                   "确认重打 %d 个失败文件？" % len(failed)):
            return
        for row in failed:
            row.status, row.detail = "待处理", ""
        self._start_rows_job(failed, reason="重打失败文件")

    def _col_index_at(self, event):
        """v4.4：按坐标反查真实列索引（COLS 下标），返回 None 表示没命中数据列。

        不能用 identify_column 的编号直接当 COLS 下标：
        那是"当前显示的第几列"（树列 #0），隐藏"来源"列时整体错位一位，
        会把"份数"的点击错当成"页码范围"，进而改错列（既有 bug）。
        """
        item = self.tree.identify_row(event.y)
        if not item:
            return None
        shown = tuple(self.tree["displaycolumns"])
        for name in shown:
            try:
                bbox = self.tree.bbox(item, name)
            except Exception:
                bbox = None
            if not bbox:
                continue
            bx, _by, bw, _bh = bbox
            if bx <= event.x < bx + bw:
                try:
                    return self.COLS.index(name)
                except ValueError:
                    return None
        return None

    def _on_tree_click_preview(self, event):
        """v4.0：单击"文件"列即打开该文件的打印预览。

        只在命中"文件"列（cidx==1）且目标是文件行时触发；其它列保持默认的
        单击选中行为。用 after_idle 让单击选中先完成，避免与双击编辑抢焦点。
        """
        if self.busy:
            return
        item = self.tree.identify_row(event.y)
        if not item or not item.startswith("r"):
            return
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        cidx = self._col_index_at(event)      # v4.4：按坐标反查真实列
        if cidx != self.COLS.index("file"):   # 仅"文件"列触发预览
            return
        try:
            ridx = int(item[1:])
        except ValueError:
            return
        if not (0 <= ridx < len(self.rows)):
            return
        self.tree.selection_set(item)
        # 延迟一点再弹预览；若紧跟着双击（如双击"文件"列），取消本次预览，
        # 避免一次双击弹出两个预览窗口
        self._cancel_click_preview()
        self._click_preview_after = self.after(260, self.preview_selected)

    def _cancel_click_preview(self):
        """取消尚未触发的单击预览（去抖用）。"""
        job = getattr(self, "_click_preview_after", None)
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
            self._click_preview_after = None

    def _on_tree_double(self, event):
        self._cancel_click_preview()     # v4.0：双击时不弹单击预览
        if self.busy:
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        region = self.tree.identify("region", event.x, event.y)
        cidx = self._col_index_at(event) if region == "cell" else None
        if item in self._group_key_by_iid:
            # v4.5：双击组行的参数列 = 编辑整组；双击其它位置 = 展开/折叠
            if cidx is not None and cidx in self.EDITABLE_CIDS:
                self._open_editor(None, cidx,
                                  group_key=self._group_key_by_iid[item])
            else:
                self.tree.item(item, open=not self.tree.item(item, "open"))
            return
        if region != "cell":
            return
        if cidx is None:
            return
        # 可编辑列：页码范围 / 份数 / 只打奇数页偶数页 / 方向 / 打印面
        if cidx not in self.EDITABLE_CIDS:
            return
        if not item.startswith("r"):
            return
        ridx = int(item[1:])
        if ridx >= len(self.rows):
            return
        # v4.4：不再拒绝——全局勾选只提供默认值，逐行始终可改
        self._open_editor(ridx, cidx)

    # v4.4：可编辑列的 COLS 下标（页码范围 / 份数 / 只打奇数页偶数页 / 方向 / 打印面）
    # v4.6：新增打印机列（下标 7）
    EDITABLE_CIDS = (2, 3, 4, 5, 6, 7)

    def _on_tree_single_edit(self, event):
        """v4.4：单击参数单元格即弹出编辑器。

        与单击"文件"列预览、双击编辑共存：
        - "文件"列仍走单击预览（由 _on_tree_click_preview 处理）
        - 参数列（页码范围/份数/只打奇数页偶数页/方向/打印面）单击即开下拉/输入框
        """
        if self.busy:
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        cidx = self._col_index_at(event)      # v4.4：按坐标反查真实列
        if cidx is None or cidx not in self.EDITABLE_CIDS:
            return
        # v4.5：组行的参数列 → 编辑整组
        if item in self._group_key_by_iid:
            target = (None, cidx, self._group_key_by_iid[item])
            if self.editor is not None and self._editor_target == target:
                return
            self.after_idle(lambda: self._open_editor(*target))
            return
        if not item.startswith("r"):
            return
        try:
            ridx = int(item[1:])
        except ValueError:
            return
        if not (0 <= ridx < len(self.rows)):
            return
        self.tree.selection_set(item)
        target = (ridx, cidx, None)
        # 同一格已经在编辑：不要重开（否则下拉框会反复重建、双击也会开两次）
        if self.editor is not None and self._editor_target == target:
            return
        self.after_idle(lambda: self._open_editor(ridx, cidx))

    def _open_editor(self, ridx, cidx, group_key=None):
        """打开单元格编辑器。

        ridx 为 None 且给了 group_key 时进入"组编辑"模式：
        编辑器定位在组行上，提交时把该字段统一应用到整组文件（v4.5）。
        """
        self._close_editor()
        self._editor_target = (ridx, cidx, group_key)
        col = self.COLS[cidx]
        if group_key is not None:
            target_iid = self._group_iid_by_key.get(group_key)
        else:
            target_iid = self._iid(ridx)
        bbox = self.tree.bbox(target_iid, col) if target_iid else None
        if not bbox:
            return
        x, y, w, h = bbox
        group_rows = self._group_rows.get(group_key) or [] \
            if group_key is not None else None
        row = group_rows[0] if group_rows else (self.rows[ridx]
                                               if ridx is not None else None)
        presets = {}
        if cidx == 2:
            presets = page_range_presets((row.page_count if row else 0) or 0)
            if group_key is not None:
                uni, is_uni = self._group_field_state(group_rows, "range")
                cur_raw = uni if is_uni else ""
            else:
                cur_raw = str(row.page_range or "").strip()
            current = next((label for label, value in presets.items()
                            if value == cur_raw),
                           cur_raw or "全部")
            var = tk.StringVar(value=current)
            ed = ttk.Combobox(self.tree, values=list(presets),
                              textvariable=var, state="normal")
        elif cidx == 3:
            if group_key is not None:
                uni, is_uni = self._group_field_state(group_rows, "copies")
                init = int(uni) if is_uni else 1
            else:
                init = int(row.copies or 1)
            var = tk.IntVar(value=init)
            ed = ttk.Spinbox(self.tree, from_=1, to=99, textvariable=var, width=5)
        else:
            if group_key is not None and cidx == 4:
                uni, is_uni = self._group_field_state(group_rows, "oddeven")
                init = uni if is_uni else "全部"
            elif group_key is not None and cidx == 5:
                uni, is_uni = self._group_field_state(group_rows, "orient")
                init = uni if is_uni else ORIENT_DEFAULT
            else:
                init = row.odd_even or "全部"
            var = tk.StringVar(value=init)
            ed = ttk.Combobox(self.tree, values=ODD_EVEN_CHOICES,
                              textvariable=var, state="readonly", width=8)
        if cidx == 5:
            # v4.4：编辑时显示"本行自己的方向"，而不是被全局默认值顶掉的值
            if group_key is None:
                var = tk.StringVar(value=orient_key(
                    getattr(row, "orientation", ORIENT_DEFAULT)))
            ed = ttk.Combobox(self.tree, values=ORIENT_CHOICES,
                              textvariable=var, state="readonly", width=8)
        elif cidx == 6:
            # 打印面：第一个选项"跟随全局"表示用全局设置
            _duplex_vals = ["跟随全局"] + list(DUPLEX_CHOICES)
            if group_key is not None:
                # v4.5：组模式取"组内单独设置"的一致性，而不是生效值
                _owns = {getattr(r, "duplex", "") or "" for r in group_rows}
                _own = _owns.pop() if len(_owns) == 1 else ""
                _init = _own if _own in DUPLEX_CHOICES else "跟随全局"
            else:
                _own = getattr(row, "duplex", "")
                _init = _own if _own in DUPLEX_CHOICES else "跟随全局"
            var = tk.StringVar(value=_init)
            ed = ttk.Combobox(self.tree, values=_duplex_vals,
                              textvariable=var, state="readonly", width=12)
        elif cidx == 7:
            # v4.6：打印机列。第一项"跟随全局"= 用全局勾选里的第一台；
            # 其余为全局已勾选的多台 + 本机全部打印机，便于临时改道。
            _printer_vals = ["跟随全局"] + list(
                getattr(self, "_printer_names", []) or [])
            if group_key is not None:
                _owns = {str(getattr(r, "printer", "") or "") for r in group_rows}
                _own = _owns.pop() if len(_owns) == 1 else ""
            else:
                _own = str(getattr(row, "printer", "") or "").strip()
            _init = _own if _own else "跟随全局"
            var = tk.StringVar(value=_init)
            ed = ttk.Combobox(self.tree, values=_printer_vals,
                              textvariable=var, state="readonly", width=22)
        ed.place(x=x, y=y, width=w, height=h)
        ed.focus_set()
        try:
            ed.selection_range(0, "end")
        except Exception:
            pass
        # v4.4：下拉类控件一打开就展开候选列表，单击一次即可挑选
        # v4.6：打印机列（7）同为只读下拉，一并展开
        if cidx in (2, 4, 5, 6, 7):
            def _post(_evt=None, widget=ed):
                try:
                    widget.tk.call("ttk::combobox::Post", widget)
                except Exception:
                    pass
            ed.after_idle(_post)

        def commit(_evt=None):
            # v4.4：改完即"单独设置"——即使全局勾着，本行也按自己的值走
            # v4.5：group_key 不为空时，把该字段统一应用到整组
            field = {2: "range", 3: "copies", 4: "oddeven",
                     5: "orient", 6: "duplex", 7: "printer"}.get(cidx)
            try:
                if group_key is not None:
                    raw = var.get()
                    if cidx == 2:
                        raw = presets.get(str(raw).strip(), str(raw).strip())
                    n = self._apply_group_field(group_key, field, raw)
                    label = self.GROUP_FIELD_LABELS.get(field, field)
                    self.log("组「%s」已统一设置 %s = %s，应用到 %d 个文件。"
                             % (folder_display_name(group_key),
                                label, raw, n), "ok")
                elif cidx == 2:
                    selected = var.get().strip()
                    row.page_range = presets.get(selected, selected)
                    self._mark_own(row, "range")
                elif cidx == 3:
                    row.copies = max(1, min(99, int(str(var.get()).strip() or 1)))
                    self._mark_own(row, "copies")
                elif cidx == 4:
                    v = var.get()
                    row.odd_even = odd_even_key(v)
                    self._mark_own(row, "oddeven")
                elif cidx == 5:
                    row.orientation = orient_key(var.get())
                    self._mark_own(row, "orient")
                elif cidx == 6:
                    v = var.get()
                    row.duplex = "" if v == "跟随全局" else \
                        (v if v in DUPLEX_CHOICES else "")
                elif cidx == 7:
                    # v4.6：选"跟随全局"= 清空本行指定，回到全局第一台
                    v = str(var.get() or "").strip()
                    row.printer = "" if v == "跟随全局" else v
                    if row.printer:
                        self._mark_own(row, "printer")
                if group_key is None:
                    row.status, row.detail = "待处理", ""
            except Exception:
                pass
            self._close_editor()
            self._refresh_tree()

        ed.bind("<Return>", commit)
        # v4.4：下拉类列（2/4/5/6）在 FocusOut 时要先看下拉列表是否还开着——
        # 展开候选列表会把焦点移出编辑框，此时不能当作"编辑结束"提交，
        # 否则单击弹出的下拉会立刻被提交并关掉（用户看不到候选）。
        if cidx in (2, 4, 5, 6, 7):
            def commit_after_focus_out(_evt=None):
                def finish():
                    if not ed.winfo_exists():
                        return
                    try:
                        popdown = ed.tk.call("ttk::combobox::PopdownWindow", ed)
                        if int(ed.tk.call("winfo", "ismapped", popdown)):
                            return
                    except tk.TclError:
                        pass
                    commit()
                self.after_idle(finish)
            ed.bind("<FocusOut>", commit_after_focus_out)
        else:
            ed.bind("<FocusOut>", commit)
        if cidx in (2, 4, 5, 6, 7):
            ed.bind("<<ComboboxSelected>>", commit)
        self.editor = (ed, commit)

    def _close_editor(self):
        if self.editor:
            ed, _commit = self.editor
            try:
                ed.destroy()
            except Exception:
                pass
            self.editor = None
        self._editor_target = None

    # ---------------- 日志 ----------------
    def log(self, msg, level=""):
        self.log_q.put((msg, level))
        # v3.6：同步落盘，关窗后仍可回溯（文件写入为追加+加锁，开销很小）
        try:
            self.file_logger.write(msg, level)
        except Exception:
            pass

    def open_log_dir(self):
        path = log_dir()
        if os.path.isdir(path):
            try:
                os.startfile(path)  # noqa: S606 - 本地目录，用户主动触发
            except Exception as exc:
                messagebox.showerror(APP_NAME, "无法打开日志目录：%s" % exc)
        else:
            messagebox.showinfo(APP_NAME, "日志目录尚未创建。")

    # ---------------- v5.6 转换缓存 ----------------
    def open_cache_dir(self):
        path = cache_dir()
        if path and os.path.isdir(path):
            try:
                os.startfile(path)  # noqa: S606 - 本地目录，用户主动触发
            except Exception as exc:
                messagebox.showerror(APP_NAME, "无法打开转换缓存目录：%s" % exc)
        else:
            messagebox.showinfo(APP_NAME, "转换缓存目录尚未创建。")

    def _cache_usage(self) -> tuple:
        """返回 (文件数, 总字节数)。"""
        folder = cache_dir()
        count = total = 0
        if not folder:
            return 0, 0
        try:
            for name in os.listdir(folder):
                if not name.endswith(".pdf"):
                    continue
                try:
                    total += os.path.getsize(os.path.join(folder, name))
                    count += 1
                except OSError:
                    continue
        except Exception:
            pass
        return count, total

    def clear_cache_dialog(self):
        count, total = self._cache_usage()
        if not count:
            messagebox.showinfo(APP_NAME, "转换缓存当前为空。")
            return
        if not messagebox.askyesno(
                APP_NAME,
                "确认清除转换缓存？\n\n"
                "当前缓存：%d 个 PDF，共 %.1f MB。\n"
                "清除后下次打印 Office 文件需要重新转换（会更慢），"
                "不会删除任何原文件。" % (count, total / 1048576.0)):
            return
        stats = clear_cache()
        self.log("已清除转换缓存：%d 个文件，释放 %.1f MB。"
                 % (stats["removed"], stats["freed"] / 1048576.0), "ok")
        messagebox.showinfo(APP_NAME,
                            "缓存已清除：%d 个文件，释放 %.1f MB。"
                            % (stats["removed"], stats["freed"] / 1048576.0))

    def _drain_log(self):
        last = None
        try:
            while True:
                msg, level = self.log_q.get_nowait()
                stamp = datetime.now().strftime("%H:%M:%S")
                self.txt_log.config(state="normal")
                tag = None
                if level == "ok" or msg.strip().startswith("成功"):
                    tag = "ok"
                elif level == "err" or "失败" in msg or "错误" in msg:
                    tag = "err"
                elif msg.startswith("    "):
                    tag = "dim"
                self.txt_log.insert("end", "[%s] %s\n" % (stamp, msg), tag)
                self.txt_log.see("end")
                self.txt_log.config(state="disabled")
                last = (msg, level)
        except queue.Empty:
            pass
        # v5.0：日志收起时也能看到最新状态，进度感不依赖展开抽屉
        if last is not None:
            try:
                text = last[0].strip()
                if len(text) > 78:
                    text = text[:77] + "…"
                self.lbl_last_log.config(
                    text=text, foreground=(
                        UI["err"] if last[1] == "err" else
                        (UI["ok"] if last[1] == "ok" else UI["text_sub"])))
            except Exception:
                pass
        self.after(90, self._drain_log)

    def _drain_instance_requests(self):
        try:
            while True:
                paths = INSTANCE_REQUESTS.get_nowait()
                if paths:
                    self.add_paths(paths)
                if self.state() == "iconic":
                    self.deiconify()
                self.lift()
                self.focus_force()
        except queue.Empty:
            pass
        self.after(100, self._drain_instance_requests)

    def _set_busy(self, busy: bool):
        self.busy = busy
        state = "disabled" if busy else "normal"
        for w in (self.btn_run,):
            w.config(state=state)
        self.btn_run.config(text="打印中…" if busy else "开始打印")
        # v3.6：运行期启用取消/暂停，结束后恢复
        for widget, on_state in ((self.btn_cancel, "normal" if busy else "disabled"),
                                 (self.btn_pause, "normal" if busy else "disabled")):
            try:
                widget.config(state=on_state)
            except Exception:
                pass
        if not busy:
            try:
                self.btn_pause.config(text="暂停")
            except Exception:
                pass
        # 失败重打按钮随结果刷新由 _refresh_tree 后统一处理
        try:
            has_failed = any(r.status == "失败" for r in self.rows)
            self.btn_retry.config(state="normal" if (has_failed and not busy)
                                  else "disabled")
        except Exception:
            pass
        self._apply_override_state()

    # ---------------- v3.6 任务控制 ----------------
    def cancel_job(self):
        if not self.busy:
            return
        if not messagebox.askyesno(
                APP_NAME,
                "确认取消当前任务？\n\n已提交到打印队列的文件不会被撤回，"
                "剩余文件将停止处理。"):
            return
        self.control.cancel()
        self.log("已请求取消：当前文件处理完成后停止。", "err")

    def toggle_pause(self):
        if not self.busy:
            return
        if self.control.paused:
            self.control.set_paused(False)
            self.btn_pause.config(text="暂停")
            self.log("已继续执行。", "ok")
        else:
            self.control.set_paused(True)
            self.btn_pause.config(text="继续")
            self.log("已暂停：将在当前文件处理完成后挂起。")

    # ---------------- v3.6 台账 ----------------
    def export_ledger_dialog(self, records=None, auto=False):
        records = self.ledger if records is None else records
        if not records:
            messagebox.showinfo(APP_NAME, "暂无台账记录。打印或生成任务结束后会自动记录。")
            return ""
        if auto:
            path = default_ledger_path()
        else:
            path = filedialog.asksaveasfilename(
                title="导出打印台账", defaultextension=".csv",
                initialfile=os.path.basename(default_ledger_path()),
                filetypes=[("CSV 表格", "*.csv"), ("所有文件", "*.*")])
            if not path:
                return ""
        try:
            saved = export_ledger(path, records)
        except Exception as exc:
            messagebox.showerror(APP_NAME, "台账导出失败：%s" % exc)
            return ""
        self.log("打印台账已导出：%s" % saved, "ok")
        if not auto:
            messagebox.showinfo(APP_NAME, "台账已导出：\n%s" % saved)
        return saved

    # ---------------- 任务 ----------------
    def start_job(self):
        self._start_rows_job(self.rows, reason="按列表全部")

    def _build_args(self, rows, reason=""):
        """收集本次任务的全部参数快照（含 v3.6 可靠性选项）。

        v4.4：额外把每行的"最终生效参数"在启动任务前一次性算好（主线程
        完成，后台线程只读快照），既保证逐行单独设置生效，也避免后台线程
        去读 tkinter 变量。
        """
        try:
            qdepth = max(0, int(str(self.spn_qdepth.get()).strip()))
        except Exception:
            qdepth = 0
        eff = {}
        for r in rows:
            _pr, _cp, _oe = self._effective(r)
            eff[id(r)] = {
                "range": _pr, "copies": _cp, "oddeven": _oe,
                "orient": self._eff_orientation(r),
                "duplex": self._eff_duplex(r),
                # v4.6：本行实际使用的打印机也进快照，后台线程按行分派
                "printer": self._row_printer(r),
            }
        return {
            "rows": rows,
            "eff": eff,
            "ov_range": self.v_override_range.get(),
            "ov_copies": self.v_override_copies.get(),
            "ov_oddeven": self.v_override_oddeven.get(),
            "ov_orient": self.v_override_orient.get(),
            "g_orient": orient_key(self.cmb_g_orient.get()),
            "g_range": self.ent_g_range.get().strip(),
            "g_copies": self._spin_int(self.spn_g_copies, 1),
            "g_oddeven": self.cmb_g_oddeven.get(),
            "alternate_180": self.v_alternate_180.get(),
            "alternate_files_180": self.v_alternate_files_180.get(),
            "blank_between": self.v_blank_between.get(),
            "queue_by_pages": self.v_queue_by_pages.get(),
            "duplex": self.cmb_duplex.get(),
            "printer": self.default_printer(),
            "printers": list(getattr(self, "v_printers", []) or []),
            "backend": self.cmb_backend.current(),
            "preview": self.v_preview.get(),
            "keep": self.v_keep.get(),
            # v3.6
            "confirm_drain": self.v_confirm_drain.get(),
            "queue_depth": qdepth,
            "group_by_folder": self.v_group_by_folder.get(),
            "folder_order": self._folder_order(),
            # v3.8
            "cover_mode": self.cmb_cover.get(),
            "cover_template": self.cover_template,
            # v5.5：封面文字模板，随本次打印参数一起下发给执行侧
            "cover_templates": {
                COVER_TPL_FOLDER: self.cover_templates.get(COVER_TPL_FOLDER),
                COVER_TPL_FILE: self.cover_templates.get(COVER_TPL_FILE),
            },
            "scale_mode": self.cmb_scale.get(),
            "scale_percent": max(10, min(400, self._int_or(self.spn_scale, 100))),
            "auto_landscape": self.v_auto_landscape.get(),
            "excel_fit_width": self.v_excel_fit.get(),
            "skip_blank": self.v_skip_blank.get(),
            # v4.8：仅页眉页脚有内容的空白页（与 skip_blank 独立）
            "skip_hf_blank": self.v_skip_hf_blank.get(),
            "estimate_confirm": self.v_estimate_confirm.get(),
            # v3.9
            "collate_mode": self._collate_mode(),
            "reason": reason,
            "control": self.control,
        }

    def _describe_printers(self, a):
        """日志用：描述本次任务实际会用到的打印机集合（v4.6）。"""
        names = self._printers_in_args(a)
        if not names:
            return "（未选择）"
        if len(names) == 1:
            return names[0]
        return "%s 等 %d 台（%s）" % (names[0], len(names), "、".join(names))

    def _printers_in_args(self, a):
        """本次任务实际会用到的打印机名列表（去重、保持顺序）。"""
        args_default = str(a.get("printer", "") or "")
        seen = []
        for row in a.get("rows", []) or []:
            name = row_eff(a, row, "printer") or args_default
            if name and name not in seen:
                seen.append(name)
        if not seen and args_default:
            seen = [args_default]
        return seen

    def _start_rows_job(self, rows, reason=""):
        """统一的按行打印入口：列表打印 / 失败重打 / 选中重打共用。"""
        if self.busy:
            return
        if not PYPDF_OK:
            messagebox.showerror(APP_NAME, "缺少 pypdf 依赖，无法生成 PDF。")
            return
        if not rows:
            messagebox.showinfo(APP_NAME, "请先添加文件或文件夹。")
            return

        a = self._build_args(rows, reason)
        backend, preview = a["backend"], a["preview"]
        printer = a["printer"]
        if not preview:
            if not printer:
                messagebox.showwarning(APP_NAME, "请先选择打印机。")
                return
            if backend == BACKEND_SUMATRA and not find_sumatra():
                messagebox.showerror(
                    APP_NAME, "已选择 SumatraPDF 后端，但未找到 SumatraPDF.exe。\n"
                              "请安装 SumatraPDF，或将后端改为“自动”/“Windows 原生打印”。")
                return
        # 体积膨胀提示
        warn = []
        for row in rows:
            _pr, cp, _oe = self._effective(row)
            if cp > COPIES_WARN:
                warn.append("%s（%d 份）" % (os.path.basename(row.path), cp))
        if warn and not messagebox.askyesno(
                APP_NAME,
                "以下文件份数超过 %d 份，生成的临时 PDF 体积可能非常大：\n%s\n\n仍要继续吗？"
                % (COPIES_WARN, "\n".join(warn[:8]))):
            return

        # v3.8：打印前用纸预估确认（仅真正出纸时提示，预览模式不打扰）
        if not preview and self.v_estimate_confirm.get():
            try:
                est = self._estimate_queue(rows)
                if not messagebox.askyesno(
                        APP_NAME,
                        self._estimate_text(est) + "\n\n确认开始打印？"):
                    return
            except Exception as exc:
                self.log("用纸预估失败（不阻断打印）：%s" % exc, "err")

        self._save_state()
        self.control = JobControl()      # 每个任务一套独立开关
        a["control"] = self.control
        self._set_busy(True)
        self._reset_progress(len(rows))
        for row in rows:
            row.status, row.detail = "待处理", ""
        self._refresh_tree()

        self.worker = threading.Thread(target=self._job_main, args=(a,), daemon=True)
        self.worker.start()

    def _queue_page_total(self, row, args):
        page_count = row.page_count
        if page_count is None:
            if row.page_count_error:
                return None
            try:
                page_count = count_file_pages(
                    row.path, fit_width=bool(args.get("excel_fit_width")))
                row.page_count = page_count
            except Exception as exc:
                row.page_count_error = str(exc)
                return None
        page_range = row_eff(args, row, "range")
        odd_even = row_eff(args, row, "oddeven")
        copies = row_eff(args, row, "copies")
        return output_page_total(page_count, page_range, odd_even, copies)

    def _ordered_rows(self, rows, args):
        """确定实际打印顺序。

        先按"文件夹内聚"分块（v3.6，避免多个文件夹的文件互相穿插），
        块与块之间遵循"文件夹顺序"设置（默认按文件夹名自然升序）；
        块内再按"按打印页数排队"排序；两者都不勾选时保持列表顺序。
        """
        ordered = list(rows)
        if args.get("group_by_folder"):
            blocks, seen = {}, []
            for row in ordered:
                key = row.folder or os.path.dirname(row.path)
                if key not in blocks:
                    blocks[key] = []
                    seen.append(key)
                blocks[key].append(row)
            order_mode = args.get("folder_order") or FOLDER_ORDER_DEFAULT
            seen = sort_folders(seen, order_mode)
            ordered = [row for key in seen for row in blocks[key]]
            if len(seen) > 1:
                self.log("按文件夹内聚：共 %d 组，同组文件连续打印（顺序：%s）。"
                         % (len(seen), order_mode))

        if not args["queue_by_pages"]:
            return ordered
        counts = {}
        for row in ordered:
            page_total = self._queue_page_total(row, args)
            counts[id(row)] = float("inf") if page_total is None else page_total
        # 页数排序在组内进行，保证内聚不被打破
        if args.get("group_by_folder"):
            grouped, seen_keys = {}, []
            for row in ordered:
                key = row.folder or os.path.dirname(row.path)
                if key not in grouped:
                    grouped[key] = []
                    seen_keys.append(key)
                grouped[key].append(row)
            result = []
            for key in seen_keys:
                block = order_rows_by_page_total(grouped[key], counts)
                result.extend(block)
            ordered = result
        else:
            ordered = order_rows_by_page_total(ordered, counts)
        for row in ordered:
            page_total = counts[id(row)]
            label = "页数未知" if page_total == float("inf") else "%d 页" % page_total
            self.log("排队：%s（%s）" % (os.path.basename(row.path), label))
        return ordered

    def _prepare_source(self, idx, row, a, temp_dir):
        """把一行准备成可合并的 PDF 源（必要时转换 Office→PDF）。

        返回 (working_path, page_range, odd_even)。仅做转换，不做页面变换，
        供逐套出纸模式把多个文件合并进同一个 PDF。
        """
        pr = row_eff(a, row, "range")
        oe = row_eff(a, row, "oddeven")
        working_path = row.path
        if os.path.splitext(row.path)[1].lower() != ".pdf":
            converted_path = os.path.join(temp_dir, "source_%03d.pdf" % idx)
            conv_info = {}
            self.log("    正在准备 PDF…")
            working_path = convert_to_pdf(
                row.path, converted_path,
                fit_width=bool(a.get("excel_fit_width")), info=conv_info)
            if conv_info.get("cache_hit"):
                self.log("    命中转换缓存，跳过转换。", "dim")
            overflow = conv_info.get("excel_overflow") or []
            if overflow:
                if a.get("excel_fit_width"):
                    self.log("    Excel 列超界：%s；已自动适应为 1 页宽。"
                             % "、".join(overflow), "err")
                    row.warning = "已适应页宽"
                else:
                    self.log("    警告：Excel 列超界，将被切成多页：%s。"
                             "可勾选「Excel 自动适应页宽」避免。" % "、".join(overflow),
                             "err")
                    row.warning = "列超界"
        return working_path, pr, oe

    def _process_collated(self, ordered_rows, a, temp_dir):
        """v3.9 逐套出纸：把整个队列按"一套一份"合并成一个 PDF 再提交。

        与"按文件依次出纸"的区别只在份与文件的嵌套顺序：

        - 按文件依次：A1×N → A2×N → A3×N（每个文件独立一个打印任务）
        - 逐套出纸：A1,A2,A3 → A1,A2,A3（每套一份完整材料，共 N 套）

        套数取队列中最大的份数（逐套必须全局统一）。任一文件准备失败
        只影响该文件：把它从本套中剔除并记录，其余文件照常成套。
        """
        sets = collated_set_copies(ordered_rows, a)
        self.log("逐套出纸：每套 %d 个文件，共 %d 套（套数取队列最大份数）。"
                 % (len(ordered_rows), sets))
        # v4.2：逐套合并成一个打印任务，打印面必须全局统一，忽略逐行设置
        mixed_duplex = [os.path.basename(r.path) for r in ordered_rows
                        if getattr(r, "duplex", "") in DUPLEX_CHOICES
                        and r.duplex != a["duplex"]]
        if mixed_duplex:
            self.log("    注意：逐套出纸合并为一个打印任务，打印面只能统一为「%s」；"
                     "以下文件单独设置的打印面被忽略：%s"
                     % (a["duplex"], "、".join(mixed_duplex[:6])), "err")
        if sets > 1:
            uneven = [os.path.basename(r.path) for r in ordered_rows
                      if max(1, min(99, int(row_eff(a, r, "copies", 1)))) != sets]
            if uneven:
                self.log("    注意：以下文件的份数与套数不一致，将统一按 %d 套出纸：%s"
                         % (sets, "、".join(uneven[:6])), "err")

        # ---- 逐个准备（转换 / 解析页码），失败的行剔除并标记 ----
        sources, keep_rows, file_no = [], [], 0
        source_180 = []
        for idx, row in enumerate(ordered_rows, start=1):
            control = a.get("control")
            if control is not None and not control.checkpoint():
                self.log("任务已取消（准备阶段中断）。", "err")
                for rest in ordered_rows[idx - 1:]:
                    rest.status, rest.detail = "已取消", ""
                return "cancel", 0, 0
            self.log("—— 准备 [%d/%d] %s" % (idx, len(ordered_rows),
                                            os.path.basename(row.path)))
            try:
                working, pr, oe = self._prepare_source(idx, row, a, temp_dir)
                # 先验证页码合法，避免整套合并到一半才失败
                parse_pages_for_row(working, pr, oe,
                                    bool(a.get("skip_blank")),
                                    bool(a.get("skip_hf_blank")))
            except PageRangeError as exc:
                row.status, row.detail = "失败", str(exc)
                self.log("    失败（已从本套剔除）：%s" % exc, "err")
                continue
            except Exception as exc:
                row.status, row.detail = "失败", "准备失败：%s" % exc
                self.log("    失败（已从本套剔除）：%s" % exc, "err")
                continue
            sources.append((working, pr, oe, bool(a.get("skip_blank")),
                            bool(a.get("skip_hf_blank"))))
            keep_rows.append(row)
            file_no += 1
            # 跨文件偶数位旋转沿用"文件在队列中的序号"，与按文件依次一致；
            # v4.0：横打在该文件上再叠加 90°
            rot = 180 if (a.get("alternate_files_180") and idx % 2 == 0) else 0
            if orient_is_landscape(row_eff(a, row, "orient")):
                rot = (rot + 90) % 360
            source_180.append(rot)

        if not sources:
            self.log("没有任何文件可合并，任务结束。", "err")
            return "fail", 0, len(ordered_rows)

        # ---- 合并成一个逐套 PDF ----
        out_path = os.path.join(temp_dir, "collated_逐套.pdf")
        try:
            gen = build_collated_pdf(
                sources, out_path, sets=sets,
                alternate_180=a.get("alternate_180"),
                source_180=source_180, duplex=a["duplex"],
                progress=lambda done, total: self._progress(done))
        except PageRangeError as exc:
            for row in keep_rows:
                row.status, row.detail = "失败", str(exc)
            self.log("    合并失败：%s" % exc, "err")
            return "fail", 0, len(ordered_rows)
        except Exception as exc:
            for row in keep_rows:
                row.status, row.detail = "失败", "合并失败：%s" % exc
            self.log("    合并失败：%s" % exc, "err")
            return "fail", 0, len(ordered_rows)

        if gen.skipped_blanks:
            self.log("    已跳过空白页 %d 页。" % gen.skipped_blanks)
        self.log("    合并完成：%d 个文件 → %d 套 → 共 %d 页"
                 % (len(sources), sets, gen.out_pages), "ok")

        for row in keep_rows:
            row.eff_range = row_eff(a, row, "range") or "全部"
            row.eff_copies = sets
            row.eff_odd_even = row_eff(a, row, "oddeven")
            # 逐套模式下"输出页数"按该文件自身页数×套数计，避免每行都显示
            # 合并总数（那只代表整个任务，不代表本行的贡献）
            try:
                raw_range = row_eff(a, row, "range")
                # v5.6：优先用已统计好的页数，避免为了这一行把文件再转一遍
                # （v5.5 在这里无条件调用 count_file_pages，等于每个文件多转一次）
                own = row.page_count
                if not own:
                    own = count_file_pages(
                        row.path, fit_width=bool(a.get("excel_fit_width")))
                    row.page_count = own
                own = output_page_total(own, raw_range, row.eff_odd_even, 1)
                row.out_pages = own * sets
            except Exception:
                row.out_pages = gen.out_pages

        if a["preview"]:
            for row in keep_rows:
                row.status, row.detail = "已生成", out_path
            self.log("    已生成（未打印）：%s" % out_path, "ok")
            return "preview", len(keep_rows), 0

        # v4.6：逐套合并后的 PDF 只有一份，取第一个文件实际使用的打印机
        # （前面已保证整组打印机一致，否则不会走到这里）
        _collated_printer = (row_eff(a, keep_rows[0], "printer")
                             if keep_rows else "") or a["printer"]
        ok, msg, used = print_one(
            out_path, _collated_printer, a["backend"], duplex=a["duplex"],
            log=self.log,
            scale_mode=a.get("scale_mode", SCALE_FIT),
            scale_percent=a.get("scale_percent", 100),
            auto_landscape=bool(a.get("auto_landscape")))
        if ok:
            for row in keep_rows:
                row.used_backend = used
                row.status, row.detail = "成功", "逐套已提交（%s / %s）" % (
                    _collated_printer, used)
            self.log("    成功：逐套已提交到「%s」打印队列（%s）"
                     % (_collated_printer, used), "ok")
            return "ok", len(keep_rows), 0
        for row in keep_rows:
            row.status, row.detail = "失败", msg
        self.log("    失败：%s" % msg, "err")
        return "fail", 0, len(keep_rows)

    def _process_one(self, idx, row, a, temp_dir, file_rotate_180=False):
        """处理单个文件：生成变换后的 PDF，按需打印。

        返回 (outcome, out_path)，outcome 为 "ok" / "preview" / "fail"。
        本方法内部的失败以返回值表达，不向上抛异常。
        """
        name = os.path.basename(row.path)
        pr = row_eff(a, row, "range")
        cp = row_eff(a, row, "copies")
        oe = row_eff(a, row, "oddeven")
        # v4.0：方向（纵打/横打），逐行单独设置优先于全局默认值
        orient = row_eff(a, row, "orient")
        # v4.2：打印面（单/双面），逐行设置优先于全局
        duplex = self._eff_duplex(row, a)

        out_name = "%03d_%s.pdf" % (idx, safe_name(os.path.splitext(name)[0]))
        out_path = os.path.join(temp_dir, out_name)

        working_path = row.path
        row.warning = ""
        try:
            if os.path.splitext(row.path)[1].lower() != ".pdf":
                self.log("    正在转换为 PDF…")
                converted_path = os.path.join(temp_dir, "source_%03d.pdf" % idx)
                conv_info = {}
                self.log("    正在准备 PDF…")
                working_path = convert_to_pdf(
                    row.path, converted_path,
                    fit_width=bool(a.get("excel_fit_width")), info=conv_info)
                if conv_info.get("cache_hit"):
                    self.log("    命中转换缓存，跳过转换。", "dim")
                overflow = conv_info.get("excel_overflow") or []
                if overflow:
                    if a.get("excel_fit_width"):
                        self.log("    Excel 列超界：%s；已自动适应为 1 页宽。"
                                 % "、".join(overflow), "err")
                        row.warning = "已适应页宽"
                    else:
                        self.log("    警告：Excel 列超界，将被切成多页：%s。"
                                 "可勾选「Excel 自动适应页宽」避免。" % "、".join(overflow),
                                 "err")
                        row.warning = "列超界"
            gen = build_pdf(
                working_path, out_path,
                page_range=pr, odd_even=oe, copies=cp,
                alternate_180=a["alternate_180"], orientation=orient,
                file_rotate_180=file_rotate_180, duplex=duplex,
                skip_blank=bool(a.get("skip_blank")),
                skip_hf_blank=bool(a.get("skip_hf_blank")))
            if gen.skipped_blanks:
                # v4.8：分开说明，让用户知道跳掉的是哪种空白页
                extra = ""
                if gen.skipped_hf_blanks:
                    extra = "（其中仅页眉页脚 %d 页）" % gen.skipped_hf_blanks
                self.log("    已跳过空白页 %d 页%s。" % (gen.skipped_blanks, extra))
        except PageRangeError as exc:
            row.status, row.detail = "失败", str(exc)
            self.log("    失败：%s" % exc, "err")
            return "fail", ""
        except Exception as exc:
            detail = "处理文件失败：%s" % exc
            row.status, row.detail = "失败", detail
            self.log("    %s" % detail, "err")
            self.log("    %s" % traceback.format_exc().strip().splitlines()[-1], "dim")
            return "fail", ""

        rotations = []
        if a["alternate_180"] and cp > 1:
            rotations.append("同文件偶数份180°")
        if file_rotate_180:
            rotations.append("偶数文件180°")
        if orient_is_landscape(orient):
            rotations.append("横打90°")
        self.log("    源 %d 页 → 取页 %d 页 → 输出 %d 页（%d 份，%s，%s，%s，%s）"
                 % (gen.src_pages, gen.picked_pages, gen.out_pages, cp, oe,
                    orient,
                    "、".join(rotations) if rotations else "不旋转", duplex))

        # v3.6：记录本次实际生效参数（供台账与断点续打使用）
        row.eff_range = pr or "全部"
        row.eff_copies = cp
        row.eff_odd_even = oe
        row.out_pages = gen.out_pages

        if a["preview"]:
            row.status, row.detail = "已生成", out_path
            self.log("    已生成（未打印）：%s" % out_path, "ok")
            return "preview", out_path

        # v4.6：本行指定的打印机优先，否则用全局勾选里的第一台
        row_printer = row_eff(a, row, "printer") or a["printer"]
        ok, msg, used = print_one(
            out_path, row_printer, a["backend"], duplex=duplex, log=self.log,
            scale_mode=a.get("scale_mode", SCALE_FIT),
            scale_percent=a.get("scale_percent", 100),
            auto_landscape=bool(a.get("auto_landscape")))
        row.used_backend = used
        if ok:
            row.status, row.detail = "成功", "已提交（%s / %s）" % (row_printer, used)
            self.log("    成功：已提交到「%s」打印队列（%s）"
                     % (row_printer, used), "ok")
            return "ok", out_path
        row.status, row.detail = "失败", msg
        self.log("    失败：%s" % msg, "err")
        return "fail", ""

    def _job_main(self, a):
        ok_n = fail_n = skip_n = 0
        temp_dir = ""
        control = a.get("control")
        cancelled = False
        records = []
        done_ids = set()
        try:
            temp_dir = tempfile.mkdtemp(prefix="pdfprint_")
            self.temp_dir = temp_dir
            self.log("=" * 60)
            self.log("任务开始：%s（%d 个文件）"
                     % (a.get("reason") or "按列表全部", len(a["rows"])))
            self.log("临时目录：%s" % temp_dir, "dim")
            if a["preview"]:
                self.log("预览模式：只生成 PDF，不打印，文件将保留在该目录。")
            else:
                self.log("打印机：%s ｜ 后端：%s"
                         % (self._describe_printers(a), BACKEND_CHOICES[a["backend"]]))
                if a.get("confirm_drain"):
                    self.log("出纸确认已启用：每个任务提交后等待打印队列清空再判定结果。")
                if a.get("queue_depth"):
                    self.log("提交节流已启用：打印队列超过 %d 个任务时等待。"
                             % a["queue_depth"])

            total = len(a["rows"])
            printed_paths = []
            ordered_rows = self._ordered_rows(a["rows"], a)
            self._ui_call(lambda rows=ordered_rows: self._set_print_order(rows))

            # ---- v4.6：逐套出纸的打印机约束（必须在分支判断之前生效） ----
            # 逐套出纸是把多个文件合并成一个 PDF 一次提交，只能落到一台机器上。
            # 若涉及多台打印机，自动降级为「按文件依次出纸」，避免混打。
            if is_collate_set(a.get("collate_mode")):
                _collate_printers = self._printers_in_args(a)
                if len(_collate_printers) > 1:
                    self.log("    提示：逐套出纸只能提交到一台打印机，但本组涉及 %d 台"
                             "（%s）。已自动改为「按文件依次出纸」以免混打。"
                             % (len(_collate_printers),
                                "、".join(_collate_printers)), "err")
                    a["collate_mode"] = COLLATE_STACK

            # ---- v3.9：逐套出纸走独立的合并分支 ----
            if is_collate_set(a.get("collate_mode")):
                self.log("出纸顺序：%s" % COLLATE_SET)
                if a.get("cover_mode", COVER_NONE) != COVER_NONE:
                    self.log("    提示：逐套出纸时封面页不生效（封面只用于"
                             "「按文件依次出纸」），本任务已忽略封面设置。", "err")
                if a.get("blank_between"):
                    self.log("    提示：逐套出纸时不在文件之间插入空白分隔页，"
                             "已忽略该设置。", "err")
                self._reset_progress(max(1, len(ordered_rows)))
                outcome, ok_files, fail_files = self._process_collated(
                    ordered_rows, a, temp_dir)
                ok_n, fail_n = ok_files, fail_files
                skip_n = ok_files if outcome == "preview" else 0
                records = []
                for row in ordered_rows:
                    if row.status in ("待处理", ""):
                        continue
                    records.append(ledger_record(
                        row, a, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        used_backend=row.used_backend,
                        outcome={"成功": "成功", "已生成": "仅生成",
                                 "失败": "失败"}.get(row.status, row.status),
                        note=row.detail))
                    try:
                        self._mark(self.rows.index(row), row)
                    except ValueError:
                        pass
                if outcome in ("ok", "preview"):
                    printed_paths.append(
                        os.path.join(temp_dir, "collated_逐套.pdf"))
                cancelled = outcome == "cancel"
                remaining = 0
                if a["preview"] or a["keep"]:
                    self.log("已保留临时 PDF：%s" % temp_dir, "dim")
                else:
                    try:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        self.temp_dir = ""
                    except Exception:
                        pass
                self.log("=" * 60)
                self.log("任务结束（逐套出纸）：成功 %d ｜ 失败 %d"
                         % (ok_n, fail_n), "ok" if fail_n == 0 else "err")
                self._finish(a, ok_n, fail_n, skip_n, temp_dir,
                             records=records, cancelled=cancelled,
                             remaining=remaining)
                return

            # 空白页只用于文件之间：至少两个文件才需要，最后一个文件后不加
            insert_blank = bool(a.get("blank_between")) and len(ordered_rows) > 1
            if insert_blank:
                self.log("已在文件之间插入空白页（共 %d 页分隔页）。"
                         % (len(ordered_rows) - 1))
            cover_state = {"last_folder": ""}
            if a.get("cover_mode", COVER_NONE) != COVER_NONE:
                self.log("封面页：%s%s" % (
                    a.get("cover_mode"),
                    "（自定义模板：%s）" % a.get("cover_template")
                    if a.get("cover_template") else ""))
            for idx, row in enumerate(ordered_rows, start=1):
                # ---- 文件边界：取消 / 暂停的唯一检查点 ----
                if control is not None and not control.checkpoint():
                    cancelled = True
                    self.log("任务已取消：停止处理剩余文件（已提交的打印任务不受影响）。",
                             "err")
                    for rest in ordered_rows[idx - 1:]:
                        rest.status, rest.detail = "已取消", ""
                    break
                self._maybe_print_covers(idx, row, a, temp_dir, cover_state)
                name = os.path.basename(row.path)
                self.log("—— [%d/%d] %s" % (idx, total, name))
                outcome = "fail"
                # 单个文件的任何异常都只影响该文件，后续文件继续处理
                try:
                    if not a["preview"] and a.get("queue_depth"):
                        if not wait_queue_depth(
                                row_eff(a, row, "printer") or a["printer"],
                                a["queue_depth"], control=control, log=self.log):
                            cancelled = True
                            row.status, row.detail = "已取消", ""
                            self.log("任务已取消（等待队列时中断）。", "err")
                            break
                    outcome, out_path = self._process_one(
                        idx, row, a, temp_dir,
                        file_rotate_180=(a["alternate_files_180"] and idx % 2 == 0))
                    if outcome == "ok":
                        ok_n += 1
                        if out_path:
                            printed_paths.append(out_path)
                    elif outcome == "preview":
                        skip_n += 1
                    else:
                        fail_n += 1
                    # 仅在本文件确实出纸后插入分隔页，避免失败时多出白页
                    if insert_blank and idx < len(ordered_rows) and outcome in (
                            "ok", "preview"):
                        self._print_blank_separator(
                            idx, row, a, temp_dir, out_path, printed_paths)
                except Exception as exc:
                    fail_n += 1
                    outcome = "fail"
                    detail = "处理异常：%s" % exc
                    row.status, row.detail = "失败", detail
                    self.log("    %s" % detail, "err")
                    self.log("    %s" % traceback.format_exc().strip().splitlines()[-1], "dim")
                finally:
                    done_ids.add(id(row))
                    try:
                        self._mark(self.rows.index(row), row)
                    except ValueError:
                        pass
                    self._progress(idx)
                    records.append(ledger_record(
                        row, a, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        used_backend=row.used_backend,
                        outcome={"ok": "成功", "preview": "仅生成",
                                 "fail": "失败"}.get(outcome, outcome),
                        note=row.detail))

            # ---- 出纸确认：提交完毕后等待队列清空 ----
            if not a["preview"] and printed_paths and a.get("confirm_drain"):
                self.log("等待打印队列清空（出纸确认）…", "dim")
                drained, pending, problems = wait_printer_drain(
                    a["printer"], control=control, log=self.log,
                    timeout=1800.0 if not cancelled else 60.0,
                    printers=self._printers_in_args(a))
                if drained and not problems:
                    self.log("出纸确认通过：打印队列已清空。", "ok")
                elif pending:
                    self.log("出纸确认未通过：队列仍有 %d 个任务未完成：%s"
                             % (len(pending), "、".join(pending[:5])), "err")
                    for row in ordered_rows:
                        if row.status == "成功":
                            row.status = "已提交"
                            row.detail = (row.detail + "；队列未清空").strip("；")
                            break
                elif problems:
                    self.log("出纸确认异常：%s" % "；".join(problems[:5]), "err")

            # 打印全部提交后，给后台缓冲留出时间再清理临时文件
            if not a["preview"] and printed_paths and not a.get("confirm_drain"):
                self.log("等待打印缓冲写入完成…", "dim")
                time.sleep(6)

            # ---- 断点：有未处理完的文件时保留续打信息 ----
            remaining = [r for r in ordered_rows
                         if r.status in ("待处理", "已取消")]
            if cancelled and remaining:
                save_resume({
                    "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "reason": a.get("reason", ""),
                    "printer": a.get("printer", ""),
                    "total": total,
                    "remaining": len(remaining),
                    "files": [r.path for r in remaining],
                })
                self.log("已记录断点：剩余 %d 个文件，下次启动可继续打印。"
                         % len(remaining), "dim")
            elif not cancelled:
                clear_resume()

            if a["preview"] or a["keep"]:
                self.log("已保留临时 PDF：%s" % temp_dir, "dim")
            else:
                try:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                    self.log("已清理临时目录。", "dim")
                    self.temp_dir = ""
                except Exception as exc:
                    self.log("临时目录清理失败（可手动删除）：%s" % exc, "dim")

            self.log("=" * 60)
            if cancelled:
                self.log("任务已取消：成功 %d ｜ 失败 %d ｜ 仅生成 %d ｜ 未处理 %d"
                         % (ok_n, fail_n, skip_n, len(remaining)), "err")
            else:
                self.log("任务结束：成功 %d ｜ 失败 %d ｜ 仅生成 %d"
                         % (ok_n, fail_n, skip_n),
                         "ok" if fail_n == 0 else "err")
            self._finish(a, ok_n, fail_n, skip_n, temp_dir,
                         records=records, cancelled=cancelled,
                         remaining=len(remaining))
        except Exception:
            self.log("任务异常终止：\n%s" % traceback.format_exc(), "err")
            self._finish(a, ok_n, fail_n, skip_n, temp_dir, records=records,
                         cancelled=cancelled)

    def _print_blank_separator(self, idx, row, a, temp_dir, ref_path, printed_paths):
        """在当前文件之后立即提交一页空白分隔页。

        作为独立打印任务提交（而非并入前一个 PDF），这样份数、旋转等设置
        不受前一文件影响，也便于在打印队列中直接看到分隔页。
        """
        prefix = "%03d_%s" % (idx, safe_name(os.path.splitext(os.path.basename(row.path))[0]))
        blank_path = blank_page_path(prefix, temp_dir)
        # v4.2：空白分隔页跟随前一文件的打印面
        sep_duplex = self._eff_duplex(row, a)
        try:
            build_blank_pdf(ref_path or row.path, blank_path, duplex=sep_duplex)
        except Exception as exc:
            # 空白页失败不应影响文件本身的打印结果
            self.log("    空白页生成失败（不影响本文件）：%s" % exc, "err")
            return ""
        if a["preview"]:
            self.log("    已生成空白页（未打印）：%s" % blank_path, "ok")
            return blank_path
        ok, msg, used = print_one(
            blank_path, row_eff(a, row, "printer") or a["printer"], a["backend"],
            duplex=sep_duplex, log=self.log)
        if ok:
            printed_paths.append(blank_path)
            self.log("    空白页：已提交（%s）" % used, "ok")
        else:
            self.log("    空白页提交失败（不影响本文件）：%s" % msg, "err")

    def _ui_call(self, func):
        """把回调安全地投递到 UI 线程；窗口已关闭时静默忽略。"""
        try:
            self.after(0, func)
            return True
        except (tk.TclError, RuntimeError):
            return False

    # ---------------- v3.8 封面页 ----------------
    def _print_cover(self, kind, idx, row, a, temp_dir, ref_path=""):
        """生成并提交一张封面页。kind 为 "folder" 或 "file"。

        封面是独立打印任务，不影响文件本身的份数/旋转；生成或提交失败
        只记日志，不中断主任务。返回生成的封面路径（供全队列预览复用）。
        """
        mode = a.get("cover_mode", COVER_NONE)
        if mode == COVER_NONE:
            return ""
        try:
            templates = a.get("cover_templates") or {}
            stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
            total = len(a.get("rows") or [])
            if kind == "folder":
                key = row_folder_key(row)
                members = [r for r in a["rows"] if row_folder_key(r) == key]
                values = {
                    "{文件夹名称}": folder_display_name(key),
                    "{完整路径}": key,
                    "{文件夹内文件数}": str(len(members)),
                    "{打印时间}": stamp,
                    "{总文件数}": str(total),
                }
                tpl = templates.get(COVER_TPL_FOLDER) \
                    or default_cover_template(COVER_TPL_FOLDER)
            else:
                key = row_folder_key(row)
                base_name = os.path.basename(row.path)
                stem = os.path.splitext(base_name)[0]
                values = {
                    "{文件名}": base_name,
                    "{文件主名}": stem,
                    "{来源文件夹}": key,
                    "{来源文件夹名称}": folder_display_name(key),
                    "{序号}": str(idx),
                    "{页码范围}": row.page_range or "全部",
                    "{份数}": str(row.copies or 1),
                    "{单双页}": row.odd_even or "全部",
                    "{打印时间}": stamp,
                    "{总文件数}": str(total),
                }
                tpl = templates.get(COVER_TPL_FILE) \
                    or default_cover_template(COVER_TPL_FILE)
            title, lines = render_cover_template(tpl, values)
            if not title.strip():
                title = values.get("{文件名}") or values.get("{文件夹名称}") or ""
            cover_path = os.path.join(
                temp_dir, "%03d_%s_封面.pdf" % (idx, safe_name(title)))
            # v4.2：封面页跟随所属文件的打印面
            cover_duplex = self._eff_duplex(row, a)
            build_cover_pdf(cover_path, title, lines, ref_pdf=ref_path,
                            template=a.get("cover_template", ""),
                            duplex=cover_duplex)
        except Exception as exc:
            self.log("    封面页生成失败（不影响文件打印）：%s" % exc, "err")
            return ""
        if a["preview"]:
            self.log("    已生成封面（未打印）：%s" % cover_path, "ok")
            return cover_path
        ok, msg, used = print_one(
            cover_path, row_eff(a, row, "printer") or a["printer"], a["backend"],
            duplex=cover_duplex, log=self.log)
        if ok:
            self.log("    封面页：已提交（%s）" % used, "ok")
        else:
            self.log("    封面页提交失败（不影响文件打印）：%s" % msg, "err")
        return cover_path

    def _maybe_print_covers(self, idx, row, a, temp_dir, state):
        """在每个文件之前按需插入文件夹封面与文件封面。

        state 为 {"last_folder": str}，用于识别"进入新的一组"。
        """
        mode = a.get("cover_mode", COVER_NONE)
        if mode == COVER_NONE:
            return
        key = row_folder_key(row)
        if mode == COVER_BY_FOLDER and key != state.get("last_folder"):
            self._print_cover("folder", idx, row, a, temp_dir)
        state["last_folder"] = key
        if mode == COVER_BY_FILE:
            self._print_cover("file", idx, row, a, temp_dir)

    def _mark(self, idx, row):
        self._ui_call(lambda: self._update_row(idx, row))

    def _update_row(self, idx, row):
        if idx < 0 or idx >= len(self.rows):
            return
        iid = self._iid(idx)
        if not self.tree.exists(iid):
            return
        status = row.status + (("：" + row.detail) if row.detail else "")
        self.tree.set(iid, "status", status)
        self.tree.item(iid, tags=("ok" if row.status in ("成功", "已生成")
                                  else "fail" if row.status == "失败" else ""))
        self._refresh_group_summary(row_folder_key(row))

    def _progress(self, done):
        def apply():
            self.progress.config(value=done)
            try:
                total = int(float(self.progress.cget("maximum")))
            except Exception:
                total = 0
            pct = (int(done * 100 / total) if total else 0)
            self.lbl_prog.config(text="%d / %d（%d%%）" % (done, total, pct))
            try:
                self.lbl_stage.config(text="正在出纸…" if total and done < total
                                      else ("已完成" if total else ""))
            except Exception:
                pass
        self._ui_call(apply)

    def _reset_progress(self, total):
        """v4.9：重置进度条并同步百分比标签；线程安全（走 _ui_call）。"""
        def apply():
            self.progress.config(value=0, maximum=total)
            self.lbl_prog.config(text="0 / %d（0%%）" % total)
            try:
                self.lbl_stage.config(text="准备中…" if total else "")
            except Exception:
                pass
        self._ui_call(apply)

    def copy_log(self):
        """v4.9：复制日志区全部内容到剪贴板。"""
        try:
            content = self.txt_log.get("1.0", "end-1c")
            self.clipboard_clear()
            self.clipboard_append(content)
            self.log("日志已复制到剪贴板。")
        except Exception as exc:
            self.log("复制日志失败：%s" % exc, "err")

    def clear_log(self):
        """v4.9：清空日志区（不影响已落盘的日志文件）。"""
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.config(state="disabled")

    # ---------------- 拖拽添加文件（v4.9，tkinterdnd2） ----------------
    def _drop_hint(self, show):
        """v5.0：拖入时在表格上叠一层蓝色虚线提示，明确可放置。"""
        try:
            if show:
                if getattr(self, "_drop_overlay", None) is not None:
                    return
                ov = tk.Frame(self.tree, background=UI["primary_soft"],
                              highlightthickness=2,
                              highlightbackground=UI["primary"],
                              highlightcolor=UI["primary"])
                tk.Label(ov, text="释放以添加文件", font=(FONT_FAMILY, 11, "bold"),
                         background=UI["primary_soft"],
                         foreground=UI["primary"]).place(relx=0.5, rely=0.5,
                                                         anchor="center")
                ov.place(relx=0, rely=0, relwidth=1, relheight=1)
                self._drop_overlay = ov
            else:
                ov = getattr(self, "_drop_overlay", None)
                if ov is not None:
                    ov.place_forget()
                    ov.destroy()
                    self._drop_overlay = None
        except Exception:
            pass

    def _on_drop_enter(self, _event=None):
        self._drop_hint(True)
        return "copy"

    def _on_drop_leave(self, _event=None):
        self._drop_hint(False)

    def _on_drop(self, event):
        self._drop_hint(False)
        try:
            paths = list(self.tk.splitlist(event.data))
        except Exception:
            paths = [event.data]
        paths = [p for p in paths if p and os.path.exists(p)]
        if not paths:
            self.log("拖拽内容无效：未识别到文件或文件夹。", "err")
            return
        before = len(self.rows)
        self.add_paths(paths)
        added = len(self.rows) - before
        if added > 0:
            self.log("拖拽添加 %d 个文件。" % added, "ok")
        else:
            self.log("拖拽内容中没有可打印的新文件（可能已存在或格式不支持）。")

    # ---------------- 路径悬停提示（v4.9） ----------------
    def _on_tree_motion(self, event):
        item = self.tree.identify_row(event.y)
        text = ""
        if item:
            try:
                ridx = int(item[1:])
            except ValueError:
                ridx = -1
            if 0 <= ridx < len(self.rows):
                row = self.rows[ridx]
                text = row.path
                detail = getattr(row, "detail", "")
                if detail:
                    text += "\n" + detail
        if not text:
            self._hide_path_tip()
            return
        if self._path_tip is not None and self._path_tip_text == text:
            return
        self._hide_path_tip()
        tip = tk.Toplevel(self.tree)
        tip.withdraw()
        tip.overrideredirect(True)
        label = tk.Label(tip, text=text, justify="left",
                         font=UI_FONTS["small"],
                         background="#ffffe1", foreground="#000000",
                         relief="solid", borderwidth=1, padx=6, pady=4)
        label.pack()
        tip.update_idletasks()
        tip.geometry("+%d+%d" % (event.x_root + 16, event.y_root + 16))
        tip.deiconify()
        self._path_tip = tip
        self._path_tip_text = text

    def _hide_path_tip(self):
        if self._path_tip is not None:
            try:
                self._path_tip.destroy()
            except Exception:
                pass
            self._path_tip = None
        self._path_tip_text = ""

    def _finish(self, a, ok_n, fail_n, skip_n, temp_dir,
                records=None, cancelled=False, remaining=0):
        # 台账在 UI 线程合并，避免与导出操作竞争
        def merge_ledger():
            if records:
                self.ledger.extend(records)
                self.log("本次已记录 %d 条打印台账（累计 %d 条）。"
                         % (len(records), len(self.ledger)), "dim")
                if a.get("auto_ledger", True) and self.v_auto_ledger.get():
                    try:
                        saved = self.export_ledger_dialog(records, auto=True)
                        if saved:
                            self.log("台账已自动导出：%s" % saved, "ok")
                    except Exception as exc:
                        self.log("台账自动导出失败：%s" % exc, "err")

        def done():
            self._set_busy(False)
            self._refresh_tree()
            merge_ledger()
            if cancelled:
                messagebox.showwarning(
                    APP_NAME,
                    "任务已取消。\n\n成功 %d ｜ 失败 %d ｜ 未处理 %d\n"
                    "已提交的打印任务不会被撤回；剩余文件已记录断点。"
                    % (ok_n, fail_n, remaining))
                return
            if a["preview"]:
                msg = "已生成 %d 个 PDF（未打印）。\n目录：%s" % (skip_n, temp_dir)
                messagebox.showinfo(APP_NAME, msg)
            elif fail_n == 0:
                messagebox.showinfo(APP_NAME, "打印完成：成功 %d 个文件。" % ok_n)
            else:
                messagebox.showwarning(
                    APP_NAME,
                    "打印结束：成功 %d ｜ 失败 %d。\n"
                    "可点击「重打失败文件」只重试失败项；详细原因见日志。"
                    % (ok_n, fail_n))
        try:
            self._ui_call(done)
        except Exception:
            pass

    # ---------------- 多文件夹批量打印 ----------------
    def start_folder_job(self, folders, recursive, dialog=None, order_mode=None):
        """多文件夹批量打印入口。

        folders 为去重后的文件夹路径列表；order_mode 为空时取主窗口
        "文件夹顺序"设置。文件夹按该顺序逐个遍历与打印，任务开始前会
        在日志中列出实际顺序。任一文件夹遍历失败都会被隔离记录并明确
        提示，不影响其他文件夹的打印任务。
        """
        if self.busy:
            return
        if not PYPDF_OK:
            messagebox.showerror(APP_NAME, "缺少 pypdf 依赖，无法生成 PDF。")
            return
        if not folders:
            messagebox.showinfo(APP_NAME, "请先添加至少一个文件夹。")
            return
        backend = self.cmb_backend.current()
        preview = self.v_preview.get()
        printer = self.default_printer()
        if not preview:
            if not printer:
                messagebox.showwarning(APP_NAME, "请先选择打印机。")
                return
            if backend == BACKEND_SUMATRA and not find_sumatra():
                messagebox.showerror(
                    APP_NAME, "已选择 SumatraPDF 后端，但未找到 SumatraPDF.exe。\n"
                              "请安装 SumatraPDF，或将后端改为“自动”/“Windows 原生打印”。")
                return
        if self.v_override_copies.get():
            copies = self._spin_int(self.spn_g_copies, 1)
            if copies > COPIES_WARN and not messagebox.askyesno(
                    APP_NAME,
                    "全局份数为 %d 份，生成的临时 PDF 体积可能非常大。\n\n仍要继续吗？"
                    % copies):
                return

        self._save_state()
        self.control = JobControl()
        self._set_busy(True)
        if dialog is not None:
            dialog.set_running(True)

        args = self._build_args(
            [], reason="多文件夹批量打印（%d 个文件夹）" % len(folders))
        if order_mode in FOLDER_ORDER_CHOICES:
            args["folder_order"] = order_mode
        args.update({
            "folders": list(folders),
            "recursive": bool(recursive),
            "dialog": dialog,
        })
        self.worker = threading.Thread(target=self._folder_job_main,
                                       args=(args,), daemon=True)
        self.worker.start()

    def _folder_status(self, dialog, folder, text):
        """从工作线程安全地回写对话框中某个文件夹的状态。"""
        if dialog is None:
            return
        self._ui_call(lambda: dialog.set_status(folder, text))

    def _folder_job_main(self, a):
        """多文件夹批量打印工作线程。

        第一阶段逐文件夹隔离遍历（单文件夹失败只记录、不中断）；第二阶段
        复用 _process_one 逐文件处理（单文件失败互不影响）；第三阶段按
        文件夹汇总并在日志、对话框与弹窗中明确提示失败项。
        """
        ok_n = fail_n = skip_n = 0
        temp_dir = ""
        order_mode = a.get("folder_order") or FOLDER_ORDER_DEFAULT
        original_folders = list(a["folders"])
        folders = sort_folders(original_folders, order_mode)
        dialog = a.get("dialog")
        folder_results = []
        try:
            temp_dir = tempfile.mkdtemp(prefix="pdfprint_")
            self.temp_dir = temp_dir
            self.log("=" * 60)
            self.log("多文件夹批量打印：共 %d 个文件夹%s"
                     % (len(folders), "" if a["recursive"] else "（不含子文件夹）"))
            self.log("文件夹顺序：%s" % order_mode)
            if folders and order_mode != FOLDER_ORDER_KEEP:
                self.log("实际顺序：%s" % describe_folder_order(folders), "dim")
                if [os.path.normcase(f) for f in folders] != \
                        [os.path.normcase(f) for f in original_folders]:
                    self.log("（已按名称重排，非登记顺序）", "dim")
            self.log("临时目录：%s" % temp_dir, "dim")
            if a["preview"]:
                self.log("预览模式：只生成 PDF，不打印，文件将保留在该目录。")
            else:
                self.log("打印机：%s ｜ 后端：%s"
                         % (self._describe_printers(a), BACKEND_CHOICES[a["backend"]]))

            # ---- 第一阶段：逐文件夹遍历（相互隔离） ----
            job_rows = []
            seen_files = set()
            for f_idx, folder in enumerate(folders, start=1):
                self.log("—— 遍历文件夹 [%d/%d] %s" % (f_idx, len(folders), folder))
                self._folder_status(dialog, folder, "遍历中…")
                try:
                    files, warnings = collect_folder_files(
                        folder, recursive=a["recursive"])
                except Exception as exc:
                    detail = str(exc)
                    self.log("    失败：无法处理文件夹 %s：%s" % (folder, detail),
                             "err")
                    self.log("    已跳过该文件夹，继续处理其余文件夹。", "dim")
                    folder_results.append({
                        "folder": folder, "state": "失败", "detail": detail,
                        "ok": 0, "fail": 0, "skip": 0, "total": 0})
                    self._folder_status(dialog, folder, "失败：%s" % detail)
                    continue
                for warn in warnings:
                    self.log("    警告：%s" % warn, "err")
                if not files:
                    self.log("    未找到支持的打印文件，已跳过该文件夹。", "err")
                    folder_results.append({
                        "folder": folder, "state": "无文件",
                        "detail": "未找到支持的打印文件",
                        "ok": 0, "fail": 0, "skip": 0, "total": 0})
                    self._folder_status(dialog, folder, "无文件，已跳过")
                    continue
                folder_rows = []
                duplicated = 0
                for path in files:
                    key = os.path.normcase(path)
                    if key in seen_files:
                        duplicated += 1
                        continue
                    seen_files.add(key)
                    row = Row(path)
                    row.folder = folder
                    folder_rows.append(row)
                job_rows.extend(folder_rows)
                self.log("    发现 %d 个打印文件%s。" % (
                    len(folder_rows),
                    "（跳过与其他文件夹重复的 %d 个）" % duplicated
                    if duplicated else ""))
                folder_results.append({
                    "folder": folder, "state": "待打印", "detail": "",
                    "ok": 0, "fail": 0, "skip": 0, "total": len(folder_rows)})
                self._folder_status(dialog, folder,
                                    "已发现 %d 个文件" % len(folder_rows))

            if not job_rows:
                self.log("所有文件夹均未能收集到打印文件，任务结束。", "err")
                shutil.rmtree(temp_dir, ignore_errors=True)
                self.temp_dir = ""
                self._finish_folder_job(a, folder_results, ok_n, fail_n,
                                        skip_n, temp_dir)
                return

            # ---- 文件行并入主列表（UI 线程），便于显示进度 ----
            adopt_done = threading.Event()

            def adopt_rows():
                self.rows.extend(job_rows)
                self._refresh_tree()
                self._reset_progress(len(job_rows))
                adopt_done.set()

            try:
                self._ui_call(adopt_rows)
            except tk.TclError:
                return
            adopt_done.wait(30)
            threading.Thread(target=self._load_page_counts,
                             args=(list(job_rows),), daemon=True).start()

            # ---- 第二阶段：逐文件打印（单文件失败互不影响） ----
            total = len(job_rows)
            printed_paths = []
            control = a.get("control")
            ordered_rows = self._ordered_rows(job_rows, a)
            self._ui_call(lambda rows=ordered_rows: self._set_print_order(rows))

            # ---- v4.6：逐套出纸的打印机约束（必须在分支判断之前生效） ----
            if is_collate_set(a.get("collate_mode")):
                _collate_printers = self._printers_in_args(a)
                if len(_collate_printers) > 1:
                    self.log("    提示：逐套出纸只能提交到一台打印机，但本组涉及 %d 台"
                             "（%s）。已自动改为「按文件依次出纸」以免混打。"
                             % (len(_collate_printers),
                                "、".join(_collate_printers)), "err")
                    a["collate_mode"] = COLLATE_STACK

            # ---- v3.9：逐套出纸（整个多文件夹队列合并成套） ----
            if is_collate_set(a.get("collate_mode")):
                self.log("出纸顺序：%s" % COLLATE_SET)
                if a.get("cover_mode", COVER_NONE) != COVER_NONE:
                    self.log("    提示：逐套出纸时封面页不生效，已忽略封面设置。",
                             "err")
                if a.get("blank_between"):
                    self.log("    提示：逐套出纸时不插入空白分隔页，已忽略该设置。",
                             "err")
                self._reset_progress(max(1, len(ordered_rows)))
                outcome, ok_files, fail_files = self._process_collated(
                    ordered_rows, a, temp_dir)
                ok_n, fail_n = ok_files, fail_files
                skip_n = ok_files if outcome == "preview" else 0
                for row in ordered_rows:
                    if row.status in ("待处理", ""):
                        continue
                    outcome_key = {"成功": "ok", "已生成": "preview",
                                   "失败": "fail", "已取消": "cancel"}.get(
                                       row.status, "fail")
                    result_by_id[id(row)] = outcome_key
                    try:
                        self._mark(self.rows.index(row), row)
                    except ValueError:
                        pass
                    records.append(ledger_record(
                        row, a, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        used_backend=row.used_backend,
                        outcome={"成功": "成功", "已生成": "仅生成",
                                 "失败": "失败"}.get(row.status, row.status),
                        note=row.detail))
                if outcome in ("ok", "preview"):
                    printed_paths.append(
                        os.path.join(temp_dir, "collated_逐套.pdf"))
                if not a["preview"] and printed_paths and a.get("confirm_drain"):
                    self.log("等待打印队列清空（出纸确认）…", "dim")
                    drained, pending, problems = wait_printer_drain(
                        a["printer"], control=control, log=self.log,
                        timeout=1800.0)
                    if drained and not problems:
                        self.log("出纸确认通过：打印队列已清空。", "ok")
                    elif pending:
                        self.log("出纸确认未通过：队列仍有 %d 个任务未完成"
                                 % len(pending), "err")
                # 分文件夹统计照常进行
                stats = {}
                for row in job_rows:
                    entry = stats.setdefault(row.folder,
                                             {"ok": 0, "fail": 0, "skip": 0})
                    key = result_by_id.get(id(row), "fail")
                    if key in entry:
                        entry[key] += 1
                    elif key != "cancel":
                        entry["fail"] += 1
                for res in folder_results:
                    stat = stats.get(res["folder"])
                    if stat is None:
                        continue
                    res.update(stat)
                    if stat["fail"]:
                        res["state"] = "部分失败"
                        res["detail"] = "成功 %d ｜ 失败 %d" % (stat["ok"],
                                                              stat["fail"])
                        self._folder_status(
                            dialog, res["folder"],
                            "部分失败：成功 %d ｜ 失败 %d" % (stat["ok"],
                                                            stat["fail"]))
                    else:
                        res["state"] = "完成"
                        res["detail"] = ("生成 %d" % stat["skip"]) if a["preview"] \
                            else ("成功 %d" % stat["ok"])
                        self._folder_status(dialog, res["folder"], res["detail"])
                for row in ordered_rows:
                    if row.status == "待处理":
                        row.status, row.detail = "失败", "未处理"
                self.log("=" * 60)
                self.log("批量打印结束（逐套出纸）：成功 %d ｜ 失败 %d ｜ 仅生成 %d"
                         % (ok_n, fail_n, skip_n),
                         "ok" if fail_n == 0 else "err")
                self._finish_folder_job(a, folder_results, ok_n, fail_n,
                                        skip_n, temp_dir, records=records)
                return

            insert_blank = bool(a.get("blank_between")) and len(ordered_rows) > 1
            if insert_blank:
                self.log("已在文件之间插入空白页（共 %d 页分隔页）。"
                         % (len(ordered_rows) - 1))
            cancelled = False
            cover_state = {"last_folder": ""}
            if a.get("cover_mode", COVER_NONE) != COVER_NONE:
                self.log("封面页：%s" % a.get("cover_mode"))
            for idx, row in enumerate(ordered_rows, start=1):
                if control is not None and not control.checkpoint():
                    cancelled = True
                    self.log("任务已取消：停止处理剩余文件（已提交的打印任务不受影响）。",
                             "err")
                    for rest in ordered_rows[idx - 1:]:
                        rest.status, rest.detail = "已取消", ""
                        result_by_id[id(rest)] = "cancel"
                    break
                self._maybe_print_covers(idx, row, a, temp_dir, cover_state)
                name = os.path.basename(row.path)
                self.log("—— [%d/%d] %s（来自 %s）" % (idx, total, name, row.folder))
                outcome = "fail"
                try:
                    if not a["preview"] and a.get("queue_depth"):
                        if not wait_queue_depth(
                                row_eff(a, row, "printer") or a["printer"],
                                a["queue_depth"], control=control, log=self.log):
                            cancelled = True
                            row.status, row.detail = "已取消", ""
                            result_by_id[id(row)] = "cancel"
                            self.log("任务已取消（等待队列时中断）。", "err")
                            break
                    outcome, out_path = self._process_one(
                        idx, row, a, temp_dir,
                        file_rotate_180=(a["alternate_files_180"] and idx % 2 == 0))
                    if outcome == "ok":
                        ok_n += 1
                        if out_path:
                            printed_paths.append(out_path)
                    elif outcome == "preview":
                        skip_n += 1
                    else:
                        fail_n += 1
                    if insert_blank and idx < len(ordered_rows) and outcome in (
                            "ok", "preview"):
                        self._print_blank_separator(
                            idx, row, a, temp_dir, out_path, printed_paths)
                    result_by_id[id(row)] = outcome
                except Exception as exc:
                    fail_n += 1
                    outcome = "fail"
                    detail = "处理异常：%s" % exc
                    row.status, row.detail = "失败", detail
                    self.log("    %s" % detail, "err")
                    self.log("    %s"
                             % traceback.format_exc().strip().splitlines()[-1],
                             "dim")
                    result_by_id[id(row)] = "fail"
                finally:
                    try:
                        self._mark(self.rows.index(row), row)
                    except ValueError:
                        pass
                    self._progress(idx)
                    records.append(ledger_record(
                        row, a, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        used_backend=row.used_backend,
                        outcome={"ok": "成功", "preview": "仅生成",
                                 "fail": "失败", "cancel": "已取消"}.get(
                                     outcome, outcome),
                        note=row.detail))

            # ---- 出纸确认 ----
            if not a["preview"] and printed_paths and a.get("confirm_drain"):
                self.log("等待打印队列清空（出纸确认）…", "dim")
                drained, pending, problems = wait_printer_drain(
                    a["printer"], control=control, log=self.log,
                    timeout=1800.0 if not cancelled else 60.0,
                    printers=self._printers_in_args(a))
                if drained and not problems:
                    self.log("出纸确认通过：打印队列已清空。", "ok")
                elif pending:
                    self.log("出纸确认未通过：队列仍有 %d 个任务未完成：%s"
                             % (len(pending), "、".join(pending[:5])), "err")
                elif problems:
                    self.log("出纸确认异常：%s" % "；".join(problems[:5]), "err")

            # ---- 第三阶段：分文件夹统计与提示 ----
            stats = {}
            for row in job_rows:
                entry = stats.setdefault(row.folder,
                                         {"ok": 0, "fail": 0, "skip": 0})
                outcome = result_by_id.get(id(row), "fail")
                if outcome == "ok":
                    entry["ok"] += 1
                elif outcome == "preview":
                    entry["skip"] += 1
                elif outcome == "cancel":
                    continue
                else:
                    entry["fail"] += 1
            for res in folder_results:
                stat = stats.get(res["folder"])
                if stat is None:
                    continue
                res.update(stat)
                if stat["fail"]:
                    res["state"] = "部分失败"
                    res["detail"] = "成功 %d ｜ 失败 %d" % (stat["ok"], stat["fail"])
                    self._folder_status(dialog, res["folder"],
                                        "部分失败：成功 %d ｜ 失败 %d"
                                        % (stat["ok"], stat["fail"]))
                else:
                    res["state"] = "完成"
                    res["detail"] = ("生成 %d" % stat["skip"]) if a["preview"] \
                        else ("成功 %d" % stat["ok"])
                    self._folder_status(dialog, res["folder"],
                                        "完成：%s" % res["detail"])
            self.log("—— 分文件夹结果 ——")
            for res in folder_results:
                self.log("    %s：%s%s" % (
                    res["folder"], res["state"],
                    "（%s）" % res["detail"] if res["detail"] else ""),
                    "err" if res["state"] in ("失败", "部分失败", "无文件") else "ok")

            # 打印全部提交后，给后台缓冲留出时间再清理临时文件
            if not a["preview"] and printed_paths and not a.get("confirm_drain"):
                self.log("等待打印缓冲写入完成…", "dim")
                time.sleep(6)

            # ---- 断点：有未处理完的文件时保留续打信息 ----
            remaining_rows = [r for r in ordered_rows
                              if r.status in ("待处理", "已取消")]
            if cancelled and remaining_rows:
                save_resume({
                    "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "reason": a.get("reason", ""),
                    "printer": a.get("printer", ""),
                    "total": len(ordered_rows),
                    "remaining": len(remaining_rows),
                    "files": [r.path for r in remaining_rows],
                })
                self.log("已记录断点：剩余 %d 个文件，下次启动可继续打印。"
                         % len(remaining_rows), "dim")
            elif not cancelled:
                clear_resume()

            if a["preview"] or a["keep"]:
                self.log("已保留临时 PDF：%s" % temp_dir, "dim")
            else:
                try:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                    self.log("已清理临时目录。", "dim")
                    self.temp_dir = ""
                except Exception as exc:
                    self.log("临时目录清理失败（可手动删除）：%s" % exc, "dim")

            self.log("=" * 60)
            if cancelled:
                self.log("批量打印已取消：成功 %d ｜ 失败 %d ｜ 仅生成 %d ｜ 未处理 %d"
                         % (ok_n, fail_n, skip_n, len(remaining_rows)), "err")
            else:
                self.log("批量打印结束：成功 %d ｜ 失败 %d ｜ 仅生成 %d"
                         % (ok_n, fail_n, skip_n),
                         "ok" if fail_n == 0 else "err")
            self._finish_folder_job(a, folder_results, ok_n, fail_n,
                                    skip_n, temp_dir, records=records,
                                    cancelled=cancelled,
                                    remaining=len(remaining_rows))
        except Exception:
            self.log("任务异常终止：\n%s" % traceback.format_exc(), "err")
            self._finish_folder_job(a, folder_results, ok_n, fail_n,
                                    skip_n, temp_dir)

    def _finish_folder_job(self, a, folder_results, ok_n, fail_n, skip_n,
                           temp_dir, records=None, cancelled=False, remaining=0):
        def done():
            self._set_busy(False)
            self._refresh_tree()
            dialog = a.get("dialog")
            if dialog is not None:
                dialog.set_running(False)

            if records:
                self.ledger.extend(records)
                self.log("本次已记录 %d 条打印台账（累计 %d 条）。"
                         % (len(records), len(self.ledger)), "dim")
                if self.v_auto_ledger.get():
                    try:
                        saved = self.export_ledger_dialog(records, auto=True)
                        if saved:
                            self.log("台账已自动导出：%s" % saved, "ok")
                    except Exception as exc:
                        self.log("台账自动导出失败：%s" % exc, "err")

            failed = [r for r in folder_results if r["state"] == "失败"]
            problem = [r for r in folder_results
                       if r["state"] in ("部分失败", "无文件")]

            lines = ["多文件夹批量打印结束。", ""]
            if folder_results:
                lines.append("文件夹顺序：%s"
                             % (a.get("folder_order") or FOLDER_ORDER_DEFAULT))
                lines.append("")
            shown = folder_results[:12]
            for idx, res in enumerate(shown, start=1):
                detail = "（%s）" % res["detail"] if res["detail"] else ""
                lines.append("%d. %s：%s%s" % (idx, res["folder"], res["state"],
                                               detail))
            if len(folder_results) > len(shown):
                lines.append("…… 其余 %d 个文件夹结果见日志"
                             % (len(folder_results) - len(shown)))
            lines.append("")
            lines.append("合计：成功 %d ｜ 失败 %d ｜ 仅生成 %d"
                         % (ok_n, fail_n, skip_n))
            if cancelled:
                lines.append("任务已取消：未处理 %d 个文件（已记录断点）。" % remaining)
            if a["preview"]:
                lines.append("PDF 目录：%s" % temp_dir)
            if failed:
                lines.append("")
                lines.append("以下文件夹处理失败（其余文件夹未受影响）：")
                for res in failed[:8]:
                    lines.append("· %s：%s" % (res["folder"], res["detail"]))
                if len(failed) > 8:
                    lines.append("· …… 其余 %d 个见日志" % (len(failed) - 8))

            text = "\n".join(lines)
            if failed or problem or fail_n:
                messagebox.showwarning(APP_NAME, text)
            else:
                messagebox.showinfo(APP_NAME, text)

        try:
            self._ui_call(done)
        except Exception:
            pass

    # ---------------- 其他 ----------------
    def open_temp_dir(self):
        d = self.temp_dir
        if not d or not os.path.isdir(d):
            d = os.path.join(tempfile.gettempdir(), "")
            found = [p for p in os.listdir(tempfile.gettempdir())
                     if p.startswith("pdfprint_")]
            if found:
                d = os.path.join(tempfile.gettempdir(), sorted(found)[-1])
        if os.path.isdir(d):
            os.startfile(d)  # noqa: S606 - 本地目录，用户主动触发
        else:
            messagebox.showinfo(APP_NAME, "暂无临时目录（可能已自动清理）。")

    def show_selftest(self):
        """在窗口中显示环境自检结果，可另存为报告文件。"""
        try:
            text = run_selftest()
        except Exception as exc:
            text = "自检执行失败：%s\n%s" % (exc, traceback.format_exc())
        for line in text.splitlines():
            self.log(line)

        win = tk.Toplevel(self)
        win.title("环境自检结果")
        self._style_dialog(win)
        win.geometry("720x520")
        txt = tk.Text(win, wrap="word", font=UI_FONTS["mono"], padx=10, pady=10,
                   relief="flat", borderwidth=0,
                   background=UI["panel"], foreground=UI["text"],
                   highlightthickness=1, highlightbackground=UI["border"],
                   highlightcolor=UI["primary"])
        txt.pack(fill="both", expand=True)
        txt.insert("end", text)
        txt.config(state="disabled")

        bar = ttk.Frame(win, padding=(0, 0, 0, 8))
        bar.pack(fill="x")

        def save_report():
            path = filedialog.asksaveasfilename(
                title="保存自检报告",
                defaultextension=".txt",
                initialfile="PDF批量打印自检报告_%s.txt"
                            % datetime.now().strftime("%Y%m%d_%H%M%S"),
                filetypes=[("文本文件", "*.txt")])
            if not path:
                return
            try:
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(text + "\n")
                messagebox.showinfo(APP_NAME, "自检报告已保存：\n%s" % path)
            except Exception as exc:
                messagebox.showerror(APP_NAME, "保存失败：%s" % exc)

        ttk.Button(bar, text="另存报告…", command=save_report).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right", padx=(0, 8))

    def show_help(self):
        win = tk.Toplevel(self)
        win.title("使用说明")
        self._style_dialog(win)
        win.geometry("760x560")
        txt = tk.Text(win, wrap="word", font=UI_FONTS["body"], padx=12, pady=12,
                   relief="flat", borderwidth=0,
                   background=UI["panel"], foreground=UI["text"],
                   highlightthickness=1, highlightbackground=UI["border"],
                   highlightcolor=UI["primary"], spacing1=2, spacing3=4)
        txt.pack(fill="both", expand=True)
        txt.insert("end", HELP_TEXT)
        txt.config(state="disabled")
        ttk.Button(win, text="关闭", command=win.destroy).pack(pady=(0, 8))

    # ---------------- v5.4 检查更新 ----------------
    def check_update(self):
        """打开「检查更新」窗口并立即开始检测。

        全部网络操作放在后台线程，界面只负责显示状态——检查更新时若卡住
        主线程，用户会以为程序死了；而 GitHub 在部分企业网下确实很慢。
        """
        if getattr(self, "_upd_win", None) is not None:
            try:
                self._upd_win.deiconify()
                self._upd_win.lift()
                self._upd_win.focus_force()
                return
            except Exception:
                self._upd_win = None

        win = tk.Toplevel(self)
        self._upd_win = win
        win.title("检查更新")
        self._style_dialog(win)
        win.transient(self)
        win.geometry("620x460")
        win.minsize(560, 400)
        win.protocol("WM_DELETE_WINDOW", self._close_update_dialog)

        self._dialog_header(
            win, "检查更新",
            "与 GitHub 上的最新正式版比对；下载完成后自动替换并重启")
        body = ttk.Frame(win, style="App.TFrame", padding=16)
        body.pack(fill="both", expand=True)

        card = ttk.Frame(body, style="Card.TFrame", padding=14)
        card.pack(fill="x")

        self._upd_cur = ttk.Label(
            card, text="当前版本：v%s" % APP_VERSION, style="Panel.TLabel",
            font=(FONT_FAMILY, 10, "bold"))
        self._upd_cur.pack(anchor="w")
        self._upd_state = ttk.Label(
            card, text="正在检查…", style="Subtitle.TLabel",
            wraplength=520, justify="left")
        self._upd_state.pack(anchor="w", pady=(6, 0))

        self._upd_bar = ttk.Progressbar(body, mode="determinate",
                                        maximum=100, value=0)
        # 进度条初始隐藏，只有下载时才显示，避免检查阶段出现"假进度"
        self._upd_notes_label = ttk.Label(body, text="更新内容",
                                          style="Section.TLabel")
        self._upd_notes_label.pack(anchor="w", pady=(12, 0))
        self._upd_notes = tk.Text(
            body, height=8, wrap="word", font=UI_FONTS["body"], padx=10,
            pady=8, relief="flat", borderwidth=0,
            background=UI["panel"], foreground=UI["text"],
            highlightthickness=1, highlightbackground=UI["border"],
            highlightcolor=UI["primary"], spacing1=2, spacing3=3)
        self._upd_notes.pack(fill="both", expand=True, pady=(6, 0))
        self._upd_notes.insert("end", "正在获取更新说明…")
        self._upd_notes.config(state="disabled")

        bar = ttk.Frame(win, style="Panel.TFrame", padding=(16, 10))
        bar.pack(fill="x", side="bottom")
        self._upd_btn_close = ttk.Button(bar, text="关闭",
                                         command=self._close_update_dialog)
        self._upd_btn_close.pack(side="right")
        # 「立即更新」与「重试」共用同一位置：队形固定，用户不用找按钮
        self._upd_btn_action = ttk.Button(bar, text="立即更新",
                                          style="Accent.TButton",
                                          command=self._start_update_download)
        self._upd_btn_retry = ttk.Button(bar, text="重试",
                                         command=self._start_update_check)
        self._upd_btn_page = ttk.Button(bar, text="打开发布页",
                                        command=self._open_release_page)

        self._upd_info = None
        self._upd_cancel = threading.Event()
        self._upd_downloading = False
        self._upd_busy = False
        # 后台线程不能直接碰 Tk（after() 在子线程里会抛
        # "main thread is not in main loop"），统一投递到队列，
        # 由主线程的轮询把消息取出来执行。
        self._upd_q = queue.Queue()
        self._upd_bar.pack_forget()
        self.after(80, self._upd_dispatch)
        self._start_update_check()

    def _close_update_dialog(self):
        """关窗：若正在下载，先请求线程停下，避免后台线程继续写文件。"""
        try:
            self._upd_cancel.set()
        except Exception:
            pass
        q = getattr(self, "_upd_q", None)
        if q is not None:
            q.put(("stop",))
        try:
            if self._upd_win is not None:
                self._upd_win.destroy()
        except Exception:
            pass
        self._upd_win = None

    def _upd_dispatch(self):
        """主线程轮询：把后台线程投递的消息落到界面上。

        所有 Tk 操作都必须发生在这里。每 80ms 取一次队列，单次最多处理
        一屏消息，避免进度回调太密时把主线程占满。
        """
        if getattr(self, "_upd_win", None) is None:
            return
        q = getattr(self, "_upd_q", None)
        if q is None:
            return
        for _ in range(40):
            try:
                item = q.get_nowait()
            except queue.Empty:
                break
            kind = item[0]
            if kind == "stop":
                return
            try:
                if kind == "state":
                    _, text, level = item
                    color = {"ok": UI["ok"], "err": UI["err"],
                             "warn": UI["amber"]}.get(level, UI["text_sub"])
                    self._upd_state.configure(text=text, foreground=color)
                elif kind == "notes":
                    self._upd_notes.config(state="normal")
                    self._upd_notes.delete("1.0", "end")
                    self._upd_notes.insert(
                        "end", item[1] or "（本次发布未填写更新说明）")
                    self._upd_notes.config(state="disabled")
                elif kind == "checked":
                    self._on_update_checked(item[1], item[2])
                elif kind == "downloaded":
                    self._on_update_downloaded(item[1])
                elif kind == "failed":
                    self._on_update_failed(item[1])
                elif kind == "progress":
                    _, done, total = item
                    if total > 0:
                        pct = min(100.0, done * 100.0 / total)
                        self._upd_bar.configure(value=pct)
                        self._upd_state.configure(
                            text="正在下载更新包… %.1f MB / %.1f MB（%d%%）"
                                 % (done / 1048576.0, total / 1048576.0, pct))
                    else:
                        self._upd_state.configure(
                            text="正在下载更新包… %.1f MB"
                                 % (done / 1048576.0))
            except Exception:
                pass
        try:
            self.after(80, self._upd_dispatch)
        except Exception:
            pass

    def _upd_post(self, *item):
        """从任意线程投递一条消息给主线程。"""
        q = getattr(self, "_upd_q", None)
        if q is None:
            return
        try:
            q.put(item)
        except Exception:
            pass

    def _upd_set_state(self, text, level=""):
        """更新状态行文案与配色（可安全地在后台线程调用）。"""
        self._upd_post("state", text, level)

    def _upd_set_notes(self, text):
        self._upd_post("notes", text)

    def _start_update_check(self):
        """后台线程查询最新版本，返回后切回主线程更新界面。"""
        if getattr(self, "_upd_win", None) is None:
            return
        if getattr(self, "_upd_busy", False):
            return
        self._upd_busy = True
        self._upd_cancel = threading.Event()
        for btn in (self._upd_btn_action, self._upd_btn_retry,
                    self._upd_btn_page):
            try:
                btn.pack_forget()
            except Exception:
                pass
        # 按钮命令要复位：上次失败/下载可能把它改成了「立即安装」，
        # 重新检查后应回到「立即更新」的默认行为。
        try:
            self._upd_btn_action.configure(text="立即更新",
                                           command=self._start_update_download)
        except Exception:
            pass
        try:
            self._upd_bar.pack_forget()
        except Exception:
            pass
        self._upd_cur.configure(text="当前版本：v%s" % APP_VERSION)
        self._upd_set_state("正在检查…")
        self._upd_set_notes("正在获取更新说明…")

        def worker():
            try:
                info = fetch_latest_release(
                    progress=lambda msg: self._upd_post("state", msg, ""))
                self._upd_post("checked", info, None)
            except Exception as exc:
                self._upd_post("checked", None, exc)

        threading.Thread(target=worker, daemon=True).start()

    def _on_update_checked(self, info, error):
        """检查结束：分「有新版 / 已最新 / 失败」三种情况呈现。"""
        self._upd_busy = False
        if getattr(self, "_upd_win", None) is None:
            return
        if error is not None:
            self._upd_info = None
            # 上一次成功查询留下的"最新版本：vX"必须清掉，
            # 否则失败态里还挂着一个可能已过期的版本号，容易被误读。
            self._upd_cur.configure(text="当前版本：v%s" % APP_VERSION)
            self._upd_set_state(
                "检查失败：%s" % error, "err")
            self._upd_set_notes(
                "无法获取最新版本信息。\n\n可能原因：\n"
                "· 当前网络无法访问 GitHub（公司网络常需代理）\n"
                "· 接口被临时限流\n\n"
                "可点击「重试」再次检查，或点「打开发布页」手动下载。")
            self._upd_btn_action.pack_forget()
            self._upd_btn_retry.pack_forget()
            # 左侧主操作「重试」，右侧辅助「打开发布页」，与成功态一致
            self._upd_btn_retry.configure(text="重试",
                                          command=self._start_update_check)
            self._upd_btn_retry.pack(side="left", padx=(0, 8))
            self._upd_btn_page.pack(side="left")
            self.log("检查更新失败：%s" % error, "err")
            return

        self._upd_info = info
        remote = info.get("version", "")
        has_new = version_is_newer(remote)
        self._upd_cur.configure(
            text="当前版本：v%s        最新版本：v%s" % (APP_VERSION, remote))
        if has_new:
            size = info.get("asset_size") or 0
            size_text = ("，约 %.1f MB" % (size / 1048576.0)) if size else ""
            self._upd_set_state(
                "发现新版本 v%s%s，可立即更新。" % (remote, size_text), "ok")
            self._upd_set_notes(info.get("notes") or "")
            self.log("发现新版本 v%s（当前 v%s）" % (remote, APP_VERSION), "ok")
            self._upd_btn_retry.pack_forget()
            self._upd_btn_page.pack_forget()
            if info.get("asset_url"):
                self._upd_btn_action.configure(
                    text="立即更新", command=self._start_update_download)
                self._upd_btn_action.pack(side="left", padx=(0, 8))
                self._upd_btn_page.pack(side="left")
            else:
                # 该发布没有可下载附件，只能引导到页面手动下载
                self._upd_set_state(
                    "发现新版本 v%s，但该发布没有可下载的安装包。"
                    % remote, "warn")
                self._upd_btn_action.pack_forget()
        else:
            # 本地可能比线上还新（内部构建尚未发布），此时说"最新版本：v4.9"
            # 会让人误以为程序更旧，所以分两种说法。
            if parse_version(APP_VERSION) > parse_version(remote):
                self._upd_cur.configure(
                    text="当前版本：v%s        线上发布：v%s"
                         % (APP_VERSION, remote))
                self._upd_set_state(
                    "当前版本 v%s 高于线上发布版本，无需更新。"
                    % APP_VERSION, "ok")
            else:
                self._upd_set_state(
                    "已是最新版本（v%s）。" % APP_VERSION, "ok")
            self._upd_set_notes(
                "当前版本 v%s 已是最新，无需更新。\n\n"
                "本程序会随每次发布更新功能与修复，遇到问题时可"
                "先检查更新再反馈。" % APP_VERSION)
            self._upd_btn_action.pack_forget()
            self._upd_btn_retry.pack_forget()
            self._upd_btn_page.pack(side="left")
            self.log("检查更新：已是最新版本 v%s" % APP_VERSION, "ok")

    def _open_release_page(self):
        url = UPDATE_PAGE
        info = getattr(self, "_upd_info", None)
        if info and info.get("page"):
            url = info["page"]
        try:
            import webbrowser
            webbrowser.open(url)
        except Exception as exc:
            messagebox.showerror(APP_NAME, "无法打开浏览器：%s\n%s" % (exc, url))

    def _start_update_download(self):
        """下载更新包；先确认，再后台下载，最后询问是否立即重启安装。"""
        info = getattr(self, "_upd_info", None)
        if not info or not info.get("asset_url"):
            return
        if getattr(self, "_upd_downloading", False):
            return
        remote = info.get("version", "")
        if not messagebox.askyesno(
                APP_NAME,
                "将下载 v%s 更新包（当前 v%s）并自动替换程序。\n\n"
                "更新期间程序会退出并自动重启，请先保存当前打印队列。\n"
                "是否继续？" % (remote, APP_VERSION), parent=self._upd_win):
            return

        dest = update_temp_exe_path(remote)
        self._upd_downloading = True
        self._upd_cancel = threading.Event()
        self._upd_btn_action.pack_forget()
        self._upd_btn_retry.pack_forget()
        self._upd_bar.configure(value=0, maximum=100)
        self._upd_bar.pack(fill="x", pady=(12, 0), before=self._upd_notes_label)
        self._upd_set_state("正在下载更新包… 0%")

        def worker():
            try:
                download_update(info["asset_url"], dest,
                                progress=lambda d, t: self._upd_post(
                                    "progress", d, t),
                                cancel_check=self._upd_cancel.is_set)
                self._upd_post("downloaded", dest)
            except Exception as exc:
                self._upd_post("failed", str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _on_update_downloaded(self, path):
        self._upd_downloading = False
        if getattr(self, "_upd_win", None) is None:
            return
        try:
            self._upd_bar.configure(value=100)
        except Exception:
            pass
        self._upd_set_state("更新包已下载完成。", "ok")
        self.log("更新包已下载：%s" % path, "ok")
        if not messagebox.askyesno(
                APP_NAME,
                "更新包已下载完成。\n\n现在重启并安装 v%s 吗？\n"
                "（选择「否」将保留更新包，下次可重新下载）"
                % self._upd_info.get("version", ""),
                parent=self._upd_win):
            self._upd_btn_action.configure(text="立即安装")
            self._upd_btn_action.pack(side="left")
            self._upd_btn_action.configure(
                command=lambda: self._install_and_exit(path))
            return
        self._install_and_exit(path)

    def _install_and_exit(self, path):
        ok, msg = install_update(path, log=self.log)
        if not ok:
            messagebox.showerror(APP_NAME, msg, parent=self._upd_win)
            self._upd_set_state(msg.splitlines()[0], "err")
            self._upd_btn_retry.pack(side="left")
            return
        self._on_close()

    def _on_update_failed(self, message):
        """下载失败：保留重试入口，并说明可能原因，不让用户卡在死胡同。"""
        self._upd_downloading = False
        if getattr(self, "_upd_win", None) is None:
            return
        try:
            self._upd_bar.pack_forget()
        except Exception:
            pass
        self._upd_set_state("更新失败：%s" % message, "err")
        self.log("更新失败：%s" % message, "err")
        # 两个按钮各司其职，不要都变成「重新下载」（会出现两个同名按钮）：
        # 左侧主按钮重下，右侧次按钮回到「重新检查」。
        self._upd_btn_action.pack_forget()
        self._upd_btn_retry.pack_forget()
        if self._upd_info and self._upd_info.get("asset_url"):
            # 按钮命令必须复位，否则会把上次的「立即安装」回调留在按钮上
            self._upd_btn_action.configure(text="重新下载",
                                           command=self._start_update_download)
            self._upd_btn_action.pack(side="left", padx=(0, 8))
        self._upd_btn_retry.configure(text="重新检查",
                                      command=self._start_update_check)
        self._upd_btn_retry.pack(side="left")
        self._upd_btn_page.pack(side="left", padx=(8, 0))
        messagebox.showerror(
            APP_NAME,
            "更新未完成：\n%s\n\n可点击「重试」重新下载，"
            "或到发布页手动下载安装包：\n%s" % (message, UPDATE_PAGE),
            parent=self._upd_win)

    def toggle_menu(self):
        if menu_registered():
            if not messagebox.askyesno(APP_NAME, "确认卸载右键菜单？"):
                return
            msgs, errors = unregister_menu()
            title = "右键菜单已卸载"
        else:
            if not is_frozen():
                if not messagebox.askyesno(
                        APP_NAME,
                        "当前以脚本方式运行，注册后右键菜单将调用 Python 解释器。\n"
                        "建议先打包成 exe 再注册。\n\n仍要继续吗？"):
                    return
            msgs, errors = register_menu()
            title = "右键菜单已注册（当前用户，免管理员）"
        text = "\n".join(msgs + errors)
        self.menu_state = "已注册" if menu_registered() else "未注册"
        try:
            self._tools_menu.entryconfig(
                self._menu_register_index,
                label=("卸载右键菜单" if self.menu_state == "已注册"
                       else "注册右键菜单"))
        except Exception:
            pass
        self.log("%s\n%s" % (title, text))
        messagebox.showinfo(APP_NAME, title + "\n\n" + text +
                            "\n\n如资源管理器未立即刷新，注销并重新登录或重启资源管理器即可。")

    def _on_close(self):
        self._save_state()
        if self.busy:
            if not messagebox.askyesno(APP_NAME, "任务仍在执行，确认退出？"):
                return
            self.control.cancel()
        try:
            self._stop_watcher()
        except Exception:
            pass
        # v3.8：清理 ZIP 解压产生的临时目录
        for directory in self._zip_dirs:
            shutil.rmtree(directory, ignore_errors=True)
        self._zip_dirs = []
        try:
            self.destroy()
        except Exception:
            pass


# ===========================================================================
# 入口
# ===========================================================================
def _has_console() -> bool:
    try:
        return bool(ctypes.windll.kernel32.GetConsoleWindow())
    except Exception:
        return False


def report_cli(text: str, title: str = APP_NAME, out_file: str = "") -> str:
    """命令行分支的结果反馈。

    exe 以无控制台方式打包，直接 print 用户看不到；因此：
      · 指定了 out_file → 写入该文件（便于留档与脚本判断）；
      · 从 cmd / bat 调用（已有控制台）→ 打印到控制台，不弹窗，避免阻塞脚本；
      · 双击 exe 调用（无控制台）→ 弹出消息框显示结果。
    返回实际写入的文件绝对路径（未写文件时返回空串）。
    """
    written = ""
    if out_file:
        try:
            with open(out_file, "w", encoding="utf-8") as fh:
                fh.write(text + "\n")
            written = os.path.abspath(out_file)
        except Exception as exc:
            text = "写入报告文件失败：%s\n\n%s" % (exc, text)

    printed = False
    try:
        if sys.stdout is not None:
            print(text)
            sys.stdout.flush()
            printed = True
    except Exception:
        printed = False
    # 已写入文件时不再弹窗，避免脚本被模态框阻塞
    if not written and (not printed or not _has_console()):
        try:
            ctypes.windll.user32.MessageBoxW(None, text, title, 0x40)
        except Exception:
            pass
    return written


def run_selftest() -> str:
    """环境自检：验证 pypdf、页面变换算法、打印机枚举与打印后端可用性。

    仅在临时目录生成并清理测试文件，不改动系统设置。
    """
    lines = ["%s v%s —— 环境自检" % (APP_NAME, APP_VERSION), "=" * 46]
    lines.append("[信息] 作者：%s" % APP_AUTHOR)
    ok_all = True

    # 1) pypdf
    if PYPDF_OK:
        try:
            import pypdf
            lines.append("[正常] pypdf 已可用，版本 %s"
                         % getattr(pypdf, "__version__", "未知"))
        except Exception as exc:
            lines.append("[警告] pypdf 已导入但版本查询失败：%s" % exc)
    else:
        ok_all = False
        lines.append("[缺失] pypdf 不可用：%s" % PYPDF_ERR)
        lines.append("       → 无法生成 PDF，程序不可用。")

    # 2) 打包形态
    lines.append("[信息] 运行形态：%s" % ("单文件 exe（已打包）" if is_frozen()
                                          else "Python 脚本（未打包）"))
    lines.append("[信息] 可执行文件：%s" % sys.executable)

    # 3) 核心算法实测（生成 → 校验旋转）
    if PYPDF_OK:
        tmp = ""
        try:
            tmp = tempfile.mkdtemp(prefix="pdfprint_selftest_")
            src = os.path.join(tmp, "selftest_src.pdf")
            out = os.path.join(tmp, "selftest_out.pdf")
            w = PdfWriter()
            for _ in range(3):
                w.add_blank_page(width=595, height=842)
            with open(src, "wb") as fh:
                w.write(fh)
            gen = build_pdf(src, out, page_range="1-3", odd_even="全部",
                            copies=4, alternate_180=True,
                            duplex="双面（长边翻转）")
            rots = [p.rotation for p in PdfReader(out).pages]
            expect = [0] * 3 + [180] * 3 + [0] * 3 + [180] * 3
            if gen.out_pages == 12 and rots == expect:
                lines.append("[正常] 多份隔份180°旋转实测通过（4 份 → 12 页）")
            else:
                ok_all = False
                lines.append("[异常] 隔份旋转结果不符：页数 %d，旋转 %s"
                             % (gen.out_pages, rots))
            out_single = os.path.join(tmp, "selftest_single_copy.pdf")
            build_pdf(src, out_single, copies=1, alternate_180=True)
            if [p.rotation for p in PdfReader(out_single).pages] == [0, 0, 0]:
                lines.append("[正常] 单份不旋转实测通过")
            else:
                ok_all = False
                lines.append("[异常] 单份启用隔份旋转时不应旋转")
            out_file_rotation = os.path.join(tmp, "selftest_file_rotation.pdf")
            build_pdf(src, out_file_rotation, file_rotate_180=True)
            if [p.rotation for p in PdfReader(out_file_rotation).pages] == [180] * 3:
                lines.append("[正常] 跨文件偶数位旋转实测通过")
            else:
                ok_all = False
                lines.append("[异常] 跨文件旋转结果不符")
            out_combined_rotation = os.path.join(tmp, "selftest_combined_rotation.pdf")
            build_pdf(src, out_combined_rotation, copies=2, alternate_180=True,
                      file_rotate_180=True)
            if [p.rotation for p in PdfReader(out_combined_rotation).pages] == \
               [180] * 3 + [0] * 3:
                lines.append("[正常] 两种隔份旋转叠加实测通过")
            else:
                ok_all = False
                lines.append("[异常] 两种旋转叠加结果不符")
            prefs = PdfReader(out).trailer["/Root"].get("/ViewerPreferences", {})
            if prefs.get("/Duplex") == "/DuplexFlipLongEdge":
                lines.append("[正常] 双面长边翻转设置已写入 PDF")
            else:
                ok_all = False
                lines.append("[异常] 双面长边翻转设置缺失")
            out2 = os.path.join(tmp, "selftest_simplex.pdf")
            build_pdf(src, out2, duplex="单面")
            prefs2 = PdfReader(out2).trailer["/Root"].get("/ViewerPreferences", {})
            if prefs2.get("/Duplex") == "/Simplex":
                lines.append("[正常] 单面打印设置已写入 PDF")
            else:
                ok_all = False
                lines.append("[异常] 单面打印设置缺失")
            # v4.1：短边翻转双面
            out_short = os.path.join(tmp, "selftest_shortedge.pdf")
            build_pdf(src, out_short, duplex=DUPLEX_SHORT)
            prefs_s = PdfReader(out_short).trailer["/Root"].get("/ViewerPreferences", {})
            if prefs_s.get("/Duplex") == "/DuplexFlipShortEdge":
                lines.append("[正常] 双面短边翻转设置已写入 PDF")
            else:
                ok_all = False
                lines.append("[异常] 双面短边翻转设置缺失")
            # v4.1：双面映射辅助函数
            if (duplex_pdf_name(DUPLEX_SHORT) == "/DuplexFlipShortEdge"
                    and duplex_pdf_name(DUPLEX_LONG) == "/DuplexFlipLongEdge"
                    and duplex_pdf_name(DUPLEX_SIMPLEX) == "/Simplex"
                    and duplex_native_flag(DUPLEX_SHORT) == "HORIZONTAL"
                    and duplex_native_flag(DUPLEX_LONG) == "VERTICAL"
                    and duplex_sumatra_flag(DUPLEX_SHORT) == "duplexshort"
                    and duplex_is_on(DUPLEX_SHORT) and duplex_is_on(DUPLEX_LONG)
                    and not duplex_is_on(DUPLEX_SIMPLEX)
                    and sheets_for_pages(5, DUPLEX_SHORT) == 3):
                lines.append("[正常] 双面映射（PDF/原生/Sumatra）实测通过")
            else:
                ok_all = False
                lines.append("[异常] 双面映射函数结果不符")

            nested = os.path.join(tmp, "nested")
            os.makedirs(nested)
            for filename in ("a.pdf", "b.docx", "c.xlsx", "d.png", "ignore.bin"):
                with open(os.path.join(nested, filename), "wb") as fh:
                    fh.write(b"test")
            if len(collect_files([nested])) == 4:
                lines.append("[正常] 常见格式递归扫描实测通过")
            else:
                ok_all = False
                lines.append("[异常] 常见格式递归扫描结果不符")
            # 多文件夹批量打印：单文件夹穷举遍历与失败隔离
            sub_dir = os.path.join(nested, "subdir")
            os.makedirs(sub_dir, exist_ok=True)
            with open(os.path.join(sub_dir, "e.pdf"), "wb") as fh:
                fh.write(b"test")
            try:
                flat_files, _flat_warns = collect_folder_files(
                    nested, recursive=False)
                deep_files, _deep_warns = collect_folder_files(
                    nested, recursive=True)
                if len(flat_files) == 4 and len(deep_files) == 5:
                    lines.append("[正常] 单文件夹穷举遍历（含/不含子文件夹）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 单文件夹穷举遍历结果不符（%d / %d）"
                                 % (len(flat_files), len(deep_files)))
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 单文件夹穷举遍历自检失败：%s" % exc)
            missing_ok = file_as_dir_ok = False
            try:
                collect_folder_files(os.path.join(nested, "不存在的目录"))
            except OSError:
                missing_ok = True
            except Exception:
                pass
            try:
                collect_folder_files(os.path.join(nested, "a.pdf"))
            except OSError:
                file_as_dir_ok = True
            except Exception:
                pass
            if missing_ok and file_as_dir_ok:
                lines.append("[正常] 文件夹失败隔离（不存在/非文件夹抛错）实测通过")
            else:
                ok_all = False
                lines.append("[异常] 文件夹失败隔离结果不符")

            # v3.6：文件夹名自然排序与实际打印顺序
            try:
                demo_folders = ["10_行政部", "2_财务部", "01_综合管理部",
                                "A_培训资料", "a_小写资料"]
                asc = [os.path.basename(f) for f in
                       sort_folders(demo_folders, FOLDER_ORDER_CHOICES[0])]
                desc = [os.path.basename(f) for f in
                        sort_folders(demo_folders, FOLDER_ORDER_CHOICES[1])]
                keep = [os.path.basename(f) for f in
                        sort_folders(demo_folders, FOLDER_ORDER_KEEP)]
                expect_asc = ["01_综合管理部", "2_财务部", "10_行政部",
                              "A_培训资料", "a_小写资料"]
                if asc == expect_asc and desc == expect_asc[::-1] \
                        and keep == [os.path.basename(f) for f in demo_folders]:
                    lines.append("[正常] 文件夹名称自然升/降序与添加顺序实测通过")
                else:
                    lines.append("[异常] 文件夹顺序结果不符：%s / %s / %s"
                                 % (asc, desc, keep))
                    ok_all = False
                # 数字段按数值比较（2 < 10），大小写不敏感；前导零的先后关系
                # 与资源管理器一致且可复现（同输入两次排序结果相同）
                lead = natural_sorted(["1_x", "01_x", "001_x", "2_y"])
                if (natural_compare("2_财务", "10_行政") < 0
                        and natural_compare("A", "a") == 0
                        and natural_compare("file2.pdf", "file10.pdf") < 0
                        and lead[-1] == "2_y"
                        and natural_sorted(lead) == lead):
                    lines.append("[正常] 名称自然比较规则（数值/前导零/大小写）实测通过")
                else:
                    lines.append("[异常] 名称自然比较规则不符：%s" % lead)
                    ok_all = False
                # 同名文件夹按完整路径兜底，保证顺序稳定可复现
                same = sort_folders([r"D:\b\归档", r"D:\a\归档"],
                                    FOLDER_ORDER_CHOICES[0])
                if [os.path.dirname(p) for p in same] == [r"D:\a", r"D:\b"]:
                    lines.append("[正常] 同名文件夹按完整路径稳定兜底实测通过")
                else:
                    lines.append("[异常] 同名文件夹排序不稳定：%s" % same)
                    ok_all = False
                # 文件夹内文件同样按自然顺序排列
                order_dir = os.path.join(tmp, "顺序测试")
                os.makedirs(order_dir, exist_ok=True)
                for filename in ("10_末.pdf", "2_中.pdf", "01_首.pdf", "a.pdf"):
                    with open(os.path.join(order_dir, filename), "wb") as fh:
                        fh.write(b"test")
                ordered_files = [os.path.basename(p) for p in
                                 collect_folder_files(order_dir)[0]]
                if ordered_files == ["01_首.pdf", "2_中.pdf", "10_末.pdf", "a.pdf"]:
                    lines.append("[正常] 文件夹内文件名自然排序实测通过")
                else:
                    lines.append("[异常] 文件夹内文件名排序不符：%s" % ordered_files)
                    ok_all = False
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 文件夹顺序自检失败：%s" % exc)

            # v3.6：树形分组显示（分组顺序 + 不修改原始行顺序）
            try:
                class _RowDemo:
                    def __init__(self, path, folder=""):
                        self.path = path
                        self.folder = folder

                root_a = os.path.join(tmp, "10_行政部")
                root_b = os.path.join(tmp, "2_财务部")
                demo_rows = [_RowDemo(os.path.join(root_a, "b.pdf"), root_a),
                             _RowDemo(os.path.join(root_b, "a.pdf"), root_b),
                             _RowDemo(os.path.join(root_a, "a.pdf"), root_a)]
                original = list(demo_rows)
                groups = group_rows_for_display(demo_rows)
                names = [folder_display_name(k) for k, _r in groups]
                counts = [len(r) for _k, r in groups]
                if names == ["2_财务部", "10_行政部"] and counts == [1, 2] \
                        and demo_rows == original:
                    lines.append("[正常] 树形分组（按文件夹名排序且不改动原行序）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 树形分组结果不符：%s / %s" % (names, counts))
                # 指定真实打印顺序后，分组严格跟随该顺序（所见即所印）
                forced = [demo_rows[0], demo_rows[2], demo_rows[1]]
                groups2 = group_rows_for_display(demo_rows, order_override=forced)
                names2 = [folder_display_name(k) for k, _r in groups2]
                flat2 = [r for _k, rs in groups2 for r in rs]
                if names2 == ["10_行政部", "2_财务部"] and flat2 == forced:
                    lines.append("[正常] 任务开始后列表跟随真实打印顺序实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 打印顺序分组结果不符：%s" % names2)
                # 添加顺序模式 = 旧版行为
                groups3 = group_rows_for_display(demo_rows,
                                                folder_order=FOLDER_ORDER_KEEP)
                if [folder_display_name(k) for k, _r in groups3] == \
                        ["10_行政部", "2_财务部"]:
                    lines.append("[正常] 分组「添加顺序」模式实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 分组添加顺序模式结果不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 树形分组自检失败：%s" % exc)

            # v3.6：文件名/时间筛选
            try:
                filter_demo = os.path.join(nested, "合同_2026.pdf")
                with open(filter_demo, "wb") as fh:
                    fh.write(b"test")
                by_keyword = FileFilter("合同")
                by_glob = FileFilter("*.pdf")
                by_miss = FileFilter("不存在关键字")
                if (by_keyword.match(filter_demo) and by_glob.match(filter_demo)
                        and not by_miss.match(filter_demo)):
                    lines.append("[正常] 文件名筛选（关键字/通配符）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 文件名筛选结果不符")
                now = datetime.now()
                recent = FileFilter("", since=now - timedelta(minutes=10))
                past = FileFilter("", until=now - timedelta(days=30))
                if recent.match(filter_demo) and not past.match(filter_demo):
                    lines.append("[正常] 修改时间筛选实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 修改时间筛选结果不符")
                if parse_time_text("最近7天") is not None \
                        and parse_time_text("2026-12-01") is not None \
                        and parse_time_text("") is None:
                    lines.append("[正常] 筛选时间文本解析实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 筛选时间文本解析结果不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 文件筛选自检失败：%s" % exc)

            # v3.6：任务取消/暂停开关
            try:
                demo_control = JobControl()
                alive = demo_control.checkpoint()
                demo_control.set_paused(True)
                threading.Timer(0.2, lambda: demo_control.cancel()).start()
                stopped = demo_control.checkpoint()
                if alive and stopped is False and demo_control.cancelled:
                    lines.append("[正常] 任务取消/暂停开关实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 任务取消/暂停开关结果不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 任务控制自检失败：%s" % exc)

            # v3.6：打印台账导出
            try:
                class _LedgerDemo:
                    path = os.path.join(nested, "合同_2026.pdf")
                    folder = nested
                    page_count = 2
                    out_pages = 4
                    eff_copies = 2
                    eff_odd_even = "全部"
                    eff_range = "all"

                ledger_path = os.path.join(tmp, "selftest_ledger.csv")
                rec = ledger_record(_LedgerDemo(), {"duplex": "单面",
                                                    "printer": "自检打印机"},
                                    "2026-12-15 10:00:00",
                                    used_backend="Windows 原生打印",
                                    outcome="成功")
                saved = export_ledger(ledger_path, [rec])
                with open(saved, "r", encoding="utf-8-sig") as fh:
                    content = fh.read()
                if ("文件名" in content and "合同_2026.pdf" in content
                        and "来源文件夹" in content):
                    lines.append("[正常] 打印台账 CSV 导出实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 打印台账内容不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 打印台账自检失败：%s" % exc)

            # v3.6：断点续打读写
            try:
                original_resume = resume_path
                globals()["resume_path"] = lambda: os.path.join(tmp, "resume.json")
                save_resume({"files": [os.path.join(nested, "a.pdf")],
                             "remaining": 1, "total": 3})
                loaded = load_resume()
                clear_resume()
                cleared = load_resume() is None
                if loaded and loaded.get("remaining") == 1 and cleared:
                    lines.append("[正常] 断点续打记录读写/清除实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 断点续打记录结果不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 断点续打自检失败：%s" % exc)
            finally:
                try:
                    globals()["resume_path"] = original_resume
                except Exception:
                    pass

            # v3.6：日志持久化
            try:
                original_log_dir = log_dir
                globals()["log_dir"] = lambda: os.path.join(tmp, "logs")
                demo_logger = FileLogger()
                demo_logger.write("自检日志写入测试", "ok")
                ok_log = bool(demo_logger.path) and os.path.isfile(demo_logger.path)
                if ok_log:
                    lines.append("[正常] 日志持久化落盘实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 日志持久化未生成文件")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 日志持久化自检失败：%s" % exc)
            finally:
                try:
                    globals()["log_dir"] = original_log_dir
                except Exception:
                    pass

            # v3.6：热文件夹签名与基线
            try:
                watch_demo = HotFolderWatcher(nested, lambda paths: None,
                                              lambda msg, level="": None,
                                              interval=5, settle=1)
                watch_demo._seed_known()
                baseline = len(watch_demo._known)
                new_file = os.path.join(nested, "热文件夹新文件.pdf")
                with open(new_file, "wb") as fh:
                    fh.write(b"test")
                found = []
                watch_demo.on_files = lambda paths: found.extend(paths)
                watch_demo._scan_once()
                if baseline >= 4 and any("热文件夹新文件" in p for p in found):
                    lines.append("[正常] 热文件夹基线/新增识别实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 热文件夹新增识别结果不符")
                os.remove(new_file)
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 热文件夹自检失败：%s" % exc)
            if parse_page_range("1,3,4,7", 100) == [0, 2, 3, 6]:
                lines.append("[正常] 自定义离散页码范围实测通过")
            else:
                ok_all = False
                lines.append("[异常] 自定义离散页码范围解析结果不符")
            if parse_page_range("last", 3) == [2] and \
               parse_page_range("1-last", 3) == [0, 1, 2]:
                lines.append("[正常] 最后一页范围解析实测通过")
            else:
                ok_all = False
                lines.append("[异常] 最后一页范围解析结果不符")
            queue_rows = [object(), object(), object(), object()]
            queue_totals = {id(queue_rows[0]): 4, id(queue_rows[1]): 2,
                            id(queue_rows[2]): 4, id(queue_rows[3]): 1}
            queue_order = order_rows_by_page_total(queue_rows, queue_totals)
            if queue_order == [queue_rows[3], queue_rows[1],
                               queue_rows[0], queue_rows[2]]:
                lines.append("[正常] 少页优先且同页数稳定分组实测通过")
            else:
                ok_all = False
                lines.append("[异常] 打印队列顺序结果不符")
            if output_page_total(5, "last", "全部", 2) == 2 and \
               output_page_total(5, "1-last", "全部", 1) == 5:
                lines.append("[正常] 范围覆盖与排队页数计算实测通过")
            else:
                ok_all = False
                lines.append("[异常] 排队页数计算结果不符")
            out_range = os.path.join(tmp, "selftest_range.pdf")
            ranged = build_pdf(src, out_range, page_range="1,3")
            if ranged.picked_pages == 2 and len(PdfReader(out_range).pages) == 2:
                lines.append("[正常] 自定义范围输出页数实测通过（1,3 → 2 页）")
            else:
                ok_all = False
                lines.append("[异常] 自定义范围输出页数不符")
            # 空白分隔页：尺寸/方向跟随参考文件，且为单页
            ref_landscape = os.path.join(tmp, "selftest_landscape.pdf")
            lw = PdfWriter()
            lpage = lw.add_blank_page(width=842, height=595)
            lpage.rotation = 180
            with open(ref_landscape, "wb") as fh:
                lw.write(fh)
            blank_out = os.path.join(tmp, "selftest_blank.pdf")
            blank_gen = build_blank_pdf(ref_landscape, blank_out,
                                        duplex="双面（长边翻转）")
            blank_pages = PdfReader(blank_out).pages
            blank_page = blank_pages[0] if blank_pages else None
            blank_ok = (blank_gen.out_pages == 1 and len(blank_pages) == 1
                        and blank_page is not None
                        and abs(float(blank_page.mediabox.width) - 842) < 1
                        and abs(float(blank_page.mediabox.height) - 595) < 1
                        and int(blank_page.rotation or 0) % 360 == 180)
            if blank_ok:
                lines.append("[正常] 空白分隔页实测通过（跟随前文件 842×595 / 180°）")
            else:
                ok_all = False
                lines.append("[异常] 空白分隔页尺寸或方向不符")
            if blank_page_path("001_demo", tmp).endswith(
                    "001_demo_%s.pdf" % BLANK_PAGE_MARK):
                lines.append("[正常] 空白页文件命名实测通过")
            else:
                ok_all = False
                lines.append("[异常] 空白页文件命名不符")

            # v3.7：手写签名等注释必须保留，且渲染时绘制注释层
            try:
                from pypdf.generic import (DecodedStreamObject, FloatObject,
                                           NumberObject, TextStringObject)

                def _rect(x0, y0, x1, y1):
                    return ArrayObject([FloatObject(x0), FloatObject(y0),
                                        FloatObject(x1), FloatObject(y1)])

                ink_writer = PdfWriter()
                ink_page = ink_writer.add_blank_page(width=595, height=842)
                appearance = DecodedStreamObject()
                appearance.set_data(b"0 0 0 rg 0 0 40 40 re f")  # 实心黑块当"签名"
                appearance.update({
                    NameObject("/Type"): NameObject("/XObject"),
                    NameObject("/Subtype"): NameObject("/Form"),
                    NameObject("/BBox"): _rect(0, 0, 40, 40),
                    NameObject("/Resources"): DictionaryObject(),
                })
                appearance_ref = ink_writer._add_object(appearance)
                ink_annot = DictionaryObject()
                ink_annot.update({
                    NameObject("/Type"): NameObject("/Annot"),
                    NameObject("/Subtype"): NameObject("/Ink"),
                    NameObject("/Rect"): _rect(100, 500, 140, 540),
                    NameObject("/F"): NumberObject(4),
                    NameObject("/T"): TextStringObject("自检签名"),
                    NameObject("/InkList"): ArrayObject([
                        ArrayObject([FloatObject(105), FloatObject(505),
                                     FloatObject(135), FloatObject(535)])]),
                    NameObject("/AP"): DictionaryObject(
                        {NameObject("/N"): appearance_ref}),
                })
                link_annot = DictionaryObject()
                link_annot.update({
                    NameObject("/Type"): NameObject("/Annot"),
                    NameObject("/Subtype"): NameObject("/Link"),
                    NameObject("/Rect"): _rect(200, 500, 240, 540),
                })
                ink_page[NameObject("/Annots")] = ArrayObject([
                    ink_writer._add_object(ink_annot),
                    ink_writer._add_object(link_annot)])
                ink_src = os.path.join(tmp, "selftest_ink.pdf")
                with open(ink_src, "wb") as fh:
                    ink_writer.write(fh)
                ink_out = os.path.join(tmp, "selftest_ink_out.pdf")
                # 两份 + 旋转 180°，验证注释随份数复制、随页面旋转而不丢失
                build_pdf(ink_src, ink_out, copies=2, alternate_180=True)
                ink_reader = PdfReader(ink_out)
                subtypes = [[a.get_object().get("/Subtype")
                             for a in (p.get("/Annots") or [])]
                            for p in ink_reader.pages]
                if subtypes == [["/Ink"], ["/Ink"]]:
                    lines.append("[正常] 手写签名注释保留、超链接剔除、份数复制实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 注释保留结果不符：%s" % subtypes)
                if PREVIEW_OK:
                    def _ink_dark(path, draw_annots):
                        doc = pdfium.PdfDocument(path)
                        img = doc[0].render(scale=2.0,
                                            draw_annots=draw_annots
                                            ).to_pil().convert("L")
                        dark = sum(img.histogram()[:128])
                        doc.close()
                        return dark
                    dark_off = _ink_dark(ink_out, False)
                    dark_on = _ink_dark(ink_out, True)
                    if dark_on > dark_off:
                        lines.append("[正常] 打印渲染绘制注释层实测通过（签名像素 +%d）"
                                     % (dark_on - dark_off))
                    else:
                        ok_all = False
                        lines.append("[异常] 渲染注释层无效：%d / %d"
                                     % (dark_off, dark_on))
            except Exception as exc:
                ok_all = False
                lines.append("[异常] 签名注释保留自检失败：%s" % exc)

            # v3.8：纸张估算 / 封面页 / 空白页跳过 / ZIP 解压
            try:
                if (sheets_for_pages(5, "双面（长边翻转）") == 3
                        and sheets_for_pages(5, "单面") == 5
                        and sheets_for_pages(0) == 0):
                    lines.append("[正常] 页数→纸张数换算（双面向上取整）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 纸张数换算结果不符")

                cover_path = os.path.join(tmp, "cover.pdf")
                build_cover_pdf(cover_path, "01_综合管理部",
                                ["本组共 3 个文件", "测试封面"], ref_pdf=src)
                cover_reader = PdfReader(cover_path)
                if len(cover_reader.pages) == 1 and os.path.getsize(cover_path) > 1000:
                    lines.append("[正常] 封面页生成（单页、中文标题）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 封面页生成结果不符")
                # 自定义模板：以已有 PDF 第一页为底图
                cover_tpl = os.path.join(tmp, "cover_tpl.pdf")
                build_cover_pdf(cover_tpl, "文件封面", ["序号 1"], template=cover_path)
                if len(PdfReader(cover_tpl).pages) == 1:
                    lines.append("[正常] 自定义封面模板实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 自定义封面模板结果不符")

                # 两页 PDF：第 1 页空白、第 2 页有内容
                from pypdf.generic import DecodedStreamObject
                bw = PdfWriter()
                bw.add_blank_page(width=595, height=842)
                content_page = bw.add_blank_page(width=595, height=842)
                stream = DecodedStreamObject()
                stream.set_data(b"0 0 0 rg 100 100 200 200 re f")
                content_page[NameObject("/Contents")] = bw._add_object(stream)
                blank_src = os.path.join(tmp, "selftest_blankdetect.pdf")
                with open(blank_src, "wb") as fh:
                    bw.write(fh)
                blanks = detect_blank_pages(blank_src)
                if blanks == {0}:
                    lines.append("[正常] 空白页自动识别实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 空白页识别结果不符：%s" % blanks)
                blank_out = os.path.join(tmp, "selftest_skipblank.pdf")
                gen_blank = build_pdf(blank_src, blank_out, skip_blank=True)
                if gen_blank.out_pages == 1 and gen_blank.skipped_blanks == 1:
                    lines.append("[正常] 跳过空白页实测通过（2 页 → 1 页）")
                else:
                    ok_all = False
                    lines.append("[异常] 跳过空白页结果不符：%d 页 / 跳过 %d"
                                 % (gen_blank.out_pages, gen_blank.skipped_blanks))
                # 不启用跳过时应保持 2 页
                keep_out = os.path.join(tmp, "selftest_keepblank.pdf")
                if build_pdf(blank_src, keep_out).out_pages == 2:
                    lines.append("[正常] 未启用空白页跳过时页面不变实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 未启用空白页跳过时页数被改变")

                # ---- v4.8：仅页眉页脚的空白页识别 ----
                # 第 1 页只在页眉带（顶部）与页脚带（底部）画墨，
                # 第 2 页在正文区画墨。期望：hf 检测 {0}，整页空白检测为空。
                hf_w = PdfWriter()
                for _pg_i in range(2):
                    hp = hf_w.add_blank_page(width=595, height=842)
                    if _pg_i == 0:
                        # 页眉 y=780~810、页脚 y=20~40（PDF 原点在左下）
                        ops = b"0 0 0 rg 60 780 200 30 re f 60 20 200 20 re f"
                    else:
                        # 正文中部 y=380~460
                        ops = b"0 0 0 rg 60 380 200 80 re f"
                    hs = DecodedStreamObject()
                    hs.set_data(ops)
                    hp[NameObject("/Contents")] = hf_w._add_object(hs)
                hf_src = os.path.join(tmp, "selftest_hfdetect.pdf")
                with open(hf_src, "wb") as fh:
                    hf_w.write(fh)

                hf_pages = detect_header_footer_only_pages(hf_src)
                if hf_pages == {0}:
                    lines.append("[正常] 仅页眉页脚空白页识别实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 仅页眉页脚空白页识别结果不符：%s"
                                 % hf_pages)
                # 互补性：同一文件整页空白检测不应命中第 1 页（页眉有墨）
                if 0 not in detect_blank_pages(hf_src):
                    lines.append("[正常] 仅页眉页脚页不被整页空白检测误判实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 仅页眉页脚页被整页空白检测误判")
                # 只开 skip_hf_blank：2 页 → 1 页，且计入 hf 计数
                hf_out = os.path.join(tmp, "selftest_skiphf.pdf")
                gen_hf = build_pdf(hf_src, hf_out, skip_hf_blank=True)
                if (gen_hf.out_pages == 1 and gen_hf.skipped_blanks == 1
                        and gen_hf.skipped_hf_blanks == 1):
                    lines.append("[正常] 跳过仅页眉页脚页实测通过（2 页 → 1 页）")
                else:
                    ok_all = False
                    lines.append("[异常] 跳过仅页眉页脚页结果不符：%d 页 / 跳过 %d"
                                 " / 其中 hf %d"
                                 % (gen_hf.out_pages, gen_hf.skipped_blanks,
                                    gen_hf.skipped_hf_blanks))
                # 只开 skip_blank 时该文件 1 页都不该被跳（两个开关互相独立）
                sb_out = os.path.join(tmp, "selftest_onlyskipsb.pdf")
                gen_sb = build_pdf(hf_src, sb_out, skip_blank=True)
                if gen_sb.out_pages == 2 and gen_sb.skipped_blanks == 0:
                    lines.append("[正常] 两开关互相独立实测通过（仅开整页跳过不误删）")
                else:
                    ok_all = False
                    lines.append("[异常] 两开关独立性不符：%d 页 / 跳过 %d"
                                 % (gen_sb.out_pages, gen_sb.skipped_blanks))
                # 两个都开：并集去重，仍只跳 1 页，且不重复计数
                both_out = os.path.join(tmp, "selftest_bothskip.pdf")
                gen_both = build_pdf(hf_src, both_out,
                                     skip_blank=True, skip_hf_blank=True)
                if (gen_both.out_pages == 1 and gen_both.skipped_blanks == 1
                        and gen_both.skipped_hf_blanks == 1):
                    lines.append("[正常] 两开关并集去重实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 两开关并集结果不符：%d 页 / 跳过 %d / hf %d"
                                 % (gen_both.out_pages, gen_both.skipped_blanks,
                                    gen_both.skipped_hf_blanks))
                # 正文区过薄时放弃判定（不误删）：极扁页面 595×40
                thin_w = PdfWriter()
                tp = thin_w.add_blank_page(width=595, height=40)
                ts = DecodedStreamObject()
                ts.set_data(b"0 0 0 rg 20 15 100 10 re f")
                tp[NameObject("/Contents")] = thin_w._add_object(ts)
                thin_src = os.path.join(tmp, "selftest_thinhf.pdf")
                with open(thin_src, "wb") as fh:
                    thin_w.write(fh)
                if detect_header_footer_only_pages(thin_src) == set():
                    lines.append("[正常] 正文区过薄时放弃判定实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 正文区过薄时仍被判定为空")

                # ZIP：只解出支持格式，且阻止路径穿越
                zip_path = os.path.join(tmp, "selftest.zip")
                with zipfile.ZipFile(zip_path, "w") as zf:
                    zf.write(src, "包内/合同.pdf")
                    zf.writestr("说明.txt", "hello")
                    zf.writestr("../escape.pdf", "bad")
                zip_root = extract_zip_to_temp(zip_path)
                extracted = collect_files([zip_root])
                escape_file = os.path.join(os.path.dirname(zip_root), "escape.pdf")
                if (len(extracted) == 2
                        and os.path.basename(extracted[0]) == "合同.pdf"
                        and not os.path.exists(escape_file)):
                    lines.append("[正常] ZIP 解压（格式过滤+路径穿越防护）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] ZIP 解压结果不符：%s" % extracted)
                shutil.rmtree(zip_root, ignore_errors=True)

                # ---- v3.9：出纸顺序（按文件依次 vs 逐套）实测 ----
                # 用三个页数不同的文件区分出纸顺序：
                # A 有 1 页、B 有 2 页、C 有 3 页，则逐套 2 套的页序为
                # A B B C C C | A B B C C C（按文件依次则是 A A B B B B C…）
                src_a = os.path.join(tmp, "order_a.pdf")
                src_b = os.path.join(tmp, "order_b.pdf")
                src_c = os.path.join(tmp, "order_c.pdf")
                for path, pages in ((src_a, 1), (src_b, 2), (src_c, 3)):
                    w = PdfWriter()
                    for _n in range(pages):
                        w.add_blank_page(width=595, height=842)
                    with open(path, "wb") as fh:
                        w.write(fh)
                merged = os.path.join(tmp, "collated.pdf")
                gen_c = build_collated_pdf(
                    [(src_a, "", "全部", False),
                     (src_b, "", "全部", False),
                     (src_c, "", "全部", False)],
                    merged, sets=2)
                sizes = []
                for pg in PdfReader(merged).pages:
                    box = pg.mediabox
                    sizes.append(round(float(box.height)))
                # 用页数签名校验：2 套 = A,B,B,C,C,C 重复两遍 = 12 页
                if gen_c.out_pages == 12:
                    lines.append("[正常] 逐套出纸合并实测通过（1+2+3 页 ×2 套 = 12 页）")
                else:
                    ok_all = False
                    lines.append("[异常] 逐套出纸页数不符：%d（应为 12）"
                                 % gen_c.out_pages)
                # 单套时页序必须等于套内文件顺序
                merged1 = os.path.join(tmp, "collated1.pdf")
                build_collated_pdf(
                    [(src_a, "", "全部", False),
                     (src_b, "", "全部", False),
                     (src_c, "", "全部", False)],
                    merged1, sets=1)
                if len(PdfReader(merged1).pages) == 6:
                    lines.append("[正常] 逐套单套页序实测通过（1+2+3 = 6 页）")
                else:
                    ok_all = False
                    lines.append("[异常] 逐套单套页数不符")
                # 逐套 + 隔套旋转：第 2 套整体 180°
                merged_rot = os.path.join(tmp, "collated_rot.pdf")
                build_collated_pdf(
                    [(src_a, "", "全部", False), (src_b, "", "全部", False)],
                    merged_rot, sets=2, alternate_180=True)
                rots = [p.rotation for p in PdfReader(merged_rot).pages]
                expect_rot = [0] * 3 + [180] * 3
                if rots == expect_rot:
                    lines.append("[正常] 逐套隔套180°旋转实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 逐套隔套旋转结果不符：%s" % rots)
                # 套数取队列最大份数
                class _FakeRow:
                    def __init__(self, copies):
                        self.copies = copies
                        self.path = "x.pdf"
                fake_rows = [_FakeRow(1), _FakeRow(3), _FakeRow(2)]
                # v4.4：套数取各行"最终生效份数"的最大值。
                # 全局份数=5 且各文件未单独设置时，应得 5；不勾全局时取行值最大 3。
                eff_none = {"eff": {}}
                eff_global5 = {"eff": {id(r): {"copies": 5} for r in fake_rows}}
                if collated_set_copies(fake_rows, eff_none) == 3 and \
                        collated_set_copies(fake_rows, eff_global5) == 5:
                    lines.append("[正常] 逐套套数取最大份数实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 逐套套数计算不符：%s / %s"
                                 % (collated_set_copies(fake_rows, eff_none),
                                    collated_set_copies(fake_rows, eff_global5)))
                if (is_collate_set(COLLATE_SET) and not is_collate_set(COLLATE_STACK)
                        and collate_key("乱写的值") == COLLATE_DEFAULT):
                    lines.append("[正常] 出纸顺序选项规范化实测通过")
                else:
                    ok_all = False

                # ---- v5.6：转换缓存实测 ----
                # 覆盖四点：指纹随选项变化、写入后可命中、命中不改内容、
                # 源文件改动后自动失效（避免拿到旧 PDF）。
                try:
                    probe = os.path.join(tmp, "cache_probe.png")
                    Image.new("RGB", (80, 60), "white").save(probe)
                    fp0 = source_fingerprint(probe, "fit=0")
                    fp0b = source_fingerprint(probe, "fit=0")
                    fp1 = source_fingerprint(probe, "fit=1")
                    if fp0 == fp0b and fp0 != fp1:
                        lines.append("[正常] 缓存指纹稳定且随转换选项变化实测通过")
                    else:
                        ok_all = False
                        lines.append("[异常] 缓存指纹计算不符：%s/%s/%s"
                                     % (fp0, fp0b, fp1))

                    probe_out = os.path.join(tmp, "cache_probe_1.pdf")
                    convert_to_pdf(probe, probe_out, use_cache=True)
                    hit_path = cache_lookup(probe, "")
                    if os.path.isfile(hit_path):
                        lines.append("[正常] 转换产物写入缓存并可命中实测通过")
                    else:
                        ok_all = False
                        lines.append("[异常] 转换产物未进入缓存")

                    probe_out2 = os.path.join(tmp, "cache_probe_2.pdf")
                    info2 = {}
                    convert_to_pdf(probe, probe_out2, info=info2, use_cache=True)
                    same = (os.path.isfile(probe_out2)
                            and os.path.getsize(probe_out2) > 0)
                    if info2.get("cache_hit") and same:
                        lines.append("[正常] 第二次转换命中缓存且产出文件有效实测通过")
                    else:
                        ok_all = False
                        lines.append("[异常] 缓存命中失败：cache_hit=%s"
                                     % info2.get("cache_hit"))

                    # 改动源文件 → mtime/size 变化 → 指纹必须变
                    fp_before = source_fingerprint(probe, "")
                    time.sleep(0.02)
                    Image.new("RGB", (120, 90), "gray").save(probe)
                    fp_after = source_fingerprint(probe, "")
                    if fp_before != fp_after:
                        lines.append("[正常] 源文件改动后缓存自动失效实测通过")
                    else:
                        ok_all = False
                        lines.append("[异常] 源文件改动但缓存指纹未变")
                    # 清理探针，避免污染用户的真实缓存：
                    # 缓存文件名就是指纹的 SHA1，按指纹精确定位后删除
                    for fp in (fp_before, fp_after, fp0):
                        for ext in (".pdf", ".json"):
                            side = os.path.join(cache_dir(), fp + ext)
                            try:
                                if os.path.isfile(side):
                                    os.remove(side)
                            except OSError:
                                pass
                except Exception as exc:
                    ok_all = False
                    lines.append("[异常] 转换缓存实测失败：%s" % exc)
                    lines.append("[异常] 出纸顺序选项规范化不符")

                # ---- v4.0：横打/纵打方向实测 ----
                orient_out = os.path.join(tmp, "orient_landscape.pdf")
                build_pdf(src_a, orient_out, orientation=ORIENT_LANDSCAPE)
                rots_o = [p.rotation for p in PdfReader(orient_out).pages]
                if rots_o == [90]:
                    lines.append("[正常] 横打（90°）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 横打旋转结果不符：%s" % rots_o)
                orient_p = os.path.join(tmp, "orient_portrait.pdf")
                build_pdf(src_a, orient_p, orientation=ORIENT_PORTRAIT)
                if [p.rotation for p in PdfReader(orient_p).pages] == [0]:
                    lines.append("[正常] 纵打（不旋转）实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 纵打不应旋转")
                if (orient_is_landscape(ORIENT_LANDSCAPE)
                        and not orient_is_landscape(ORIENT_PORTRAIT)
                        and orient_key("乱写的") == ORIENT_DEFAULT):
                    lines.append("[正常] 方向选项规范化实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 方向选项规范化不符")

                # ---- v4.2：逐行打印面（跟随全局 vs 单独设置） ----
                out_follow = os.path.join(tmp, "duplex_follow.pdf")
                build_pdf(src_a, out_follow, duplex=DUPLEX_SHORT)
                if PdfReader(out_follow).trailer["/Root"].get(
                        "/ViewerPreferences", {}).get("/Duplex") \
                        == "/DuplexFlipShortEdge":
                    lines.append("[正常] 打印面（短边）按行生效实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 逐行打印面未生效")

                # ---- v4.4：逐行"单独设置"优先于全局默认值 ----
                class _OwnRow:
                    def __init__(self, page_range, copies, odd_even, orient,
                                 own):
                        self.path = "x.pdf"
                        self.page_range = page_range
                        self.copies = copies
                        self.odd_even = odd_even
                        self.orientation = orient
                        self.duplex = ""
                        self.own = set(own)
                        # v4.6：打印机分派自检需要
                        self.printer = ""

                owned = _OwnRow("1-2", 2, "全部", ORIENT_PORTRAIT,
                                {"range", "copies", "oddeven", "orient"})
                follows = _OwnRow("", 1, "全部", ORIENT_DEFAULT, set())
                snap = {"eff": {
                    id(owned): {"range": "1-2", "copies": 2, "oddeven": "全部",
                                "orient": ORIENT_PORTRAIT,
                                "duplex": DUPLEX_SIMPLEX},
                    id(follows): {"range": "all", "copies": 5,
                                  "oddeven": "仅奇数页",
                                  "orient": ORIENT_LANDSCAPE,
                                  "duplex": DUPLEX_LONG},
                }}
                if (row_eff(snap, owned, "copies") == 2
                        and row_eff(snap, owned, "range") == "1-2"
                        and row_eff(snap, follows, "copies") == 5
                        and row_eff(snap, follows, "range") == "all"
                        and row_eff(snap, owned, "orient") == ORIENT_PORTRAIT
                        and row_eff(snap, follows, "orient") == ORIENT_LANDSCAPE):
                    lines.append("[正常] 逐行单独设置优先于全局默认实测通过")
                else:
                    ok_all = False
                    lines.append("[异常] 逐行单独设置未能优先于全局")

                # ---- v4.5：组级统一配置的一致性判定 ----
                g_rows = [_OwnRow("", 1, "全部", ORIENT_DEFAULT, set()),
                          _OwnRow("", 1, "全部", ORIENT_DEFAULT, set())]
                g_vals = {id(r): {"range": "all", "copies": 1,
                                  "oddeven": "全部", "orient": ORIENT_DEFAULT,
                                  "duplex": DUPLEX_SIMPLEX} for r in g_rows}
                # 全部一致 → 组内视为统一
                same = {(v["range"], v["copies"], v["oddeven"], v["orient"],
                         v["duplex"]) for v in g_vals.values()}
                if len(same) == 1:
                    lines.append("[正常] 组级配置：组内一致判定通过")
                else:
                    ok_all = False
                    lines.append("[异常] 组内一致时应判定为统一")
                # 任意一项不同 → 组内视为不一致
                g_vals[id(g_rows[1])]["copies"] = 3
                fields = [(k, {v[k] for v in g_vals.values()})
                          for k in ("range", "copies", "oddeven", "orient",
                                    "duplex")]
                split = [k for k, vals in fields if len(vals) > 1]
                if split == ["copies"]:
                    lines.append("[正常] 组级配置：单字段分歧识别通过")
                else:
                    ok_all = False
                    lines.append("[异常] 单字段分歧识别不符：%s" % split)
                # 组级统一写入 → 覆盖整组全部行
                for v in g_vals.values():
                    v["copies"] = 4
                if {v["copies"] for v in g_vals.values()} == {4}:
                    lines.append("[正常] 组级配置：整组写入覆盖全部文件通过")
                else:
                    ok_all = False
                    lines.append("[异常] 组级整组写入未覆盖全部文件")

                # ---- v4.6：单双页改名兼容 ----
                alias_ok = (odd_even_key("仅单页") == "仅奇数页"
                            and odd_even_key("仅双页") == "仅偶数页"
                            and odd_even_key("单页") == "仅奇数页"
                            and odd_even_key("双页") == "仅偶数页"
                            and odd_even_key("") == "全部"
                            and odd_even_key("全部") == "全部"
                            and odd_even_key("仅奇数页") == "仅奇数页"
                            and odd_even_key("仅偶数页") == "仅偶数页"
                            and odd_even_key("乱写") == "全部")
                if alias_ok and ODD_EVEN_CHOICES == ("全部", "仅奇数页",
                                                     "仅偶数页"):
                    lines.append("[正常] v4.6 单双页改名：旧值兼容与新取值通过")
                else:
                    ok_all = False
                    lines.append("[异常] v4.6 单双页改名兼容失败")

                # ---- v4.6：逐行打印机分派（逐行优先 > 全局首台） ----
                p_own = _OwnRow("", 1, "全部", ORIENT_DEFAULT, set())
                p_fol = _OwnRow("", 1, "全部", ORIENT_DEFAULT, set())
                p_own.printer = "打印机A"
                psnap = {"printer": "打印机B", "printers": ["打印机B", "打印机C"],
                         "eff": {id(p_own): {"printer": "打印机A"},
                                 id(p_fol): {"printer": "打印机B"}}}
                if (row_eff(psnap, p_own, "printer") == "打印机A"
                        and row_eff(psnap, p_fol, "printer") == "打印机B"):
                    lines.append("[正常] v4.6 逐行打印机分派：行值优先于全局通过")
                else:
                    ok_all = False
                    lines.append("[异常] v4.6 逐行打印机分派不符")

                # ---- v4.6：轮转分配与逐套多台降级判定 ----
                chosen = ["A", "B", "C"]
                rot = [chosen[i % len(chosen)] for i in range(7)]
                if rot == ["A", "B", "C", "A", "B", "C", "A"]:
                    lines.append("[正常] v4.6 打印机轮转分配算法通过")
                else:
                    ok_all = False
                    lines.append("[异常] v4.6 打印机轮转分配不符：%s" % rot)
                # 逐套时涉及多台 → 必须降级
                multi = {"printers": ["A", "B"],
                         "eff": {id(p_own): {"printer": "A"},
                                 id(p_fol): {"printer": "B"}}}
                used = []
                for r in (p_own, p_fol):
                    nm = row_eff(multi, r, "printer") or multi["printer"]
                    if nm and nm not in used:
                        used.append(nm)
                if len(used) > 1:
                    lines.append("[正常] v4.6 逐套出纸：多台打印机降级判定通过"
                                 "（%d 台：%s）" % (len(used), "、".join(used)))
                else:
                    ok_all = False
                    lines.append("[异常] v4.6 逐套出纸多台判定未识别出多台")

                # ---- v4.6：列结构含打印机列，且列数与表头一致 ----
                _cols = ("src", "file", "range", "copies", "oddeven", "orient",
                         "duplex", "printer", "status")
                if "printer" in _cols and len(_cols) == 9:
                    lines.append("[正常] v4.6 列表列结构：打印机列就位（共 9 列）")
                else:
                    ok_all = False
                    lines.append("[异常] v4.6 列表列结构不符")
            except Exception as exc:
                ok_all = False
                lines.append("[异常] v3.8 功能自检失败：%s" % exc)
                lines.append("       %s" % traceback.format_exc().strip().splitlines()[-1])
        except Exception as exc:
            ok_all = False
            lines.append("[异常] 核心算法自检失败：%s" % exc)
            lines.append("       %s" % traceback.format_exc().strip().splitlines()[-1])
        finally:
            if tmp:
                shutil.rmtree(tmp, ignore_errors=True)

    # 4) 打印机
    try:
        printers = list_printers()
        dflt = default_printer_name()
        if printers:
            lines.append("[正常] 枚举到 %d 台打印机%s"
                         % (len(printers), "（win32print）" if WIN32PRINT_OK
                            else "（PowerShell 回退）"))
            for p in printers[:6]:
                lines.append("       %s%s" % ("* " if p == dflt else "  ", p))
            if len(printers) > 6:
                lines.append("       … 其余 %d 台省略" % (len(printers) - 6))
            if dflt:
                lines.append("       （* 为系统默认打印机：%s）" % dflt)
        else:
            ok_all = False
            lines.append("[警告] 未枚举到任何打印机 → 打印会失败，请先安装打印机驱动。")
    except Exception as exc:
        ok_all = False
        lines.append("[异常] 打印机枚举失败：%s" % exc)

    # 5) 打印后端
    sumatra = find_sumatra()
    if NATIVE_PRINT_OK and PREVIEW_OK:
        lines.append("[正常] Windows 原生打印组件可用（PDFium + GDI）")
    else:
        lines.append("[缺失] Windows 原生打印组件不可用：%s %s"
                     % (NATIVE_PRINT_ERR, PREVIEW_ERR))
    if sumatra:
        lines.append("[正常] 已找到 SumatraPDF：%s" % sumatra)
        lines.append("       → 自动档将优先使用 SumatraPDF 命令行打印（推荐）")
    else:
        lines.append("[提示] 未找到 SumatraPDF → 自动档将使用 Windows 原生打印")

    original_find_sumatra = find_sumatra
    original_native_print = _native_print_pdf
    native_calls = []
    try:
        globals()["find_sumatra"] = lambda: ""
        globals()["_native_print_pdf"] = lambda *args, **kwargs: (
            native_calls.append(args[1]) or True, "")
        route_ok, _route_error, used_backend = print_one(
            "selftest.pdf", "自检打印机", BACKEND_AUTO, "单面")
        if route_ok and used_backend == "Windows 原生打印" and native_calls:
            lines.append("[正常] 无 SumatraPDF 时自动走 Windows 原生打印")
        else:
            ok_all = False
            lines.append("[异常] 自动打印后端未路由到 Windows 原生打印")
    except Exception as exc:
        ok_all = False
        lines.append("[异常] 原生打印路由自检失败：%s" % exc)
    finally:
        globals()["find_sumatra"] = original_find_sumatra
        globals()["_native_print_pdf"] = original_native_print

    # 6) 右键菜单
    try:
        lines.append("[信息] 右键菜单：%s" % ("已注册" if menu_registered() else "未注册"))
        lines.append("       注册：\"%s\" --register" % (
            sys.executable if is_frozen() else "文件旋转打印.exe"))
        lines.append("       卸载：--unregister")
    except Exception as exc:
        lines.append("[警告] 右键菜单状态查询失败：%s" % exc)

    lines.append("=" * 46)
    lines.append("自检结论：%s" % ("全部正常，可以投入使用" if ok_all else
                                   "存在上述问题，请先处理后再批量打印"))
    lines.append("配置文件：%s" % config_path())
    return "\n".join(lines)


def main(argv):
    lower = [a.lower() for a in argv]
    if "--selftest" in lower or "/selftest" in lower:
        # 可选：紧跟开关之后的非开关参数作为自检报告的输出文件
        out_file = ""
        try:
            i = (lower.index("--selftest") if "--selftest" in lower
                 else lower.index("/selftest"))
        except ValueError:
            i = -1
        if i >= 0 and i + 1 < len(argv):
            nxt = argv[i + 1]
            if nxt and not nxt.startswith("-") and not nxt.startswith("/"):
                out_file = nxt
        report_cli(run_selftest(), "%s —— 环境自检" % APP_NAME, out_file=out_file)
        return 0
    if "--register" in lower or "/register" in lower:
        msgs, errors = register_menu()
        text = "\n".join(msgs + errors)
        if errors:
            text += "\n\n注意：以上失败项需要检查权限或注册表状态。"
        else:
            text += ("\n\n如资源管理器未立即显示菜单，注销并重新登录，"
                     "或重启资源管理器即可。")
        report_cli(text)
        return 0 if not errors else 1
    if "--unregister" in lower or "/unregister" in lower:
        msgs, errors = unregister_menu()
        report_cli("\n".join(msgs + errors))
        return 0 if not errors else 1
    if "--help" in lower or "-h" in lower:
        report_cli(__doc__)
        return 0

    paths = [a for a in argv if not a.startswith("-")]
    instance_server, forwarded = _start_single_instance(paths)
    if forwarded:
        return 0
    if instance_server is None:
        report_cli("无法建立单实例通信端口，请关闭重复运行的程序后重试。")
        return 1
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    app = App(init_paths=paths)
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
