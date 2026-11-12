# -*- coding: utf-8 -*-
"""
PDF/PPT 批量打印助手（多模式，Windows）  —— APP_NAME / APP_VERSION 见文件头部常量

功能：
  1. 六种模式自由切换（顶部页签）：
       - 「PDF 批量打印」：识别并批量打印 .pdf；
       - 「PPT 批量打印」：识别并批量打印 .ppt / .pptx（含子文件夹递归）；
       - 「Excel 批量打印」：识别并批量打印 .xlsx / .xls（逐工作表打印）；
       - 「其他格式」：识别 Word（.doc/.docx）与图片（.png/.jpg/.jpeg/.bmp）；
       - 「PDF+PPT 混合」：同一打印库同时识别 PDF 与 PPT，表格增加"类型"列；
       - 「所有格式混合」：PDF/PPT/Excel/Word/图片 全部支持，混合打印。
  2. 支持将文件或文件夹拖拽进对应"打印库"表格（也可用"添加文件"按钮选择）；
     还支持直接把资源管理器里复制的文件/文件夹用 Ctrl+V 粘贴进当前打印库；
     拖入文件夹会自动递归扫描（含子文件夹）其中所有匹配类型并合并加入，多个
     文件夹与单个文件可混合同时拖入；表格列：序号 / 文件名 /（类型）/ 份数，
     按加入顺序显示，可移除条目，重复路径自动去重；非当前模式支持的类型自动忽略。
  3. 每个文件可单独设置份数：选中行点击「−」「＋」按钮快速增减，或双击"份数"
     单元格直接输入；另提供「全部 −1」「全部 ＋1」按钮，一键加减本批次（当前
     页签打印库）内所有文件的份数。默认 1 份，范围 1~99 校验。
     份数始终写回"份数"列：列号按当前表格动态定位（混合模式含"类型"列时
     份数是第 6 列），不会再把份数写到"类型"/"大小"列。
  4. 点击"开始打印"时弹出共享打印对话框（自绘 Tk 模态：打印机下拉 + 空白页
     测试 + 打印/取消；异常时回退系统 PrintDlgW / win32ui）；确认后按列表顺序
     逐个打印（每个文件按其行内份数提交），文件内部页面顺序保持原样
     （按文档原始页序提交，不合并、不打乱）；点"取消"则不打印。
  5. 打印过程中实时显示传输进度：当前文件类型/总页数/已提交份数/整体完成百分比，
     进度条按份数比例推进；支持暂停 / 继续，也可取消。
  6. 提供双面打印设置（打印机 / 对应程序不支持时自动忽略并提示）。
  7. 顶部「使用说明」按钮（或按 F1）打开内置说明窗口，按页签介绍软件功能、
     快速上手步骤、功能细节与常见问题；窗口与任务栏使用自带应用图标。
  8. 顶部显示本机蓝牙开关状态，并提供「接收手机蓝牙文件」开关：打开后启动 Windows
     蓝牙文件接收向导并自动监视接收目录，手机传来的受支持文件自动加入「所有格式
     混合」打印库；遇到不支持的格式会弹窗说明原因（不会静默丢弃）。
  9. 顶部「粘贴文件」按钮（或 Ctrl+V）：把资源管理器复制的文件/文件夹粘贴进
     打印库；若粘贴内容不属于当前页签，会询问是否自动加入对应页签。

打印引擎说明（按优先级自动选择）：
  PDF：
  - ① Adobe Acrobat（AcroExch COM）：可设置份数与双面，按文档页序打印；
  - ② pypdfium2 渲染 + GDI 直发打印机：不依赖系统 PDF 默认关联程序，
    将 PDF 每页渲染为位图后通过 StartDoc/StartPage/StretchDIBits/EndPage
    直接发送到所选打印机；份数按作业循环实现，双面通过 DEVMODE 设置；
  - ③ 系统默认 PDF 程序（os.startfile print 动词，仅当检测到系统已配置
    .pdf 默认打开程序时使用，避免 WinError 1155）。
  PPT：
  - ① PowerPoint COM（PowerPoint.Application）：打开演示文稿后 PrintOut
    按页序 1..N 提交，份数直接传 COM；双面由 PowerPoint/打印机驱动决定；
  - ② 系统关联程序（os.startfile print 动词）兜底；两者均不可用时返回
    明确原因与替代方案（安装 Office / 转 PDF 后用模式A打印 / LibreOffice）。
  Excel / Word：
  - ① Microsoft Excel / Word COM（子进程隔离）：打开文档后逐份 PrintOut，
    Excel 按可见工作表逐个打印，Word 整篇打印；
  - ② WPS 表格 / WPS 文字 COM（Ket.Application / KWps.Application）；
  - ③ 系统关联打印命令兜底。
  图片：
  - Pillow 解码 + GDI 直发打印机：等比缩放居中、逐份提交，可设双面；
  - Pillow 不可用时退回系统关联打印。

编码说明：
  - 弹打印对话框改用 comdlg32 PrintDlgW（Unicode 版）直接调用，避免 pywin32
    内部将 DEVMODE/DEVNAMES 的 ANSI 字段按 utf-8 解码，从而根治中文打印机名
    报 "utf-8 codec can't decode byte 0xb4" 的问题；win32ui 方式保留为兜底。
  - 所有从系统 API 取回的打印机名 / 注册表字符串统一经过 _safe_text() 做
    编码归一（bytes 按 GBK/cp936 优先解码，兜底 utf-8 + errors=replace）。

依赖：
  - Python 3.8+
  - tkinterdnd2 (pip install tkinterdnd2) —— 拖拽支持；缺失时自动降级为按钮选择
  - pywin32 (pip install pywin32) —— 读取默认打印机 / 系统打印对话框兜底 / PPT COM
  - pypdfium2 (pip install pypdfium2) —— 不依赖 PDF 关联的渲染打印引擎
"""

import os
import re
import sys
import ctypes
import functools
import queue
import shutil
import subprocess
import tempfile
import threading
import time
import traceback
import zipfile
import math
import json
from datetime import datetime, date, timedelta

from ctypes import wintypes

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    HAS_DND = False

try:
    import win32print
    HAS_WIN32PRINT = True
except Exception:
    HAS_WIN32PRINT = False

try:
    import win32ui
    import win32con
    HAS_WIN32UI = True
except Exception:
    HAS_WIN32UI = False

# 渲染打印引擎（不依赖系统 PDF 关联）
try:
    import pypdfium2 as pdfium
    HAS_PDFIUM = True
except Exception:
    HAS_PDFIUM = False

# PDF 页数解析（仅用于显示实时进度；不可用时页数显示为"未知"，不影响打印）
_PDFPAGES_READER = None
try:
    import fitz  # PyMuPDF
    _PDFPAGES_READER = "fitz"
except Exception:
    try:
        from pypdf import PdfReader
        _PDFPAGES_READER = "pypdf"
    except Exception:
        _PDFPAGES_READER = None

COPY_MIN = 1
COPY_MAX = 99

# ---------------------------------------------------------------------------
# 应用标识（名称 / 版本 / 图标）
# ---------------------------------------------------------------------------
APP_NAME = "PDF/PPT 批量打印助手"
APP_VERSION = "2.5.2"
APP_BUILD = "2026-11-12"
APP_TITLE = f"{APP_NAME}（多模式）"

# ---------------------------------------------------------------------------
# 支持的文件格式（扩展名 -> 内部类型；kind 决定用哪个打印引擎）
# ---------------------------------------------------------------------------
KIND_EXTS = {
    "pdf": (".pdf",),
    "ppt": (".ppt", ".pptx"),
    "excel": (".xlsx", ".xls"),
    "word": (".doc", ".docx"),
    "image": (".png", ".jpg", ".jpeg", ".bmp"),
}
EXT_KIND = {ext: kind for kind, exts in KIND_EXTS.items() for ext in exts}
KIND_LABELS = {
    "pdf": "PDF",
    "ppt": "PPT",
    "excel": "Excel",
    "word": "Word",
    "image": "图片",
}
SUPPORTED_EXTS = tuple(EXT_KIND.keys())
SUPPORTED_EXTS_TEXT = "PDF、PPT、Excel、Word、图片（.png/.jpg/.jpeg/.bmp）"

# 每个页签（模式）接收的扩展名
MODE_EXTS = {
    "pdf": (".pdf",),
    "ppt": (".ppt", ".pptx"),
    "excel": (".xlsx", ".xls"),
    "other": (".doc", ".docx", ".png", ".jpg", ".jpeg", ".bmp"),
    "mixed": (".pdf", ".ppt", ".pptx"),
    "all": SUPPORTED_EXTS,
}
# 表格里需要显示“类型”列的页签（含多种 kind）
KIND_COLUMN_MODES = ("mixed", "other", "all")
# 页签颜色标识（只用于页签前的彩色方块/选中文字颜色，不影响打印）
MODE_TAB_COLORS = {
    "pdf": "#d93025",      # 红
    "ppt": "#e37400",      # 橙
    "mixed": "#9334e6",    # 紫
    "excel": "#188038",    # 绿
    "other": "#00796b",    # 青
    "all": "#1a73e8",      # 蓝
}
HISTORY_TAB_COLOR = "#5f6368"
# 页签上显示的短名称（状态栏/说明里仍用完整名称）
MODE_TAB_TITLES = {
    "pdf": "PDF 打印",
    "ppt": "PPT 打印",
    "mixed": "PDF+PPT 混合",
    "excel": "Excel 打印",
    "other": "其他格式",
    "all": "所有格式混合",
}


def _resource_base_dir():
    """返回资源目录：PyInstaller 打包后为解包目录，源码运行为脚本目录。"""
    if getattr(sys, "frozen", False):
        return getattr(
            sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable))
        )
    return os.path.dirname(os.path.abspath(__file__))


def _resource_path(name):
    """定位随程序分发的资源文件（如 app_icon.ico），找不到返回空串。"""
    for base in (_resource_base_dir(), os.path.dirname(os.path.abspath(__file__))):
        try:
            path = os.path.join(base, name)
        except Exception:
            continue
        if os.path.exists(path):
            return path
    return ""


# ---------------------------------------------------------------------------
# 使用说明内容（顶部“使用说明”按钮 / F1 打开的窗口按页签展示）
# ---------------------------------------------------------------------------
AUTHOR_NAME = "故熙"
CONTACT_PHONE = "18898342660"
CONTACT_WECHAT = "故熙"

COPYRIGHT_TEXT = (
    "本软件《PDF/PPT 批量打印助手》由作者（故熙）独立开发，\n"
    "版权归作者所有，© 2026 保留所有权利。\n\n"
    "未经作者书面许可，任何单位或个人不得复制、修改、反编译、\n"
    "传播、出售、出租本软件，或将其用于商业用途；\n"
    "不得删除、遮盖本说明及软件中的版权信息。\n\n"
    "如需定制、二次开发、商业授权或批量部署，\n"
    "请通过微信或电话联系作者。"
)

_HELP_SECTIONS = (
    (
        "软件介绍",
        f"""《{APP_NAME}》v{APP_VERSION}
面向工程图纸、汇报材料、表格与图片等成批输出场景的 Windows 批量打印小工具。

把 PDF / PPT / Excel / Word / 图片（含子文件夹）拖进打印库，逐份设置份数后
一键按顺序打印，不用再一个一个打开文件、点打印、选份数。

主要特点
● 六个页签：PDF / PPT / PDF+PPT 混合 / Excel / 其他格式（Word+图片）/
  所有格式混合，每个页签的打印库互不干扰
● 页签颜色：每个页签用对应颜色做底色（未选中浅色填充，选中页签完整颜色+白字），
  当前在哪个页签一眼就能看出来
● 多种收集方式：拖拽、添加文件、剪贴板粘贴（Ctrl+V）、蓝牙接收手机文件
● 蓝牙开关：顶部实时显示蓝牙开关状态和**当前连接的设备名称 + 设备类型**
  （名称太长会自动横向滚动）；旁边同一个按钮按状态切换「打开蓝牙 / 关闭蓝牙」，
  打开“接收手机蓝牙文件”开关后，手机发来的文件自动进入「所有格式混合」打印库，
  格式不支持会弹窗说明原因
● 份数可控：每个文件单独设份数（1~99），也可一键调整本批次全部文件
● 顺序稳定：按列表顺序逐个打印，文件内部页序保持原样，不合并、不打乱
● 进度可见：显示当前文件、页数、已提交份数和总进度，可暂停/继续/取消
● 记录可查：每次打印的文件、份数、页数、成功失败都能在“传输记录”里回看
● 快速定位：选中文件后点右侧「打开所在文件夹」（或表格右键同名菜单），
  直接在资源管理器中打开并选中该文件
● 压缩包导入：粘贴/拖入 ZIP（装了 7-Zip 时也支持 7z/RAR）会自动解压一层，
  把里面支持的格式加入「所有格式混合」；嵌套压缩包/解压异常会弹窗说明
● 双面打印：打印机/驱动程序支持时生效，不支持会自动忽略并提示
● 文件校验：加入列表后自动检查文件是否存在、0 字节、扩展名与内容是否相符

版本：v{APP_VERSION}（构建 {APP_BUILD}）
""",
    ),
    (
        "快速上手",
        """第 1 步  选择页签
顶部选择「PDF 批量打印」「PPT 批量打印」「PDF+PPT 混合」「Excel 批量打印」
「其他格式」或「所有格式混合」。每个页签各自维护独立的打印库、份数和顺序，
“开始打印”只打印当前页签里的文件。

第 2 步  加入文件（任选一种）
• 拖拽：把文件或整个文件夹拖到表格里（文件夹会连同子文件夹一起扫描）；
• 添加：点表格右侧「添加文件…」选择；右键菜单里还有「添加文件夹…」；
• 粘贴：在资源管理器里复制文件/文件夹，回到本工具按 Ctrl+V，
  或点顶部「粘贴文件（Ctrl+V）」、在表格上点右键选「粘贴文件 / 文件夹」；
  粘贴的格式会自动加入对应页签，并自动切换到该格式页签；
• 蓝牙：先确认顶部蓝牙状态显示“已开启”（显示“已关闭”时点旁边的「打开蓝牙」按钮，
  会自动打开本机蓝牙；按钮在开启后会变成「关闭蓝牙」，同一个按钮再点就关闭；
  如系统限制会自动打开 Windows 蓝牙设置页），状态上方会显示当前连接的蓝牙设备
  名称和设备类型（名称过长自动滚动）；
  然后勾选「接收手机蓝牙文件（自动入库）」，手机与电脑配对后选择
  “分享/发送文件 → 蓝牙 → 本电脑”；
  收到的文件会自动加入「所有格式混合」打印库；若格式不支持会弹窗说明原因。
• 压缩包：直接把 .zip 粘贴/拖进软件（装了 7-Zip 时也支持 .7z/.rar），
  会自动解压一层，把里面支持的格式加入「所有格式混合」页签；
  压缩包内还有压缩包、加密/损坏、路径异常时会弹窗说明原因。

第 3 步  设置份数
• 选中一行或多行，点「−」「＋」调整份数；
• 双击某行的「份数」格，直接输入 1~99 后按回车；
• 想让本批次所有文件统一加减，点「全部 −1」「全部 ＋1」。

第 4 步  开始打印
点「开始打印」，在弹窗中选择目标打印机。
可先点「空白页测试」确认出纸正常，再点打印；点取消则不会打印。

第 5 步  打印过程
进度条显示整体进度，“页面传输状态”可展开查看每一页/每一份的提交结果。
可以「暂停 / 继续」；「取消」只停止后续文件，已经进入系统打印队列的任务
需要到 Windows 打印队列中手动删除。

第 6 步  查看结果
打印结束会提示成功/失败数量；点右上角「传输记录」可按今天、昨天、全部查看
每一次打印的明细。
""",
    ),
    (
        "功能详解",
        """打印库与顺序
• 表格列：序号 / 文件名 /（混合页签多一列“类型”）/ 大小 / 修改日期 / 份数 / 状态。
• 按加入顺序打印；用「移除选中」「清空列表」调整；异常文件标红且不参与打印。
• 每个页签独立，切换页签不会丢文件，也不会把文件加到别的页签。
• 从文件夹导入时，同一文件夹内的文件和子文件夹按 Windows 资源管理器“名称”列
  同样的顺序排序（数字按数值大小、符号/大小写按 Windows 规则）；
  同时拖入多个文件夹时按拖入顺序依次加入，不会互相插队。
• 想一次清掉所有格式：点顶部「全部清空」（或表格右键菜单「全部清空（所有页签）」），
  确认后会清空 PDF / PPT / 混合 / Excel / 其他格式 / 所有格式混合 六个打印库；
  只清列表，不删磁盘文件。

粘贴（Ctrl+V）
• 在资源管理器复制文件或文件夹后，在本工具按 Ctrl+V（或点「粘贴文件」，
  或在表格上点右键选「粘贴文件 / 文件夹（Ctrl+V）」）；
• 粘贴的内容会按类型自动加入对应页签，并自动切换到该格式的页签：
  例如在 PDF 页签粘贴 xlsx，会自动加入 Excel 页签并跳过去；
• 在「所有格式混合」页签粘贴时全部留在本页签，方便混合打印；
• 一次粘贴多种格式时，文件分别进入各自页签，界面跳到第一个有内容的格式页签；
• 粘贴文件夹会递归扫描，同样按类型分配到各页签；重复文件自动跳过。

右键菜单
• 在打印库表格上点右键，可快速：粘贴文件/文件夹、添加文件…、添加文件夹…、
  打开文件所在文件夹、清空列表（当前页签）、全部清空（所有页签）。
• 选中某个文件后点「打开文件所在文件夹」，会在资源管理器中打开它所在的文件夹
  并自动选中该文件（右侧也有同名按钮）。

蓝牙文件接收（手机传文件）
• 顶部状态上方显示当前已连接的蓝牙设备名称和设备类型（如“Baseus Bowie MC1（耳机）”）；
  名称过长时会在固定宽度内横向循环滚动，完整名称都能看到；
• 顶部会实时显示本机蓝牙开关状态（已开启 / 已关闭 / 未检测到）；
• 状态旁边是同一个切换按钮：显示「打开蓝牙」时点它打开蓝牙；
  显示「关闭蓝牙」时点它关闭蓝牙（关闭前会自动停止蓝牙文件接收）；
  已开启且系统允许时也可以用它关闭，避免再去 Windows 设置里操作；
• 蓝牙开启且手机已配对后，勾选「接收手机蓝牙文件（自动入库）」；
  本工具会启动 Windows 自带的“蓝牙文件传输”接收向导，并自动监视接收目录；
• 手机选择“分享/发送文件 → 蓝牙 → 本电脑”发送，收到的受支持文件会自动加入
  「所有格式混合」打印库，并自动切换到该页签；
• 若收到的文件格式不支持（如 .zip/.rar 等），会弹窗列出文件名和不支持的原因，
  不会静默丢弃；
• 关闭开关即停止接收并关闭本软件打开的接收向导。

压缩包导入
• 支持直接粘贴/拖入 .zip；装了 7-Zip 的电脑还支持 .7z / .rar；
• 只解压一层：压缩包里的文件按名称自然排序后加入「所有格式混合」页签，
  并自动切换过去；打印中只入库不切页签；
• 压缩包内不支持的格式会忽略，并在状态栏/提示里给出数量；
• 压缩包内还有压缩包（多层）：只解一层，内层跳过并弹窗列出名称；
• 加密、损坏、路径越界、文件过大（单文件>1GB 或解压后>2GB）、未安装 7-Zip
  等情况会弹窗说明原因；
• 解压文件放在系统临时目录，关闭软件时自动清理；同名文件重复粘贴会自动去重。
• 底部右侧有「打开临时目录」（查看解压位置）和「清理临时文件」按钮：
  清理会删除临时文件，并把打印库中来自压缩包的条目一起移除；打印中不可清理。

份数
• 范围 1~99，默认 1 份。
• 选中行「− / ＋」增减；双击份数格直接输入；「全部 −1 / ＋1」整批调整。
• 打印时按每行份数逐份提交，文件内部页序保持原样。

文件校验
• 加入后后台检查：文件是否存在、是否 0 字节、扩展名与内容是否相符。
• 异常文件在“状态”列标红，打印时自动跳过，避免打印中途弹修复框。

打印引擎（自动选择）
• PDF：优先渲染直发打印机（不依赖系统默认 PDF 程序，可设份数/双面），
  其次 Adobe Acrobat，最后系统关联程序。
• PPT：优先 Microsoft PowerPoint COM，其次 WPS 演示 COM，最后系统关联程序。
• Excel：优先 Microsoft Excel COM，其次 WPS 表格 COM，最后系统关联程序；
  按工作簿中的可见工作表逐个打印。
• Word：优先 Microsoft Word COM，其次 WPS 文字 COM，最后系统关联程序。
• 图片：Pillow 解码后直接发送打印机（等比缩放居中、可设份数与双面）；
  没有 Pillow 时退回系统关联打印。
• 所有格式混合：按每个文件自己的类型自动选用上面对应的引擎，混合排队打印。
• 打印机不可用（端口异常/离线/虚拟打印机损坏）时会在开始前提示并中止。

进度与记录
• 进度条按份数比例推进；页面传输状态区可展开查看逐页/逐份状态。
• Office（PPT/Excel/Word）以整份作业提交，无法逐页确认；图片按 1 页/份显示。
• “传输记录”按日期筛选，明细包含文件、份数、页数、结果和失败原因；
  记录文件：程序目录下 pdf_batch_printer_history.jsonl。

打印设置
• “双面打印”为全局开关，打印机/驱动不支持时自动忽略；
• 打印对话框内可切换打印机、测试空白页；确认后按当前页签列表顺序打印。
""",
    ),
    (
        "常见问题",
        """Q：拖入/粘贴文件没有反应或被忽略？
A：请确认当前页签与文件类型匹配：PDF 页签只收 .pdf；PPT 页签只收 .ppt/.pptx；
   Excel 页签只收 .xlsx/.xls；其他格式页签收 .doc/.docx 和常见图片；
   混合页签收 PDF+PPT；「所有格式混合」页签全部支持。Office 临时文件
   （~$ 开头）会被自动排除。
   粘贴其他类型的文件会自动加入对应页签并跳转过去；文件夹会递归扫描后按类型分配。

Q：为什么文件夹导入后，软件里的顺序和资源管理器里看到的不一样？
A：本工具使用与 Windows 资源管理器“名称”列完全相同的排序规则（Windows 自然排序：
   数字按数值大小、符号/大小写按系统规则），同一文件夹按该顺序加入，多个文件夹按
   拖入顺序依次加入，不会互相插队。请确认资源管理器窗口是按“名称”排序；
   如果按“修改日期/类型/大小”排序，显示顺序会不同。

Q：提示“打印机不可用”怎么办？
A：检查打印机电源、连接、驱动和端口；虚拟打印机（如 pdfFactory）请确认端口正常。
   可先点「空白页测试」验证打印机是否能正常出纸。

Q：PPT 打印失败 / 提示找不到 PPT 引擎？
A：需要安装 Microsoft PowerPoint 或 WPS 演示（支持 COM 调用）。
   也可以把 PPT 另存为 PDF，切换到 PDF 页签打印，效果更稳定。

Q：Excel / Word 打印失败或提示找不到引擎？
A：需要安装 Microsoft Excel/Word 或 WPS 表格/文字（支持 COM 调用）。
   未安装时会退回系统关联程序打印（份数可能由关联程序决定）。
   也可以另存为 PDF 后到 PDF 页签打印。

Q：图片打印出来不清晰 / 提示图片直打不可用？
A：图片通过 Pillow 解码后按打印机分辨率等比缩放打印；打包版已内置 Pillow。
   源码运行请安装 Pillow（pip install Pillow），否则会退回系统关联打印。

Q：打印出来的份数不对？
A：请确认表格「份数」列的值——工具严格按该列逐份提交。
   某些系统关联程序可能不识别份数，建议安装 Office/WPS 或先转 PDF 再打印。

Q：蓝牙接收不到手机文件 / 顶部显示蓝牙已关闭？
A：先看顶部蓝牙状态标签：显示“已关闭”时，点旁边的「打开蓝牙」按钮自动打开本机蓝牙
   （若系统限制会自动打开 Windows 蓝牙设置页，请在设置里打开蓝牙开关）；
   打开后按钮会变成「关闭蓝牙」，同一个按钮再点就关闭蓝牙；
   状态上方会显示当前连接的蓝牙设备名称和类型，名称过长会自动横向滚动。
   状态变为“已开启”后，再勾选「接收手机蓝牙文件（自动入库）」。
   本工具会启动 Windows 自带的蓝牙文件接收向导，手机选择“分享/发送文件 → 蓝牙 →
   本电脑”即可。若系统提示无蓝牙硬件，可改用数据线/U盘拷贝后拖入本工具。

Q：蓝牙收到的文件格式不支持会怎样？
A：“接收手机蓝牙文件”打开期间，收到不支持的文件时，本工具会弹窗
   列出文件名和原因（例：不支持的格式：.apk），不会静默丢弃；
   如果收到的是 .zip/.7z/.rar 压缩包，会自动解压一层并导入里面支持的文件；
   受支持的 PDF/PPT/Excel/Word/图片会自动加入「所有格式混合」打印库。

Q：粘贴/拖入压缩包会怎样？
A：.zip 会直接自动解压一层，把里面支持的 PDF/PPT/Excel/Word/图片按名称排序后
   加入「所有格式混合」页签并自动切过去；.7z/.rar 需要电脑安装 7-Zip 才能解压。
   压缩包里还有压缩包时只解一层，内层会跳过并弹窗列出；加密、损坏、路径异常、
   文件过大等情况也会弹窗说明原因。

Q：混合页签里“类型”列显示 PDF/PPT 是什么意思？
A：表示该文件会走哪一种打印引擎，不是份数；“其他格式”页签也会显示 Excel 之外的
   Word / 图片类型。

Q：怎么一次性清空所有页签的文件？
A：点顶部「全部清空」按钮，或在表格上点右键选「全部清空（所有页签）」。
   确认后 PDF / PPT / 混合 / Excel / 其他格式 / 所有格式混合 六个打印库会一起清空；
   此操作只清列表，不会删除磁盘上的原文件。

Q：列宽乱了 / 想恢复默认？
A：列宽偏好保存在 %APPDATA%\\PDFBatchPrinter\\ui_prefs.json，删除该文件后重启即可重置。

Q：打印历史存在哪里？
A：程序目录下 pdf_batch_printer_history.jsonl；也可以用「传输记录」窗口查看。

Q：想查看打印任务在不在队列里？
A：点主界面右侧「打开打印队列」，会打开最近一次打印所用打印机（没有则默认打印机）
   的队列窗口，可以直接查看、暂停或删除该打印机的任务；若该打印机已被删除，
   会自动退回到“打印机文件夹 / 系统设置”入口。
""",
    ),
    (
        "关于本软件",
        f"""软件名称：{APP_NAME}
版本：v{APP_VERSION}
构建日期：{APP_BUILD}
运行平台：Windows（打包 exe 可直接运行；源码运行需 Python 3.8+）

主要依赖
• tkinterdnd2 —— 拖拽支持（缺失时自动降级为“添加文件”按钮）
• pywin32 —— 打印机信息、打印对话框兜底、Office COM 打印、剪贴板文件读取
• pypdfium2 —— PDF 渲染直发打印机
• Pillow —— 图片解码与直发打印（打包版已内置）

蓝牙说明
• 顶部实时显示蓝牙开关状态，以及当前已连接设备的名称和设备类型（过长自动滚动）；
• 状态旁的同一个按钮按状态显示「打开蓝牙」或「关闭蓝牙」，点一下即可切换；
• 「接收手机蓝牙文件（自动入库）」开关会启动 Windows 自带的“蓝牙文件传输”
  接收向导（fsquirt.exe），并自动监视接收目录；本工具不直接访问蓝牙硬件；
• 收到的受支持文件自动加入「所有格式混合」页签，不支持格式会弹窗说明原因。

使用须知
• 本工具只负责把文件提交给打印机或打印程序，不会修改原文件；
• 所有打印都在您本机完成，不联网、不上传文件；
• 打印前请确认份数与目标打印机，避免浪费纸张。

按 F1 可随时打开本说明。
""",
    ),
    (
        "联系作者",
        None,   # 特殊页签：显示微信二维码 / 电话 / 版权声明，见 _build_contact_help_tab
    ),
)

# ---------------------------------------------------------------------------
# ctypes 结构（64 位 / 32 位通用，字段偏移与 Windows SDK 一致）
# ---------------------------------------------------------------------------

class DEVMODEW(ctypes.Structure):
    """Windows DEVMODEW 固定部分（到 dmPanningHeight，标准 sizeof=220）。"""
    _fields_ = [
        ("dmDeviceName", ctypes.c_wchar * 32),
        ("dmSpecVersion", ctypes.c_uint16),
        ("dmDriverVersion", ctypes.c_uint16),
        ("dmSize", ctypes.c_uint16),
        ("dmDriverExtra", ctypes.c_uint16),
        ("dmFields", ctypes.c_uint32),
        ("dmOrientation", ctypes.c_int16),
        ("dmPaperSize", ctypes.c_int16),
        ("dmPaperLength", ctypes.c_int16),
        ("dmPaperWidth", ctypes.c_int16),
        ("dmScale", ctypes.c_int16),
        ("dmCopies", ctypes.c_int16),
        ("dmDefaultSource", ctypes.c_int16),
        ("dmPrintQuality", ctypes.c_int16),
        ("dmColor", ctypes.c_int16),
        ("dmDuplex", ctypes.c_int16),
        ("dmYResolution", ctypes.c_int16),
        ("dmTTOption", ctypes.c_int16),
        ("dmCollate", ctypes.c_int16),
        ("dmFormName", ctypes.c_wchar * 32),
        ("dmLogPixels", ctypes.c_uint16),
        ("dmBitsPerPel", ctypes.c_uint32),
        ("dmPelsWidth", ctypes.c_uint32),
        ("dmPelsHeight", ctypes.c_uint32),
        ("dmDisplayFlags", ctypes.c_uint32),
        ("dmDisplayFrequency", ctypes.c_uint32),
        ("dmICMMethod", ctypes.c_uint32),
        ("dmICMIntent", ctypes.c_uint32),
        ("dmMediaType", ctypes.c_uint32),
        ("dmDitherType", ctypes.c_uint32),
        ("dmReserved1", ctypes.c_uint32),
        ("dmReserved2", ctypes.c_uint32),
        ("dmPanningWidth", ctypes.c_uint32),
        ("dmPanningHeight", ctypes.c_uint32),
    ]


class DEVNAMES(ctypes.Structure):
    _fields_ = [
        ("wDriverOffset", wintypes.WORD),
        ("wDeviceOffset", wintypes.WORD),
        ("wOutputOffset", wintypes.WORD),
        ("wDefaultFlag", wintypes.WORD),
    ]


class PRINTDLGW(ctypes.Structure):
    """PRINTDLGW 完整布局（Windows SDK commdlg.h），字段顺序不可调换：
    hDC 在 Flags 之后；lpfnPrintHook / lpfnSetupHook 为回调指针；
    末尾补齐 lpSetupTemplateName / hPrintTemplate / hSetupTemplate。
    此前结构缺字段且顺序错误，导致 lStructSize 与实际不符、hook 赋值
    类型错配，PrintDlgW 在真正调用前即抛异常（弹窗从未弹出）。
    """
    _fields_ = [
        ("lStructSize", wintypes.DWORD),
        ("hwndOwner", wintypes.HWND),
        ("hDevMode", wintypes.HGLOBAL),
        ("hDevNames", wintypes.HGLOBAL),
        ("hDC", wintypes.HDC),
        ("Flags", wintypes.DWORD),
        ("nFromPage", wintypes.WORD),
        ("nToPage", wintypes.WORD),
        ("nMinPage", wintypes.WORD),
        ("nMaxPage", wintypes.WORD),
        ("nCopies", wintypes.WORD),
        ("hInstance", wintypes.HINSTANCE),
        ("lCustData", wintypes.LPARAM),
        ("lpfnPrintHook", ctypes.c_void_p),
        ("lpfnSetupHook", ctypes.c_void_p),
        ("lpPrintTemplateName", wintypes.LPCWSTR),
        ("lpSetupTemplateName", wintypes.LPCWSTR),
        ("hPrintTemplate", wintypes.HGLOBAL),
        ("hSetupTemplate", wintypes.HGLOBAL),
    ]


class DOCINFOW(ctypes.Structure):
    _fields_ = [
        ("cbSize", ctypes.c_int),
        ("lpszDocName", wintypes.LPCWSTR),
        ("lpszOutput", wintypes.LPCWSTR),
        ("lpszDatatype", wintypes.LPCWSTR),
        ("fwType", wintypes.DWORD),
    ]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", ctypes.c_uint32),
        ("biWidth", ctypes.c_int32),
        ("biHeight", ctypes.c_int32),
        ("biPlanes", ctypes.c_uint16),
        ("biBitCount", ctypes.c_uint16),
        ("biCompression", ctypes.c_uint32),
        ("biSizeImage", ctypes.c_uint32),
        ("biXPelsPerMeter", ctypes.c_int32),
        ("biYPelsPerMeter", ctypes.c_int32),
        ("biClrUsed", ctypes.c_uint32),
        ("biClrImportant", ctypes.c_uint32),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER)]


# ---------------------------------------------------------------------------
# 原生 Win32 API 惰性加载（每次调用动态获取，避免打包后 DLL 解析问题）
# ---------------------------------------------------------------------------

def _load_gdi():
    """加载 GDI 打印相关函数。不同 Windows 环境的 gdi32 导出名不完全一致
    （StartPageW/EndPageW/EndDocW 在部分精简系统不存在，只有无后缀版本），
    因此统一按候选名逐一探测，返回函数字典。"""
    gdi32 = ctypes.WinDLL("gdi32.dll", use_last_error=True)

    def _get(*names):
        for n in names:
            try:
                return getattr(gdi32, n)
            except AttributeError:
                continue
        raise AttributeError(" / ".join(names))

    f = {}
    f["CreateDCW"] = _get("CreateDCW")
    f["DeleteDC"] = _get("DeleteDC")
    f["GetDeviceCaps"] = _get("GetDeviceCaps")
    f["StartDocW"] = _get("StartDocW", "StartDoc")
    f["StartPage"] = _get("StartPageW", "StartPage")
    f["EndPage"] = _get("EndPageW", "EndPage")
    f["EndDoc"] = _get("EndDocW", "EndDoc")
    f["AbortDoc"] = _get("AbortDoc")
    f["StretchDIBits"] = _get("StretchDIBits")

    f["CreateDCW"].argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p]
    f["CreateDCW"].restype = wintypes.HDC
    f["DeleteDC"].argtypes = [wintypes.HDC]
    f["DeleteDC"].restype = wintypes.BOOL
    f["GetDeviceCaps"].argtypes = [wintypes.HDC, ctypes.c_int]
    f["GetDeviceCaps"].restype = ctypes.c_int
    f["StartDocW"].argtypes = [wintypes.HDC, ctypes.c_void_p]
    f["StartDocW"].restype = ctypes.c_int
    f["StartPage"].argtypes = [wintypes.HDC]
    f["StartPage"].restype = ctypes.c_int
    f["EndPage"].argtypes = [wintypes.HDC]
    f["EndPage"].restype = ctypes.c_int
    f["EndDoc"].argtypes = [wintypes.HDC]
    f["EndDoc"].restype = ctypes.c_int
    f["AbortDoc"].argtypes = [wintypes.HDC]
    f["AbortDoc"].restype = ctypes.c_int
    f["StretchDIBits"].argtypes = [
        wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint, ctypes.c_uint,
    ]
    f["StretchDIBits"].restype = ctypes.c_int
    return f


def _load_winspool():
    ws = ctypes.WinDLL("winspool.drv", use_last_error=True)
    ws.OpenPrinterW.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
    ws.OpenPrinterW.restype = wintypes.BOOL
    ws.ClosePrinter.argtypes = [wintypes.HANDLE]
    ws.ClosePrinter.restype = wintypes.BOOL
    ws.DocumentPropertiesW.argtypes = [
        wintypes.HWND, wintypes.HANDLE, wintypes.LPCWSTR,
        ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD,
    ]
    ws.DocumentPropertiesW.restype = ctypes.c_long
    return ws


def _load_comdlg32():
    cd = ctypes.WinDLL("comdlg32.dll", use_last_error=True)
    cd.PrintDlgW.argtypes = [ctypes.c_void_p]
    cd.PrintDlgW.restype = wintypes.BOOL
    try:
        cd.CommDlgExtendedError.restype = ctypes.c_uint
    except AttributeError:
        pass
    return cd


def _load_kernel32():
    k32 = ctypes.WinDLL("kernel32.dll", use_last_error=True)
    k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k32.GlobalAlloc.restype = wintypes.HGLOBAL
    k32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    k32.GlobalLock.restype = wintypes.LPVOID
    k32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    k32.GlobalUnlock.restype = wintypes.BOOL
    k32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    k32.GlobalFree.restype = wintypes.HGLOBAL
    return k32


# GDI / 打印对话框相关常量
DM_OUT_BUFFER = 0x00000002
DM_IN_BUFFER = 0x00000008
DM_ORIENTATION = 0x00000001
DM_DUPLEX = 0x00000100
DMORIENT_PORTRAIT = 1
DMORIENT_LANDSCAPE = 2
DMDUP_SIMPLEX = 1
DMDUP_VERTICAL = 2
DMDUP_HORIZONTAL = 3

LOGPIXELSX = 88
LOGPIXELSY = 90
HORZRES = 8
VERTRES = 10

PD_ALLPAGES = 0x00000000
PD_NOSELECTION = 0x00000004
PD_NOPAGENUMS = 0x00000008
PD_RETURNDC = 0x00000100
PD_USEDEVMODECOPIES = 0x00080000
PD_HIDEPRINTTOFILE = 0x00100000
PD_NOCURRENTPAGE = 0x00800000

GMEM_MOVEABLE = 0x0002
GMEM_ZEROINIT = 0x0040

DIB_RGB_COLORS = 0
SRCCOPY = 0x00CC0020

# 渲染分辨率上限（dpi）。绝大多数打印机 300dpi 已足够清晰，防止大页面内存爆炸。
RENDER_DPI_CAP = 300
RENDER_MAX_PIXELS = 24_000_000


def _orientation_for_page(width, height):
    """Return a printer orientation matching a PDF page's aspect ratio."""
    return "landscape" if float(width) > float(height) else "portrait"


def _render_page_dib(page, scale):
    """白底 BGRx / 32bpp，行宽按 DWORD 对齐，限制超大 CAD 页内存。"""
    width, height = page.get_size()
    if not all(math.isfinite(v) and v > 0 for v in (width, height, scale)):
        raise ValueError("PDF 页面尺寸或渲染比例无效")
    scale = min(scale, math.sqrt(RENDER_MAX_PIXELS / (width * height)))
    bmp = page.render(
        scale=scale, force_bitmap_format=pdfium.raw.FPDFBitmap_BGRx,
        fill_color=(255, 255, 255, 255), optimize_mode="print",
    )
    try:
        wpx, hpx = bmp.width, bmp.height
        stride = wpx * 4
        raw = bytes(bmp.buffer)
        if bmp.stride < stride or len(raw) < bmp.stride * hpx:
            raise ValueError("PDF 位图缓冲区长度异常")
        if bmp.stride == stride:
            data = raw
        else:
            data = b"".join(raw[y * bmp.stride:y * bmp.stride + stride] for y in range(hpx))
        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = wpx
        bmi.bmiHeader.biHeight = -hpx
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bmi.bmiHeader.biCompression = 0
        bmi.bmiHeader.biSizeImage = len(data)
        return wpx, hpx, data, bmi
    finally:
        bmp.close()


def _image_to_dib(path, max_width, max_height):
    """把图片解码并等比缩放为适合 StretchDIBits 的 32bpp BGRx 位图。

    返回 (w, h, data, bmi, 原图宽, 原图高)；Pillow 不可用时抛 RuntimeError。
    允许适度放大以铺满可打印区域，同时用 RENDER_MAX_PIXELS 限制内存。
    """
    try:
        from PIL import Image
    except Exception as exc:  # pragma: no cover - 依赖缺失时才触发
        raise RuntimeError("未安装 Pillow（pip install Pillow），无法直接打印图片") from exc

    max_width = int(max_width or 0)
    max_height = int(max_height or 0)
    if max_width <= 0 or max_height <= 0:
        raise ValueError("打印机可打印区域无效")
    with Image.open(path) as img:
        img.load()
        iw, ih = img.size
        if iw <= 0 or ih <= 0:
            raise ValueError("图片尺寸无效")
        fit = min(float(max_width) / iw, float(max_height) / ih, 8.0)
        wpx = max(1, int(round(iw * fit)))
        hpx = max(1, int(round(ih * fit)))
        if wpx * hpx > RENDER_MAX_PIXELS:
            shrink = math.sqrt(RENDER_MAX_PIXELS / float(wpx * hpx))
            wpx = max(1, int(wpx * shrink))
            hpx = max(1, int(hpx * shrink))
        resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS", 1)
        img = img.convert("RGB")
        if (wpx, hpx) != img.size:
            img = img.resize((wpx, hpx), resample)
        data = img.tobytes("raw", "BGRX")
    bmi = BITMAPINFO()
    bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bmi.bmiHeader.biWidth = wpx
    bmi.bmiHeader.biHeight = -hpx
    bmi.bmiHeader.biPlanes = 1
    bmi.bmiHeader.biBitCount = 32
    bmi.bmiHeader.biCompression = 0
    bmi.bmiHeader.biSizeImage = len(data)
    return wpx, hpx, data, bmi, iw, ih

# PDF 渲染打印子进程超时（秒）。超复杂/超大 PDF 渲染很慢，但必须兜底防止无限卡死。
PDF_SUBPROC_TIMEOUT = 900

# CommDlgExtendedError 常见错误码（打印对话框失败原因，便于给用户明确提示）
_COMMDLG_ERR_TEXT = {
    0xFFFF: "对话框创建失败（CDERR_DIALOGFAILURE）",
    0x0001: "结构大小错误（CDERR_STRUCTSIZE）",
    0x0004: "初始化失败（CDERR_INITIALIZATION）",
    0x0005: "加载字符串资源失败（CDERR_LOADSTRFAILURE）",
    0x0007: "加载模板资源失败（CDERR_LOADRESFAILURE）",
    0x0008: "锁定资源失败（CDERR_LOCKRESFAILURE）",
    0x0009: "内存分配失败（CDERR_MEMALLOCFAILURE）",
    0x000A: "内存锁定失败（CDERR_MEMLOCKFAILURE）",
    0x000B: "未提供模块实例句柄（CDERR_NOHINSTANCE）",
    0x000C: "未提供挂接函数（CDERR_NOHHOOK）",
    0x000D: "未指定对话框模板（CDERR_NOTEMPLATE）",
    0x000E: "注册窗口消息失败（CDERR_REGISTERMSGFAIL）",
    0x1001: "返回默认打印机 DEVMODE 失败（PDERR_RETDEFFAILURE）",
    0x1002: "系统中没有默认打印机（PDERR_NODEFAULTPRN）",
    0x1003: "加载打印机驱动失败（PDERR_LOADDRVFAILURE）",
    0x1004: "未找到任何打印机设备（PDERR_NODEVICES）",
    0x1005: "创建打印机 DC 失败（PDERR_CREATEFDC）",
    0x1006: "获取 DEVMODE 失败（PDERR_GETDEVMODEFAIL）",
    0x1007: "初始化失败（PDERR_INITFAILURE）",
    0x1008: "默认打印机与所选打印机不一致（PDERR_DEFAULTDIFFERENT）",
    0x1009: "DEVMODE 与 DEVMODEW 不匹配（PDERR_DNDMMISMATCH）",
    0x100A: "解析打印文件失败（PDERR_PARSEFAILURE）",
    0x100B: "未找到指定打印机（PDERR_PRINTERNOTFOUND）",
    0x100C: "设置对话框失败（PDERR_SETUPFAILURE）",
}


def _commdlg_error_text(err):
    """把 CommDlgExtendedError 错误码转成可读中文原因。"""
    return _COMMDLG_ERR_TEXT.get(err & 0xFFFF, f"未知错误码 0x{err & 0xFFFF:04X}")


def _main_window_handle(widget):
    """取主窗口原生句柄（供 PrintDlgW.hwndOwner 使用），失败返回 None。"""
    try:
        return int(widget.winfo_id())
    except Exception:
        return None


# ---------------------------------------------------------------------------
# 打印对话框内"空白页打印测试"按钮
# ---------------------------------------------------------------------------
# 说明：Win8+ 的 comdlg32 打印对话框为"新式"对话框，系统不回调
# lpfnPrintHook/lpfnSetupHook（实测 Hook 永远不会被调用），因此测试按钮
# 不再注入系统对话框，改由自绘打印对话框（_open_custom_print_dialog）提供。

def _open_printer_dc_impl(printer_name, duplex, orientation=None):
    """以指定打印机名创建打印机 HDC（模块级实现，供实例方法与 Hook 复用）。

    返回 HDC（int）；失败返回 0。打印机名中文也可正确处理（Unicode API）。
    """
    try:
        winspool = _load_winspool()
        gdi = _load_gdi()
        prn = _safe_text(printer_name)
        hpr = wintypes.HANDLE()
        if not winspool.OpenPrinterW(prn, ctypes.byref(hpr), None):
            return 0
        try:
            size = winspool.DocumentPropertiesW(
                None, hpr.value, prn, None, None, 0
            )
            if size <= 0:
                return 0
            buf = ctypes.create_string_buffer(size)
            winspool.DocumentPropertiesW(
                None, hpr.value, prn, buf, buf, DM_OUT_BUFFER
            )
            if orientation in ("portrait", "landscape"):
                dm = ctypes.cast(buf, ctypes.POINTER(DEVMODEW)).contents
                dm.dmFields |= DM_ORIENTATION
                dm.dmOrientation = (
                    DMORIENT_LANDSCAPE
                    if orientation == "landscape"
                    else DMORIENT_PORTRAIT
                )
                winspool.DocumentPropertiesW(
                    None, hpr.value, prn, buf, buf, DM_IN_BUFFER | DM_OUT_BUFFER
                )
            if duplex:
                dm = ctypes.cast(buf, ctypes.POINTER(DEVMODEW)).contents
                if dm.dmFields & DM_DUPLEX:
                    dm.dmFields |= DM_DUPLEX
                    dm.dmDuplex = DMDUP_VERTICAL
                    winspool.DocumentPropertiesW(
                        None, hpr.value, prn, buf, buf, DM_IN_BUFFER | DM_OUT_BUFFER
                    )
            hdc = gdi["CreateDCW"](None, prn, None, buf)
            return hdc if hdc else 0
        finally:
            winspool.ClosePrinter(hpr.value)
    except Exception:
        return 0


def _send_blank_page(printer_name):
    """向指定打印机发送一页空白页（GDI StartDoc/StartPage/EndPage/EndDoc）。

    返回 (成功, 说明)。供打印对话框内测试按钮与主界面测试按钮复用。
    """
    try:
        hdc = _open_printer_dc_impl(printer_name, False)
        if not hdc:
            return False, f"无法连接打印机 {printer_name}"
        gdi = _load_gdi()
        doc_name = "PDF Batch Printer - Blank Test Page"
        di = DOCINFOW()
        di.cbSize = ctypes.sizeof(DOCINFOW)
        di.lpszDocName = doc_name
        di.lpszOutput = None
        di.lpszDatatype = None
        di.fwType = 0
        try:
            if gdi["StartDocW"](hdc, ctypes.byref(di)) <= 0:
                return False, f"开始打印作业失败（StartDoc，错误码 {ctypes.get_last_error() or 0}）"
            if not gdi["StartPage"](hdc):
                return False, "开始页面失败（StartPage）"
            gdi["EndPage"](hdc)
            gdi["EndDoc"](hdc)
            return True, f"已向 {printer_name} 发送 1 页空白页"
        finally:
            try:
                gdi["DeleteDC"](hdc)
            except Exception:
                pass
    except Exception as e:
        return False, f"空白页测试异常：{e}"




def get_default_printer_name():
    """返回系统默认打印机名称（编码安全）；失败返回 None。"""
    if HAS_WIN32PRINT:
        try:
            return _safe_text(win32print.GetDefaultPrinter())
        except Exception:
            return None
    return None


def _has_powerpoint_com():
    """检测系统是否可创建 PowerPoint COM 对象（PrintOut 打印需要）。"""
    try:
        import win32com.client
        dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
        app = dispatch("PowerPoint.Application")
        try:
            app.Quit()
        except Exception:
            pass
        return True
    except Exception:
        return False


_OFFICE_COM_PROGIDS = {
    "excel": ("Excel.Application", "Ket.Application", "KET.Application"),
    "word": ("Word.Application", "KWps.Application", "KWPS.Application"),
}


def _has_office_com(kind):
    """检测 Excel/Word 打印引擎是否可用（Microsoft Office 或 WPS）。"""
    try:
        import win32com.client
    except Exception:
        return False
    dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
    for progid in _OFFICE_COM_PROGIDS.get(kind, ()):
        try:
            app = dispatch(progid)
        except Exception:
            continue
        try:
            app.Quit()
        except Exception:
            pass
        return True
    return False


_WPS_PRESENTATION_PROGIDS = (
    "KWPP.Application",  # WPS/Kingsoft Presentation (常见 ProgID)
    "WPP.Application",   # 老版本 WPS 演示
    "WPS.Application",   # 部分版本注册的兼容 ProgID
)


def _has_wps_com():
    """检测是否能创建 WPS 演示 COM 对象。"""
    try:
        import win32com.client
        dispatchers = []
        for name in ("DispatchEx", "Dispatch"):
            factory = getattr(win32com.client, name, None)
            if factory is not None and factory not in dispatchers:
                dispatchers.append(factory)
        for factory in dispatchers:
            for progid in _WPS_PRESENTATION_PROGIDS:
                try:
                    app = factory(progid)
                    try:
                        app.Visible = False
                    except Exception:
                        pass
                    try:
                        app.Quit()
                    except Exception:
                        pass
                    return True
                except Exception:
                    continue
    except Exception:
        pass
    return False


def _ppt_associated_print_command(path):
    """读取 .ppt/.pptx 的系统打印命令，优先使用 WPS 的 /p 关联命令。"""
    try:
        import winreg
        ext = os.path.splitext(str(path))[1].lower()
        if ext not in (".ppt", ".pptx"):
            return None
        progids = []
        for root, key_path in (
            (winreg.HKEY_CURRENT_USER,
             r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts" + ext + r"\UserChoice"),
            (winreg.HKEY_CURRENT_USER, "Software\\Classes\\" + ext),
            (winreg.HKEY_CLASSES_ROOT, ext),
        ):
            try:
                with winreg.OpenKey(root, key_path) as key:
                    value = winreg.QueryValueEx(key, "ProgId" if key_path.endswith("UserChoice") else "")[0]
                    if value and value not in progids:
                        progids.append(str(value))
            except OSError:
                pass
        # WPS commonly registers these ProgIds even when UserChoice is absent.
        if ext == ".pptx":
            progids.extend(x for x in ("WPP.PPTX.6", "WPP.PPTX.12") if x not in progids)
        else:
            progids.extend(x for x in ("WPP.PPT.6", "WPP.PPT.12") if x not in progids)
        for progid in progids:
            for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_CLASSES_ROOT):
                try:
                    with winreg.OpenKey(root, fr"Software\Classes\{progid}\shell\print\command" if root == winreg.HKEY_CURRENT_USER else fr"{progid}\shell\print\command") as key:
                        command = str(winreg.QueryValueEx(key, "")[0] or "").strip()
                    if command:
                        return command
                except OSError:
                    pass
    except Exception:
        pass
    return None


def _start_associated_ppt_print(path):
    """启动 PPT 文件关联打印；返回 (process, description)，失败抛出 OSError。"""
    import subprocess
    command = _ppt_associated_print_command(path)
    quoted = subprocess.list2cmdline([os.path.abspath(path)])
    if command:
        command_line = command.replace("%1", quoted).replace("%L", quoted).replace("%l", quoted)
        if "%" not in command_line:
            command_line += " " + quoted
        try:
            return subprocess.Popen(command_line, shell=False), command_line
        except FileNotFoundError:
            # 某些沙盒/映射盘环境中注册表路径暂时不可见，交给 Shell 重新解析。
            os.startfile(path, "print")
            return None, "Shell print（注册命令路径不可用）"
    # 关联命令未能从注册表读取时，保留系统 Shell 作为最后兜底。
    try:
        return os.startfile(path, "print"), "Shell print"
    except TypeError:
        os.startfile(path, "print")
        return None, "Shell print"


def _associated_print_command(path):
    """读取任意扩展名的系统“打印”关联命令（Shell\\print\\command）。"""
    try:
        import winreg
        ext = os.path.splitext(str(path))[1].lower()
        if not ext:
            return None
        progids = []
        for root, key_path, value_name in (
            (winreg.HKEY_CURRENT_USER,
             r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts"
             + ext + r"\UserChoice", "ProgId"),
            (winreg.HKEY_CURRENT_USER, "Software\\Classes\\" + ext, ""),
            (winreg.HKEY_CLASSES_ROOT, ext, ""),
        ):
            try:
                with winreg.OpenKey(root, key_path) as key:
                    value = winreg.QueryValueEx(key, value_name)[0]
                if value and str(value) not in progids:
                    progids.append(str(value))
            except OSError:
                pass
        for progid in progids:
            for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_CLASSES_ROOT):
                try:
                    key_path = (
                        fr"Software\Classes\{progid}\shell\print\command"
                        if root == winreg.HKEY_CURRENT_USER
                        else fr"{progid}\shell\print\command"
                    )
                    with winreg.OpenKey(root, key_path) as key:
                        command = str(winreg.QueryValueEx(key, "")[0] or "").strip()
                    if command:
                        return command
                except OSError:
                    pass
    except Exception:
        pass
    return None


def _start_associated_print(path):
    """启动任意文件的系统关联打印；返回 (process, description)，失败抛 OSError。"""
    import subprocess
    command = _associated_print_command(path)
    quoted = subprocess.list2cmdline([os.path.abspath(path)])
    if command:
        command_line = (
            command.replace("%1", quoted).replace("%L", quoted).replace("%l", quoted)
        )
        if "%" not in command_line:
            command_line += " " + quoted
        try:
            return subprocess.Popen(command_line, shell=False), command_line
        except FileNotFoundError:
            os.startfile(path, "print")
            return None, "Shell print（注册命令路径不可用）"
    try:
        return os.startfile(path, "print"), "Shell print"
    except TypeError:
        os.startfile(path, "print")
        return None, "Shell print"


def _find_wps_executable():
    """查找 WPS 安装目录中的演示程序，供 COM 不可用时命令行兜底。"""
    candidates = []
    try:
        import winreg
        for root, subkey in (
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Kingsoft\Office\6.0\Common"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\Common"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Kingsoft\Office\6.0\wpsoffice"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\wpsoffice"),
            (winreg.HKEY_CURRENT_USER, r"Software\Kingsoft\Office\6.0\wpsoffice"),
        ):
            try:
                with winreg.OpenKey(root, subkey) as key:
                    value, _ = winreg.QueryValueEx(key, "InstallRoot")
                    if value:
                        base = os.fspath(value)
                        candidates.extend(
                            os.path.join(base, rel)
                            for rel in (
                                r"office6\wpp.exe", r"office6\wps.exe",
                                r"wpp.exe", r"wps.exe",
                            )
                        )
            except OSError:
                continue
    except Exception:
        pass
    for path in candidates:
        if os.path.isfile(path):
            return path
    return None


def _count_pptx_slides_from_zip(path):
    """读取 PPTX 包中的幻灯片数量；COM 忙或不可用时用于队列页数校验。"""
    try:
        from zipfile import ZipFile
        import re as _re
        with ZipFile(path) as archive:
            names = archive.namelist()
        slides = [name for name in names if _re.match(r"^ppt/slides/slide\d+\.xml$", name, _re.I)]
        return len(slides) or None
    except Exception:
        return None


def _materialize_pptx_master_images(path):
    """将 PPTX 母版中的图片复制到每一页，修复 WPS PrintOut 漏掉母版图片。

    返回 ``(临时PPTX路径, 临时目录)``；调用方负责删除临时目录。原文件只读。
    仅复制包含图片 blip 的母版节点，保留母版原始坐标和图片关系，避免重新
    序列化 CAD/WPS 复杂对象造成格式损坏。
    """
    import posixpath
    import shutil
    import tempfile
    from copy import deepcopy
    from zipfile import ZIP_DEFLATED, ZipFile
    from lxml import etree

    if str(path).lower().split("?")[0].endswith(".ppt"):
        return path, None
    source = os.path.abspath(str(path))
    temp_dir = tempfile.mkdtemp(prefix="ppt_wps_master_")
    output = os.path.join(temp_dir, os.path.basename(source))
    try:
        ns = {
            "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
            "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
        }
        p_ns = ns["p"]
        r_ns = ns["r"]
        pr_ns = ns["pr"]
        with ZipFile(source, "r") as zin:
            files = {name: zin.read(name) for name in zin.namelist()}

        def rel_map(rel_name, base_dir):
            result = {}
            if rel_name not in files:
                return result
            root = etree.fromstring(files[rel_name])
            for rel in root:
                rid = rel.get("Id")
                target = rel.get("Target")
                if rid and target and not target.startswith("http"):
                    result[rid] = posixpath.normpath(posixpath.join(base_dir, target))
            return result

        # Map each slide to its master through slideLayout relationships.
        presentation_rels = rel_map("ppt/_rels/presentation.xml.rels", "ppt")
        slide_to_master = {}
        pres_root = etree.fromstring(files.get("ppt/presentation.xml", b""))
        for sid in pres_root.xpath(".//p:sldId", namespaces=ns):
            rid = sid.get("{%s}id" % r_ns)
            slide_target = presentation_rels.get(rid)
            if not slide_target or not slide_target.startswith("ppt/slides/"):
                continue
            slide_name = posixpath.basename(slide_target)
            slide_rel_name = "ppt/slides/_rels/%s.rels" % slide_name
            slide_rels = rel_map(slide_rel_name, "ppt/slides")
            slide_root = etree.fromstring(files.get(slide_target, b""))
            layout_target = next((v for v in slide_rels.values() if v.startswith("ppt/slideLayouts/")), None)
            master_target = None
            if layout_target:
                layout_rel_name = "ppt/slideLayouts/_rels/%s.rels" % posixpath.basename(layout_target)
                layout_rels = rel_map(layout_rel_name, "ppt/slideLayouts")
                master_target = next((v for v in layout_rels.values() if v.startswith("ppt/slideMasters/")), None)
            if master_target:
                slide_to_master[slide_target] = master_target

        changed = {}
        for slide_target, master_target in slide_to_master.items():
            master_xml = files.get(master_target)
            if not master_xml:
                continue
            slide_xml = files.get(slide_target)
            if not slide_xml:
                continue
            master_root = etree.fromstring(master_xml)
            slide_root = etree.fromstring(slide_xml)
            master_rel_name = posixpath.join(posixpath.dirname(master_target), "_rels", posixpath.basename(master_target) + ".rels")
            master_rels = rel_map(master_rel_name, posixpath.dirname(master_target))
            candidates = []
            sp_tree = master_root.find("{%s}cSld/{%s}spTree" % (p_ns, p_ns))
            if sp_tree is None:
                continue
            for child in sp_tree:
                if child.xpath(".//a:blip", namespaces=ns):
                    candidates.append(child)
            if not candidates:
                continue
            slide_rel_name = posixpath.join(posixpath.dirname(slide_target), "_rels", posixpath.basename(slide_target) + ".rels")
            slide_rel_root = etree.fromstring(files.get(slide_rel_name, b"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>"))
            # ``x`` is an XML relationship element; read its Id attribute
            # before extracting the numeric suffix.  The previous code sliced
            # the element itself, raised TypeError, and silently disabled the
            # whole master materialization fallback.
            existing_ids = [
                int((x.get("Id") or "")[3:])
                for x in slide_rel_root
                if (x.get("Id") or "").startswith("rId")
                and ((x.get("Id") or "")[3:]).isdigit()
            ]
            next_rid = max(existing_ids or [0]) + 1
            existing_cnv = [int(x) for x in slide_root.xpath(".//p:cNvPr/@id", namespaces=ns) if str(x).isdigit()]
            next_cnv = max(existing_cnv or [0]) + 1
            target_to_rid = {}
            for original in candidates:
                copied = deepcopy(original)
                for cnv in copied.xpath(".//p:cNvPr", namespaces=ns):
                    cnv.set("id", str(next_cnv))
                    next_cnv += 1
                for blip in copied.xpath(".//a:blip", namespaces=ns):
                    old_rid = blip.get("{%s}embed" % r_ns)
                    target = master_rels.get(old_rid)
                    if not target:
                        continue
                    target_rel = posixpath.relpath(target, posixpath.dirname(slide_target))
                    if target_rel not in target_to_rid:
                        new_rid = "rId%d" % next_rid
                        next_rid += 1
                        rel = etree.Element("{%s}Relationship" % pr_ns)
                        rel.set("Id", new_rid)
                        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
                        rel.set("Target", target_rel)
                        slide_rel_root.append(rel)
                        target_to_rid[target_rel] = new_rid
                    blip.set("{%s}embed" % r_ns, target_to_rid[target_rel])
                sp_tree_slide = slide_root.find("{%s}cSld/{%s}spTree" % (p_ns, p_ns))
                if sp_tree_slide is not None:
                    sp_tree_slide.append(copied)
            changed[slide_target] = etree.tostring(slide_root, xml_declaration=True, encoding="UTF-8", standalone=True)
            changed[slide_rel_name] = etree.tostring(slide_rel_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        if not changed:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return path, None
        with ZipFile(output, "w", compression=ZIP_DEFLATED) as zout:
            for name, data in files.items():
                zout.writestr(name, changed.get(name, data))
        return output, temp_dir
    except Exception:
        shutil.rmtree(temp_dir, ignore_errors=True)
        return path, None


def _open_powerpoint_presentation(app, path):
    """Open a presentation read-only, retrying WPS-exported files with repair mode."""
    errors = []

    def _detail(exc):
        """Keep the COM HRESULT visible; PowerPoint often gives only E_FAIL."""
        hr = None
        for value in reversed(getattr(exc, "args", ())):
            if isinstance(value, int) and value < 0:
                hr = value
                break
            if isinstance(value, tuple):
                for nested in reversed(value):
                    if isinstance(nested, int) and nested < 0:
                        hr = nested
                        break
            if hr is not None:
                break
        if hr is None:
            return f"{type(exc).__name__}: {exc}"
        return f"{type(exc).__name__} HRESULT 0x{(hr & 0xFFFFFFFF):08X}: {exc}"

    try:
        return app.Presentations.Open(path, True, False, False), "standard"
    except Exception as exc:
        errors.append(f"普通打开: {_detail(exc)}")
    try:
        # Open2007's fifth positional argument is OpenAndRepair.  Positional
        # arguments avoid pywin32 dynamic-dispatch name differences.
        return app.Presentations.Open2007(path, True, False, False, True), "repair"
    except Exception as exc:
        errors.append(f"修复打开: {_detail(exc)}")
    raise RuntimeError(
        "PowerPoint 无法读取该 PPT 文件；"
        + "；".join(errors)
        + "。这类 CAD/WPS 导出的 PPTX 可能与当前 Office 不兼容，"
        "请在 PowerPoint 中选择‘打开并修复’后另存为新的 PPTX 或 PDF。"
    )


def _safe_text(v):
    """编码归一：bytes 按系统常见 ANSI 编码（GBK/cp936）优先解码，兜底 utf-8 +
    errors='replace'；str / None 原样处理。杜绝中文打印机名 / 注册表字符串
    被按 utf-8 严格解码导致 UnicodeDecodeError(0xb4 等)。"""
    if v is None:
        return ""
    if isinstance(v, bytes):
        for enc in ("gbk", "cp936", "utf-8"):
            try:
                return v.decode(enc)
            except (UnicodeDecodeError, LookupError):
                continue
        return v.decode("utf-8", errors="replace")
    return str(v)


def parse_drop_data(data):
    """解析 tkinterdnd2 拖拽数据，支持带空格/花括号包裹的多路径。

    例：'{C:\\My Docs\\a b.pdf} {D:\\x.pdf}' -> ['C:\\My Docs\\a b.pdf', 'D:\\x.pdf']
    """
    items = re.findall(r"\{[^}]*\}|[^\s]+", data or "")
    paths = []
    for it in items:
        p = it.strip()
        if p.startswith("{") and p.endswith("}"):
            p = p[1:-1]
        if p:
            paths.append(p)
    return paths


def _kind_for_ext(path):
    """按扩展名返回内部类型（pdf/ppt/excel/word/image），未知返回空串。"""
    try:
        ext = os.path.splitext(str(path))[1].lower()
    except Exception:
        return ""
    return EXT_KIND.get(ext, "")


def _mode_for_path(path):
    """按扩展名找到应该接收该文件的第一优先页签（模式）。"""
    kind = _kind_for_ext(path)
    if kind == "pdf":
        return "pdf"
    if kind == "ppt":
        return "ppt"
    if kind == "excel":
        return "excel"
    if kind in ("word", "image"):
        return "other"
    return ""


# ---------------------------------------------------------------------------
# 文件名排序：与 Windows 资源管理器“名称”列完全一致
# ---------------------------------------------------------------------------
# 资源管理器用 Shell 的 StrCmpLogicalW 做自然排序（数字按数值、符号/大小写按
# Windows 语言规则），Python 直接比较字符串（甚至自写的数字分段排序）在
# “L4-S5`...”/“L4-S5·...”/“L4-S5-2...” 这类文件名上顺序会不一样。
# 这里直接调用同一个 Windows API，保证文件夹里看到的顺序 = 软件里的顺序。
try:
    _SHLWAPI = ctypes.WinDLL("shlwapi", use_last_error=True)
    _SHLWAPI.StrCmpLogicalW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p]
    _SHLWAPI.StrCmpLogicalW.restype = ctypes.c_int
except Exception:
    _SHLWAPI = None


def _natural_name_key(name):
    """回退用排序键（非 Windows 或 API 不可用时）：忽略大小写、数字按数值。"""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(name))]


def _explorer_name_cmp(a, b):
    """与 Windows 资源管理器“名称”列一致的比较函数。"""
    if _SHLWAPI is not None:
        try:
            return int(_SHLWAPI.StrCmpLogicalW(str(a), str(b)))
        except Exception:
            pass
    ka, kb = _natural_name_key(a), _natural_name_key(b)
    return (ka > kb) - (ka < kb)


EXPLORER_NAME_KEY = functools.cmp_to_key(_explorer_name_cmp)


def _sort_names_like_explorer(names):
    """按资源管理器“名称”列排序文件名列表/目录名列表。"""
    try:
        return sorted(names, key=EXPLORER_NAME_KEY)
    except Exception:
        return sorted(names, key=_natural_name_key)


def _compare_folder_paths(a, b):
    """按“文件夹层级 + 文件名”比较两个完整路径（资源管理器名称顺序）。"""
    pa = [p for p in re.split(r"[\\/]", os.path.normpath(str(a))) if p]
    pb = [p for p in re.split(r"[\\/]", os.path.normpath(str(b))) if p]
    for x, y in zip(pa, pb):
        c = _explorer_name_cmp(x, y)
        if c:
            return c
    return len(pa) - len(pb)


def _sort_paths_like_folder(paths):
    """把文件路径按所在的文件夹顺序 + 文件名顺序排序。"""
    try:
        return sorted(paths, key=functools.cmp_to_key(_compare_folder_paths))
    except Exception:
        return list(paths)


# ---------------------------------------------------------------------------
# 压缩包导入（ZIP 内置；7z/RAR 在装有 7-Zip 时可用）
# ---------------------------------------------------------------------------
ARCHIVE_EXTS = (".zip", ".7z", ".rar")
ARCHIVE_MAX_ENTRIES = 5000
ARCHIVE_MAX_TOTAL_BYTES = 2 * 1024 ** 3      # 解压后总大小上限 2 GB
ARCHIVE_MAX_FILE_BYTES = 1 * 1024 ** 3       # 单个文件上限 1 GB
ARCHIVE_TEMP_ROOT = os.path.join(
    tempfile.gettempdir(), "PDFBatchPrinter_Archives"
)


def _is_archive_path(path):
    """是否支持的压缩包扩展名（.zip/.7z/.rar）。"""
    try:
        return str(path).lower().endswith(ARCHIVE_EXTS)
    except Exception:
        return False


def _find_7zip():
    """查找 7-Zip 命令行程序；未安装时返回空串。"""
    for exe in ("7z.exe", "7za.exe", "7zr.exe"):
        found = shutil.which(exe)
        if found:
            return found
    roots = [
        os.environ.get("ProgramW6432"),
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramFiles(x86)"),
    ]
    for root in roots:
        if not root:
            continue
        for sub in ("7-Zip", "7-Zip-Zstandard", "7-Zip (x86)"):
            candidate = os.path.join(root, sub, "7z.exe")
            if os.path.isfile(candidate):
                return candidate
    return ""


def _archive_member_name(info):
    """修正 ZIP 内中文文件名（GBK 编码但未设置 UTF-8 标志的情况）。"""
    name = info.filename
    try:
        if not (getattr(info, "flag_bits", 0) & 0x800):
            raw = name.encode("cp437")
            for enc in ("gbk", "utf-8"):
                try:
                    return raw.decode(enc)
                except Exception:
                    continue
    except Exception:
        pass
    return name


def _archive_skip_name(name):
    """压缩包内应忽略的系统/垃圾项。"""
    name = str(name).replace("\\", "/")
    base = os.path.basename(name)
    low = base.lower()
    if not base:
        return True
    if base.startswith(".") or base.startswith("~$"):
        return True
    if "__MACOSX" in name:
        return True
    if low in ("desktop.ini", "thumbs.db", "iconcache.db"):
        return True
    return False


def _archive_safe_target(root, member_name):
    """把压缩包内路径安全映射到 root 目录内；含 .. / 非法路径时返回空串。"""
    name = str(member_name).replace("\\", "/").lstrip("/")
    parts = []
    for part in name.split("/"):
        if not part or part == ".":
            continue
        if part == "..":
            return ""
        part = re.sub(r'[<>:"|?*\x00-\x1f]', "_", part)
        if part:
            parts.append(part)
    if not parts:
        return ""
    target = os.path.normpath(os.path.join(root, *parts))
    try:
        if target == root or target.startswith(root + os.sep):
            return target
    except Exception:
        pass
    return ""


def _sort_archive_paths(paths, base):
    """按压缩包内相对路径逐级使用资源管理器名称顺序排序。"""
    def _parts(path):
        try:
            rel = os.path.relpath(path, base)
        except Exception:
            rel = str(path)
        return [p for p in re.split(r"[\\/]", rel) if p]

    def _cmp(a, b):
        pa, pb = _parts(a), _parts(b)
        for x, y in zip(pa, pb):
            c = _explorer_name_cmp(x, y)
            if c:
                return c
        return len(pa) - len(pb)

    try:
        return sorted(paths, key=functools.cmp_to_key(_cmp))
    except Exception:
        return list(paths)


def _archive_temp_dir_for(path):
    """为压缩包创建唯一临时目录（失败返回空串）。"""
    try:
        stem = os.path.splitext(os.path.basename(path))[0]
        stem = re.sub(r'[<>:"|?*\x00-\x1f]', "_", stem).strip(" .") or "archive"
        stem = stem[:40]
        os.makedirs(ARCHIVE_TEMP_ROOT, exist_ok=True)
        folder = os.path.join(
            ARCHIVE_TEMP_ROOT, f"{stem}_{time.time_ns() // 1000000}"
        )
        os.makedirs(folder, exist_ok=True)
        return folder
    except Exception:
        return ""


def _extract_archive_files(path):
    """解压一个压缩包（只解一层），返回导入信息。

    返回 dict：files / unsupported / nested / errors / temp_dir / error
    - files：支持格式的解压后路径（已按名称排序）；
    - unsupported：压缩包内不支持格式的数量；
    - nested：压缩包内嵌套压缩包名称（只解一层，跳过）；
    - errors：个别文件解压失败/路径不安全的原因；
    - error：整个压缩包无法处理的错误（加密/损坏/未装 7-Zip 等）。
    """
    result = {
        "files": [], "unsupported": 0, "nested": [], "errors": [],
        "temp_dir": "", "error": "",
    }
    path = os.path.normpath(str(path))
    ext = os.path.splitext(path)[1].lower()
    temp_dir = _archive_temp_dir_for(path)
    if not temp_dir:
        result["error"] = "无法创建临时解压目录（请检查系统临时目录权限或磁盘空间）"
        return result
    result["temp_dir"] = temp_dir

    def _cleanup_empty():
        try:
            if not result["files"]:
                shutil.rmtree(temp_dir, ignore_errors=True)
                result["temp_dir"] = ""
        except Exception:
            pass

    if ext == ".zip":
        try:
            with zipfile.ZipFile(path) as zf:
                infos = zf.infolist()
                if len(infos) > ARCHIVE_MAX_ENTRIES:
                    result["error"] = (
                        f"压缩包内条目太多（{len(infos)} 个，上限 {ARCHIVE_MAX_ENTRIES} 个）"
                    )
                    return result
                total_size = sum(max(0, int(i.file_size)) for i in infos)
                if total_size > ARCHIVE_MAX_TOTAL_BYTES:
                    result["error"] = (
                        f"压缩包解压后过大（约 {total_size / 1024 ** 3:.1f} GB，"
                        "上限 2 GB）"
                    )
                    return result
                if any(int(getattr(i, "flag_bits", 0)) & 0x1 for i in infos):
                    result["error"] = "压缩包已加密（需要密码），无法自动导入"
                    return result
                for info in infos:
                    if info.is_dir():
                        continue
                    name = _archive_member_name(info)
                    base = os.path.basename(name)
                    if _archive_skip_name(name):
                        continue
                    if _is_archive_path(base):
                        result["nested"].append(name)
                        continue
                    file_ext = os.path.splitext(base)[1].lower()
                    if file_ext not in SUPPORTED_EXTS:
                        result["unsupported"] += 1
                        continue
                    if int(info.file_size) > ARCHIVE_MAX_FILE_BYTES:
                        result["errors"].append(
                            f"{name}：文件超过 1 GB，未解压"
                        )
                        continue
                    target = _archive_safe_target(temp_dir, name)
                    if not target:
                        result["errors"].append(
                            f"{name}：路径不安全（含 .. 或非法字符），已跳过"
                        )
                        continue
                    try:
                        os.makedirs(os.path.dirname(target), exist_ok=True)
                        with zf.open(info) as src, open(target, "wb") as dst:
                            shutil.copyfileobj(src, dst, 1024 * 1024)
                        result["files"].append(target)
                    except Exception as exc:
                        result["errors"].append(f"{name}：{exc}")
        except zipfile.BadZipFile:
            result["error"] = "不是有效的 ZIP 压缩包（文件可能已损坏）"
            return result
        except Exception as exc:
            result["error"] = f"读取 ZIP 压缩包失败：{exc}"
            return result
    elif ext in (".7z", ".rar"):
        seven = _find_7zip()
        if not seven:
            result["error"] = (
                "本机没有安装 7-Zip，无法解压 .7z/.rar 压缩包。\n"
                "请安装 7-Zip 后重试，或把文件重新打包为 ZIP。"
            )
            return result
        try:
            proc = subprocess.run(
                [seven, "x", "-y", "-bd", f"-o{temp_dir}", path],
                capture_output=True, text=True, timeout=300,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except subprocess.TimeoutExpired:
            result["error"] = "7-Zip 解压超时（文件过大或压缩包异常）"
            return result
        except Exception as exc:
            result["error"] = f"调用 7-Zip 失败：{exc}"
            return result
        if proc.returncode != 0:
            detail = ((proc.stdout or "") + (proc.stderr or "")).strip()
            detail = detail[-500:]
            if "password" in detail.lower() or "加密" in detail:
                result["error"] = "压缩包已加密（需要密码），无法自动导入"
            else:
                result["error"] = f"7-Zip 解压失败：{detail or '未知错误'}"
            return result
        for root_dir, dirs, names in os.walk(temp_dir):
            dirs[:] = [d for d in dirs if d != "__MACOSX"]
            for name in names:
                full = os.path.join(root_dir, name)
                rel = os.path.relpath(full, temp_dir)
                if _archive_skip_name(rel):
                    continue
                if _is_archive_path(name):
                    result["nested"].append(rel)
                    continue
                if os.path.splitext(name)[1].lower() not in SUPPORTED_EXTS:
                    result["unsupported"] += 1
                    continue
                result["files"].append(full)
    else:
        result["error"] = "不支持的压缩包格式（仅支持 ZIP；7z/RAR 需安装 7-Zip）"
        return result

    if result["files"]:
        result["files"] = _sort_archive_paths(result["files"], temp_dir)
    else:
        _cleanup_empty()
    return result


# ---------------------------------------------------------------------------
# 蓝牙无线电状态（读取本机蓝牙开关状态）
# ---------------------------------------------------------------------------
class _BLUETOOTH_FIND_RADIO_PARAMS(ctypes.Structure):
    _fields_ = [("dwSize", wintypes.DWORD)]


class _BLUETOOTH_RADIO_INFO(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("address", ctypes.c_ulonglong),
        ("szName", wintypes.WCHAR * 248),
        ("ulClassofDevice", wintypes.ULONG),
        ("lmpSubversion", wintypes.USHORT),
        ("manufacturer", wintypes.USHORT),
    ]


class _BLUETOOTH_SYSTEMTIME(ctypes.Structure):
    _fields_ = [
        ("wYear", wintypes.WORD),
        ("wMonth", wintypes.WORD),
        ("wDayOfWeek", wintypes.WORD),
        ("wDay", wintypes.WORD),
        ("wHour", wintypes.WORD),
        ("wMinute", wintypes.WORD),
        ("wSecond", wintypes.WORD),
        ("wMilliseconds", wintypes.WORD),
    ]


class _BLUETOOTH_DEVICE_INFO(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("address", ctypes.c_ulonglong),
        ("ulClassofDevice", wintypes.ULONG),
        ("fConnected", wintypes.BOOL),
        ("fRemembered", wintypes.BOOL),
        ("fAuthenticated", wintypes.BOOL),
        ("stLastSeen", _BLUETOOTH_SYSTEMTIME),
        ("stLastUsed", _BLUETOOTH_SYSTEMTIME),
        ("szName", wintypes.WCHAR * 248),
    ]


class _BLUETOOTH_DEVICE_SEARCH_PARAMS(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("fReturnAuthenticated", wintypes.BOOL),
        ("fReturnRemembered", wintypes.BOOL),
        ("fReturnUnknown", wintypes.BOOL),
        ("fReturnConnected", wintypes.BOOL),
        ("fIssueInquiry", wintypes.BOOL),
        ("cTimeoutMultiplier", ctypes.c_ubyte),
        ("hRadio", wintypes.HANDLE),
    ]


try:
    _BTHPROPS = ctypes.WinDLL("bthprops.cpl", use_last_error=True)
    _BTHPROPS.BluetoothFindFirstRadio.argtypes = [
        ctypes.POINTER(_BLUETOOTH_FIND_RADIO_PARAMS),
        ctypes.POINTER(wintypes.HANDLE),
    ]
    _BTHPROPS.BluetoothFindFirstRadio.restype = wintypes.HANDLE
    _BTHPROPS.BluetoothFindRadioClose.argtypes = [wintypes.HANDLE]
    _BTHPROPS.BluetoothFindRadioClose.restype = wintypes.BOOL
    _BTHPROPS.BluetoothGetRadioInfo.argtypes = [
        wintypes.HANDLE,
        ctypes.POINTER(_BLUETOOTH_RADIO_INFO),
    ]
    _BTHPROPS.BluetoothGetRadioInfo.restype = wintypes.DWORD
    _BTHPROPS.BluetoothFindFirstDevice.argtypes = [
        ctypes.POINTER(_BLUETOOTH_DEVICE_SEARCH_PARAMS),
        ctypes.POINTER(_BLUETOOTH_DEVICE_INFO),
    ]
    _BTHPROPS.BluetoothFindFirstDevice.restype = wintypes.HANDLE
    _BTHPROPS.BluetoothFindNextDevice.argtypes = [
        wintypes.HANDLE,
        ctypes.POINTER(_BLUETOOTH_DEVICE_INFO),
    ]
    _BTHPROPS.BluetoothFindNextDevice.restype = wintypes.BOOL
    _BTHPROPS.BluetoothFindDeviceClose.argtypes = [wintypes.HANDLE]
    _BTHPROPS.BluetoothFindDeviceClose.restype = wintypes.BOOL
except Exception:
    _BTHPROPS = None


def _bluetooth_radio_name():
    """返回本机当前可用的蓝牙无线电名称；蓝牙关闭/无硬件时返回空串。"""
    if _BTHPROPS is None:
        return ""
    params = _BLUETOOTH_FIND_RADIO_PARAMS()
    params.dwSize = ctypes.sizeof(_BLUETOOTH_FIND_RADIO_PARAMS)
    hradio = wintypes.HANDLE()
    hfind = 0
    try:
        hfind = _BTHPROPS.BluetoothFindFirstRadio(
            ctypes.byref(params), ctypes.byref(hradio)
        )
        if not hfind:
            return ""
        info = _BLUETOOTH_RADIO_INFO()
        info.dwSize = ctypes.sizeof(_BLUETOOTH_RADIO_INFO)
        rc = _BTHPROPS.BluetoothGetRadioInfo(hradio, ctypes.byref(info))
        if rc == 0:
            name = str(info.szName or "").strip()
            if name:
                return name
        return "蓝牙"
    except Exception:
        return ""
    finally:
        try:
            if hfind:
                _BTHPROPS.BluetoothFindRadioClose(hfind)
        except Exception:
            pass
        try:
            if getattr(hradio, "value", None):
                ctypes.windll.kernel32.CloseHandle(hradio)
        except Exception:
            pass


def _bluetooth_device_type_label(class_of_device):
    """把蓝牙设备 Class of Device 解码成中文设备类型（手机/耳机/键盘…）。"""
    try:
        cod = int(class_of_device) & 0xFFFFFF
    except Exception:
        return "蓝牙设备"
    major = (cod >> 8) & 0x1F
    minor = (cod >> 2) & 0x3F
    if major == 0x01:  # Computer
        return {
            0x01: "台式电脑", 0x02: "服务器", 0x03: "笔记本电脑",
            0x04: "掌上电脑", 0x05: "掌上设备", 0x06: "穿戴设备",
            0x07: "平板电脑",
        }.get(minor, "电脑")
    if major == 0x02:  # Phone
        return "手机"
    if major == 0x03:  # LAN / Network Access Point
        return "网络设备"
    if major == 0x04:  # Audio / Video
        return {
            0x01: "耳机", 0x02: "通话耳机", 0x04: "麦克风",
            0x05: "音箱", 0x06: "耳机", 0x07: "随身音频",
            0x08: "车载音响", 0x09: "机顶盒", 0x0A: "音响",
            0x0B: "录像机", 0x0C: "摄像机", 0x0D: "摄像机",
            0x0E: "显示器", 0x0F: "带音箱显示器",
            0x10: "视频会议设备", 0x12: "游戏设备",
        }.get(minor, "音频设备")
    if major == 0x05:  # Peripheral
        return {
            0x10: "键盘", 0x20: "鼠标", 0x30: "键盘鼠标",
            0x40: "游戏手柄",
        }.get(minor, "外设")
    if major == 0x06:  # Imaging
        return {
            0x10: "打印机", 0x20: "扫描仪", 0x40: "相机", 0x80: "显示器",
        }.get(minor, "成像设备")
    if major == 0x07:
        return "手环/手表"
    if major == 0x08:
        return "玩具"
    if major == 0x09:
        return "健康设备"
    return "蓝牙设备"


def _bluetooth_connected_devices():
    """返回当前已连接的蓝牙设备 [(名称, 设备类型)]；蓝牙关闭时返回空列表。"""
    if _BTHPROPS is None:
        return []
    params = _BLUETOOTH_FIND_RADIO_PARAMS()
    params.dwSize = ctypes.sizeof(_BLUETOOTH_FIND_RADIO_PARAMS)
    hradio = wintypes.HANDLE()
    hfind = 0
    devices = []
    try:
        hfind = _BTHPROPS.BluetoothFindFirstRadio(
            ctypes.byref(params), ctypes.byref(hradio)
        )
        if not hfind:
            return []
        search = _BLUETOOTH_DEVICE_SEARCH_PARAMS()
        search.dwSize = ctypes.sizeof(_BLUETOOTH_DEVICE_SEARCH_PARAMS)
        search.fReturnAuthenticated = False
        search.fReturnRemembered = False
        search.fReturnUnknown = False
        search.fReturnConnected = True
        search.fIssueInquiry = False
        search.cTimeoutMultiplier = 0
        search.hRadio = hradio
        info = _BLUETOOTH_DEVICE_INFO()
        info.dwSize = ctypes.sizeof(_BLUETOOTH_DEVICE_INFO)
        hdev = _BTHPROPS.BluetoothFindFirstDevice(
            ctypes.byref(search), ctypes.byref(info)
        )
        if hdev:
            try:
                while True:
                    name = str(info.szName or "").strip()
                    if name:
                        devices.append((
                            name,
                            _bluetooth_device_type_label(info.ulClassofDevice),
                        ))
                    nxt = _BLUETOOTH_DEVICE_INFO()
                    nxt.dwSize = ctypes.sizeof(_BLUETOOTH_DEVICE_INFO)
                    if not _BTHPROPS.BluetoothFindNextDevice(
                        hdev, ctypes.byref(nxt)
                    ):
                        break
                    info = nxt
            finally:
                _BTHPROPS.BluetoothFindDeviceClose(hdev)
        return devices
    except Exception:
        return []
    finally:
        try:
            if hfind:
                _BTHPROPS.BluetoothFindRadioClose(hfind)
        except Exception:
            pass
        try:
            if getattr(hradio, "value", None):
                ctypes.windll.kernel32.CloseHandle(hradio)
        except Exception:
            pass


def _bluetooth_service_running():
    """蓝牙支持服务（bthserv）是否运行；pywin32 不可用时返回 None（未知）。"""
    try:
        import win32service
    except Exception:
        return None
    try:
        scm = win32service.OpenSCManager(
            None, None, win32service.SC_MANAGER_CONNECT
        )
    except Exception:
        return None
    try:
        try:
            svc = win32service.OpenService(
                scm, "bthserv", win32service.SERVICE_QUERY_STATUS
            )
        except Exception:
            return False
        try:
            return win32service.QueryServiceStatus(svc)[1] == win32service.SERVICE_RUNNING
        finally:
            try:
                win32service.CloseServiceHandle(svc)
            except Exception:
                pass
    finally:
        try:
            win32service.CloseServiceHandle(scm)
        except Exception:
            pass


def _bluetooth_state_text():
    """返回 (状态文本, 蓝牙是否可用) 供界面显示。"""
    name = _bluetooth_radio_name()
    if name:
        return "蓝牙：已开启", True
    running = _bluetooth_service_running()
    if running is False:
        return "蓝牙：未检测到", False
    return "蓝牙：已关闭", False


def _set_bluetooth_radio_state(turn_on, timeout=20):
    """尝试用 Windows Radio API 打开/关闭本机蓝牙，成功返回 True。

    桌面程序没有直接切换蓝牙的公开 Win32 API，这里调用 PowerShell 的 WinRT
    Radio 接口（Windows 10/11 自带），后台线程执行，不阻塞界面。
    """
    if os.name != "nt":
        return False
    target = "On" if turn_on else "Off"
    script = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Devices.Radios.Radio,Windows.System.Devices,ContentType=WindowsRuntime] | Out-Null
$op = [Windows.Devices.Radios.Radio]::GetRadiosAsync()
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
$task = $asTask.MakeGenericMethod(
    [System.Collections.Generic.IReadOnlyList[Windows.Devices.Radios.Radio]]
).Invoke($null, @($op))
[void]$task.Wait(5000)
$ok = $false
foreach ($r in $task.Result) {
    if ($r.Kind -eq 'Bluetooth') {
        try {
            if ($r.State -ne '__TARGET__') {
                $r.SetStateAsync([Windows.Devices.Radios.RadioState]::__TARGET__) | Out-Null
                Start-Sleep -Milliseconds 1500
            }
            if ($r.State -eq '__TARGET__') { $ok = $true }
        } catch { }
    }
}
if ($ok) { 'RESULT: OK' } else { 'RESULT: FAIL' }
""".replace("__TARGET__", target)
    try:
        proc = subprocess.run(
            [
                "powershell", "-NoProfile", "-NonInteractive",
                "-ExecutionPolicy", "Bypass", "-Command", script,
            ],
            capture_output=True,
            text=True,
            timeout=timeout,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        out = (proc.stdout or "") + (proc.stderr or "")
        return "RESULT: OK" in out
    except Exception:
        return False


def _mix_with_white(hex_color, ratio):
    """把颜色与白色混合（ratio 越大越浅），用于未选中页签的浅色底。"""
    try:
        h = str(hex_color).lstrip("#")
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        mix = lambda c: int(round(c + (255 - c) * ratio))
        return "#{:02x}{:02x}{:02x}".format(mix(r), mix(g), mix(b))
    except Exception:
        return "#eeeeee"


class ColorTabNotebook(tk.Frame):
    """带彩色底填充页签的容器（API 兼容 ttk.Notebook 的常用方法）。

    Windows 的 vista 主题会忽略 ttk 页签的背景色，因此这里用 tk 控件自己画
    页签：每个页签用对应模式的浅色填充，选中页签用完整颜色填充、白色文字。
    """

    def __init__(self, master, **kwargs):
        kwargs.pop("bg", None)
        try:
            bg = master.cget("bg")
        except Exception:
            bg = "#f0f0f0"
        super().__init__(master, bg=bg, **kwargs)
        self._bg = bg
        self._bar = tk.Frame(self, bg=bg)
        self._bar.pack(side="top", fill="x")
        self._pages = []
        self._tabs = []
        self._current = None
        self._current_index = None

    # ------------------------------------------------------------ 页签管理
    def add(self, child, text="", color="#5f6368", **kwargs):
        """添加一页；text=页签名，color=该页签的填充颜色。"""
        idx = len(self._pages)
        self._pages.append(child)
        light = _mix_with_white(color, 0.85)
        label = tk.Label(
            self._bar, text=text, bg=light, fg="#333333",
            padx=10, pady=4, cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        )
        label.pack(side="left", padx=(0, 1))
        label.bind("<Button-1>", lambda _e, i=idx: self.select(i))
        label.bind("<Enter>", lambda _e, i=idx: self._hover(i, True))
        label.bind("<Leave>", lambda _e, i=idx: self._hover(i, False))
        self._tabs.append({
            "page": child,
            "title": text,
            "color": color,
            "light": light,
            "label": label,
        })
        try:
            child.pack_forget()
        except Exception:
            pass
        if self._current is None:
            self._select_silent(0)
        return child

    def _select_silent(self, idx):
        if not self._pages or idx < 0 or idx >= len(self._pages):
            return
        for page in self._pages:
            try:
                page.pack_forget()
            except Exception:
                pass
        self._tabs[idx]["page"].pack(fill="both", expand=True)
        self._current = self._tabs[idx]["page"]
        self._current_index = idx
        self._paint()

    def select(self, selector=None):
        if selector is None:
            return self._current
        if isinstance(selector, str) and selector == "current":
            selector = self._current_index
        idx = None
        if isinstance(selector, int):
            idx = selector
        else:
            for i, page in enumerate(self._pages):
                if page is selector or str(page) == str(selector):
                    idx = i
                    break
        if idx is None or idx < 0 or idx >= len(self._pages):
            return None
        if self._current_index == idx:
            return self._current
        old = self._current_index
        for page in self._pages:
            try:
                page.pack_forget()
            except Exception:
                pass
        self._tabs[idx]["page"].pack(fill="both", expand=True)
        self._current = self._tabs[idx]["page"]
        self._current_index = idx
        self._paint()
        if old is not None:
            try:
                self.event_generate("<<NotebookTabChanged>>")
            except Exception:
                pass
        return self._current

    def index(self, selector):
        if selector == "current":
            return self._current_index if self._current_index is not None else 0
        for i, page in enumerate(self._pages):
            if page is selector or str(page) == str(selector):
                return i
        try:
            return int(selector)
        except Exception:
            return 0

    def tabs(self):
        return tuple(str(page) for page in self._pages)

    def tab(self, index, option=None):
        try:
            idx = int(index)
            item = self._tabs[idx]
        except Exception:
            return ""
        if option in (None, "text"):
            return item["title"]
        return ""

    def _paint(self):
        for i, item in enumerate(self._tabs):
            try:
                if i == self._current_index:
                    item["label"].configure(bg=item["color"], fg="#ffffff")
                else:
                    item["label"].configure(bg=item["light"], fg="#333333")
            except Exception:
                pass

    def _hover(self, idx, entering):
        if idx == self._current_index or idx >= len(self._tabs):
            return
        try:
            item = self._tabs[idx]
            item["label"].configure(
                bg=_mix_with_white(item["color"], 0.70 if entering else 0.85)
            )
        except Exception:
            pass


class PDFBatchPrinterApp:
    """主应用窗口。"""

    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1000x720")
        self.root.minsize(860, 600)
        self._apply_window_icon()

        # 使用说明窗口（同一时刻只保留一个）与图标引用（防止 Tk 图片被回收）
        self._help_window = None
        self._help_icon_photo = None
        self._help_qr_photo = None
        self._window_icon_photo = None
        self._context_menu = None   # 常驻右键菜单（复用同一个实例，见 _get_context_menu）

        # 六个打印模式，每个模式拥有独立打印库：
        # pdf=PDF / ppt=PPT / mixed=PDF+PPT 混合 / excel=Excel / other=Word+图片
        # all=所有格式混合（PDF/PPT/Excel/Word/图片 都收）
        # 队列元素统一为 {"path": str, "kind": "pdf"/"ppt"/"excel"/"word"/"image",
        #                "copies": int}
        self.MODES = ("pdf", "ppt", "mixed", "excel", "other", "all")
        self._views = {}
        for _m in self.MODES:
            self._views[_m] = {"items": [], "known": set(), "tree": None, "buttons": []}
        self.mode = "pdf"            # 当前激活模式

        # 表格列宽偏好：文件名较长时可拖动表头分隔线，宽度跨次启动保留。
        self._column_pref_path = os.path.join(
            os.environ.get("APPDATA", os.path.expanduser("~")),
            "PDFBatchPrinter", "ui_prefs.json",
        )
        self._column_widths = {}
        try:
            with open(self._column_pref_path, "r", encoding="utf-8") as _f:
                _prefs = json.load(_f)
            if isinstance(_prefs, dict) and isinstance(_prefs.get("columns"), dict):
                self._column_widths = {
                    str(k): max(24, int(v)) for k, v in _prefs["columns"].items()
                }
        except Exception:
            self._column_widths = {}

        # 后台线程控制
        self._worker_thread = None
        self._validate_thread = None
        self._pause_event = threading.Event()
        self._pause_event.set()          # set=继续, clear=暂停
        self._cancel_event = threading.Event()
        self._running = False
        self._prev_printer = None   # 打印对话框切换打印机前的原默认打印机

        # 文件夹扫描队列：多个文件夹按拖入/添加顺序“串行”扫描，避免多线程
        # 同时扫描互相插队，导致打印库顺序和文件夹顺序不一致。
        self._scan_queue = queue.Queue()
        self._scan_worker = None

        # 蓝牙接收：后台监视线程 / 停止事件 / 已导入文件集合
        self._bt_stop_event = None
        self._bt_thread = None
        self._bt_imported = set()
        self._bt_watch_since = 0.0
        self._bt_receive_on = False       # 本软件“接收手机蓝牙文件”开关状态
        self._bt_receiver_proc = None     # fsquirt.exe 接收向导进程
        self._bt_state_last = None        # 上次显示的蓝牙状态文本（避免重复刷新）
        self._bt_device_last = None       # 上次显示的已连接设备文本
        self._bt_device_full_text = "已连接蓝牙：检测中…"  # 设备行完整文本（过长时滚动）
        self._bt_marquee_index = 0
        self._bt_marquee_rendered = None
        self._bt_state_thread = None
        self._bt_lost_notified = True     # 蓝牙掉线是否已提示过（避免重复弹窗）
        self._bt_open_busy = False        # “打开蓝牙”按钮是否正在执行

        # 压缩包导入：本次解压产生的临时目录（关闭软件时清理）
        self._archive_temp_dirs = []
        try:
            self._cleanup_stale_archive_dirs()
        except Exception:
            pass

        # UI 消息队列（线程 -> 主线程）
        self._msg_q = queue.Queue()

        # 行内份数编辑框（同一时刻最多一个）
        self._edit_entry = None

        # "打印设置"对话框是否已打开（防止重复弹出）
        self._dlg_open = False

        # 传输记录：JSONL 追加写入，便于按今天/昨天/全部查询，不影响打印线程。
        self._history_path = os.path.join(
            os.path.dirname(sys.executable if getattr(sys, "frozen", False) else __file__),
            "pdf_batch_printer_history.jsonl",
        )
        self._history_window = None
        self._print_started_at = None
        self._print_printer = ""
        self._last_printer = ""      # 最近一次实际打印使用的打印机（供“打开打印队列”定位）
        self._active_progress_copy_totals = []
        self._active_progress_total_copies = 0
        self._active_progress_items = []
        # 当前批次的页级传输事件；任务结束后会随文件记录一起落盘。
        self._history_live = {}

        self._build_ui()
        self._refresh_list()
        self._update_printer_label()
        # 关闭窗口时先停止蓝牙接收（关闭本软件打开的 fsquirt 接收向导）
        try:
            self.root.protocol("WM_DELETE_WINDOW", self._on_close_window)
        except Exception:
            pass

        # 后台轮询本机蓝牙开关状态，更新界面上的蓝牙状态标签
        try:
            self._bt_state_thread = threading.Thread(
                target=self._bt_state_loop, daemon=True
            )
            self._bt_state_thread.start()
        except Exception:
            self._bt_state_thread = None

        # 已连接蓝牙设备名称过长时，横向滚动显示完整名称
        try:
            self.root.after(500, self._bt_marquee_tick)
        except Exception:
            pass

        # 轮询后台消息
        self.root.after(100, self._poll_messages)

        # 绑定拖拽（每个模式页签的表格都支持）
        if HAS_DND:
            for _m in self.MODES:
                _t = self._views[_m]["tree"]
                if _t is None:
                    continue
                try:
                    _t.drop_target_register(DND_FILES)
                    _t.dnd_bind("<<Drop>>", self._on_drop)
                except Exception:
                    pass

        # F1 随时打开“使用说明”
        try:
            self.root.bind("<F1>", lambda _event: self._open_help_dialog())
        except Exception:
            pass

        # Ctrl+V：把剪贴板里复制的文件/文件夹粘贴进当前打印库。
        # 正在编辑“份数”输入框时保留输入框自身的文本粘贴行为。
        def _on_paste_shortcut(_event=None):
            if self._edit_entry is not None:
                return None
            self._paste_files()
            return "break"

        try:
            self.root.bind("<Control-v>", _on_paste_shortcut)
            self.root.bind("<Control-V>", _on_paste_shortcut)
        except Exception:
            pass

    # ------------------------------------------------------------------ UI
    def _apply_window_icon(self):
        """设置窗口 / 任务栏图标；图标缺失时静默跳过，不影响功能。"""
        try:
            ico = _resource_path("app_icon.ico")
            if ico:
                self.root.iconbitmap(default=ico)
                return
            png = _resource_path("app_icon.png")
            if png:
                self._window_icon_photo = tk.PhotoImage(file=png)
                self.root.iconphoto(True, self._window_icon_photo)
        except Exception:
            pass

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # 顶部说明 + 右侧按钮 + 默认打印机长条
        top = ttk.Frame(self.root)
        top.pack(fill="x", **pad)
        # 默认打印机占最右侧长条，按钮放在它左侧
        self.printer_label = ttk.Label(
            top, text="默认打印机：查询中…", foreground="#555", anchor="center"
        )
        self.printer_label.pack(
            side="right", fill="x", expand=True, padx=(8, 0)
        )
        self.history_button = ttk.Button(
            top, text="传输记录", width=10, command=self._open_transfer_history
        )
        self.history_button.pack(side="right", padx=(0, 8))
        self.help_button = ttk.Button(
            top, text="使用说明", width=10, command=self._open_help_dialog
        )
        self.help_button.pack(side="right", padx=(0, 8))
        self.top_hint = ttk.Label(
            top,
            text="拖入 / 粘贴 / 蓝牙接收文件 → 设置份数 → 开始打印（六个页面打印库相互独立）",
        )
        self.top_hint.pack(side="left", padx=(0, 8))

        # 当前模式打印库总数（左侧）+ 液晶日期时间（右侧，黑色数码管）
        count_row = ttk.Frame(self.root)
        count_row.pack(fill="x", **pad)
        self.count_label = ttk.Label(
            count_row,
            text="打印库：0 个文件",
            foreground="#333",
            font=("Microsoft YaHei UI", 9, "bold"),
        )
        self.count_label.pack(side="left")
        try:
            _bg = self.root.cget("bg")
        except Exception:
            _bg = "#f0f0f0"
        self.clock_canvas = tk.Canvas(
            count_row, width=380, height=40, bg=_bg, bd=0,
            highlightthickness=0,
        )
        self.clock_canvas.pack(
            side="right", fill="x", expand=True, padx=(8, 0)
        )
        self._clock_job = None
        # 等窗口完成布局后再首次绘制，避免时钟从左侧跳到中间
        self.root.after(80, self._update_clock_label)
        self.clock_canvas.bind("<Configure>", lambda _e: self._draw_clock())

        # 快捷操作：粘贴（Ctrl+V）+ 蓝牙状态 + 本软件蓝牙文件接收开关 + 全部清空
        quick = ttk.Frame(self.root)
        quick.pack(fill="x", **pad)
        self.btn_paste = ttk.Button(
            quick, text="粘贴文件（Ctrl+V）", width=17, command=self._paste_files
        )
        self.btn_paste.pack(side="left", padx=(0, 8))
        # 蓝牙信息区：上排 = 当前连接的蓝牙设备名称 + 设备类型；下排 = 开关状态 + 打开蓝牙
        bt_box = ttk.Frame(quick)
        bt_box.pack(side="left", padx=(0, 8))
        self.bt_device_label = ttk.Label(
            bt_box, text="已连接蓝牙：检测中…", foreground="#666",
            width=46, anchor="w",
        )
        self.bt_device_label.pack(anchor="w")
        bt_row = ttk.Frame(bt_box)
        bt_row.pack(anchor="w")
        # 本机蓝牙开关状态（后台轮询刷新）
        self.bt_status_label = ttk.Label(
            bt_row, text="蓝牙：检测中…", foreground="#666"
        )
        self.bt_status_label.pack(side="left", padx=(0, 6))
        # 一键打开本机蓝牙（已开启时打开 Windows 蓝牙设置，方便配对设备）
        self.btn_bt_on = ttk.Button(
            bt_row, text="打开蓝牙", width=9, command=self._on_open_bluetooth
        )
        self.btn_bt_on.pack(side="left")
        # 本软件“接收手机蓝牙文件”开关：开启后自动接收并加入“所有格式混合”打印库
        self.bt_receive_var = tk.BooleanVar(value=False)
        self.bt_receive_chk = ttk.Checkbutton(
            quick,
            text="接收手机蓝牙文件（自动入库）",
            variable=self.bt_receive_var,
            command=self._on_bt_receive_toggle,
        )
        self.bt_receive_chk.pack(side="left", padx=(0, 8))
        self.btn_clear_all = ttk.Button(
            quick, text="全部清空", width=10,
            command=self._clear_all_libraries,
        )
        self.btn_clear_all.pack(side="left", padx=4)

        # 打印库页签（每个模式独立）；页签用颜色底填充，选中页签用完整颜色+白字
        self.notebook = ColorTabNotebook(self.root)
        self.notebook.pack(fill="both", expand=True, **pad)
        for _m in self.MODES:
            self._build_tab(
                _m, MODE_TAB_TITLES.get(_m, self._mode_title(_m))
            )
        # 独立记录页签位于打印库页签之后；点击后打开可筛选的记录窗口。
        self._history_tab = ttk.Frame(self.notebook)
        self.notebook.add(
            self._history_tab, text="传输记录", color=HISTORY_TAB_COLOR
        )
        ttk.Label(
            self._history_tab,
            text="按日期查看打印传输记录（点击上方“传输记录”按钮打开明细）。",
            foreground="#666",
        ).pack(anchor="w", padx=16, pady=16)
        self.notebook.bind("<<NotebookTabChanged>>", self._on_mode_changed)

        # 份数调整工具条（作用于当前模式页签的选中行）
        adj = ttk.Frame(self.root)
        adj.pack(fill="x", **pad)
        ttk.Label(adj, text="份数:").pack(side="left", padx=(0, 1))
        self.btn_dec = ttk.Button(adj, text="−", width=2, command=self._dec_selected, state="disabled")
        self.btn_dec.pack(side="left", padx=1)
        self.btn_inc = ttk.Button(adj, text="＋", width=2, command=self._inc_selected, state="disabled")
        self.btn_inc.pack(side="left", padx=1)
        self.sel_label = ttk.Label(adj, text="未选中行", foreground="#666")
        self.sel_label.pack(side="left", padx=4)
        ttk.Label(adj, text="双击份数格输入 1~99", foreground="#888").pack(side="left", padx=2)

        # 本批次全部文件份数批量加减：不依赖选中行，一次调整当前页签
        # 打印库内所有文件的份数（范围 1~99，越界自动夹紧）。
        ttk.Separator(adj, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(adj, text="全部文件份数:").pack(side="left", padx=(0, 2))
        self.btn_all_dec = ttk.Button(
            adj, text="全部 −1", width=8,
            command=lambda: self._adjust_all(-1), state="disabled",
        )
        self.btn_all_dec.pack(side="left", padx=1)
        self.btn_all_inc = ttk.Button(
            adj, text="全部 ＋1", width=8,
            command=lambda: self._adjust_all(+1), state="disabled",
        )
        self.btn_all_inc.pack(side="left", padx=1)

        # 打印设置（双面为全局项；份数已移到表格每行）
        opt = ttk.LabelFrame(self.root, text="打印设置")
        opt.pack(fill="x", **pad)

        self.duplex_var = tk.BooleanVar(value=False)
        self.duplex_chk = ttk.Checkbutton(
            opt, text="双面打印（若打印机 / 对应程序不支持则自动忽略）",
            variable=self.duplex_var,
        )
        self.duplex_chk.pack(side="left", padx=6, pady=4)

        if not HAS_WIN32PRINT:
            ttk.Label(
                opt,
                text="（未安装 pywin32，无法读取默认打印机信息）",
                foreground="#c00",
            ).pack(side="left", padx=12)

        # 进度
        prog = ttk.Frame(self.root)
        prog.pack(fill="x", **pad)
        self.progress_label = ttk.Label(prog, text="就绪")
        self.progress_label.pack(side="left")
        self.progressbar = ttk.Progressbar(prog, mode="determinate")
        self.progressbar.pack(side="left", fill="x", expand=True, padx=8)

        # 页面传输明细：打印过程中展开显示，任务结束后自动折叠。
        self.page_status_frame = ttk.LabelFrame(self.root, text="页面传输状态")
        self.page_status_header = ttk.Frame(self.page_status_frame)
        self.page_status_header.pack(fill="x", padx=4, pady=(2, 0))
        self.page_status_summary = ttk.Label(
            self.page_status_header, text="暂无传输任务", foreground="#666"
        )
        self.page_status_summary.pack(side="left")
        self.page_status_toggle = ttk.Button(
            self.page_status_header, text="展开", width=6,
            command=self._toggle_page_status,
        )
        self.page_status_toggle.pack(side="right")
        page_body = ttk.Frame(self.page_status_frame)
        page_body.pack(fill="both", expand=True, padx=4, pady=3)
        self.page_status_body = page_body
        self.page_status_tree = ttk.Treeview(
            page_body, columns=("page", "copy", "status"),
            show="headings", height=5,
        )
        self.page_status_tree.heading("page", text="页码")
        self.page_status_tree.heading("copy", text="份数")
        self.page_status_tree.heading("status", text="传输状态")
        self.page_status_tree.column("page", width=70, anchor="center", stretch=False)
        self.page_status_tree.column("copy", width=70, anchor="center", stretch=False)
        self.page_status_tree.column("status", anchor="w")
        page_scroll = ttk.Scrollbar(
            page_body, orient="vertical", command=self.page_status_tree.yview
        )
        self.page_status_tree.configure(yscrollcommand=page_scroll.set)
        self.page_status_tree.pack(side="left", fill="both", expand=True)
        page_scroll.pack(side="right", fill="y")
        self.page_status_tree.tag_configure("sending", foreground="#1769aa")
        self.page_status_tree.tag_configure("sent", foreground="#188038")
        self.page_status_tree.tag_configure("failed", foreground="#c5221f")
        self.page_status_tree.tag_configure("cancelled", foreground="#8a5a00")
        self.page_status_tree.tag_configure("unconfirmed", foreground="#8a5a00")
        self.page_status_body.pack_forget()
        self._page_status_rows = {}
        self._page_status_path = None
        self.page_status_frame.pack(fill="x", **pad)

        # 控制按钮
        ctrl = ttk.Frame(self.root)
        ctrl.pack(fill="x", **pad)

        self.btn_start = ttk.Button(ctrl, text="开始打印", command=self._start_printing)
        self.btn_start.pack(side="left", padx=4)
        self.btn_pause = ttk.Button(ctrl, text="暂停", command=self._toggle_pause, state="disabled")
        self.btn_pause.pack(side="left", padx=4)
        self.btn_cancel = ttk.Button(ctrl, text="取消", command=self._cancel_printing, state="disabled")
        self.btn_cancel.pack(side="left", padx=4)

        # 压缩包临时文件：打开临时目录 / 清理临时文件（靠右下角）
        self.btn_clean_temp = ttk.Button(
            ctrl, text="清理临时文件", command=self._clean_archive_temp_files_ui
        )
        self.btn_clean_temp.pack(side="right", padx=4)
        self.btn_open_temp = ttk.Button(
            ctrl, text="打开临时目录", command=self._open_archive_temp_dir
        )
        self.btn_open_temp.pack(side="right", padx=4)

        self.status_label = ttk.Label(ctrl, text="", foreground="#666")
        self.status_label.pack(side="right")

        # 初始化当前模式（页签构建完成后）
        self._on_mode_changed()

    # ------------------------------------------------------------ 顶部液晶时钟
    _CLOCK_ON = "#111111"
    _CLOCK_DIGITS = {
        "0": "abcdef", "1": "bc", "2": "abged", "3": "abgcd",
        "4": "fgbc", "5": "afgcd", "6": "afgedc", "7": "abc",
        "8": "abcdefg", "9": "abcdfg",
    }

    @staticmethod
    def _clock_display_text(now=None):
        """返回 (日期, 时间) 文本，供顶部时钟显示/自检使用。"""
        now = now or datetime.now()
        return now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S")

    def _clock_draw_digit(self, canvas, x, y, w, h, segments):
        """画一个方正块状数码管数字：只画亮段（黑块），没有点亮残影。"""
        t = 4
        rects = {
            "a": (x + 2, y, x + w - 2, y + t),
            "b": (x + w - t, y + 2, x + w, y + h // 2 - 1),
            "c": (x + w - t, y + h // 2 + 1, x + w, y + h - 2),
            "d": (x + 2, y + h - t, x + w - 2, y + h),
            "e": (x, y + h // 2 + 1, x + t, y + h - 2),
            "f": (x, y + 2, x + t, y + h // 2 - 1),
            "g": (x + 2, y + h // 2 - t // 2, x + w - 2, y + h // 2 + t // 2),
        }
        for name, coords in rects.items():
            if name in segments:
                canvas.create_rectangle(
                    *coords, fill=self._CLOCK_ON, outline=""
                )

    def _draw_clock(self):
        """按画布当前宽度居中绘制日期时间（窗口缩放/首次显示都可调用）。"""
        try:
            canvas = self.clock_canvas
            canvas_width = int(canvas.winfo_width())
            if canvas_width <= 20:
                return False
            date_text, time_text = self._clock_display_text()
            canvas.delete("all")
            text = f"{date_text} {time_text}"
            slot, w, h = 19, 16, 28
            x0 = max(2, (canvas_width - len(text) * slot) // 2)
            y = 6
            for i, ch in enumerate(text):
                x = x0 + i * slot
                if ch.isdigit():
                    self._clock_draw_digit(
                        canvas, x, y, w, h,
                        self._CLOCK_DIGITS.get(ch, ""),
                    )
                elif ch == "-":
                    canvas.create_rectangle(
                        x + 3, y + h // 2 - 2, x + w - 3, y + h // 2 + 2,
                        fill=self._CLOCK_ON, outline="",
                    )
                elif ch == ":":
                    canvas.create_rectangle(
                        x + 5, y + 7, x + 10, y + 12,
                        fill=self._CLOCK_ON, outline="",
                    )
                    canvas.create_rectangle(
                        x + 5, y + h - 12, x + 10, y + h - 7,
                        fill=self._CLOCK_ON, outline="",
                    )
            return True
        except Exception:
            return False

    def _update_clock_label(self):
        """每秒刷新顶部液晶时钟（日期 + 时:分:秒，黑色方块数字）。"""
        self._draw_clock()
        try:
            self._clock_job = self.root.after(1000, self._update_clock_label)
        except Exception:
            pass

    def _toggle_page_status(self):
        """展开/折叠当前任务的逐页传输明细。"""
        if self.page_status_body.winfo_manager():
            self.page_status_body.pack_forget()
            self.page_status_toggle.configure(text="展开")
        else:
            self.page_status_body.pack(fill="both", expand=True, padx=4, pady=3)
            self.page_status_toggle.configure(text="折叠")

    def _open_page_status(self):
        self.page_status_body.pack(fill="both", expand=True, padx=4, pady=3)
        self.page_status_toggle.configure(text="折叠")

    def _reset_page_status(self, path, kind, pages, copies):
        self.page_status_tree.delete(*self.page_status_tree.get_children())
        self._page_status_rows = {}
        self._page_status_path = os.path.normcase(os.path.abspath(path))
        page_count = int(pages or 0) if pages else 0
        self._page_status_page_count = page_count
        self._page_status_copies = int(copies)
        if kind in ("ppt", "excel", "word"):
            kind_note = f"（{KIND_LABELS.get(kind, kind)} 以整份作业传输，无法逐页确认）"
        elif kind == "image":
            kind_note = "（图片按 1 页/份提交）"
        else:
            kind_note = ""
        self.page_status_summary.configure(
            text=(f"{os.path.basename(path)}：共 {page_count or '未知'} 页，{copies} 份"
                  + kind_note)
        )
        if page_count:
            initial_status = (
                "等待整份 PPT 作业提交" if kind == "ppt" else "等待传输"
            )
            for copy_no in range(1, int(copies) + 1):
                for page_no in range(1, page_count + 1):
                    iid = f"{copy_no}:{page_no}"
                    self._page_status_rows[(copy_no, page_no)] = iid
                    self.page_status_tree.insert(
                        "", "end", iid=iid,
                        values=(f"第 {page_no}/{page_count} 页", f"第 {copy_no}/{copies} 份",
                                initial_status),
                    )
        self._open_page_status()

    def _update_page_status(self, path, copy_no, copies, page_no, page_count,
                            status, detail=""):
        if getattr(self, "_page_status_path", None) != os.path.normcase(os.path.abspath(path)):
            self._reset_page_status(path, "pdf", page_count, copies)
        self._page_status_page_count = int(page_count)
        self._page_status_copies = int(copies)
        if status == "init":
            for row_copy in range(1, int(copies) + 1):
                self._ensure_page_rows(row_copy, page_count, "等待传输")
            return
        key = (int(copy_no), int(page_no))
        iid = self._page_status_rows.get(key)
        if iid is None:
            iid = f"{key[0]}:{key[1]}"
            self._page_status_rows[key] = iid
            self.page_status_tree.insert(
                "", "end", iid=iid,
                values=(f"第 {page_no}/{page_count} 页", f"第 {copy_no}/{copies} 份", "准备传输"),
            )
        labels = {
            "sending": "正在传输",
            "spooling": "PowerPoint 正在传输页面",
            "sent": "已提交打印队列",
            "failed": "传输失败",
            "cancelled": "已取消",
            "queued": "整份文档作业已入队（逐页状态不可用）",
            "started": "已启动关联程序，队列未确认",
            "unconfirmed": "已调用打印，但队列未确认",
        }
        status_text = labels.get(status, str(status))
        if detail:
            status_text += f"：{detail}"
        self.page_status_tree.item(
            iid, values=(f"第 {page_no}/{page_count} 页", f"第 {copy_no}/{copies} 份", status_text),
            tags=(status,),
        )
        if status in ("sending", "failed", "cancelled"):
            self.page_status_tree.see(iid)
        self.page_status_summary.configure(
            text=f"{os.path.basename(path)}：第 {page_no}/{page_count} 页，第 {copy_no}/{copies} 份 — {status_text}"
        )

    def _ensure_page_rows(self, copy_no, page_count, initial_status):
        for page_no in range(1, int(page_count) + 1):
            key = (int(copy_no), page_no)
            if key in self._page_status_rows:
                continue
            iid = f"{key[0]}:{key[1]}"
            self._page_status_rows[key] = iid
            self.page_status_tree.insert(
                "", "end", iid=iid,
                values=(f"第 {page_no}/{page_count} 页",
                        f"第 {copy_no}/{self._page_status_copies} 份", initial_status),
            )

    def _mark_page_copy(self, path, copy_no, copies, status, detail=""):
        path_key = os.path.normcase(os.path.abspath(path))
        if getattr(self, "_page_status_path", None) != path_key:
            return
        if status == "queued" and not self._page_status_rows:
            self._ensure_page_rows(copy_no, getattr(self, "_page_status_page_count", 0), "等待整份 PPT 作业提交")
        prefix = {
            "queued": "整份 PPT 页面已完整提交到打印端口（PowerPoint 不提供逐页回调）",
            "started": "关联程序已启动，系统队列未确认",
            "sending": "正在提交整份 PPT 作业",
            "spooling": "PowerPoint 打印任务已创建，正在向打印端口传输页面",
            "unconfirmed": "已调用打印，但队列未确认",
            "failed": "传输失败",
        }.get(status, status)
        if detail:
            prefix += f"：{detail}"
        for (row_copy, _page_no), iid in self._page_status_rows.items():
            if row_copy == int(copy_no):
                vals = list(self.page_status_tree.item(iid, "values"))
                vals[2] = prefix
                self.page_status_tree.item(iid, values=vals, tags=(status,))
        self.page_status_summary.configure(
            text=f"{os.path.basename(path)}：第 {copy_no}/{copies} 份 — {prefix}"
        )

    def _mark_file_error(self, path, detail, status="failed"):
        path_key = os.path.normcase(os.path.abspath(path))
        if getattr(self, "_page_status_path", None) != path_key:
            return
        label = "已取消" if status == "cancelled" else "作业中止"
        for iid in self.page_status_tree.get_children():
            vals = list(self.page_status_tree.item(iid, "values"))
            vals[2] = label + (f"：{detail}" if detail else "")
            self.page_status_tree.item(iid, values=vals, tags=(status,))
        self.page_status_summary.configure(
            text=f"{os.path.basename(path)}：{label}" + (f"：{detail}" if detail else "")
        )

    def _mark_file_pages(self, path, status, detail=""):
        path_key = os.path.normcase(os.path.abspath(path))
        if getattr(self, "_page_status_path", None) != path_key:
            return
        label = {
            "sent": "已完成传输",
            "queued": "已提交打印队列",
            "failed": "传输失败",
            "cancelled": "已取消",
        }.get(status, "作业中止")
        for iid in self.page_status_tree.get_children():
            vals = list(self.page_status_tree.item(iid, "values"))
            vals[2] = label + (f"：{detail}" if detail else "")
            self.page_status_tree.item(iid, values=vals, tags=(status,))
        self.page_status_summary.configure(
            text=f"{os.path.basename(path)}：{label}" + (f"：{detail}" if detail else "")
        )

    def _collapse_page_status(self):
        self.page_status_body.pack_forget()
        self.page_status_toggle.configure(text="展开")

    def _clear_page_status(self):
        """清除已结束任务的页级状态，避免切换页签后显示上一份文件。"""
        try:
            self.page_status_tree.delete(*self.page_status_tree.get_children())
            self._page_status_rows = {}
            self._page_status_path = None
            self._page_status_page_count = 0
            self._page_status_copies = 0
            self.page_status_summary.configure(text="暂无传输任务")
            self._collapse_page_status()
        except Exception:
            pass

    def _build_tab(self, mode, title):
        """构建一个模式页签：单一类型页签六列，混合类型页签七列（含"类型"列）。"""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(
            tab, text=title,
            color=MODE_TAB_COLORS.get(mode, HISTORY_TAB_COLOR),
        )

        table_frame = ttk.Frame(tab)
        table_frame.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)

        if mode in KIND_COLUMN_MODES:
            columns = ("idx", "name", "kind", "size", "mtime", "copies", "status")
        else:
            columns = ("idx", "name", "size", "mtime", "copies", "status")
        tree = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="extended"
        )
        tree.heading("idx", text="序号")
        tree.heading("name", text="文件名")
        if mode in KIND_COLUMN_MODES:
            tree.heading("kind", text="类型")
        tree.heading("size", text="大小")
        tree.heading("mtime", text="修改日期")
        tree.heading("copies", text="份数")
        tree.heading("status", text="状态")
        tree.column("idx", width=56, anchor="center", stretch=False)
        # 给文件名一个足够的初始宽度；仍允许拖动表头分隔线继续放大/缩小。
        if mode in KIND_COLUMN_MODES:
            # 混合类型页签列更多，适当压缩各列，保证右侧按钮列完整显示
            tree.column("name", width=268, anchor="w", stretch=True)
            tree.column("kind", width=58, anchor="center", stretch=False)
            tree.column("size", width=80, anchor="center", stretch=False)
            tree.column("mtime", width=120, anchor="center", stretch=False)
            tree.column("copies", width=64, anchor="center", stretch=False)
            tree.column("status", width=100, anchor="center", stretch=False)
        else:
            tree.column("name", width=320, anchor="w", stretch=True)
            tree.column("size", width=92, anchor="center", stretch=False)
            tree.column("mtime", width=132, anchor="center", stretch=False)
            tree.column("copies", width=72, anchor="center", stretch=False)
            tree.column("status", width=130, anchor="center", stretch=False)
        # 异常文件行以红色状态列突出显示
        tree.tag_configure("bad", foreground="#c0392b")

        sb_y = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        sb_x = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side="right", fill="y")
        sb_x.pack(side="bottom", fill="x")
        tree.pack(side="left", fill="both", expand=True)

        # 双击"份数"单元格进入编辑 / 选中状态；右键弹出快捷菜单（粘贴等）
        tree.bind("<Double-1>", self._on_double_click)
        tree.bind("<Button-3>", self._show_context_menu)
        tree.bind("<<TreeviewSelect>>", self._on_select)
        # 表头手动拖拽调整列宽（命中分隔线 ±6px，横向滚动下坐标修正）
        self._setup_col_resize(tree, mode)

        btn_frame = ttk.Frame(tab)
        btn_frame.pack(side="left", fill="y", padx=(8, 8), pady=8)
        tab_btns = [
            ttk.Button(btn_frame, text="添加文件…", command=self._add_files),
            ttk.Button(btn_frame, text="移除选中", command=self._remove_selected),
            ttk.Button(btn_frame, text="清空列表", command=self._clear_list),
            ttk.Button(
                btn_frame, text="按文件夹排序",
                command=self._resort_all_views_by_folder,
            ),
            ttk.Button(btn_frame, text="打开所在文件夹", command=self._open_containing_folder),
            ttk.Button(btn_frame, text="打开打印队列", command=self._open_print_queue),
        ]
        for b in tab_btns:
            b.pack(fill="x", pady=2)

        self._views[mode]["tree"] = tree
        self._views[mode]["buttons"] = tab_btns

    def _save_column_width(self, key, width):
        self._column_widths[str(key)] = int(max(24, width))
        try:
            os.makedirs(os.path.dirname(self._column_pref_path), exist_ok=True)
            with open(self._column_pref_path, "w", encoding="utf-8") as _f:
                json.dump({"columns": self._column_widths}, _f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _setup_col_resize(self, tree, mode=None):
        """启用表头拖拽调整列宽。

        默认 Treeview 分隔线过细且易受高 DPI / 其它事件绑定干扰，这里提供
        自定义拖拽：命中列右分隔线 ±6px 即进入拖拽，横向滚动后坐标仍正确。
        仅当按下点位于表头且贴近分隔线时接管事件（return "break"），
        其余区域（选择行、双击编辑等）完全不受影响。
        """
        _st = {"col": None, "start_x": 0, "start_w": 0}

        # 恢复本模式上次拖动后的宽度；没有偏好时使用上面的默认值。
        for _c in tree["columns"]:
            _key = f"{mode or 'table'}:{_c}"
            _saved = self._column_widths.get(_key)
            if _saved:
                try:
                    tree.column(_c, width=int(_saved))
                except Exception:
                    pass

        def _col_right_x(col):
            total = 0
            target = None
            for c in tree["columns"]:
                try:
                    w = int(tree.column(c, "width"))
                except Exception:
                    w = 0
                total += w
                if c == col:
                    target = total
                    break
            if target is None:
                return None
            try:
                frac = tree.xview()[0]
            except Exception:
                frac = 0.0
            offset = int(frac * total) if total else 0
            return target - offset

        def _on_press(e):
            if tree.identify_region(e.x, e.y) != "heading":
                return
            col = tree.identify_column(e.x)
            if not col or col == "#0":
                return
            rx = _col_right_x(col)
            if rx is None:
                return
            if abs(e.x - rx) <= 6:
                _st["col"] = col
                _st["start_x"] = e.x
                _st["start_w"] = int(tree.column(col, "width"))
                try:
                    tree.configure(cursor="sb_h_double_arrow")
                except Exception:
                    pass
                return "break"

        def _on_drag(e):
            if _st["col"] is None:
                return
            delta = e.x - _st["start_x"]
            nw = max(24, _st["start_w"] + delta)
            tree.column(_st["col"], width=nw)
            return "break"

        def _on_release(e):
            active = _st["col"] is not None
            if active:
                try:
                    _name = tree.identify_column(e.x) or _st["col"]
                    # 保存正在拖动的列，而不是鼠标释放位置命中的列。
                    _name = _st["col"]
                    _col_name = tree["columns"][int(_name[1:]) - 1]
                    self._save_column_width(
                        f"{mode or 'table'}:{_col_name}",
                        int(tree.column(_col_name, "width")),
                    )
                except Exception:
                    pass
            _st["col"] = None
            try:
                tree.configure(cursor="")
            except Exception:
                pass
            return "break" if active else None

        def _on_motion(e):
            if _st["col"] is not None:
                return
            if tree.identify_region(e.x, e.y) != "heading":
                return
            col = tree.identify_column(e.x)
            rx = _col_right_x(col) if col and col != "#0" else None
            try:
                tree.configure(cursor="sb_h_double_arrow" if rx is not None and abs(e.x - rx) <= 6 else "")
            except Exception:
                pass

        tree.bind("<ButtonPress-1>", _on_press, add="+")
        tree.bind("<B1-Motion>", _on_drag, add="+")
        tree.bind("<ButtonRelease-1>", _on_release, add="+")
        tree.bind("<Motion>", _on_motion, add="+")

    def _on_mode_changed(self, event=None):
        """页签切换：更新当前模式并刷新列表，同时同步状态区提示，
        确保状态栏 / 进度提示与当前页签表格一致（不残留上一模式的提示）。"""
        old_mode = getattr(self, "mode", None)
        try:
            idx = self.notebook.index(self.notebook.select())
            if idx >= len(self.MODES):
                self._open_transfer_history()
                self.notebook.select(self.MODES.index(self.mode))
                return
            self.mode = self.MODES[idx]
        except Exception:
            return
        if not self._running and old_mode != self.mode:
            self._clear_page_status()
        self._cancel_edit()
        self._refresh_list()
        self._on_select()
        # 切换页签后：清空残留的扫描/打印状态，改为显示当前模式库统计，
        # 避免"提示已加入但当前表格为空"的误导
        if not self._running:
            self.status_label.configure(text="")
            _n = len(self._items())
            self.progress_label.configure(
                text=(
                    f"当前模式：{self._mode_title(self.mode)}"
                    + (f"，打印库 {_n} 个文件" if _n else "（打印库为空）")
                )
            )

    # 辅助：当前模式的打印库 / 去重集合 / 表格
    def _items(self):
        return self._views[self.mode]["items"]

    def _known(self):
        return self._views[self.mode]["known"]

    def _tree(self):
        return self._views[self.mode]["tree"]

    # ------------------------------------------------------------ 表格操作
    # 当前模式支持的扩展名（含点、小写）
    def _exts_for_mode(self, mode):
        return MODE_EXTS.get(mode, MODE_EXTS["mixed"])

    def _kind_of(self, path):
        """按扩展名判断文件类型（pdf/ppt/excel/word/image）。"""
        return _kind_for_ext(path)

    def _refresh_list(self):
        self._cancel_edit()
        tree = self._tree()
        if tree is None:
            return
        for iid in tree.get_children():
            tree.delete(iid)
        items = self._items()
        for i, item in enumerate(items):
            values = self._row_values(i, item)
            tag = ("bad",) if item.get("status") else ()
            tree.insert("", "end", iid=str(i), values=values, tags=tag)
        # The value is a percentage while printing; keep the scale stable
        # when the library is refreshed or files are added.
        self.progressbar.configure(maximum=100)
        self._update_count()
        self._update_all_copies_buttons()

    def _update_count(self):
        """实时刷新当前模式打印库总数标签（扫描逐条增 / 移除 / 清空均同步）。"""
        if getattr(self, "count_label", None) is not None:
            self.count_label.configure(text=f"打印库：{len(self._items())} 个文件")

    def _add_files(self):
        mode = self.mode
        title, ft = {
            "pdf": ("选择 PDF 文件", [("PDF 文件", "*.pdf"), ("所有文件", "*.*")]),
            "ppt": ("选择 PPT 文件", [("PPT 文件", "*.ppt *.pptx"), ("所有文件", "*.*")]),
            "excel": ("选择 Excel 文件", [("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")]),
            "other": ("选择 Word / 图片文件",
                      [("Word / 图片", "*.doc *.docx *.png *.jpg *.jpeg *.bmp"),
                       ("所有文件", "*.*")]),
            "all": ("选择所有支持的文件",
                    [("PDF/PPT/Excel/Word/图片",
                      "*.pdf *.ppt *.pptx *.xlsx *.xls *.doc *.docx *.png *.jpg *.jpeg *.bmp"),
                     ("所有文件", "*.*")]),
        }.get(mode, ("选择 PDF / PPT 文件",
                    [("支持文件", "*.pdf *.ppt *.pptx"), ("所有文件", "*.*")]))
        paths = filedialog.askopenfilenames(title=title, filetypes=ft)
        exts = self._exts_for_mode(mode)
        files = []
        for p in paths:
            p = os.path.normpath(p)
            if p.lower().endswith(exts) and os.path.isfile(p):
                files.append(p)
        added, dup, skipped_tmp = self._add_files_common(files)
        if added:
            self._refresh_list()
            self._start_validation(self.mode)
        if dup:
            self.status_label.configure(text=f"已跳过 {dup} 个重复文件")
        if skipped_tmp:
            self.status_label.configure(
                text=f"已跳过 {skipped_tmp} 个 Office 临时文件（~$ 开头）"
            )

    def _remove_selected(self):
        sel = list(self._tree().selection())
        if not sel:
            return
        self._cancel_edit()
        items = self._items()
        known = self._known()
        # 按 iid 升序删除，从后往前删索引；同步清理去重集合
        for iid in sorted(sel, key=int, reverse=True):
            idx = int(iid)
            key = os.path.normcase(items[idx]["path"])
            known.discard(key)
            del items[idx]
        self._refresh_list()

    def _clear_list(self):
        items = self._items()
        if items:
            self._cancel_edit()
            items.clear()
            self._known().clear()
            self._refresh_list()

    def _resort_view_by_folder(self, mode):
        """把某个页签的打印库按“文件夹顺序 + 文件名”重新排序。"""
        try:
            items = self._views[mode]["items"]
            if len(items) < 2:
                return False
            items.sort(
                key=functools.cmp_to_key(
                    lambda a, b: _compare_folder_paths(
                        a.get("path", ""), b.get("path", "")
                    )
                )
            )
            if mode == self.mode:
                self._refresh_list()
            return True
        except Exception:
            return False

    def _resort_all_views_by_folder(self):
        """按钮/右键：所有页签按文件夹内文件顺序重新排序。"""
        total = 0
        for mode in self.MODES:
            total += len(self._views[mode]["items"])
            self._resort_view_by_folder(mode)
        self._refresh_list()
        try:
            self.status_label.configure(
                text=f"已按文件夹顺序重排全部页签（共 {total} 个文件）"
            )
            self.progress_label.configure(
                text="排序完成：所有页签均按文件夹内文件顺序排列"
            )
        except Exception:
            pass
        return True

    def _open_containing_folder(self):
        """打开选中文件所在的文件夹，并在资源管理器中选中该文件。"""
        try:
            tree = self._tree()
            sel = list(tree.selection()) if tree is not None else []
        except Exception:
            sel = []
        if not sel:
            try:
                self.status_label.configure(text="请先在列表里选中一个文件，再打开所在文件夹")
            except Exception:
                pass
            return False
        try:
            idx = min(int(iid) for iid in sel)
        except Exception:
            idx = -1
        items = self._items()
        if idx < 0 or idx >= len(items):
            return False
        path = os.path.normpath(str(items[idx].get("path") or ""))
        if not path:
            return False
        folder = os.path.dirname(path)
        if not os.path.isdir(folder):
            try:
                self.status_label.configure(text=f"文件夹不存在：{folder}")
                messagebox.showwarning(
                    "打开文件夹失败",
                    f"文件所在文件夹不存在：\n{folder}\n\n"
                    "文件可能已被移动或删除。",
                    parent=self.root,
                )
            except Exception:
                pass
            return False
        try:
            if os.path.isfile(path):
                subprocess.Popen(["explorer", "/select,", path])
                self.status_label.configure(
                    text=f"已打开所在文件夹并选中：{os.path.basename(path)}"
                )
            else:
                os.startfile(folder)
                self.status_label.configure(
                    text=f"文件已不存在，已打开所在文件夹：{folder}"
                )
            return True
        except Exception as exc:
            try:
                os.startfile(folder)
                self.status_label.configure(text=f"已打开所在文件夹：{folder}")
                return True
            except Exception:
                try:
                    messagebox.showerror(
                        "打开文件夹失败",
                        f"无法打开文件夹：\n{folder}\n\n{exc}",
                        parent=self.root,
                    )
                except Exception:
                    pass
                return False

    def _clear_all_libraries(self, confirm=True):
        """清空全部页签（所有格式）的打印库。

        只移除列表条目，不删除磁盘上的原文件；操作前弹确认框显示各页签数量。
        返回 True 表示已清空 / 本来就是空的，False 表示取消或打印中不允许。
        """
        if self._running:
            self.status_label.configure(text="打印中不能清空打印库，请等打印结束")
            return False
        total = sum(len(self._views[m]["items"]) for m in self.MODES)
        if total == 0:
            self.status_label.configure(text="所有打印库已经是空的")
            return True
        counts = "、".join(
            f"{self._mode_title(m)} {len(self._views[m]['items'])} 个"
            for m in self.MODES
            if self._views[m]["items"]
        )
        if confirm and not messagebox.askyesno(
            "全部清空",
            "确定要清空所有页签的打印库吗？\n\n"
            f"{counts}\n共 {total} 个文件\n\n"
            "此操作只清空列表，不会删除磁盘上的原文件。",
            parent=self.root,
        ):
            return False
        self._cancel_edit()
        for mode in self.MODES:
            view = self._views[mode]
            view["items"].clear()
            view["known"].clear()
            tree = view["tree"]
            if tree is not None:
                try:
                    tree.delete(*tree.get_children())
                except Exception:
                    pass
        # 刷新当前页签的计数 / 份数按钮状态，并清理进度区
        self._refresh_list()
        self._on_select()
        self._update_count()
        try:
            self._clear_page_status()
        except Exception:
            pass
        self.status_label.configure(text=f"已清空全部打印库（共 {total} 个文件）")
        return True

    def _on_drop(self, event):
        paths = parse_drop_data(event.data)
        self._handle_dropped_paths(paths)

    def _handle_dropped_paths(self, paths):
        """处理拖入的路径：压缩包后台解压到「所有格式混合」；匹配当前模式的
        文件直接加入；文件夹后台递归扫描。"""
        paths = [os.path.normpath(str(p)) for p in (paths or []) if p]
        archives = [
            p for p in paths
            if _is_archive_path(p) and os.path.isfile(p)
        ]
        if archives:
            self._start_archive_import(archives)
            paths = [p for p in paths if p not in archives]
        exts = self._exts_for_mode(self.mode)
        files, folders, skipped = [], [], []
        for p in paths:
            if os.path.isdir(p):
                folders.append(p)
            elif p.lower().endswith(exts) and os.path.isfile(p):
                files.append(p)
            else:
                skipped.append(os.path.basename(p) if p else "(空)")
        if files:
            added, dup, skipped_tmp = self._add_files_common(
                files, sort_by_folder=True
            )
            if added:
                self._refresh_list()
                self._start_validation(self.mode)
            if dup:
                self.status_label.configure(text=f"已跳过 {dup} 个重复文件")
            if skipped_tmp:
                self.status_label.configure(
                    text=f"已跳过 {skipped_tmp} 个 Office 临时文件（~$ 开头）"
                )
        for folder in folders:
            self._scan_folder(folder)
        if skipped:
            kind_txt = self._mode_title(self.mode).replace(" 批量打印", "")
            messagebox.showwarning(
                "已忽略不支持的文件",
                f"以下条目不是当前「{kind_txt}」页签支持的文件，已忽略：\n\n"
                + "\n".join(skipped),
            )

    # 模式显示名（状态栏 / 进度提示 / 页签切换提示复用）
    _MODE_TITLES = {
        "pdf": "PDF 批量打印",
        "ppt": "PPT 批量打印",
        "excel": "Excel 批量打印",
        "other": "其他格式（Word/图片）",
        "mixed": "PDF+PPT 混合",
        "all": "所有格式混合",
    }

    def _mode_title(self, mode):
        return self._MODE_TITLES.get(mode, mode)

    def _add_files_common(self, files, mode=None, archive_keys=None,
                          sort_by_folder=True):
        """按路径去重加入指定模式（默认当前模式）的打印库（kind 由扩展名推断）；
        读取文件大小与最后修改时间供列表展示；
        返回 (新增数, 重复跳过数, 临时文件跳过数)。mode 显式传入时写入该模式库，
        保证后台扫描结果不因用户切换页签而写错库或丢失。
        archive_keys 与 files 一一对应，用于压缩包内文件去重（重复粘贴同一压缩包）。"""
        if mode is None:
            mode = self.mode
        added, dup, skipped_tmp = 0, 0, 0
        view = self._views[mode]
        items = view["items"]
        known = view["known"]
        existing_archive_keys = {
            it.get("archive_key") for it in items if it.get("archive_key")
        }
        for pos, p in enumerate(files):
            akey = ""
            if archive_keys is not None and pos < len(archive_keys):
                akey = archive_keys[pos] or ""
            if akey and akey in existing_archive_keys:
                dup += 1
                continue
            key = os.path.normcase(p)
            if key in known:
                dup += 1
                continue
            base = os.path.basename(p)
            if base.startswith("~$"):
                # Office 临时锁定文件不应入库（兜底防御，正常已由扫描过滤）
                skipped_tmp += 1
                continue
            known.add(key)
            size, mtime = None, None
            try:
                st = os.stat(p)
                size, mtime = st.st_size, st.st_mtime
            except Exception:
                size, mtime = None, None
            item = {
                "path": p,
                "kind": self._kind_of(p),
                "copies": 1,
                "size": size,
                "mtime": mtime,
                "status": "",
            }
            if akey:
                item["archive_key"] = akey
                existing_archive_keys.add(akey)
            items.append(item)
            added += 1
        if sort_by_folder and len(items) >= 2:
            try:
                items.sort(
                    key=functools.cmp_to_key(
                        lambda a, b: _compare_folder_paths(
                            a.get("path", ""), b.get("path", "")
                        )
                    )
                )
            except Exception:
                pass
        return added, dup, skipped_tmp

    # ------------------------------------------------------ 粘贴 / 智能导入
    def _clipboard_file_paths(self):
        """读取剪贴板中复制的文件/文件夹路径（资源管理器复制为 CF_HDROP）。

        优先用 pywin32 读 CF_HDROP；没有 pywin32 或剪贴板只有文本时，
        退化为按文本路径解析（每行一个路径 / 带引号路径）。
        """
        paths = []
        try:
            import win32clipboard
            import win32con
            if win32clipboard.IsClipboardFormatAvailable(win32con.CF_HDROP):
                win32clipboard.OpenClipboard()
                try:
                    data = win32clipboard.GetClipboardData(win32con.CF_HDROP)
                finally:
                    win32clipboard.CloseClipboard()
                if isinstance(data, (list, tuple)):
                    paths = [str(x) for x in data]
                elif data:
                    paths = [str(data)]
        except Exception:
            paths = []
        if not paths:
            try:
                text = self.root.clipboard_get()
            except Exception:
                text = ""
            if text:
                candidates = parse_drop_data(text.strip())
                if len(candidates) == 1 and "\n" in text:
                    candidates = [x.strip() for x in text.splitlines() if x.strip()]
                for p in candidates:
                    if os.path.exists(p):
                        paths.append(p)
        return [p for p in paths if p]

    def _paste_files(self):
        """Ctrl+V / 「粘贴文件」按钮 / 右键菜单：把剪贴板文件粘贴进打印库。

        文件按类型自动加入对应页签，并自动切换到该格式的页签（不再弹询问框）。
        """
        if self._running:
            self.status_label.configure(text="打印中不能粘贴文件，请等打印结束")
            return
        paths = self._clipboard_file_paths()
        if not paths:
            self.status_label.configure(
                text="剪贴板中没有文件：请先在资源管理器里复制文件或文件夹，再按 Ctrl+V"
            )
            return
        self._import_paths_smart(paths, jump=True, source="粘贴")

    # ------------------------------------------------------ 压缩包导入
    def _start_archive_import(self, archives):
        """后台解压压缩包（只解一层），支持的文件优先加入「所有格式混合」。"""
        archives = [p for p in archives if p]
        if not archives:
            return
        if self._running:
            try:
                self.status_label.configure(text="打印中不能导入压缩包，请等打印结束")
            except Exception:
                pass
            return
        try:
            self.status_label.configure(text="正在解压压缩包，请稍候…")
            self.progress_label.configure(
                text="正在识别压缩包内支持的文件（ZIP 内置；7z/RAR 需安装 7-Zip）"
            )
        except Exception:
            pass
        threading.Thread(
            target=self._archive_worker, args=(list(archives),), daemon=True
        ).start()

    def _archive_worker(self, archives):
        all_files, all_keys = [], []
        unsupported, nested, errors, failures, temp_dirs = 0, [], [], [], []
        for path in archives:
            try:
                result = _extract_archive_files(path)
            except Exception as exc:
                failures.append(f"• {os.path.basename(path)}：解压过程异常：{exc}")
                continue
            temp_dir = result.get("temp_dir") or ""
            if result.get("error"):
                failures.append(f"• {os.path.basename(path)}：{result['error']}")
                if temp_dir:
                    shutil.rmtree(temp_dir, ignore_errors=True)
                continue
            if temp_dir:
                temp_dirs.append(temp_dir)
            archive_id = os.path.normcase(os.path.abspath(path))
            for file_path in result.get("files") or []:
                try:
                    rel = os.path.relpath(file_path, temp_dir)
                except Exception:
                    rel = os.path.basename(file_path)
                all_files.append(file_path)
                all_keys.append(archive_id + "|" + rel)
            unsupported += int(result.get("unsupported") or 0)
            for name in result.get("nested") or []:
                nested.append(f"{os.path.basename(path)} → {name}")
            for msg in result.get("errors") or []:
                errors.append(f"{os.path.basename(path)} → {msg}")
        try:
            self._msg_q.put(("archive_done", {
                "files": all_files,
                "keys": all_keys,
                "unsupported": unsupported,
                "nested": nested,
                "errors": errors,
                "failures": failures,
                "temp_dirs": temp_dirs,
                "archives": archives,
            }))
        except Exception:
            pass

    def _handle_archive_done(self, payload):
        """主线程处理压缩包解压结果：入库、提示、弹窗报警。"""
        files = list(payload.get("files") or [])
        keys = list(payload.get("keys") or [])
        unsupported = int(payload.get("unsupported") or 0)
        nested = list(payload.get("nested") or [])
        errors = list(payload.get("errors") or [])
        failures = list(payload.get("failures") or [])
        temp_dirs = list(payload.get("temp_dirs") or [])
        for folder in temp_dirs:
            if folder and folder not in self._archive_temp_dirs:
                self._archive_temp_dirs.append(folder)

        if files:
            added, dup, _tmp = self._add_files_common(
                files, "all", archive_keys=keys, sort_by_folder=True
            )
            if added:
                if self.mode == "all":
                    try:
                        self._refresh_list()
                        self._start_validation("all")
                    except Exception:
                        pass
                elif not self._running:
                    try:
                        self._switch_to_mode("all")
                    except Exception:
                        pass
            bits = [
                f"{added} 个文件已加入「所有格式混合」页签"
                if added else "新增 0 个文件"
            ]
            if dup:
                bits.append(f"重复跳过 {dup} 个")
            if unsupported:
                bits.append(f"忽略不支持 {unsupported} 个")
            if nested:
                bits.append(f"跳过嵌套压缩包 {len(nested)} 个")
            if errors:
                bits.append(f"解压异常 {len(errors)} 个")
            message = "压缩包导入：" + "，".join(bits)
        else:
            bits = []
            if unsupported:
                bits.append(f"忽略不支持文件 {unsupported} 个")
            message = "压缩包导入：没有找到支持的文件"
            if bits:
                message += "（" + "，".join(bits) + "）"
        try:
            self.status_label.configure(text=message)
            self.progress_label.configure(text=message)
        except Exception:
            pass
        # 自动切换页签会触发 <<NotebookTabChanged>> 清空状态栏，稍后恢复提示
        if files and not self._running:
            def _restore_archive_msg(_msg=message):
                try:
                    if not self._running:
                        self.status_label.configure(text=_msg)
                        self.progress_label.configure(text=_msg)
                except Exception:
                    pass
            try:
                self.root.after(120, _restore_archive_msg)
            except Exception:
                pass

        # 多层压缩包 / 解压异常 / 整包失败：弹窗说明
        if failures:
            messagebox.showerror(
                "压缩包导入失败",
                "以下压缩包无法导入：\n\n" + "\n\n".join(failures[:8]),
                parent=self.root,
            )
        if nested:
            preview = "\n".join(f"• {x}" for x in nested[:20])
            if len(nested) > 20:
                preview += f"\n…（共 {len(nested)} 个）"
            messagebox.showwarning(
                "压缩包内还有压缩包",
                "检测到压缩包内还有压缩包，本工具只解压一层，"
                "内层压缩包已跳过：\n\n" + preview,
                parent=self.root,
            )
        if errors:
            preview = "\n".join(f"• {x}" for x in errors[:15])
            if len(errors) > 15:
                preview += f"\n…（共 {len(errors)} 个）"
            messagebox.showwarning(
                "压缩包部分文件未解压",
                "以下文件未能解压或被跳过：\n\n" + preview,
                parent=self.root,
            )
        if not files and not failures:
            messagebox.showinfo(
                "压缩包内没有支持的文件",
                "已检查压缩包，但没有找到支持的格式。\n\n"
                "支持格式：PDF、PPT、Excel、Word、图片（.png/.jpg/.jpeg/.bmp）。\n"
                f"已忽略不支持的文件：{unsupported} 个。",
                parent=self.root,
            )

    def _cleanup_archive_temp_dirs(self):
        """关闭软件时清理本次解压用的临时目录。"""
        for folder in list(getattr(self, "_archive_temp_dirs", [])):
            try:
                shutil.rmtree(folder, ignore_errors=True)
            except Exception:
                pass
        self._archive_temp_dirs = []

    @staticmethod
    def _cleanup_stale_archive_dirs(max_age_days=7):
        """启动时清理以前崩溃/异常退出留下的旧解压目录（默认 7 天前）。"""
        try:
            if not os.path.isdir(ARCHIVE_TEMP_ROOT):
                return
            now = time.time()
            for name in os.listdir(ARCHIVE_TEMP_ROOT):
                full = os.path.join(ARCHIVE_TEMP_ROOT, name)
                try:
                    if os.path.isdir(full) and (
                        now - os.path.getmtime(full) > max_age_days * 86400
                    ):
                        shutil.rmtree(full, ignore_errors=True)
                except Exception:
                    pass
        except Exception:
            pass

    def _open_archive_temp_dir(self):
        """打开压缩包解压临时目录。"""
        try:
            os.makedirs(ARCHIVE_TEMP_ROOT, exist_ok=True)
        except Exception:
            pass
        if not os.path.isdir(ARCHIVE_TEMP_ROOT):
            try:
                messagebox.showwarning(
                    "临时目录不存在",
                    f"无法创建或找到临时目录：\n{ARCHIVE_TEMP_ROOT}",
                    parent=self.root,
                )
            except Exception:
                pass
            return False
        try:
            os.startfile(ARCHIVE_TEMP_ROOT)
            self.status_label.configure(text=f"已打开临时目录：{ARCHIVE_TEMP_ROOT}")
            return True
        except Exception:
            try:
                subprocess.Popen(["explorer", ARCHIVE_TEMP_ROOT])
                self.status_label.configure(text=f"已打开临时目录：{ARCHIVE_TEMP_ROOT}")
                return True
            except Exception as exc:
                try:
                    messagebox.showerror(
                        "打开临时目录失败",
                        f"无法打开：\n{ARCHIVE_TEMP_ROOT}\n\n{exc}",
                        parent=self.root,
                    )
                except Exception:
                    pass
                return False

    @staticmethod
    def _archive_dir_stats(path):
        """统计压缩包临时目录里的文件数与总大小（字节）。"""
        total_bytes, total_files = 0, 0
        try:
            if not os.path.isdir(path):
                return 0, 0
            for root, _dirs, files in os.walk(path):
                for name in files:
                    try:
                        total_bytes += os.path.getsize(os.path.join(root, name))
                        total_files += 1
                    except Exception:
                        pass
        except Exception:
            pass
        return total_bytes, total_files

    def _clean_archive_temp_files_ui(self):
        """清理压缩包临时文件按钮：删除解压目录，同时移除打印库中来自压缩包的条目。"""
        if self._running:
            try:
                messagebox.showwarning(
                    "打印中",
                    "正在打印，暂时不能清理临时文件。\n"
                    "请等打印结束后再清理。",
                    parent=self.root,
                )
            except Exception:
                pass
            return False
        total_bytes, file_count = self._archive_dir_stats(ARCHIVE_TEMP_ROOT)
        archive_item_count = sum(
            1
            for mode in self.MODES
            for item in self._views[mode]["items"]
            if item.get("archive_key")
        )
        if total_bytes == 0 and file_count == 0 and archive_item_count == 0:
            try:
                self.status_label.configure(text="没有压缩包临时文件需要清理")
            except Exception:
                pass
            return True
        detail = (
            f"临时目录：{ARCHIVE_TEMP_ROOT}\n"
            f"共 {file_count} 个文件，约 {total_bytes / 1024 / 1024:.1f} MB"
        )
        if archive_item_count:
            detail += f"\n打印库中来自压缩包的 {archive_item_count} 个文件也会一起移除"
        try:
            if not messagebox.askyesno(
                "清理临时文件",
                "确定清理压缩包解压产生的临时文件吗？\n\n"
                + detail
                + "\n\n清理后如需再次打印这些文件，请重新粘贴压缩包。",
                parent=self.root,
            ):
                return False
        except Exception:
            return False
        removed_items = 0
        for mode in self.MODES:
            view = self._views[mode]
            keep = []
            for item in view["items"]:
                if item.get("archive_key"):
                    removed_items += 1
                else:
                    keep.append(item)
            view["items"][:] = keep
            view["known"].clear()
            for item in keep:
                try:
                    view["known"].add(os.path.normcase(item["path"]))
                except Exception:
                    pass
        try:
            shutil.rmtree(ARCHIVE_TEMP_ROOT, ignore_errors=True)
        except Exception:
            pass
        self._archive_temp_dirs = []
        self._refresh_list()
        self._on_select()
        self._update_count()
        try:
            self.status_label.configure(
                text=(
                    f"已清理临时文件：删除 {file_count} 个文件"
                    + (f"，并从打印库移除 {removed_items} 个压缩包文件"
                       if removed_items else "")
                )
            )
            self.progress_label.configure(text="临时文件已清理")
        except Exception:
            pass
        return True

    def _switch_to_mode(self, mode):
        """切换到指定模式页签（粘贴自动跳转、跨页签导入时使用）。"""
        try:
            idx = self.MODES.index(mode)
        except ValueError:
            return
        if mode == self.mode:
            self._refresh_list()
            self._on_select()
            return
        try:
            self.notebook.select(idx)
            self._on_mode_changed()
        except Exception:
            return

    def _add_folder(self):
        """右键菜单 / 快捷操作：选择文件夹并递归扫描加入当前页签。"""
        if self._running:
            self.status_label.configure(text="打印中不能添加文件夹，请等打印结束")
            return
        folder = filedialog.askdirectory(
            title="选择要加入当前打印库的文件夹", mustexist=True
        )
        if folder:
            self._scan_folder(folder)

    def _create_context_menu(self):
        """创建打印库表格的右键菜单（粘贴 / 添加 / 打开所在文件夹 / 清空）。"""
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="粘贴文件 / 文件夹（Ctrl+V）", command=self._paste_files)
        menu.add_separator()
        menu.add_command(label="添加文件…", command=self._add_files)
        menu.add_command(label="添加文件夹…", command=self._add_folder)
        menu.add_command(
            label="打开文件所在文件夹", command=self._open_containing_folder
        )
        menu.add_command(
            label="按文件夹顺序重新排序（所有页签）",
            command=self._resort_all_views_by_folder,
        )
        menu.add_separator()
        menu.add_command(label="清空列表（当前页签）", command=self._clear_list)
        menu.add_command(label="全部清空（所有页签）", command=self._clear_all_libraries)
        return menu

    def _get_context_menu(self):
        """返回常驻右键菜单（同一个实例复用）。

        注意：不能每次右键都新建菜单、然后在 tk_popup 之后立刻 destroy——
        Windows 下 tk_popup 会立即返回，菜单对象被销毁后原生菜单还留在屏幕上，
        但菜单项已经没有对应的 Tcl 命令，点了“没有反应”。因此这里保持一个
        常驻菜单对象，只在需要时改状态/复用，由 Tk 在关闭时统一回收。
        """
        menu = getattr(self, "_context_menu", None)
        try:
            if menu is not None and menu.winfo_exists():
                return menu
        except Exception:
            pass
        self._context_menu = self._create_context_menu()
        return self._context_menu

    def _show_context_menu(self, event):
        """在打印库表格上右键弹出菜单（右键所在行会顺手选中）。"""
        try:
            tree = event.widget
            iid = tree.identify_row(event.y)
            if iid and iid not in tree.selection():
                tree.selection_set(iid)
                tree.focus(iid)
            self._on_select()
        except Exception:
            pass
        menu = self._get_context_menu()
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass

    def _import_paths_smart(self, paths, jump=True, source="粘贴"):
        """把一批路径按文件类型智能加入对应页签，并（可选）自动跳到对应页签。

        返回 (新增总数, {模式: 新增数}, 未加入列表, 重复跳过数)。
        - 文件按扩展名自动分配到 PDF/PPT/混合/Excel/其他格式页签；
        - 文件夹递归扫描后同样按类型分配；
        - jump=True：若当前页签没有可加入的文件，自动切换到目标格式页签。
        """
        if self._running:
            self.status_label.configure(text="打印中不能导入文件，请等打印结束")
            return 0, {}, list(paths or []), 0
        # 压缩包单独走后台解压（只解一层），解出文件优先放入「所有格式混合」
        archives, normal_paths = [], []
        for raw in paths or []:
            try:
                p = os.path.normpath(str(raw))
            except Exception:
                continue
            if _is_archive_path(p) and os.path.isfile(p):
                archives.append(p)
            else:
                normal_paths.append(raw)
        if archives:
            self._start_archive_import(archives)
            if not normal_paths:
                try:
                    self.status_label.configure(
                        text="正在后台解压压缩包，完成后会自动加入「所有格式混合」页签…"
                    )
                except Exception:
                    pass
                return 0, {}, [], 0
        ordered = []   # [(路径, 目标页签)]，保留原始/扫描顺序
        skipped = []
        folder_files = []
        for raw in normal_paths:
            try:
                p = os.path.normpath(str(raw))
            except Exception:
                continue
            if not p:
                continue
            if os.path.isdir(p):
                # 文件夹递归扫描，然后和普通文件一样按类型分配页签
                try:
                    folder_files.extend(self._iter_files_sorted(p, SUPPORTED_EXTS))
                except Exception:
                    skipped.append(os.path.basename(p) or p)
                continue
            if not os.path.isfile(p):
                skipped.append(os.path.basename(p) or p)
                continue
            mode = _mode_for_path(p)
            if not mode:
                skipped.append(os.path.basename(p) or p)
                continue
            ordered.append((p, mode))
        for p in folder_files:
            mode = _mode_for_path(p)
            if not mode:
                skipped.append(os.path.basename(p) or p)
                continue
            ordered.append((p, mode))

        if self.mode == "all":
            # 在“所有格式混合”页签里粘贴/粘贴文件夹：全部留在本页签，保持顺序
            groups = {"all": [p for p, _m in ordered]} if ordered else {}
        else:
            groups = {}
            for p, mode in ordered:
                groups.setdefault(mode, []).append(p)

        total_added = 0
        per_mode = {}
        dup_total = 0
        tmp_total = 0
        for mode, files in groups.items():
            added, dup, tmp = self._add_files_common(
                files, mode, sort_by_folder=True
            )
            per_mode[mode] = added
            total_added += added
            dup_total += dup
            tmp_total += tmp
            if added and mode == self.mode:
                self._refresh_list()
                self._start_validation(mode)

        # 自动跳到“粘贴进来的格式”对应页签：
        # 当前页签有加入的文件就留在当前页签，否则跳到第一个有新增的页签。
        jumped = None
        if jump and total_added:
            candidates = [m for m in groups if per_mode.get(m)]
            target = self.mode if self.mode in candidates else (
                candidates[0] if candidates else None
            )
            if target and target != self.mode:
                self._switch_to_mode(target)
                jumped = target

        parts = []
        if jumped:
            parts.append(f"已自动切换到「{self._mode_title(jumped)}」页签")
        if total_added:
            detail = "、".join(
                f"{self._mode_title(m)} +{n}" for m, n in per_mode.items() if n
            )
            parts.append(f"{source}成功：已加入 {total_added} 个文件（{detail}）")
        if dup_total:
            parts.append(f"重复跳过 {dup_total} 个")
        if tmp_total:
            parts.append(f"Office 临时文件跳过 {tmp_total} 个")
        if skipped:
            parts.append(f"不支持/未加入 {len(skipped)} 个")
        if not parts:
            parts.append(f"{source}：没有可加入的文件")
        message = "；".join(parts)
        try:
            self.status_label.configure(text=message)
        except Exception:
            pass
        if jumped:
            # 切页签会触发 <<NotebookTabChanged>> 清空状态栏，这里稍后恢复提示
            def _restore(_msg=message):
                try:
                    if not self._running:
                        self.status_label.configure(text=_msg)
                except Exception:
                    pass
            try:
                self.root.after(80, _restore)
            except Exception:
                pass
        if skipped and source == "粘贴":
            preview = "\n".join(skipped[:20])
            if len(skipped) > 20:
                preview += f"\n…（共 {len(skipped)} 个）"
            messagebox.showwarning(
                "部分文件未加入",
                "以下文件不是本工具支持的类型（PDF/PPT/Excel/Word/图片），已忽略：\n\n"
                + preview,
                parent=self.root,
            )
        return total_added, per_mode, skipped, dup_total

    # ------------------------------------------------------ 蓝牙接收手机文件
    @staticmethod
    def _bluetooth_folders():
        """返回可能的蓝牙接收目录（只返回存在的目录，去重）。"""
        home = os.environ.get("USERPROFILE") or os.path.expanduser("~")
        docs = os.path.join(home, "Documents")
        candidates = [
            os.path.join(docs, "Bluetooth Exchange Folder"),
            os.path.join(home, "Downloads"),
            os.path.join(home, "Desktop"),
            docs,
        ]
        onedrive = os.environ.get("OneDrive")
        if onedrive:
            candidates.append(os.path.join(onedrive, "Documents", "Bluetooth Exchange Folder"))
        result, seen = [], set()
        for path in candidates:
            try:
                key = os.path.normcase(os.path.abspath(path))
            except Exception:
                continue
            if key in seen:
                continue
            seen.add(key)
            if os.path.isdir(path):
                result.append(path)
        return result

    @staticmethod
    def _fsquirt_path():
        return os.path.join(
            os.environ.get("WINDIR", r"C:\Windows"), "System32", "fsquirt.exe"
        )

    @staticmethod
    def _bt_ignore_name(name):
        """蓝牙监视时忽略的系统/临时噪声文件（避免误报格式不支持）。"""
        low = name.lower()
        if name.startswith(".") or name.startswith("~$"):
            return True
        if low in ("desktop.ini", "thumbs.db", "iconcache.db"):
            return True
        return os.path.splitext(low)[1] in (
            ".tmp", ".temp", ".crdownload", ".part", ".partial", ".download",
        )

    @staticmethod
    def _open_windows_bluetooth_settings():
        """打开 Windows 蓝牙设置页（兼容 Win10/11，供手动开关/配对）。"""
        for target in ("ms-settings:bluetooth", "bthprops.cpl"):
            try:
                os.startfile(target)
                return True
            except Exception:
                pass
            try:
                subprocess.Popen(
                    ["cmd", "/c", "start", "", target],
                    close_fds=True,
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                return True
            except Exception:
                continue
        return False

    def _on_open_bluetooth(self):
        """“打开/关闭蓝牙”同一个按钮：蓝牙关时点它打开，开时点它关闭。"""
        if getattr(self, "_bt_open_busy", False):
            return
        _text, on = _bluetooth_state_text()
        target_on = not on
        if on and getattr(self, "_bt_receive_on", False):
            # 关闭蓝牙前先停止蓝牙文件接收
            try:
                self._stop_bluetooth_receive()
                self.bt_receive_var.set(False)
            except Exception:
                pass
        self._bt_open_busy = True
        self._bt_busy_target_on = target_on
        try:
            self.btn_bt_on.configure(
                text="正在关闭…" if on else "正在打开…", state="disabled"
            )
            self.status_label.configure(
                text="正在关闭本机蓝牙，请稍候…" if on
                else "正在打开本机蓝牙，请稍候…"
            )
        except Exception:
            pass

        def _worker():
            result = False
            try:
                result = _set_bluetooth_radio_state(target_on)
            finally:
                try:
                    self._msg_q.put(("bt_toggle_result", bool(target_on), bool(result)))
                except Exception:
                    pass

        try:
            threading.Thread(target=_worker, daemon=True).start()
        except Exception:
            try:
                result = _set_bluetooth_radio_state(target_on)
            except Exception:
                result = False
            self._handle_message(("bt_toggle_result", bool(target_on), bool(result)))

    def _on_bt_receive_toggle(self):
        """界面“接收手机蓝牙文件”开关回调。"""
        if bool(self.bt_receive_var.get()):
            if not self._start_bluetooth_receive():
                try:
                    self.bt_receive_var.set(False)
                except Exception:
                    pass
        else:
            self._stop_bluetooth_receive()

    def _start_bluetooth_receive(self):
        """打开本软件蓝牙文件接收：启动系统接收向导 + 自动监视接收目录。"""
        if self._bt_receive_on:
            return True
        if self._running:
            messagebox.showwarning(
                "打印中",
                "正在打印，暂时不能启动蓝牙文件接收。\n"
                "请等打印结束后再打开“接收手机蓝牙文件”。",
                parent=self.root,
            )
            return False
        text, radio_on = _bluetooth_state_text()
        if not radio_on:
            messagebox.showwarning(
                "蓝牙未开启",
                f"{text}\n\n请先在 Windows「设置 → 蓝牙和其他设备」中打开蓝牙，"
                "并让手机与电脑完成配对，再勾选“接收手机蓝牙文件（自动入库）”。",
                parent=self.root,
            )
            return False
        fsq = self._fsquirt_path()
        if not os.path.isfile(fsq):
            messagebox.showerror(
                "蓝牙接收不可用",
                "未找到 Windows 蓝牙文件接收程序（fsquirt.exe）。\n\n"
                "请确认系统蓝牙组件完整；也可以先用数据线/U盘拷文件后拖入本工具。",
                parent=self.root,
            )
            return False
        try:
            self._bt_receiver_proc = subprocess.Popen(
                [fsq, "-Receive"],
                close_fds=True,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except Exception:
            try:
                os.startfile(fsq)
                self._bt_receiver_proc = None
            except Exception as exc:
                messagebox.showerror(
                    "蓝牙接收失败",
                    f"无法启动蓝牙文件接收程序：{exc}",
                    parent=self.root,
                )
                return False
        self._bt_receive_on = True
        self._bt_lost_notified = False
        self._start_bluetooth_watch(self._bluetooth_folders())
        try:
            self.status_label.configure(
                text="蓝牙文件接收已开启：手机发送文件后会自动加入「所有格式混合」打印库"
            )
            self.progress_label.configure(
                text="蓝牙文件接收已开启：请用手机通过蓝牙发送文件"
            )
        except Exception:
            pass
        return True

    def _stop_bluetooth_receive(self):
        """关闭蓝牙文件接收：停止监视并关闭本软件打开的接收向导。"""
        self._bt_receive_on = False
        self._bt_lost_notified = True
        self._stop_bluetooth_watch()
        proc = getattr(self, "_bt_receiver_proc", None)
        self._bt_receiver_proc = None
        if proc is not None:
            try:
                if proc.poll() is None:
                    self._close_window_by_pid(proc.pid)
                    time.sleep(0.3)
                    if proc.poll() is None:
                        proc.terminate()
            except Exception:
                pass
        try:
            self.status_label.configure(text="蓝牙文件接收已关闭")
        except Exception:
            pass

    def _on_close_window(self):
        """关闭主窗口：先停止蓝牙接收，并清理压缩包解压临时目录。"""
        try:
            if getattr(self, "_bt_receive_on", False):
                self._stop_bluetooth_receive()
        except Exception:
            pass
        try:
            self._cleanup_archive_temp_dirs()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    @staticmethod
    def _close_window_by_pid(pid):
        """向指定进程的可见窗口发送 WM_CLOSE（用于关闭 fsquirt 接收向导）。"""
        try:
            import win32gui
            import win32con
            import win32process

            def _visit(hwnd, _):
                try:
                    if not win32gui.IsWindowVisible(hwnd):
                        return True
                    _, wpid = win32process.GetWindowThreadProcessId(hwnd)
                    if wpid == pid:
                        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                except Exception:
                    pass
                return True

            win32gui.EnumWindows(_visit, None)
        except Exception:
            pass

    def _bt_state_loop(self):
        """后台轮询蓝牙开关状态与已连接设备，变化时通知主线程刷新标签。"""
        while True:
            try:
                text, on = _bluetooth_state_text()
            except Exception:
                text, on = "蓝牙：状态未知", False
            devices = []
            if on:
                try:
                    devices = _bluetooth_connected_devices()
                except Exception:
                    devices = []
            if devices:
                device_text = "已连接蓝牙：" + "、".join(
                    f"{name}（{kind}）" for name, kind in devices
                )
            elif on:
                device_text = "已连接蓝牙：无"
            else:
                device_text = "已连接蓝牙：无（蓝牙未开启）"
            if text != self._bt_state_last or device_text != self._bt_device_last:
                self._bt_state_last = text
                self._bt_device_last = device_text
                try:
                    self._msg_q.put(("bt_state", text, bool(on), device_text))
                except Exception:
                    pass
            if not on and getattr(self, "_bt_receive_on", False):
                if not getattr(self, "_bt_lost_notified", False):
                    self._bt_lost_notified = True
                    try:
                        self._msg_q.put(("bt_receive_lost",))
                    except Exception:
                        pass
            elif on:
                self._bt_lost_notified = False
            time.sleep(2.5)

    def _bt_marquee_tick(self):
        """已连接蓝牙名称过长时，在固定宽度标签里横向循环滚动显示。"""
        try:
            full = getattr(self, "_bt_device_full_text", "") or ""
            label = self.bt_device_label
            if full != getattr(self, "_bt_marquee_rendered", None):
                self._bt_marquee_rendered = full
                self._bt_marquee_index = 0
            try:
                import tkinter.font as tkfont
                font = tkfont.nametofont("TkDefaultFont")
                text_w = font.measure(full)
            except Exception:
                text_w = len(full) * 8
            avail = max(140, label.winfo_width() - 8)
            if text_w <= avail or len(full) <= 6:
                if label.cget("text") != full:
                    label.configure(text=full)
            else:
                total = len(full)
                k = int(getattr(self, "_bt_marquee_index", 0)) % (total + 6)
                disp = (full + "      ") * 2
                label.configure(text=disp[k:])
                self._bt_marquee_index = k + 1
        except Exception:
            pass
        finally:
            try:
                self.root.after(280, self._bt_marquee_tick)
            except Exception:
                pass

    def _start_bluetooth_watch(self, folders):
        """启动后台线程监视蓝牙接收目录，文件写入稳定后自动识别。"""
        self._stop_bluetooth_watch()
        self._bt_imported = set()
        try:
            for folder in folders:
                for name in os.listdir(folder):
                    self._bt_imported.add(os.path.normcase(os.path.join(folder, name)))
        except OSError:
            pass
        stop_event = threading.Event()
        self._bt_stop_event = stop_event
        self._bt_watch_since = time.time() - 2.0
        thread = threading.Thread(
            target=self._bluetooth_watch_loop,
            args=(stop_event, list(folders), self._bt_watch_since),
            daemon=True,
        )
        self._bt_thread = thread
        thread.start()

    def _stop_bluetooth_watch(self):
        if getattr(self, "_bt_stop_event", None) is not None:
            try:
                self._bt_stop_event.set()
            except Exception:
                pass
        self._bt_stop_event = None
        self._bt_thread = None

    def _bluetooth_watch_loop(self, stop_event, folders, since):
        """轮询接收目录：识别新文件，支持的自动入库，不支持的弹窗说明原因。"""
        pending = {}
        while not stop_event.is_set():
            supported, unsupported = [], []
            for folder in folders:
                try:
                    names = _sort_names_like_explorer(os.listdir(folder))
                except OSError:
                    continue
                for name in names:
                    if stop_event.is_set():
                        return
                    if self._bt_ignore_name(name):
                        continue
                    full = os.path.join(folder, name)
                    try:
                        if not os.path.isfile(full):
                            continue
                        st = os.stat(full)
                    except OSError:
                        continue
                    key = os.path.normcase(os.path.abspath(full))
                    if key in self._bt_imported:
                        continue
                    if st.st_mtime < since:
                        continue
                    if pending.get(full) == st.st_size:
                        # 大小连续两次不变：认为文件已传输完整
                        self._bt_imported.add(key)
                        pending.pop(full, None)
                        ext = os.path.splitext(name)[1].lower()
                        if ext in SUPPORTED_EXTS:
                            supported.append(full)
                        else:
                            unsupported.append((
                                full,
                                f"不支持的格式：{ext or '无扩展名'}",
                            ))
                    else:
                        pending[full] = st.st_size
            if supported:
                try:
                    self._msg_q.put(("bt_received", supported))
                except Exception:
                    pass
            if unsupported:
                try:
                    self._msg_q.put(("bt_unsupported", unsupported))
                except Exception:
                    pass
            for path in [p for p in pending if not os.path.exists(p)]:
                pending.pop(path, None)
            time.sleep(1.2)

    def _handle_bluetooth_received(self, paths):
        """主线程处理蓝牙收到的受支持文件：统一加入“所有格式混合”打印库。"""
        if not paths:
            return
        added, dup, tmp = self._add_files_common(
            paths, "all", sort_by_folder=True
        )
        if added:
            if self.mode == "all":
                try:
                    self._refresh_list()
                    self._start_validation("all")
                except Exception:
                    pass
            elif not self._running:
                try:
                    self._switch_to_mode("all")
                except Exception:
                    pass
            names = "、".join(os.path.basename(p) for p in paths[:5])
            more = "…" if len(paths) > 5 else ""
            message = (
                f"蓝牙接收：收到 {len(paths)} 个文件（{names}{more}），"
                f"已加入「所有格式混合」页签"
            )
            try:
                self.progress_label.configure(text=message)
                self.status_label.configure(text=message)
                if self.mode == "all":
                    return
                self.root.after(80, lambda m=message: self.status_label.configure(text=m))
            except Exception:
                pass
        elif paths:
            try:
                self.status_label.configure(
                    text="蓝牙接收：文件已在打印库中（重复），未重复加入"
                )
            except Exception:
                pass

    def _handle_bt_unsupported(self, items):
        """蓝牙收到的文件格式不支持：弹窗报警并说明原因。"""
        if not items:
            return
        lines = [
            f"• {os.path.basename(path)}（{reason}）"
            for path, reason in items[:12]
        ]
        if len(items) > 12:
            lines.append(f"…（共 {len(items)} 个）")
        text = (
            f"蓝牙收到 {len(items)} 个文件，但格式不在支持范围内，未加入打印库：\n\n"
            + "\n".join(lines)
            + f"\n\n本软件支持：{SUPPORTED_EXTS_TEXT}。\n"
            "请把文件转换为支持的格式后，用手机重新发送。"
        )
        try:
            self.status_label.configure(text="蓝牙接收：有文件格式不支持，已提示")
        except Exception:
            pass
        messagebox.showwarning("蓝牙文件格式不支持", text, parent=self.root)

    # ------------------------------------------------ 属性格式化（列表展示）
    @staticmethod
    def _fmt_size(n):
        """大小人性化显示：0 B / 3,498 KB / 1.5 MB 等。"""
        if n is None:
            return "—"
        try:
            n = int(n)
        except Exception:
            return "—"
        if n < 0:
            return "—"
        if n < 1024:
            return f"{n} B"
        if n < 100 * 1024 * 1024:
            return f"{n / 1024:,.0f} KB"
        return f"{n / (1024 * 1024):,.1f} MB"

    @staticmethod
    def _fmt_mtime(ts):
        """修改日期：YYYY/MM/DD HH:MM（本地时间）。"""
        if ts is None:
            return "—"
        try:
            return time.strftime("%Y/%m/%d %H:%M", time.localtime(ts))
        except Exception:
            return "—"

    def _row_values(self, i, it):
        """按当前模式构造表格行 values（列顺序与 _build_tab 一致）。"""
        kind = self._kind_label(it.get("kind", ""))
        if self.mode in KIND_COLUMN_MODES:
            return (
                f"[{i + 1}]",
                os.path.basename(it["path"]),
                kind,
                self._fmt_size(it.get("size")),
                self._fmt_mtime(it.get("mtime")),
                str(it.get("copies", 1)),
                it.get("status", ""),
            )
        return (
            f"[{i + 1}]",
            os.path.basename(it["path"]),
            self._fmt_size(it.get("size")),
            self._fmt_mtime(it.get("mtime")),
            str(it.get("copies", 1)),
            it.get("status", ""),
        )

    @staticmethod
    def _kind_label(kind):
        return KIND_LABELS.get(kind, kind.upper() if kind else "")

    # ------------------------------------------------ 文件健康校验
    @staticmethod
    def _file_header(path, n=16):
        """读取文件头部字节；失败返回 None。"""
        try:
            with open(path, "rb") as f:
                return f.read(n)
        except Exception:
            return None

    def _validate_item(self, item):
        """单文件完整性/健康检查，返回状态字符串（"" 表示正常）。

        检查项：文件存在性、大小（0 字节异常）、文件头与扩展名是否相符
        （PDF 需 %PDF 头；PPTX/DOCX/XLSX 为 ZIP 容器；PPT/DOC/XLS 为 OLE2
        容器；图片需 PNG/JPEG/BMP 文件头），PDF 额外用 pypdf 尝试打开验证。
        返回"异常：原因"或空串。
        """
        path = item.get("path", "")
        kind = item.get("kind", self._kind_of(path))
        base = os.path.basename(path)
        if base.startswith("~$"):
            return "异常：Office 临时文件"
        if not os.path.isfile(path):
            return "异常：文件不存在"
        try:
            size = os.path.getsize(path)
        except Exception:
            size = -1
        if size == 0:
            return "异常：0字节"
        head = self._file_header(path)
        if head is None:
            return "异常：无法读取文件"

        ole2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        is_zip = (
            head.startswith(b"PK\x03\x04")
            or head.startswith(b"PK\x05\x06")
            or head.startswith(b"PK\x07\x08")
        )

        # 文件头与扩展名一致性检测
        if kind == "pdf":
            if not head.startswith(b"%PDF"):
                return "异常：扩展名与内容不符"
            if _PDFPAGES_READER == "pypdf":
                try:
                    PdfReader(path).pages
                except Exception:
                    return "异常：文件损坏"
        elif kind in ("ppt", "excel", "word"):
            ext = os.path.splitext(path)[1].lower()
            if ext in (".ppt", ".xls", ".doc"):
                # 旧版二进制 Office 文档为 OLE2 容器
                if not head.startswith(ole2):
                    return "异常：扩展名与内容不符"
            else:
                # .pptx / .xlsx / .docx 应为 ZIP 容器
                if not is_zip:
                    return "异常：扩展名与内容不符"
        elif kind == "image":
            if head.startswith(b"\x89PNG\r\n\x1a\n"):
                pass
            elif head.startswith(b"\xff\xd8\xff"):
                pass
            elif head.startswith(b"BM"):
                pass
            else:
                return "异常：扩展名与内容不符"
        return ""

    def _start_validation(self, mode):
        """后台线程校验指定模式打印库内文件健康状态（不阻塞界面）。"""
        if getattr(self, "_validate_thread", None) is not None:
            if self._validate_thread.is_alive():
                return  # 已有校验在跑，避免堆积
        self._validate_thread = threading.Thread(
            target=self._validate_thread_work, args=(mode,), daemon=True
        )
        self._validate_thread.start()

    def _validate_thread_work(self, mode):
        try:
            items = list(self._views[mode]["items"])
            bad_names = []
            for it in items:
                # 校验期间文件可能已被移除：仅当对象仍在库中时才写回状态
                if it not in self._views[mode]["items"]:
                    continue
                status = self._validate_item(it)
                it["status"] = status
                if status:
                    bad_names.append(os.path.basename(it["path"]))
            self._msg_q.put(
                (
                    "validated",
                    mode,
                    len(self._views[mode]["items"]),
                    len(bad_names),
                    bad_names,
                )
            )
        except Exception:
            self._msg_q.put(("log", "文件校验过程出现异常，已跳过本次校验"))

    def _scan_folder(self, folder, mode=None):
        """把文件夹加入后台扫描队列（多个文件夹按加入顺序串行扫描）。

        以前每个文件夹起一个线程，多个文件夹同时拖入时线程会互相插队，
        打印库里的顺序就和文件夹顺序不一致；这里改成单线程队列，先加入的
        文件夹先扫描完，再扫描下一个。"""
        mode = mode or self.mode
        try:
            self.status_label.configure(text=f"正在扫描文件夹：{os.path.basename(folder)}…")
        except Exception:
            pass
        self._scan_queue.put((mode, os.path.normpath(folder)))
        self._ensure_scan_worker()

    def _ensure_scan_worker(self):
        t = getattr(self, "_scan_worker", None)
        if t is not None and t.is_alive():
            return
        t = threading.Thread(target=self._scan_worker_loop, daemon=True)
        self._scan_worker = t
        t.start()

    def _scan_worker_loop(self):
        """常驻扫描线程：按队列顺序串行处理文件夹，保证入库顺序稳定。"""
        while True:
            try:
                mode, folder = self._scan_queue.get(timeout=0.5)
            except queue.Empty:
                continue
            try:
                self._scan_folder_thread(mode, folder)
            except Exception as e:
                self._msg_q.put(("scan_error", str(e)))

    def _scan_folder_thread(self, mode, folder):
        exts = self._exts_for_mode(mode)
        found = []
        try:
            for p in self._iter_files_sorted(folder, exts):
                found.append(p)
                # 逐条上报：扫描过程中实时逐条加入打印库并更新总数
                self._msg_q.put(("scan_found", mode, folder, p))
        except Exception as e:
            self._msg_q.put(("scan_error", str(e)))
            return
        self._msg_q.put(("scanned", mode, folder, found))

    @staticmethod
    def _natural_key(s):
        """回退排序键（保留旧接口）：忽略大小写，数字片段按数值比较。"""
        return _natural_name_key(s)

    def _iter_files_sorted(self, folder, exts):
        """按 Windows 资源管理器“名称”顺序递归产出匹配文件。

        同一目录内文件、子文件夹都使用资源管理器同款排序（StrCmpLogicalW，
        数字按数值、符号/大小写按 Windows 规则），保证打印库顺序与文件夹里
        看到的顺序一致；每个目录先产出本目录文件（根目录优先），再依次递归
        各子文件夹。"""
        def walk(dirpath):
            try:
                names = os.listdir(dirpath)
            except Exception:
                return
            dirs, files = [], []
            for name in names:
                full = os.path.join(dirpath, name)
                try:
                    if os.path.isdir(full):
                        dirs.append(name)
                    elif name.startswith("~$"):
                        # Office 临时锁定文件（~$ 开头），常损坏且不应入库，直接跳过
                        continue
                    elif name.lower().endswith(exts):
                        files.append(name)
                except Exception:
                    continue
            files = _sort_names_like_explorer(files)
            dirs = _sort_names_like_explorer(dirs)
            for fn in files:
                yield os.path.normpath(os.path.join(dirpath, fn))
            for dn in dirs:
                for p in walk(os.path.join(dirpath, dn)):
                    yield p
        yield from walk(folder)

    # ------------------------------------------------ 选中行份数调整按钮
    def _on_select(self, event=None):
        sel = self._tree().selection() if self._tree() else ()
        if self._running or not sel:
            self.btn_dec.configure(state="disabled")
            self.btn_inc.configure(state="disabled")
            self.sel_label.configure(
                text="未选中行" if not sel else "打印中不可调整"
            )
        else:
            self.btn_dec.configure(state="normal")
            self.btn_inc.configure(state="normal")
            self.sel_label.configure(text=f"已选 {len(sel)} 行")
        # 全部文件份数按钮与选中行无关，只看"是否打印中 + 打印库是否为空"
        self._update_all_copies_buttons()

    def _update_all_copies_buttons(self):
        """切换「全部 −1 / 全部 ＋1」按钮可用状态。"""
        enabled = (not self._running) and bool(self._items())
        for name in ("btn_all_dec", "btn_all_inc"):
            btn = getattr(self, name, None)
            if btn is None:
                continue
            try:
                btn.configure(state="normal" if enabled else "disabled")
            except Exception:
                pass

    def _dec_selected(self):
        self._adjust_selected(-1)

    def _inc_selected(self):
        self._adjust_selected(+1)

    def _adjust_selected(self, delta):
        if self._running:
            return
        self._cancel_edit()
        tree = self._tree()
        if tree is None:
            return
        sel = list(tree.selection())
        if not sel:
            return
        items = self._items()
        # 必须按当前表格实际列号写回"份数"列：混合模式含"类型"列时份数是
        # 第 6 列（#6），PDF/PPT 模式是第 5 列（#5）。旧代码写死 "#3"，
        # 混合模式会把份数写到"类型"列（类型显示变成数字），PDF/PPT 模式
        # 会写到"大小"列，同时可见的"份数"单元格始终不更新。
        copies_col = self._copies_column(tree)
        if not copies_col:
            return
        changed = False
        for iid in sel:
            try:
                idx = int(iid)
            except Exception:
                continue
            if not (0 <= idx < len(items)):
                continue
            val = int(items[idx].get("copies", 1) or 1) + delta
            if COPY_MIN <= val <= COPY_MAX:
                items[idx]["copies"] = val
                tree.set(iid, f"#{copies_col}", str(val))
                changed = True
        if not changed:
            hint = "份数最大为 99。" if delta > 0 else "份数最小为 1。"
            messagebox.showinfo("份数已达边界", hint)

    # ------------------------------------------- 本批次全部文件份数批量调整
    def _adjust_all(self, delta):
        """一键调整当前打印库内所有文件的份数（+1 / -1，范围 1~99）。

        不依赖选中行；越界份数自动夹紧到 1 / 99，并在状态栏给出汇总，
        避免逐个弹窗打断批量操作。
        """
        if self._running:
            return
        self._cancel_edit()
        tree = self._tree()
        items = self._items()
        if tree is None or not items:
            return
        copies_col = self._copies_column(tree)
        if not copies_col:
            return
        changed = 0
        clamped = 0
        for idx, it in enumerate(items):
            try:
                current = int(it.get("copies", 1) or 1)
            except Exception:
                current = 1
            val = max(COPY_MIN, min(COPY_MAX, current + delta))
            if val == current:
                clamped += 1
                continue
            it["copies"] = val
            iid = str(idx)
            try:
                if tree.exists(iid):
                    tree.set(iid, f"#{copies_col}", str(val))
            except Exception:
                pass
            changed += 1
        total = sum(int(it.get("copies", 1) or 1) for it in items)
        if changed:
            msg = (
                f"已调整本批次全部 {len(items)} 个文件的份数 {delta:+d}："
                f"更新 {changed} 个，合计 {total} 份"
            )
            if clamped:
                limit = COPY_MAX if delta > 0 else COPY_MIN
                msg += (
                    f"（{clamped} 个已到{'上限' if delta > 0 else '下限'} "
                    f"{limit}，保持不变）"
                )
            self.status_label.configure(text=msg)
        else:
            limit = COPY_MAX if delta > 0 else COPY_MIN
            self.status_label.configure(
                text=f"全部文件份数均已达{'上限' if delta > 0 else '下限'} {limit}，未做修改"
            )

    # ------------------------------------------------------ 行内份数编辑
    def _on_double_click(self, event):
        if self._running:
            return
        tree = self._tree()
        if tree is None:
            return
        region = tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        column = tree.identify_column(event.x)
        row = tree.identify_row(event.y)
        copies_col = self._copies_column(tree)
        if not row or column != f"#{copies_col}":   # 仅"份数"列可编辑
            return
        self._edit_copies(row)

    def _copies_column(self, tree):
        """返回当前表格"份数"列的 1-based 列号（Treeview 内部 #N）。

        找不到 "copies" 列时返回 0（调用方必须跳过写回）；这里绝不再回退到
        固定列号，避免像旧版那样把份数写到"类型"/"大小"列。
        """
        try:
            return tree["columns"].index("copies") + 1
        except Exception:
            return 0

    def _edit_copies(self, iid):
        self._cancel_edit()
        idx = int(iid)
        tree = self._tree()
        if tree is None:
            return
        copies_col = self._copies_column(tree)
        if not copies_col:
            return
        bbox = tree.bbox(iid, column=f"#{copies_col}")
        if not bbox:
            return
        self._edit_entry = ttk.Entry(tree, width=8, justify="center")
        self._edit_entry.place(
            x=bbox[0] - 2, y=bbox[1] - 2, width=bbox[2] + 4, height=bbox[3] + 4
        )
        self._edit_entry.insert(0, str(self._items()[idx]["copies"]))
        self._edit_entry.select_range(0, "end")
        self._edit_entry.focus_set()
        self._edit_entry.bind("<Return>", lambda e: self._commit_edit(iid))
        self._edit_entry.bind("<FocusOut>", lambda e: self._commit_edit(iid))
        self._edit_entry.bind("<Escape>", lambda e: self._cancel_edit())

    def _commit_edit(self, iid):
        entry = self._edit_entry
        if entry is None:
            return
        text = entry.get().strip()
        idx = int(iid)
        self._cancel_edit()
        try:
            val = int(text)
        except Exception:
            val = -1
        items = self._items()
        if idx >= len(items):
            return
        if COPY_MIN <= val <= COPY_MAX:
            items[idx]["copies"] = val
            tree = self._tree()
            copies_col = self._copies_column(tree)
            if copies_col:
                tree.set(iid, f"#{copies_col}", str(val))
        else:
            messagebox.showwarning(
                "份数无效",
                f"份数必须为 {COPY_MIN}~{COPY_MAX} 的整数，已保持原值。",
            )

    def _cancel_edit(self):
        if self._edit_entry is not None:
            self._edit_entry.destroy()
            self._edit_entry = None

    # ------------------------------------------------------------ 其他 UI
    def _update_printer_label(self):
        name = get_default_printer_name()
        self.printer_label.configure(
            text=f"默认打印机：{name}" if name else "默认打印机：无法获取"
        )

    def _open_print_queue(self, printer=None):
        """打开 Windows 打印队列窗口（“打开打印队列”按钮）。

        旧实现用 os.startfile("shell:PrintQueue")，在部分 Windows 机器上直接报
        WinError 2；兜底 os.startfile("control", "printers") 会报
        WinError 1155（没有应用程序与此操作的指定文件有关联）——因为这是把
        "printers" 当作 Shell 动词传给文件关联，注册表里通常不存在。

        现改为直接启动系统程序（不经过文件关联），依次尝试：
          1. rundll32 printui.dll,PrintUIEntry /o /n "<打印机>" —— 打开该打印机
             的经典队列窗口（能直接看到排队/正在打印的任务）；
          2. explorer.exe shell:PrintQueue —— Win10/11 的打印队列窗口；
          3. explorer.exe shell:PrintersFolder —— “打印机”文件夹；
          4. explorer.exe ms-settings:printers —— 设置 → 打印机和扫描仪；
          5. control.exe printers —— 旧版控制面板入口。
        全部失败时给出可读原因并提示手动打开路径。
        """
        # 目标打印机：优先最近一次实际打印所用打印机，其次系统默认打印机；
        # 仅当它仍存在于系统打印机列表中时才用它打开对应队列。
        target = _safe_text(printer or getattr(self, "_last_printer", "") or "")
        if not target:
            target = _safe_text(get_default_printer_name())
        try:
            available = [str(n) for n in self._enum_printer_names()]
        except Exception:
            available = []
        if target and available and target not in available:
            target = ""

        attempts = []
        if target:
            attempts.append((
                f"打印机队列：{target}",
                ["rundll32.exe", "printui.dll,PrintUIEntry", "/o", "/n", target],
            ))
        attempts.extend([
            ("打印队列（shell:PrintQueue）",
             ["explorer.exe", "shell:PrintQueue"]),
            ("打印机文件夹",
             ["explorer.exe", "shell:PrintersFolder"]),
            ("设置 - 打印机和扫描仪",
             ["explorer.exe", "ms-settings:printers"]),
            ("控制面板 - 打印机",
             ["control.exe", "printers"]),
        ])

        errors = []
        for desc, argv in attempts:
            try:
                subprocess.Popen(
                    argv,
                    close_fds=True,
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                try:
                    if not getattr(self, "_running", False):
                        self.status_label.configure(text=f"已打开打印队列（{desc}）")
                except Exception:
                    pass
                return True
            except Exception as exc:
                errors.append(f"{desc}：{exc}")

        messagebox.showerror(
            "打开打印队列失败",
            "无法自动打开打印队列。\n\n"
            + "\n".join(f"• {e}" for e in errors)
            + "\n\n可手动打开：任务栏搜索“打印机”，或进入"
              "“设置 → 蓝牙和其他设备 → 打印机和扫描仪”。",
        )
        return False

    # ------------------------------------------------------------ 使用说明
    def _copy_contact_phone(self):
        """复制作者电话号码到剪贴板。"""
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(CONTACT_PHONE)
            self.status_label.configure(
                text=f"已复制电话号码：{CONTACT_PHONE}"
            )
        except Exception:
            pass

    def _build_contact_help_tab(self, tab):
        """使用说明-“联系作者”页签：微信二维码 + 电话 + 版权声明。"""
        outer = ttk.Frame(tab, padding=12)
        outer.pack(fill="both", expand=True)

        left = ttk.Frame(outer)
        left.pack(side="left", fill="y", padx=(0, 18))
        qr_path = _resource_path("wechat_qr.png")
        shown = False
        if qr_path:
            try:
                photo = tk.PhotoImage(file=qr_path)
                factor = max(1, int(photo.width() // 220))
                self._help_qr_photo = photo.subsample(factor, factor)
                ttk.Label(
                    left, image=self._help_qr_photo,
                    relief="solid", borderwidth=1,
                ).pack()
                shown = True
            except Exception:
                self._help_qr_photo = None
        if not shown:
            ttk.Label(
                left, text="（微信二维码图片缺失）", foreground="#c00"
            ).pack(pady=60)
        ttk.Label(left, text="微信扫码添加作者", foreground="#666").pack(
            pady=(6, 0)
        )

        right = ttk.Frame(outer)
        right.pack(side="left", fill="both", expand=True)
        ttk.Label(
            right, text="联系作者 / 版权声明",
            font=("Microsoft YaHei UI", 14, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            right,
            text=f"微信：{CONTACT_WECHAT}（扫码添加，备注“批量打印”）",
            font=("Microsoft YaHei UI", 10),
        ).pack(anchor="w", pady=(12, 2))
        ttk.Label(
            right, text=f"电话：{CONTACT_PHONE}",
            font=("Microsoft YaHei UI", 10),
        ).pack(anchor="w")
        ttk.Button(
            right, text="复制电话号码", command=self._copy_contact_phone
        ).pack(anchor="w", pady=(8, 12))
        ttk.Separator(right, orient="horizontal").pack(fill="x", pady=(0, 10))
        ttk.Label(
            right, text=COPYRIGHT_TEXT,
            wraplength=500, justify="left", foreground="#333",
            font=("Microsoft YaHei UI", 9),
        ).pack(anchor="w")

    def _open_help_dialog(self):
        """打开“使用说明 / 软件介绍”窗口（顶部按钮或 F1）。

        按页签展示：软件介绍、快速上手、功能详解、常见问题、关于本软件。
        同一时刻只保留一个说明窗口，重复点击会把已有窗口置顶。
        """
        if self._help_window is not None:
            try:
                if self._help_window.winfo_exists():
                    self._help_window.deiconify()
                    self._help_window.lift()
                    self._help_window.focus_force()
                    return
            except Exception:
                pass
            self._help_window = None

        dlg = tk.Toplevel(self.root)
        self._help_window = dlg
        try:
            dlg.title(f"使用说明 - {APP_NAME}")
            dlg.geometry("820x600")
            dlg.minsize(640, 440)
            dlg.transient(self.root)
            dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)

            def _on_destroy(_event=None):
                if self._help_window is dlg:
                    self._help_window = None
                    self._help_icon_photo = None
                    self._help_qr_photo = None

            dlg.bind("<Destroy>", _on_destroy, add="+")

            # 顶部：图标 + 软件名 + 版本
            header = ttk.Frame(dlg, padding=(16, 14, 16, 4))
            header.pack(fill="x")
            try:
                png = _resource_path("app_icon.png")
                if png:
                    photo = tk.PhotoImage(file=png)
                    factor = max(1, photo.width() // 64)
                    self._help_icon_photo = photo.subsample(factor, factor)
                    ttk.Label(header, image=self._help_icon_photo).pack(
                        side="left", padx=(0, 14)
                    )
            except Exception:
                pass
            title_box = ttk.Frame(header)
            title_box.pack(side="left", fill="x", expand=True)
            ttk.Label(
                title_box,
                text=APP_NAME,
                font=("Microsoft YaHei UI", 15, "bold"),
            ).pack(anchor="w")
            ttk.Label(
                title_box,
                text=f"v{APP_VERSION} · 使用说明 / 软件介绍（第一次使用建议先看“快速上手”）",
                foreground="#666",
            ).pack(anchor="w", pady=(2, 0))

            # 主体：按页签展示说明内容
            nb = ttk.Notebook(dlg)
            nb.pack(fill="both", expand=True, padx=16, pady=(6, 4))
            for title, text in _HELP_SECTIONS:
                tab = ttk.Frame(nb)
                nb.add(tab, text=title)
                if text is None:
                    self._build_contact_help_tab(tab)
                    continue
                frame = ttk.Frame(tab)
                frame.pack(fill="both", expand=True, padx=6, pady=6)
                body = tk.Text(
                    frame, wrap="word", relief="flat", background="#fbfcfe",
                    font=("Microsoft YaHei UI", 10), padx=12, pady=10,
                    height=16, cursor="arrow",
                )
                scroll = ttk.Scrollbar(frame, orient="vertical", command=body.yview)
                body.configure(yscrollcommand=scroll.set)
                body.pack(side="left", fill="both", expand=True)
                scroll.pack(side="right", fill="y")
                body.insert("1.0", text)
                body.configure(state="disabled")

            # 鼠标滚轮滚动当前页签内容（Tk 默认把滚轮发给焦点窗口，这里统一处理）
            def _on_wheel(event):
                try:
                    tab = nb.nametowidget(nb.select())
                    for frame in tab.winfo_children():
                        for child in frame.winfo_children():
                            if isinstance(child, tk.Text):
                                child.yview_scroll(int(-event.delta / 120), "units")
                                return "break"
                except Exception:
                    pass
                return None

            dlg.bind("<MouseWheel>", _on_wheel, add="+")

            footer = ttk.Frame(dlg, padding=(16, 4, 16, 12))
            footer.pack(fill="x")
            ttk.Label(
                footer,
                text="提示：按 F1 可随时打开本说明；关闭本窗口不会影响打印任务。",
                foreground="#888",
            ).pack(side="left")
            ttk.Button(footer, text="关闭", width=10, command=dlg.destroy).pack(
                side="right"
            )
            dlg.bind("<Escape>", lambda _event: dlg.destroy())
            dlg.grab_set()
            dlg.lift()
            dlg.focus_force()
        except Exception as exc:
            try:
                self._help_window = None
                dlg.destroy()
            except Exception:
                pass
            messagebox.showerror("使用说明", f"无法打开使用说明窗口：{exc}")

    # ------------------------------------------------------------ 传输记录
    def _history_event(self, path, event, copy_no=None, page_no=None, pages=None,
                       status="", detail=""):
        """记录当前文件的一次页/份传输事件，供历史窗口展开分析。"""
        try:
            key = os.path.normcase(os.path.abspath(path))
            live = self._history_live.setdefault(key, {"events": [], "pages": 0})
            if pages:
                live["pages"] = max(int(live.get("pages") or 0), int(pages))
            item = {
                "time": datetime.now().astimezone().isoformat(timespec="seconds"),
                "event": str(event or ""),
                "copy": int(copy_no) if copy_no is not None else 0,
                "page": int(page_no) if page_no is not None else 0,
                "pages": int(pages) if pages else int(live.get("pages") or 0),
                "status": str(status or ""),
                "detail": str(detail or ""),
            }
            events = live.setdefault("events", [])
            # 同一页的完全相同回调不提供新信息，避免记录被重复刷屏。
            if not events or events[-1] != item:
                events.append(item)
        except Exception:
            pass

    def _append_transfer_history(self, path, ok, detail, started=None, finished=None,
                                 printer=None, copies=1, pages=None, events=None):
        """追加文件级记录，并保留页级事件；历史文件损坏时只跳过本条。"""
        try:
            now = finished or datetime.now().astimezone()
            if not isinstance(now, datetime):
                now = datetime.now().astimezone()
            live = self._history_live.pop(
                os.path.normcase(os.path.abspath(path)), {}
            )
            event_rows = list(events if events is not None else live.get("events", []))
            page_count = int(pages or live.get("pages") or 0)
            failed_pages = [
                row for row in event_rows
                if str(row.get("status", "")).lower() in ("failed", "error")
                or "失败" in str(row.get("detail", ""))
            ]
            # 渲染器可能在第一张页面回调前就失败；仍为已知页数生成逐页失败条目，
            # 这样历史记录不会只剩一条笼统的文件级错误。
            if not ok and page_count and not failed_pages:
                failure_time = now.isoformat(timespec="seconds")
                synthetic = [
                    {"time": failure_time, "event": "page",
                     "copy": copy_no, "page": page_no, "pages": page_count,
                     "status": "failed", "detail": str(detail or "未知传输失败")}
                    for copy_no in range(1, int(copies or 1) + 1)
                    for page_no in range(1, page_count + 1)
                ]
                event_rows.extend(synthetic)
                failed_pages = synthetic
            record = {
                "time": now.isoformat(timespec="seconds"),
                "start": started.isoformat(timespec="seconds") if isinstance(started, datetime) else "",
                "file": os.path.abspath(path),
                "name": os.path.basename(path),
                "result": "成功" if ok else "失败",
                "printer": printer or "",
                "copies": int(copies or 1),
                "pages": page_count,
                "events": event_rows,
                "failed_pages": failed_pages,
                "failed_count": len(failed_pages),
                "detail": str(detail or ""),
            }
            with open(self._history_path, "a", encoding="utf-8") as f:
                f.write(json.dumps(record, ensure_ascii=False) + "\n")
        except Exception as exc:
            try:
                self.status_label.configure(text=f"传输记录写入失败：{exc}")
            except Exception:
                pass

    def _read_transfer_history(self):
        rows = []
        try:
            with open(self._history_path, "r", encoding="utf-8") as f:
                for line in f:
                    try:
                        item = json.loads(line)
                        if isinstance(item, dict) and item.get("time"):
                            rows.append(item)
                    except Exception:
                        continue
        except OSError:
            pass
        return rows

    def _open_transfer_history(self):
        """打开紧凑的传输记录窗口，可切换今天、昨天或全部日期。"""
        if self._history_window is not None and self._history_window.winfo_exists():
            self._history_window.deiconify()
            self._history_window.lift()
            return
        dlg = tk.Toplevel(self.root)
        self._history_window = dlg
        dlg.title("传输记录")
        dlg.geometry("900x480")
        dlg.minsize(620, 300)
        dlg.transient(self.root)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        def on_destroy(_event=None):
            if self._history_window is dlg:
                self._history_window = None
        dlg.bind("<Destroy>", on_destroy, add="+")

        toolbar = ttk.Frame(dlg)
        toolbar.pack(fill="x", padx=8, pady=6)
        ttk.Label(toolbar, text="日期：").pack(side="left")
        filter_var = tk.StringVar(value="今天")
        combo = ttk.Combobox(
            toolbar, textvariable=filter_var, state="readonly", width=10,
            values=("今天", "昨天", "全部"),
        )
        combo.pack(side="left", padx=(2, 8))
        summary = ttk.Label(toolbar, text="")
        summary.pack(side="left", padx=8)
        ttk.Button(toolbar, text="刷新", command=lambda: refresh()).pack(side="right")
        ttk.Button(toolbar, text="打开日志文件夹", command=lambda: os.startfile(os.path.dirname(self._history_path))).pack(side="right", padx=4)

        # 使用层级树：顶层为文件，展开后显示该文件每一页/每一份的传输事件。
        frame = ttk.Frame(dlg)
        frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        columns = ("time", "result", "printer", "copies", "pages", "failed", "detail")
        tree = ttk.Treeview(frame, columns=columns, show="tree headings", selectmode="browse")
        tree.heading("#0", text="文件 / 页级明细")
        tree.column("#0", width=330, anchor="w", stretch=True)
        headings = {
            "time": "时间", "result": "结果", "printer": "打印机",
            "copies": "份数", "pages": "页数", "failed": "失败页", "detail": "传输详情",
        }
        widths = {"time": 145, "result": 65, "printer": 120, "copies": 55,
                  "pages": 55, "failed": 65, "detail": 420}
        for col in columns:
            tree.heading(col, text=headings[col])
            tree.column(col, width=widths[col], anchor="w", stretch=(col == "detail"))
        tree.tag_configure("ok", foreground="#188038")
        tree.tag_configure("bad", foreground="#c5221f")
        tree.tag_configure("event", foreground="#555")
        tree.tag_configure("warn", foreground="#8a5a00")
        sb_y = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        sb_x = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        tree.pack(side="left", fill="both", expand=True)
        sb_y.pack(side="right", fill="y")
        sb_x.pack(side="bottom", fill="x")

        def parse_time(value):
            try:
                return datetime.fromisoformat(str(value)).astimezone()
            except Exception:
                return None

        def status_text(value):
            return {
                "sent": "已提交", "sending": "传输中", "spooling": "排队传输",
                "failed": "失败", "error": "失败", "started": "已开始",
                "initialized": "已识别", "queued": "已入队", "unconfirmed": "未确认",
                "cancelled": "已取消",
            }.get(str(value or "").lower(), str(value or "—"))

        def expand_all(expanded=True):
            for iid in tree.get_children(""):
                tree.item(iid, open=expanded)

        def refresh(*_args):
            selected = filter_var.get()
            today = date.today()
            target = today if selected == "今天" else today - timedelta(days=1)
            all_rows = self._read_transfer_history()
            shown = []
            for item in all_rows:
                dt = parse_time(item.get("time", ""))
                if selected != "全部" and (dt is None or dt.date() != target):
                    continue
                shown.append(item)
            shown.sort(key=lambda x: str(x.get("time", "")), reverse=True)
            tree.delete(*tree.get_children())
            failed_files = 0
            failed_pages = 0
            for idx, item in enumerate(shown):
                failed_count = int(item.get("failed_count") or 0)
                if item.get("result") != "成功":
                    failed_files += 1
                failed_pages += failed_count
                parent = f"file:{idx}"
                result = str(item.get("result", ""))
                pages = int(item.get("pages") or 0)
                name = str(item.get("name") or os.path.basename(str(item.get("file", ""))))
                label = f"{name}  [{result}]"
                if failed_count:
                    label += f"  失败 {failed_count} 页"
                events = item.get("events") if isinstance(item.get("events"), list) else []
                tree.insert(
                    "", "end", iid=parent, text=label,
                    values=(item.get("time", ""), result, item.get("printer", ""),
                            item.get("copies", 1), pages or "—", failed_count or "—",
                            item.get("detail", "")),
                    tags=("ok" if result == "成功" and not failed_count else "bad",),
                    open=False,
                )
                for event_idx, event in enumerate(events):
                    copy_no = event.get("copy") or "—"
                    page_no = event.get("page") or "—"
                    page_total = event.get("pages") or pages or "—"
                    event_status = status_text(event.get("status"))
                    event_label = f"第 {page_no}/{page_total} 页 · 第 {copy_no} 份 · {event_status}"
                    if event.get("event") == "file":
                        event_label = f"文件事件 · {event_status}"
                    event_tag = "bad" if str(event.get("status", "")).lower() in ("failed", "error") or "失败" in str(event.get("detail", "")) else "event"
                    tree.insert(
                        parent, "end", iid=f"{parent}:{event_idx}", text=event_label,
                        values=(event.get("time", ""), event_status, item.get("printer", ""),
                                copy_no, page_total, "是" if event_tag == "bad" else "—",
                                event.get("detail", "")), tags=(event_tag,),
                    )
            summary.configure(
                text=(f"显示 {len(shown)} 个文件，共 {len(all_rows)} 个；"
                      f"失败文件 {failed_files} 个，失败页 {failed_pages} 页")
            )

        combo.bind("<<ComboboxSelected>>", refresh)
        ttk.Button(toolbar, text="全部展开", command=lambda: expand_all(True)).pack(side="right", padx=2)
        ttk.Button(toolbar, text="全部折叠", command=lambda: expand_all(False)).pack(side="right", padx=2)
        refresh()

    # ------------------------------------------------------------ 打印控制
    def _choose_printer(self):
        """弹出打印对话框选择打印机（编码安全）。

        返回三元组 (status, value)：
          - ("ok", 打印机名)：用户点击"打印/确定"，已选中打印机
          - ("cancel", None)：用户点击"取消"，未选择打印机
          - ("error", 原因字符串)：对话框弹出失败 / 异常。绝不静默当作取消，
            由调用方弹错误框 + 状态栏同步显示具体原因。

        使用自绘打印对话框（_open_custom_print_dialog）：模态 Tk 对话框，
        提供打印机下拉、"空白页打印测试"按钮与打印/取消，任何环境都能稳定
        弹出。自绘对话框失败时直接返回错误原因，绝不再回退到原生 C 层
        对话框（comdlg32.PrintDlgW / win32ui）——原生对话框在个别环境
        初始化失败会导致进程闪退，且 C 层崩溃无法被 Python 异常捕获。
        """
        # 自绘打印对话框（稳定弹出、内置"空白页打印测试"按钮）
        err1 = ""
        try:
            return self._open_custom_print_dialog()
        except Exception as e:
            err1 = str(e)

        return ("error", f"自绘打印对话框打开失败：{err1}")

    # ------------------------------------------------------------------
    # 自绘打印对话框（稳定弹出 + "空白页打印测试"按钮）
    # ------------------------------------------------------------------
    def _enum_printer_names(self):
        """枚举可用打印机名列表（本地 + 网络连接）。

        失败时回退为仅含系统默认打印机的列表；都失败返回空列表（对话框仍
        允许打开，测试/打印时给出明确原因）。
        """
        names = []
        if HAS_WIN32PRINT:
            try:
                for p in win32print.EnumPrinters(
                    win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
                ):
                    nm = _safe_text(p[2])
                    if nm and nm not in names:
                        names.append(nm)
            except Exception:
                pass
        if not names:
            try:
                d = get_default_printer_name()
                if d:
                    names.append(d)
            except Exception:
                pass
        return names

    @staticmethod
    def _printer_ready(name):
        """检测打印机是否处于可实际输出状态。返回 (ok, reason)。

        覆盖常见静默失败场景：
        - 打印机已被删除/无权限：OpenPrinter 失败
        - pdfFactory 虚拟端口（FPP\\d*:）：端口注册缺失、服务未运行时作业会被
          静默丢弃（表现为"打印成功"但队列无作业、无任何输出），直接判不可用
        - Standard TCP/IP 网络端口：探测 9100 连通性
        其它端口类型（WSD/USB/LPT/PORTPROMPT 等）无法低成本探测，保守放行。
        """
        import re as _re
        import socket as _socket
        if not HAS_WIN32PRINT:
            return False, "win32print 不可用"
        try:
            h = win32print.OpenPrinter(name)
            info = None
            try:
                info = win32print.GetPrinter(h, 2)
            except Exception:
                pass
            win32print.ClosePrinter(h)
        except Exception:
            return False, "无法打开打印机（可能已被删除或当前用户无权限）"
        port = ""
        if info:
            port = _safe_text(info.get("pPortName") or info.get("PortName") or "")
        if not port:
            try:
                import winreg
                with winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SYSTEM\CurrentControlSet\Control\Print\Printers\\" + name,
                ) as k:
                    port = winreg.QueryValueEx(k, "Port")[0] or ""
            except Exception:
                port = ""
        port = (port or "").strip()
        if not port:
            return True, ""  # 拿不到端口信息，保守放行
        if _re.match(r"FPP\d*:", port, _re.I):
            # pdfFactory 虚拟打印机：PDF/GDI 链路完全正常，仅提示类型，不禁用
            return True, "虚拟 PDF 打印机（FPP 端口，PDF/测试页可正常打印）"
        host = port.split("_")[0]
        if _re.match(r"^\d{1,3}(\.\d{1,3}){3}$", host):
            try:
                s = _socket.create_connection((host, 9100), timeout=1.5)
                s.close()
                return True, ""
            except Exception:
                return False, f"打印机 {host}:9100 网络端口不通，无法接收打印作业（请检查打印机是否开机/联网）"
        return True, ""

    def _pick_default_printer(self, printers):
        """从枚举结果中选择默认选中项：优先可用打印机（虚拟 PDF 打印机也视为可用）。"""
        if not printers:
            return ""
        default = get_default_printer_name() or printers[0]
        if default in printers:
            ok, _ = self._printer_ready(default)
            if ok:
                return default
        for p in printers:
            ok, _ = self._printer_ready(p)
            if ok:
                return p
        return default if default in printers else printers[0]

    def _open_custom_print_dialog(self):
        """自绘模态打印对话框：打印机下拉 + 空白页测试 + 打印/取消。

        返回三元组契约同 _choose_printer。构建/运行异常向上抛出，由
        _choose_printer 回退到系统对话框；正常用户交互返回 ok/cancel。
        """
        import tkinter.ttk as ttk

        printers = self._enum_printer_names()
        dlg = tk.Toplevel(self.root)
        dlg.title("打印")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.protocol("WM_DELETE_WINDOW", lambda: self._dlg_close(dlg, None))

        frame = ttk.Frame(dlg, padding=12)
        frame.grid(sticky="nsew")

        ttk.Label(frame, text="打印机：").grid(
            row=0, column=0, sticky="w", padx=(0, 8), pady=4
        )
        printer_var = tk.StringVar()
        if printers:
            printer_var.set(self._pick_default_printer(printers))
        combo = ttk.Combobox(
            frame,
            textvariable=printer_var,
            values=printers,
            state="readonly",
            width=42,
        )
        combo.grid(row=0, column=1, columnspan=2, sticky="we", pady=4)

        status_lbl = ttk.Label(frame, text="", foreground="#333333")
        status_lbl.grid(row=1, column=0, columnspan=3, sticky="we", pady=(8, 2))

        def _update_printer_hint(*_a):
            prn = printer_var.get().strip()
            if not prn:
                status_lbl.configure(text="", foreground="#333333")
                return
            ok, reason = self._printer_ready(prn)
            if ok:
                status_lbl.configure(text=f"✓ {prn} 可用", foreground="#1a7f37")
            else:
                status_lbl.configure(
                    text=f"⚠ {reason}", foreground="#c62828"
                )

        combo.bind("<<ComboboxSelected>>", _update_printer_hint)
        _update_printer_hint()

        def do_test():
            prn = printer_var.get().strip()
            if not prn:
                status_lbl.configure(text="请先选择打印机")
                messagebox.showerror("空白页打印测试", "请先选择打印机。", parent=dlg)
                return
            status_lbl.configure(text=f"正在向 {prn} 发送空白页…")
            dlg.update_idletasks()
            ok, msg = _send_blank_page(prn)
            status_lbl.configure(text=msg)
            if ok:
                messagebox.showinfo("空白页打印测试成功", msg, parent=dlg)
            else:
                messagebox.showerror("空白页打印测试失败", msg, parent=dlg)

        def do_ok():
            prn = printer_var.get().strip()
            if not prn:
                status_lbl.configure(text="请先选择打印机")
                messagebox.showerror("未选择打印机", "请先选择打印机。", parent=dlg)
                return
            self._dlg_close(dlg, ("ok", prn))

        def do_cancel():
            self._dlg_close(dlg, ("cancel", None))

        btns = ttk.Frame(frame)
        btns.grid(row=2, column=0, columnspan=3, sticky="e", pady=(10, 0))
        ttk.Button(btns, text="空白页打印测试", command=do_test).grid(
            row=0, column=0, padx=4
        )
        ttk.Button(btns, text="打印", command=do_ok).grid(row=0, column=1, padx=4)
        ttk.Button(btns, text="取消", command=do_cancel).grid(row=0, column=2, padx=4)

        dlg.result = None
        dlg.grab_set()
        self.root.wait_window(dlg)
        if dlg.result is None:
            return ("cancel", None)
        return dlg.result

    def _dlg_close(self, dlg, result):
        """关闭自绘打印对话框并记录结果（供 WM_DELETE_WINDOW / 按钮复用）。"""
        dlg.result = result
        try:
            dlg.grab_release()
        except Exception:
            pass
        dlg.destroy()

    # ------------------------------------------------------------------
    # 原生 PrintDlgW 实现（根治中文打印机名 utf-8 解码问题）
    # ------------------------------------------------------------------
    def _choose_printer_ctypes(self):
        """调用 comdlg32.PrintDlgW 弹出系统打印对话框。

        返回打印机名（str，编码安全）；用户取消返回 None；
        对话框弹出失败 / 异常抛出 RuntimeError（含错误码与可读原因），
        调用方据此区分"取消"与"失败"，绝不静默当作取消。
        """
        comdlg32 = _load_comdlg32()
        k32 = _load_kernel32()
        winspool = _load_winspool()

        # 取得默认打印机的 DEVMODE 作为对话框初始值（含中文名也走宽字符路径）
        h_devmode = None
        try:
            current = None
            if HAS_WIN32PRINT:
                try:
                    current = _safe_text(win32print.GetDefaultPrinter())
                except Exception:
                    current = None
            if current:
                hpr = wintypes.HANDLE()
                if winspool.OpenPrinterW(current, ctypes.byref(hpr), None):
                    try:
                        size = winspool.DocumentPropertiesW(
                            None, hpr.value, current, None, None, 0
                        )
                        if size > 0:
                            h_devmode = k32.GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, size)
                            if h_devmode:
                                p = k32.GlobalLock(h_devmode)
                                if p:
                                    try:
                                        winspool.DocumentPropertiesW(
                                            None, hpr.value, current, p, p, DM_OUT_BUFFER
                                        )
                                    finally:
                                        k32.GlobalUnlock(h_devmode)
                    finally:
                        winspool.ClosePrinter(hpr.value)

            pd = PRINTDLGW()
            pd.lStructSize = ctypes.sizeof(PRINTDLGW)
            # 传入主窗口句柄，确保对话框弹出且置前（不传可能被系统当作无主窗口）
            pd.hwndOwner = _main_window_handle(self.root)
            pd.hDevMode = h_devmode
            pd.hDevNames = None
            pd.Flags = (
                PD_ALLPAGES | PD_NOSELECTION | PD_NOPAGENUMS
                | PD_NOCURRENTPAGE | PD_HIDEPRINTTOFILE | PD_USEDEVMODECOPIES
                | PD_RETURNDC
            )
            pd.nFromPage = 1
            pd.nToPage = 0xFFFF
            pd.nMinPage = 1
            pd.nMaxPage = 0xFFFF
            pd.nCopies = 1
            pd.hInstance = None
            # 不使用 Hook（Win8+ 新式打印对话框不会回调 lpfnPrintHook/
            # lpfnSetupHook，实测注入按钮永远不会出现），"空白页打印测试"
            # 按钮改由自绘打印对话框（_open_custom_print_dialog）提供。
            pd.lpfnPrintHook = None
            pd.lpfnSetupHook = None
            pd.lpPrintTemplateName = None
            pd.lpSetupTemplateName = None

            ok = comdlg32.PrintDlgW(ctypes.byref(pd))
            if not ok:
                # 关键区分：CommDlgExtendedError()==0 表示用户点击"取消"；
                # 非 0 表示对话框弹出失败（此前代码把失败也当成取消，导致
                # "已取消，未开始打印"而实际根本没弹窗）。
                err = 0
                try:
                    err = int(comdlg32.CommDlgExtendedError() or 0)
                except Exception:
                    err = 0
                if h_devmode:
                    try:
                        k32.GlobalFree(h_devmode)
                    except Exception:
                        pass
                if err == 0:
                    return None  # 用户取消
                raise RuntimeError(
                    f"系统打印对话框弹出失败（错误码 0x{err & 0xFFFF:04X}："
                    f"{_commdlg_error_text(err)}）"
                )

            # 成功：从 DEVNAMES 读打印机名（宽字符，编码安全）
            device_name = None
            try:
                if pd.hDevNames:
                    p = k32.GlobalLock(pd.hDevNames)
                    if p:
                        try:
                            names = ctypes.cast(p, ctypes.POINTER(DEVNAMES)).contents
                            offset = names.wDeviceOffset
                            device_name = ctypes.wstring_at(p.value + offset)
                        finally:
                            k32.GlobalUnlock(pd.hDevNames)
            except Exception:
                device_name = None

            # 释放 PrintDlgW 返回的资源（成功后 hDevMode/hDevNames 已被系统
            # 接管并重新分配，不再触碰局部 h_devmode）
            if pd.hDevMode:
                try:
                    k32.GlobalFree(pd.hDevMode)
                except Exception:
                    pass
            if pd.hDevNames:
                try:
                    k32.GlobalFree(pd.hDevNames)
                except Exception:
                    pass
            if pd.hDC:
                gdi = _load_gdi()
                try:
                    gdi["DeleteDC"](pd.hDC)
                except Exception:
                    pass
            h_devmode = None  # 已由系统接管，except 分支不再释放

            if device_name:
                return _safe_text(device_name)
            # 对话框成功但读不到名字：按失败处理，让用户看到明确原因
            raise RuntimeError("系统打印对话框已打开，但未能读取所选打印机名称")
        except Exception:
            if h_devmode:
                try:
                    k32.GlobalFree(h_devmode)
                except Exception:
                    pass
            raise

    # ------------------------------------------------------------ 打印控制
    @staticmethod
    def _has_pdf_association():
        """检测系统是否为 .pdf 配置了默认打开程序（第三级 os.startfile 回退需要）。

        返回 True 表示有关联程序；False 表示无关联（此时 os.startfile 会触发
        WinError 1155：没有应用程序与此操作的指定文件有关联）。
        """
        import winreg
        # 1) 用户显式选择的关联（Windows 8+ 的 UserChoice）
        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.pdf\UserChoice",
            ) as k:
                winreg.QueryValueEx(k, "ProgId")
                return True
        except OSError:
            pass
        # 2) 系统级默认关联 / 打开方式候选
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r".pdf") as k:
                progid = winreg.QueryValue(k, None)
                if progid:
                    return True
                try:
                    with winreg.OpenKey(k, "OpenWithProgids") as owk:
                        winreg.QueryInfoKey(owk)
                        return True
                except OSError:
                    pass
        except OSError:
            pass
        return False

    def _start_printing(self):
        """点击"开始打印"：无论文件列表是否为空，都先弹出系统打印对话框。"""
        if self._running:
            return
        if self._dlg_open:
            return
        self._dlg_open = True
        self._cancel_edit()
        self.status_label.configure(text="正在弹出打印设置对话框…")
        self.btn_start.configure(state="disabled")
        try:
            self.root.after(30, self._open_print_dialog)
        except Exception:
            self._open_print_dialog()
            self.btn_start.configure(state="normal")
            self._dlg_open = False

    # ------------------------------------------------------------------
    # 打印设置对话框（模态）
    # ------------------------------------------------------------------
    def _open_print_dialog(self):
        """真正弹出系统打印对话框（必须走到这里，文件列表为空也一样弹）。

        结果通过对话框内的按钮/关闭事件驱动：
          - 用户点击"开始打印" -> _dlg_confirm -> _do_start_printing
          - 用户点击"取消"   -> _dlg_cancel   -> 状态栏明确显示已取消
          - 用户点击"空白页打印测试" -> _print_blank_test_page（不打断流程）
          - 对话框弹出失败   -> _dlg_error     -> 错误框 + 状态栏显示原因
        """
        if self._dlg_open:
            try:
                self._open_print_dialog_impl()
            finally:
                self._dlg_open = False

    def _open_print_dialog_impl(self):
        # 自绘打印对话框：返回值 ("ok"/"cancel"/"error")，异常也返回 ("error", 原因)
        st, val = self._choose_printer()
        if st == "ok":
            self._dlg_confirm(val)
            return
        if st == "cancel":
            self._dlg_cancel()
            return
        # st == "error"：弹出失败，绝不是取消
        reason = val if isinstance(val, str) else str(val)
        self._dlg_error(reason)

    def _dlg_error(self, reason):
        """对话框弹出失败/异常：错误框 + 状态栏同步显示具体原因。"""
        self.status_label.configure(text=f"弹窗失败：{reason}")
        self.btn_start.configure(state="normal")
        self._prev_printer = None
        messagebox.showerror("打印对话框失败", f"无法弹出系统打印对话框：\n{reason}")
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.after(600, lambda: self.root.attributes("-topmost", False))

    def _dlg_cancel(self):
        """用户取消：状态明确显示取消原因。"""
        self.status_label.configure(text="已取消：未选择打印机，未开始打印")
        self.btn_start.configure(state="normal")
        self._prev_printer = None
        self._msg_q.put(("log", "已取消：未选择打印机，未开始打印"))

    def _dlg_confirm(self, printer):
        """对话框点击"打印"：正常开始批量打印（作用于当前模式页签的打印库）。"""
        items = self._items()
        if not items:
            # 文件列表为空时允许选择打印机，但无文件可打印
            self.status_label.configure(
                text="已选择打印机，但文件列表为空，未开始打印"
            )
            self.btn_start.configure(state="normal")
            self._prev_printer = None
            messagebox.showinfo("打印库为空", "已选择打印机，但文件列表为空，未开始打印。")
            self.root.lift()
            return

        # 目标打印机可用性预检：不可用（端口缺失/离线/pdfFactory 类虚拟打印机损坏）时
        # 立即中止并明确提示，避免"打印成功"但作业被静默丢弃、无任何输出。
        pr_ok, pr_reason = self._printer_ready(printer)
        if not pr_ok:
            self.status_label.configure(text=f"打印机不可用：{pr_reason}")
            self.btn_start.configure(state="normal")
            self._prev_printer = None
            messagebox.showwarning(
                "打印机不可用",
                f"所选打印机 {printer} 当前无法正常输出：\n\n{pr_reason}\n\n"
                "请选择其他打印机（如 SHARP MX-3148NC）或修复打印机后重试。",
            )
            self.root.lift()
            return

        # 仅在 COM 与系统关联打印都不可用时提示；关联程序可以作为有效兜底。
        has_ppt = any(it["kind"] == "ppt" for it in items)
        has_ppt_com = _has_powerpoint_com() if has_ppt else False
        has_wps_com = _has_wps_com() if has_ppt else False
        has_ppt_association = self._has_ppt_association() if has_ppt else False
        if has_ppt and not has_ppt_com and not has_wps_com and not has_ppt_association:
            messagebox.showwarning(
                "未检测到 PPT 打印引擎",
                "当前打印库包含 PPT 文件，但系统未检测到 Microsoft PowerPoint 或 WPS 演示（COM）。\n\n"
                "替代方案：\n"
                " 1) 安装 Microsoft Office / PowerPoint 或 WPS Office 后重试；\n"
                " 2) 用 PowerPoint / WPS / LibreOffice 将 PPT 另存为 PDF，"
                "再切换到“PDF 批量打印”模式打印；\n"
                " 3) 若已安装其他 PPT 关联程序，程序会尝试系统关联兜底（可能不支持份数）。\n\n"
                "PDF 文件仍将正常打印，PPT 文件将按上述方案处理并在结果中说明。",
            )

        # Excel / Word / 图片引擎可用性提示（无 COM 时仍会尝试系统关联打印）
        kinds = {it.get("kind", "") for it in items}
        if "excel" in kinds and not _has_office_com("excel"):
            messagebox.showwarning(
                "未检测到 Excel 打印引擎",
                "当前打印库包含 Excel 文件，但未检测到 Microsoft Excel 或 WPS 表格（COM）。\n\n"
                "将尝试用系统关联程序打印（份数可能由关联程序决定）；"
                "建议安装 Microsoft Office / WPS 后重新打印。",
            )
        if "word" in kinds and not _has_office_com("word"):
            messagebox.showwarning(
                "未检测到 Word 打印引擎",
                "当前打印库包含 Word 文件，但未检测到 Microsoft Word 或 WPS 文字（COM）。\n\n"
                "将尝试用系统关联程序打印（份数可能由关联程序决定）；"
                "建议安装 Microsoft Office / WPS 后重新打印。",
            )
        if "image" in kinds:
            try:
                from PIL import Image  # noqa: F401
            except Exception:
                messagebox.showwarning(
                    "图片直打不可用",
                    "未安装 Pillow，图片将改用系统关联程序打印（可能不按份数）。\n\n"
                    "安装 Pillow（pip install Pillow）或使用打包版可获得更稳定的图片直打。",
                )

        # 进入实际批量打印（切换默认打印机、启动后台线程）
        duplex = bool(self.duplex_var.get())
        self._do_start_printing(printer, None, duplex)

    # ------------------------------------------------------------------
    # 空白页打印测试（对话框内新增按钮）
    # ------------------------------------------------------------------
    def _print_blank_test_page(self, printer=None):
        """用指定打印机立即发送一页空白页（不打断后续打印流程）。

        printer 为空时先弹打印对话框选择打印机；走渲染引擎/ GDI 的
        StartDoc/StartPage/EndPage/EndDoc 直接发一页空白页。结果在状态栏 +
        弹窗提示中显示：成功或失败+原因。
        """
        if not printer:
            st, val = self._choose_printer()
            if st == "cancel":
                self.status_label.configure(text="空白页测试已取消：未选择打印机")
                return
            if st == "error":
                reason = val if isinstance(val, str) else str(val)
                self.status_label.configure(text=f"空白页测试弹窗失败：{reason}")
                messagebox.showerror("空白页测试失败", f"无法弹出打印对话框：\n{reason}")
                return
            printer = val
        if not printer:
            self.status_label.configure(text="空白页测试失败：未取得打印机名称")
            messagebox.showerror("空白页测试失败", "未取得打印机名称，无法发送测试页。")
            return

        self.status_label.configure(text=f"空白页测试：正在发送到 {printer}…")
        self.root.update_idletasks()
        try:
            hdc = self._open_printer_dc(printer, False)
            if not hdc:
                self.status_label.configure(text=f"空白页测试失败：无法连接打印机 {printer}")
                messagebox.showerror("空白页测试失败", f"无法连接打印机 {printer}")
                return
            gdi = _load_gdi()
            doc_name = "空白页打印测试"
            doc_info = DOCINFOW()
            doc_info.cbSize = ctypes.sizeof(DOCINFOW)
            doc_info.lpszDocName = doc_name
            if not gdi["StartDocW"](hdc, ctypes.byref(doc_info)):
                err = ctypes.get_last_error()
                gdi["DeleteDC"](hdc)
                self.status_label.configure(
                    text=f"空白页测试失败：StartDoc 失败（错误码 {err}）"
                )
                messagebox.showerror(
                    "空白页测试失败", f"StartDoc 失败（错误码 {err}）"
                )
                return
            if not gdi["StartPage"](hdc):
                err = ctypes.get_last_error()
                gdi["EndDoc"](hdc)
                gdi["DeleteDC"](hdc)
                self.status_label.configure(
                    text=f"空白页测试失败：StartPage 失败（错误码 {err}）"
                )
                messagebox.showerror(
                    "空白页测试失败", f"StartPage 失败（错误码 {err}）"
                )
                return
            gdi["EndPage"](hdc)
            if not gdi["EndDoc"](hdc):
                err = ctypes.get_last_error()
                gdi["DeleteDC"](hdc)
                self.status_label.configure(
                    text=f"空白页测试失败：EndDoc 失败（错误码 {err}）"
                )
                messagebox.showerror(
                    "空白页测试失败", f"EndDoc 失败（错误码 {err}）"
                )
                return
            gdi["DeleteDC"](hdc)
            self.status_label.configure(text=f"空白页测试成功：已向 {printer} 发送 1 页空白页")
            self._msg_q.put(("log", f"空白页打印测试成功：{printer}"))
            messagebox.showinfo("空白页打印测试", f"测试页发送成功：{printer}\n\n请检查打印机输出是否正常。")
        except Exception as e:
            self.status_label.configure(text=f"空白页测试失败：{e}")
            messagebox.showerror("空白页测试失败", f"发送测试页异常：{e}")
        finally:
            self.root.lift()
            self.root.attributes("-topmost", True)
            self.root.after(600, lambda: self.root.attributes("-topmost", False))

    # ------------------------------------------------------------------
    # 实际批量打印（由对话框确认后进入）
    # ------------------------------------------------------------------
    def _do_start_printing(self, printer, files_with_copies, duplex):
        """对话框确认后，临时切换默认打印机并启动后台打印线程。"""
        self._print_started_at = datetime.now().astimezone()
        self._print_printer = str(printer or "")
        self._last_printer = self._print_printer   # 供“打开打印队列”优先打开该打印机
        self._prev_printer = None
        if HAS_WIN32PRINT and printer:
            try:
                cur = _safe_text(win32print.GetDefaultPrinter())
                if cur and cur.lower() != printer.lower():
                    win32print.SetDefaultPrinter(printer)
                    self._prev_printer = cur
            except Exception:
                self._prev_printer = None

        self._running = True
        self._pause_event.set()
        self._cancel_event.clear()

        # 禁用编辑类按钮，启用控制按钮（各页签“添加/移除/清空”按钮随页签禁用）
        self.btn_start.configure(state="disabled")
        for _b in self._views[self.mode]["buttons"]:
            _b.configure(state="disabled")
        self.btn_dec.configure(state="disabled")
        self.btn_inc.configure(state="disabled")
        self.btn_all_dec.configure(state="disabled")
        self.btn_all_inc.configure(state="disabled")
        self.btn_pause.configure(state="normal", text="暂停")
        self.btn_cancel.configure(state="normal")

        self.progressbar.configure(value=0)
        items = self._items()
        # 异常文件（损坏/0字节/扩展名不符等）不参与打印，避免打印时弹修复框或失败
        good_items = [it for it in items if not it.get("status")]
        bad_count = len(items) - len(good_items)
        if not good_items:
            self._running = False
            self.btn_start.configure(state="normal")
            for _b in self._views[self.mode]["buttons"]:
                _b.configure(state="normal")
            self.btn_pause.configure(state="disabled", text="暂停")
            # 恢复份数按钮的可编辑状态，避免空打印库早退后按钮一直灰着
            self._on_select()
            messagebox.showwarning(
                "没有可打印文件",
                "当前打印库没有可正常打印的文件（全部为异常文件）。\n"
                "请先修复异常文件或从列表移除后重试。",
            )
            return
        total_copies = sum(it["copies"] for it in good_items)
        self._active_progress_copy_totals = [int(it.get("copies", 1) or 1) for it in good_items]
        self._active_progress_total_copies = total_copies
        self._active_progress_items = list(good_items)
        skip_txt = f"，跳过 {bad_count} 个异常文件" if bad_count else ""
        self.progress_label.configure(
            text=f"准备打印：共 {len(good_items)} 个文件，合计 {total_copies} 份{skip_txt}"
        )

        files_with_copies = [
            (it["path"], it["copies"], it["kind"]) for it in good_items
        ]
        # 目标打印机名传入后台线程：PPT COM 打印（子进程）与 PDF 渲染打印需要显式指定，
        # 避免依赖"切换后的默认打印机"这一隐式状态；同时覆盖残留的
        # "正在弹出打印设置对话框…"状态文本，明确当前打印目标。
        self.status_label.configure(text=f"正在打印：目标打印机 {printer}")
        self._worker_thread = threading.Thread(
            target=self._worker,
            args=(files_with_copies, duplex, printer),
            daemon=True,
        )
        self._worker_thread.start()

    def _toggle_pause(self):
        if not self._running:
            return
        if self._pause_event.is_set():
            self._pause_event.clear()
            self.btn_pause.configure(text="继续")
            self.status_label.configure(text="已暂停，点击“继续”恢复")
            self._msg_q.put(("log", "已暂停：正在打印的任务继续，后续文件将等待"))
        else:
            self._pause_event.set()
            self.btn_pause.configure(text="暂停")
            self.status_label.configure(text="")
            self._msg_q.put(("log", "已继续"))

    def _cancel_printing(self):
        if not self._running:
            return
        self._cancel_event.set()
        self._pause_event.set()  # 唤醒等待中的线程
        self.status_label.configure(text="正在取消…")
        self._msg_q.put(("log", "已请求取消；已经提交到系统打印队列的任务请在“打开打印队列”中手动取消"))

    # ------------------------------------------------------------ 后台线程
    def _worker(self, files_with_copies, duplex, printer=None):
        total = len(files_with_copies)
        results = []
        try:
            for idx, (path, copies, kind) in enumerate(files_with_copies, 1):
                if self._cancel_event.is_set():
                    self._msg_q.put(("cancelled", idx - 1, total))
                    return
                self._pause_event.wait()          # 暂停阻塞点
                if self._cancel_event.is_set():
                    self._msg_q.put(("cancelled", idx - 1, total))
                    return

                self._msg_q.put(("progress", idx, total, path, copies))
                self._msg_q.put(("page_status_start", path, kind, copies))
                if kind == "ppt":
                    ok, msg = self._print_one_ppt(path, copies, idx, total, printer)
                elif kind == "excel":
                    ok, msg = self._print_one_excel(path, copies, idx, total, printer)
                elif kind == "word":
                    ok, msg = self._print_one_word(path, copies, idx, total, printer)
                elif kind == "image":
                    ok, msg = self._print_one_image(
                        path, copies, duplex, idx, total, printer
                    )
                else:
                    ok, msg = self._print_one_pdf(path, copies, duplex, idx, total, printer)
                if not ok:
                    self._msg_q.put(("page_status_file_error", path, msg))
                results.append((path, ok, msg))
            self._msg_q.put(("done", results))
        except Exception:
            self._msg_q.put(("error", traceback.format_exc()))

    # ------------------------------------------------------------------
    # PPT 打印引擎：PowerPoint COM 优先 -> 系统关联兜底
    # ------------------------------------------------------------------
    def _print_one_ppt(self, path, copies, idx=0, total=0, printer=None):
        """打印单个 PPT。返回 (成功, 说明)。幻灯片页序保持原样。

        引擎优先级：PowerPoint COM（可设置份数、按幻灯片页序打印）
        -> 系统默认 PPT 关联程序（os.startfile(path, 'print')，仅有关联时）。
        """
        slides = self._get_ppt_slide_count(path)
        self._msg_q.put(("page_status_init", path, "ppt", copies, slides or 0))

        # WPS PrintOut does not render picture objects that live on the slide
        # master for some CAD/WPS-generated presentations.  WPS's PDF export
        # does render them, so use that PDF as the print source first.  The
        # original PPT path is kept for all status/history messages.
        if _has_wps_com():
            export_ok, export_pdf, export_dir, export_msg = self._export_ppt_wps_pdf(path)
            if export_ok:
                try:
                    self._msg_q.put((
                        "page_status_copy", path, 1, copies, "sending",
                        "WPS 已导出 PDF，正在保留母版标识并传输",
                    ))

                    def _export_pdf_progress(copy_no, page_no, page_count, status, detail=""):
                        self._msg_q.put((
                            "page_progress", path, copy_no, copies,
                            page_no, page_count, status, detail,
                        ))

                    export_pages = self._get_pdf_page_count(export_pdf) or slides or 0
                    iso = self._print_pdf_render_isolated(
                        export_pdf, copies, False, printer,
                        progress_callback=_export_pdf_progress,
                        document_name=os.path.basename(path),
                    )
                    if iso[0] == "unavailable":
                        ok, msg = self._print_pdf_render(
                            export_pdf, copies, False, printer,
                            progress_callback=_export_pdf_progress,
                            document_name=os.path.basename(path),
                        )
                    else:
                        ok, msg = iso
                    if ok:
                        detail = "已通过 WPS 导出 PDF 后打印，母版图片已保留"
                        self._msg_q.put(("page_status_complete", path, detail))
                        self._msg_q.put((
                            "file_progress", idx, total, path,
                            copies, copies, export_pages,
                        ))
                        return True, f"{detail}（{copies} 份）"
                    # A PDF was already sent to the printer.  Do not submit the
                    # same document again through a fallback path after a
                    # partial printer failure.
                    return False, f"WPS 导出 PDF 后传输失败：{msg}"
                finally:
                    import shutil
                    shutil.rmtree(export_dir, ignore_errors=True)
            else:
                self._msg_q.put((
                    "page_status_copy", path, 1, copies, "unconfirmed",
                    f"WPS 导出 PDF 失败，将尝试兼容打印：{export_msg}",
                ))

        # 方案一：PowerPoint COM（可设置份数，子进程隔离 + 作业入队校验）
        def _ppt_progress(copy_no, status, detail=""):
            if status == "sending":
                attempted_copies.add(copy_no)
            self._msg_q.put(("page_status_copy", path, copy_no, copies, status, detail))

        attempted_copies = set()
        try:
            ok, msg = self._print_ppt_com(path, copies, printer, _ppt_progress)
        except TypeError as exc:
            # 兼容外部旧版/测试替身仍使用三参数接口。
            if "positional" not in str(exc) and "argument" not in str(exc):
                raise
            ok, msg = self._print_ppt_com(path, copies, printer)
        if ok:
            self._msg_q.put(("page_status_complete", path, "已提交打印机"))
            self._msg_q.put(("file_progress", idx, total, path, copies, copies, slides))
            return True, msg
        if attempted_copies:
            return False, msg

        # 方案二：WPS 演示 COM。PowerPoint 未安装、打开失败或无法处理 WPS
        # 生成的文件时，优先交给已安装的 WPS，并同样等待目标打印队列确认。
        attempted_wps_copies = set()
        def _wps_progress(copy_no, status, detail=""):
            if status == "sending":
                attempted_wps_copies.add(copy_no)
            self._msg_q.put(("page_status_copy", path, copy_no, copies, status, detail))
        try:
            wps_ok, wps_msg = self._print_ppt_wps(path, copies, printer, _wps_progress)
        except Exception as exc:
            wps_ok, wps_msg = False, f"WPS 演示 COM 调用异常：{exc}"
        if wps_ok:
            self._msg_q.put(("page_status_complete", path, "已通过 WPS 演示提交打印机"))
            self._msg_q.put(("file_progress", idx, total, path, copies, copies, slides))
            return True, wps_msg
        if attempted_wps_copies:
            # PrintOut 已调用但 WPS 没有返回/没有对应队列作业时，继续走
            # WPS 注册的 /p 关联打印；若已明确提交到队列则不重复提交。
            retry_associated = any(
                marker in str(wps_msg)
                for marker in ("超时", "未观察到", "无法打开", "PrintOut 调用失败", "队列")
            )
            if not retry_associated:
                return False, wps_msg

        # PowerPoint 已安装但拒绝打开文件时，不再用 shell 关联重复启动，
        # 但上面的 WPS 仍有机会处理该文件。
        if "PowerPoint 无法读取该 PPT 文件" in str(msg) and not _has_wps_com():
            return False, msg

        # 方案三：系统默认 PPT 关联程序（仅当检测到关联存在时，避免 WinError 1155）
        if self._has_ppt_association():
            for i in range(copies):
                if self._cancel_event.is_set():
                    return False, "已取消"
                before = self._printer_queue_jobs(printer) if printer else None
                try:
                    # 优先读取 WPS/PowerPoint 注册的 print command；读取不到时
                    # helper 内部才回退到 Windows Shell print 动词。
                    _start_associated_ppt_print(path)
                except OSError as e:
                    if getattr(e, "winerror", None) == 1155:
                        exe = _find_wps_executable()
                        if not exe:
                            return False, (
                                "系统未设置 PPT 默认打开程序（WinError 1155），"
                                "且未找到 PowerPoint/WPS 演示程序。请设置 .ppt/.pptx 默认程序后重试。"
                            )
                        import subprocess
                        launched = False
                        launch_errors = []
                        for args in (("/p", path), ("/print", path), (path,)):
                            try:
                                subprocess.Popen([exe, *args], close_fds=True)
                                launched = True
                                break
                            except Exception as launch_exc:
                                launch_errors.append(str(launch_exc))
                        if not launched:
                            return False, "WPS 命令行打印启动失败：" + "；".join(launch_errors[-2:])
                    else:
                        return False, f"调用系统打印失败：{e}"
                except Exception as e:
                    return False, f"调用系统打印失败：{e}"
                job, queue_reason = self._wait_for_ppt_queue_job(
                    printer, path, before, timeout=150.0, expected_pages=slides
                )
                if job is None:
                    _ppt_progress(i + 1, "unconfirmed", queue_reason)
                    return False, f"系统关联程序已启动，但第 {i + 1}/{copies} 份未确认入队：{queue_reason}"
                self._msg_q.put(
                    ("file_progress", idx, total, path, i + 1, copies, slides)
                )
                _ppt_progress(
                    i + 1, "queued",
                    f"关联程序提交的整份作业已进入队列（JobId {job.get('JobId')}）",
                )
                if i < copies - 1:
                    time.sleep(1.5)
            return True, f"系统关联程序已提交 {copies} 份 PPT 作业，并已逐份观察到目标打印队列任务"

        # COM 与系统关联均不可用：明确报告 PowerPoint/WPS 两套原因。
        return False, (
            "PowerPoint/WPS 演示 COM 均未能完成打印，且系统未设置 PPT 默认打开程序"
            "（WinError 1155 根因）。请安装或修复 Microsoft Office / WPS Office，"
            "或将 PPT 另存为 PDF 后使用 PDF 批量打印模式。"
        )

    def _export_ppt_wps_pdf(self, path):
        """Use an isolated WPS process to export a PPT/PPTX to a temporary PDF.

        Returns ``(ok, pdf_path, temp_dir, detail)``.  The caller owns the
        temporary directory on success and must remove it after printing.
        """
        import json as _json
        import multiprocessing
        import tempfile
        import shutil

        folder = tempfile.mkdtemp(prefix="ppt_wps_pdf_")
        pdf_path = os.path.join(folder, "export.pdf")
        result_file = os.path.join(folder, "result.json")
        # Materialize master pictures on a temporary PPTX so both WPS PDF
        # export and direct PrintOut see the same explicit page objects.
        # The original presentation is never modified.
        materialized_path, materialized_dir = _materialize_pptx_master_images(path)
        try:
            proc = multiprocessing.Process(
                target=_wps_export_pdf_worker,
                args=(materialized_path, pdf_path, result_file),
                daemon=True,
            )
            proc.start()
            deadline = time.time() + 120
            while proc.is_alive():
                if self._cancel_event.is_set():
                    proc.terminate()
                    proc.join(5)
                    return False, "", folder, "用户已取消 WPS PDF 导出"
                if time.time() > deadline:
                    proc.terminate()
                    proc.join(5)
                    return False, "", folder, "WPS PDF 导出超时（120 秒）"
                time.sleep(0.2)
            proc.join(5)
            if proc.exitcode != 0:
                return False, "", folder, f"WPS PDF 导出进程异常退出（退出码 {proc.exitcode}）"
            try:
                with open(result_file, encoding="utf-8") as f:
                    result = _json.load(f)
            except Exception:
                return False, "", folder, "WPS PDF 导出进程没有返回结果"
            if not result.get("ok"):
                return False, "", folder, str(result.get("msg", "WPS PDF 导出失败"))
            if not os.path.isfile(pdf_path) or os.path.getsize(pdf_path) < 128:
                return False, "", folder, "WPS 报告导出成功，但临时 PDF 不存在或为空"
            return True, pdf_path, folder, str(result.get("msg", "WPS PDF 导出成功"))
        except Exception as exc:
            return False, "", folder, f"WPS PDF 导出异常：{exc}"
        finally:
            import shutil
            if materialized_dir:
                shutil.rmtree(materialized_dir, ignore_errors=True)
            # Keep a successful directory alive until the caller has printed
            # the PDF.  Failure paths can be removed immediately.
            if not os.path.isfile(pdf_path):
                shutil.rmtree(folder, ignore_errors=True)

    def _print_ppt_wps(self, path, copies, printer=None, progress_callback=None):
        """通过 WPS 演示 COM 打印 PPT/PPTX，并隔离到独立进程。"""
        import json as _json
        import multiprocessing
        import tempfile

        folder = tempfile.mkdtemp(prefix="ppt_wps_")
        result_file = os.path.join(folder, "result.json")
        progress_file = os.path.join(folder, "progress.jsonl")
        materialized_path, materialized_dir = _materialize_pptx_master_images(path)
        try:
            proc = multiprocessing.Process(
                target=_wps_com_print_worker,
                args=(materialized_path, int(copies), printer, result_file, progress_file),
                daemon=True,
            )
            proc.start()
            offset = 0
            # WPS PrintOut 在已有交互实例忙时可能阻塞；隔离进程最多等待 90 秒，
            # 超时后由调用方继续走文件关联打印兜底，不阻塞主界面。
            deadline = time.time() + 90
            while proc.is_alive():
                offset = self._read_ppt_progress(progress_file, offset, progress_callback)
                if time.time() > deadline:
                    proc.terminate()
                    proc.join(5)
                    return False, "WPS 演示打印超时（90 秒），将尝试 WPS 文件关联打印"
                time.sleep(0.2)
            proc.join(5)
            self._read_ppt_progress(progress_file, offset, progress_callback)
            if proc.exitcode != 0:
                return False, f"WPS 演示 COM 子进程异常退出（退出码 {proc.exitcode}）"
            try:
                with open(result_file, encoding="utf-8") as f:
                    result = _json.load(f)
            except Exception:
                return False, "WPS 演示 COM 子进程无结果输出"
            return bool(result.get("ok")), str(result.get("msg", "WPS 演示 COM 打印失败"))
        except Exception as exc:
            return False, f"WPS 演示 COM 子进程异常：{exc}"
        finally:
            import shutil
            if materialized_dir:
                shutil.rmtree(materialized_dir, ignore_errors=True)
            shutil.rmtree(folder, ignore_errors=True)

    def _get_ppt_slide_count(self, path):
        """返回 PPT 幻灯片数；解析失败返回 None（不影响打印）。"""
        try:
            import win32com.client
            dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
            app = dispatch("PowerPoint.Application")
            try:
                pres, _open_mode = _open_powerpoint_presentation(app, path)
                try:
                    return int(pres.Slides.Count)
                finally:
                    pres.Close()
            finally:
                try:
                    app.Quit()
                except Exception:
                    pass
        except Exception:
            # 没有 PowerPoint 时，尝试从 WPS 演示读取页数，供队列完整传输校验使用。
            try:
                import win32com.client
                for progid in _WPS_PRESENTATION_PROGIDS:
                    for factory_name in ("DispatchEx", "Dispatch"):
                        app = None
                        pres = None
                        try:
                            factory = getattr(win32com.client, factory_name)
                            app = factory(progid)
                            try:
                                app.Visible = False
                            except Exception:
                                pass
                            presentations = getattr(app, "Presentations")
                            # WPS 的 Open 参数顺序与 PowerPoint 兼容层不同：
                            # ReadOnly=False、Untitled=True、WithWindow=False 更稳定。
                            for opener in (
                                lambda: presentations.Open(path, False, True, False),
                                lambda: presentations.Open(path, True, False, False),
                                lambda: presentations.Open(path, False, False, False),
                                lambda: presentations.Open(path),
                            ):
                                for _attempt in range(2):
                                    try:
                                        pres = opener()
                                        break
                                    except Exception:
                                        try:
                                            import pythoncom
                                            pythoncom.PumpWaitingMessages()
                                        except Exception:
                                            pass
                                        time.sleep(0.3)
                                if pres is not None:
                                    break
                            if pres is not None:
                                return int(getattr(pres.Slides, "Count"))
                        except Exception:
                            pass
                        finally:
                            try:
                                if pres is not None:
                                    pres.Close()
                            except Exception:
                                pass
                            try:
                                if app is not None:
                                    app.Quit()
                            except Exception:
                                pass
            except Exception:
                pass
            # PPTX 是 ZIP 包，即使 WPS COM 返回忙或没有 Slides 属性，也能
            # 从包内 slide XML 数量得到可靠目标页数，供打印队列确认使用。
            return _count_pptx_slides_from_zip(path)

    def _printer_queue_jobs(self, printer):
        if not printer:
            return None
        handle = None
        try:
            import win32print as _win32print
            handle = _win32print.OpenPrinter(printer)
            return _win32print.EnumJobs(handle, 0, 99, 2)
        except Exception:
            return None
        finally:
            try:
                if handle is not None:
                    _win32print.ClosePrinter(handle)
            except Exception:
                pass

    def _wait_for_ppt_queue_job(self, printer, path, before, timeout=150.0,
                                expected_pages=1, progress_callback=None):
        if before is None:
            return None, "无法读取提交前的打印队列快照"
        before_ids = {
            int(job["JobId"]) for job in before if job.get("JobId") is not None
        }
        document = os.path.basename(path).lower()
        document_stem = os.path.splitext(document)[0]
        deadline = time.monotonic() + timeout
        found_id = None
        last_job = None
        last_signature = None
        while True:
            jobs = self._printer_queue_jobs(printer)
            if jobs is None:
                return None, f"无法读取 {printer} 的打印队列"
            for job in jobs:
                job_id = job.get("JobId")
                if job_id is None:
                    continue
                name = str(job.get("pDocument", "")).lower()
                if found_id is not None:
                    if int(job_id) != found_id:
                        continue
                elif int(job_id) in before_ids:
                    continue
                elif not (document in name or document_stem in name or name == path.lower()):
                    continue
                found_id = int(job_id)
                last_job = job
                status = int(job.get("Status") or 0)
                total = int(job.get("TotalPages") or 0)
                printed = int(job.get("PagesPrinted") or 0)
                error_mask = sum((2, 32, 64, 512, 1024))
                if status & error_mask:
                    return None, (
                        f"JobId {found_id} 打印队列报告错误状态 {status}；"
                        f"页面 {printed}/{total}，目标 {expected_pages} 页"
                    )
                if total >= expected_pages and printed >= expected_pages and status & (128 | 4096):
                    return job, (
                        f"JobId {found_id} 已完成全部 {printed}/{expected_pages} 页"
                    )
                signature = (status, total, printed)
                if signature != last_signature and progress_callback:
                    progress_callback(
                        1, "spooling",
                        f"JobId {found_id}：打印端口已接收 {printed}/{max(total, expected_pages)} 页"
                    )
                last_signature = signature
                break
            else:
                if found_id is not None:
                    last_status = int((last_job or {}).get("Status") or 0)
                    total = int((last_job or {}).get("TotalPages") or 0)
                    printed = int((last_job or {}).get("PagesPrinted") or 0)
                    if total >= expected_pages and printed >= expected_pages and last_status & (128 | 4096):
                        return last_job, (
                            f"JobId {found_id} 已在队列中完成全部 {printed}/{expected_pages} 页后退出"
                        )
                    return None, (
                        f"JobId {found_id} 在页面传输完成前从队列消失；"
                        f"最后状态 {last_status}，页面 {printed}/{total}，目标 {expected_pages} 页"
                    )
            if time.monotonic() >= deadline:
                observed = [
                    f"JobId {job.get('JobId')}: {job.get('pDocument', '')}"
                    for job in jobs
                    if job.get("JobId") is not None and int(job["JobId"]) not in before_ids
                ]
                extra = "；观察到但无法关联的作业：" + " | ".join(observed[:5]) if observed else ""
                return None, (
                    f"{timeout:g} 秒内未观察到文件名匹配且完整传输 {expected_pages} 页的作业"
                    + extra
                )
            time.sleep(0.1)

    def _print_ppt_com(self, path, copies, printer=None, progress_callback=None):
        """用 PowerPoint COM 打印 PPT（独立子进程隔离执行）。

        两个关键点（对应两轮踩坑）：
        1. win32com 动态分派(Dispatch)下 PrintOut 带命名参数/多余位置参数会抛
           TypeError，必须用无参调用 PrintOut()（打印全部幻灯片、页序不变），
           份数通过循环逐份提交。
        2. 后台线程直接 Dispatch PowerPoint 时，PrintOut() 返回成功但打印作业
           会被静默丢弃（实测 20s 消息泵仍无作业入队）；改为独立子进程在主线程
           语义下执行，并显式 SetDefaultPrinter(printer)，打印后对比队列作业
           集合，确认作业真实进入系统打印队列才返回成功，从根上消除
           "点打印没反应 / 界面只剩传输、实际无输出"的静默失败。
        """
        import json as _json
        import subprocess
        import sys
        import textwrap as _tw

        # PowerPoint COM 必须在独立 multiprocessing 子进程中执行；
        # 这样源码运行和 PyInstaller 运行使用同一条可靠路径，避免
        # `python -c` 子进程在 COM 消息泵/打印驱动下静默丢作业。
        return self._print_ppt_com_frozen(path, copies, printer, progress_callback)

        script = _tw.dedent(
            f"""
            import json, sys, time, traceback
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            path = {path!r}
            copies = {copies}
            printer = {printer!r}
            def _queue_jobs(prn):
                h = None
                try:
                    import win32print
                    h = win32print.OpenPrinter(prn)
                    return win32print.EnumJobs(h, 0, 99, 2)
                except Exception:
                    return None
                finally:
                    try:
                        if h is not None:
                            win32print.ClosePrinter(h)
                    except Exception:
                        pass
            try:
                import win32print, win32com.client
                if printer:
                    try:
                        win32print.SetDefaultPrinter(printer)
                    except Exception as e:
                        print(json.dumps({{"ok": False, "msg": "无法将默认打印机切换到 " + printer + "：" + str(e)}}))
                        sys.exit(0)
                dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
                app = dispatch("PowerPoint.Application")
                try:
                    pres, _open_mode = _open_powerpoint_presentation(app, path)
                    try:
                        for _i in range(copies):
                            copy_no = _i + 1
                            print(json.dumps({{"event": "copy", "copy": copy_no, "status": "sending"}}), flush=True)
                            before = _queue_jobs(printer) if printer else None
                            # 无参调用：动态分派下 PrintOut 不接受命名/多余参数
                            pres.PrintOut()
                            if not printer:
                                print(json.dumps({{"event": "copy", "copy": copy_no, "status": "unconfirmed", "detail": "未指定目标打印机，无法确认队列"}}), flush=True)
                                print(json.dumps({{"ok": False, "msg": "PowerPoint 已调用 PrintOut，但未指定目标打印机，无法确认打印队列"}}))
                                sys.exit(0)
                            observed = None
                            found_job = False
                            doc_name = path.replace("/", chr(92)).rsplit(chr(92), 1)[-1].lower()
                            doc_stem = doc_name.rsplit(".", 1)[0]
                            for _wait in range(200):
                                observed = _queue_jobs(printer)
                                if observed is None:
                                    break
                                before_ids = {{int(j.get("JobId")) for j in (before or []) if j.get("JobId") is not None}}
                                candidates = [j for j in observed if j.get("JobId") not in before_ids]
                                if candidates:
                                    matched = [
                                        j for j in candidates
                                        if doc_name in str(j.get("pDocument", "")).lower()
                                        or doc_stem in str(j.get("pDocument", "")).lower()
                                        or str(j.get("pDocument", "")).lower() == path.lower()
                                    ]
                                    if matched or candidates:
                                        job = matched[0] if matched else candidates[0]
                                        jid = job.get("JobId")
                                        found_job = True
                                        suffix = "" if matched else "；队列名称被驱动改写"
                                        print(json.dumps({{"event": "copy", "copy": copy_no, "status": "queued", "detail": "已观察到作业进入队列（JobId " + str(jid) + "）" + suffix}}), flush=True)
                                        break
                                if _wait < 199:
                                    time.sleep(0.1)
                            else:
                                observed = observed or []
                            if observed is None:
                                detail = "无法读取目标打印机队列（权限/打印后台处理程序不可用）"
                                print(json.dumps({{"event": "copy", "copy": copy_no, "status": "unconfirmed", "detail": detail}}), flush=True)
                                print(json.dumps({{"ok": False, "msg": "PowerPoint 已调用 PrintOut，但无法读取 " + printer + " 的打印队列：" + detail}}))
                                sys.exit(0)
                            if not found_job:
                                detail = "调用 PrintOut 后在 10 秒内未观察到文件名匹配的新作业（可能被驱动拒绝或作业已瞬时完成）"
                                print(json.dumps({{"event": "copy", "copy": copy_no, "status": "unconfirmed", "detail": detail}}), flush=True)
                                print(json.dumps({{"ok": False, "msg": "PowerPoint 第 " + str(copy_no) + " 份未确认进入 " + printer + " 队列：" + detail}}))
                                sys.exit(0)
                    finally:
                        try:
                            pres.Close()
                        except Exception:
                            pass
                finally:
                    try:
                        app.Quit()
                    except Exception:
                        pass
                print(json.dumps({{"ok": True, "msg": "已通过 PowerPoint 打印（" + str(copies) + " 份）"}}))
            except Exception as e:
                print(json.dumps({{"ok": False, "msg": "PowerPoint COM 打印失败：" + str(e)}}))
            """
        )
        try:
            r = subprocess.Popen(
                [sys.executable, "-c", script],
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            line_q = queue.Queue()
            def _read_stdout():
                try:
                    for _line in r.stdout:
                        line_q.put(_line)
                finally:
                    line_q.put(None)
            threading.Thread(target=_read_stdout, daemon=True).start()
            lines = []
            deadline = time.time() + 150
            eof = False
            while time.time() < deadline:
                try:
                    _line = line_q.get(timeout=0.2)
                except queue.Empty:
                    continue
                if _line is None:
                    eof = True
                    break
                lines.append(_line)
                try:
                    _obj = _json.loads(_line)
                    if _obj.get("event") == "copy" and progress_callback:
                        progress_callback(
                            int(_obj.get("copy", 1)),
                            str(_obj.get("status", "")),
                            str(_obj.get("detail", "")),
                        )
                except Exception:
                    pass
            if not eof and r.poll() is None:
                r.terminate()
                return (False, "PowerPoint COM 打印超时（150 秒），请检查 PowerPoint 对话框或打印机状态")
            r.wait(timeout=5)
            out = "".join(lines).strip()
            if not out:
                return False, "PowerPoint COM 子进程无有效输出（未返回打印状态）"
            try:
                data = _json.loads(out.splitlines()[-1])
            except Exception:
                return (
                    False,
                    "PowerPoint COM 子进程无有效输出："
                    + out[:200].strip(),
                )
            if data.get("ok"):
                return True, data.get("msg", "已通过 PowerPoint 打印")
            return False, data.get("msg", "PowerPoint COM 打印失败")
        except Exception as e:
            return False, f"PowerPoint COM 打印子进程异常：{e}"

    def _print_ppt_com_frozen(self, path, copies, printer=None, progress_callback=None):
        import json as _json
        import multiprocessing
        import tempfile

        folder = tempfile.mkdtemp(prefix="ppt_com_")
        result_file = os.path.join(folder, "result.json")
        progress_file = os.path.join(folder, "progress.jsonl")
        try:
            proc = multiprocessing.Process(
                target=_ppt_com_print_worker,
                args=(path, int(copies), printer, result_file, progress_file),
                daemon=True,
            )
            proc.start()
            offset = 0
            deadline = time.time() + 150
            while proc.is_alive():
                offset = self._read_ppt_progress(progress_file, offset, progress_callback)
                if time.time() > deadline:
                    proc.terminate()
                    proc.join(5)
                    return False, "PowerPoint COM 打印超时（150 秒），请检查 PowerPoint 对话框或打印机状态"
                time.sleep(0.2)
            proc.join(5)
            self._read_ppt_progress(progress_file, offset, progress_callback)
            if proc.exitcode != 0:
                return False, f"PowerPoint COM 子进程异常退出（退出码 {proc.exitcode}）"
            try:
                with open(result_file, encoding="utf-8") as f:
                    result = _json.load(f)
            except Exception:
                return False, "PowerPoint COM 子进程无结果输出"
            return bool(result.get("ok")), str(result.get("msg", "PowerPoint COM 打印失败"))
        except Exception as e:
            return False, f"PowerPoint COM 子进程异常：{e}"
        finally:
            import shutil
            shutil.rmtree(folder, ignore_errors=True)

    def _read_ppt_progress(self, progress_file, offset, callback):
        if not callback:
            return offset
        try:
            with open(progress_file, encoding="utf-8") as f:
                f.seek(offset)
                for line in f:
                    try:
                        event = __import__("json").loads(line)
                        if event.get("event") == "copy":
                            callback(
                                int(event.get("copy", 1)),
                                str(event.get("status", "")),
                                str(event.get("detail", "")),
                            )
                    except Exception:
                        pass
                return f.tell()
        except OSError:
            return offset

    def _has_ppt_association(self):
        """检测系统是否为 .ppt/.pptx 配置了默认打开程序。"""
        import winreg
        for ext in (".ppt", ".pptx"):
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CURRENT_USER,
                    r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts"
                    + f"\\{ext}\\UserChoice",
                ) as k:
                    winreg.QueryValueEx(k, "ProgId")
                    return True
            except OSError:
                pass
            # 无 UserChoice 时退回 ProgId 默认值
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT, ext
                ) as k:
                    winreg.QueryValueEx(k, "")
                    return True
            except OSError:
                continue
        # WPS 某些版本只写入 HKLM\...\Common，不写 FileExts\UserChoice；
        # 找到安装程序即可走命令行打印兜底。
        return bool(_find_wps_executable())

    # ------------------------------------------------------------------
    # Excel / Word 打印引擎：Office COM（子进程隔离）-> WPS COM -> 关联打印
    # ------------------------------------------------------------------
    def _print_office_com_isolated(self, kind, path, copies, printer=None,
                                   progress_callback=None, dry_run=False):
        """Excel/Word COM 打印放到独立子进程，隔离 Office COM 崩溃。

        dry_run=True 时只打开文档并读取结构（不调用 PrintOut），用于自检。
        """
        import json as _json
        import multiprocessing
        import shutil
        import tempfile

        folder = tempfile.mkdtemp(prefix="office_com_")
        result_file = os.path.join(folder, "result.json")
        progress_file = os.path.join(folder, "progress.jsonl")
        label = "Excel" if kind == "excel" else "Word"
        try:
            proc = multiprocessing.Process(
                target=_office_com_print_worker,
                args=(kind, path, int(copies), printer, result_file,
                      progress_file, bool(dry_run)),
                daemon=True,
            )
            proc.start()
            offset = 0
            deadline = time.time() + 600
            while proc.is_alive():
                offset = self._read_ppt_progress(progress_file, offset, progress_callback)
                if self._cancel_event.is_set():
                    try:
                        proc.terminate()
                        proc.join(5)
                    except Exception:
                        pass
                    return False, "已取消"
                if time.time() > deadline:
                    try:
                        proc.terminate()
                        proc.join(5)
                    except Exception:
                        pass
                    return False, (
                        f"{label} COM 打印超时（600 秒），请检查 Office 对话框或打印机状态"
                    )
                time.sleep(0.2)
            proc.join(5)
            self._read_ppt_progress(progress_file, offset, progress_callback)
            if proc.exitcode != 0:
                return False, f"{label} COM 子进程异常退出（退出码 {proc.exitcode}）"
            try:
                with open(result_file, encoding="utf-8") as f:
                    result = _json.load(f)
            except Exception:
                return False, f"{label} COM 子进程无结果输出"
            return bool(result.get("ok")), str(result.get("msg", f"{label} 打印失败"))
        except Exception as exc:
            return False, f"{label} COM 打印子进程异常：{exc}"
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def _print_office_associated(self, path, copies, printer=None):
        """Office/WPS COM 不可用时，用系统关联程序提交打印（份数可能受程序限制）。"""
        last_error = ""
        started = False
        total = max(1, int(copies))
        for copy_no in range(1, total + 1):
            try:
                _start_associated_print(path)
                started = True
            except Exception as exc:
                last_error = str(exc)
                break
            if copy_no < total:
                time.sleep(1.2)
        if started:
            return True, (
                "已通过系统关联程序提交打印（关联程序可能不支持精确份数，"
                "建议安装 Office/WPS 以逐份控制）"
            )
        return False, f"系统关联打印失败：{last_error or '未找到可用的关联打印程序'}"

    def _print_one_excel(self, path, copies, idx=0, total=0, printer=None):
        return self._print_one_office("excel", path, copies, idx, total, printer)

    def _print_one_word(self, path, copies, idx=0, total=0, printer=None):
        return self._print_one_office("word", path, copies, idx, total, printer)

    def _print_one_office(self, kind, path, copies, idx=0, total=0, printer=None):
        """Excel/Word 单文件打印：Office COM → WPS COM → 系统关联兜底。"""
        label = "Excel" if kind == "excel" else "Word"
        self._msg_q.put(("page_status_init", path, kind, copies, 0))

        def _progress(copy_no, status, detail=""):
            self._msg_q.put(("page_status_copy", path, copy_no, copies, status, detail))

        try:
            ok, msg = self._print_office_com_isolated(
                kind, path, copies, printer, _progress
            )
        except Exception as exc:
            ok, msg = False, f"{label} COM 打印异常：{exc}"
        if ok:
            self._msg_q.put(("page_status_complete", path, "已提交打印机"))
            self._msg_q.put(("file_progress", idx, total, path, copies, copies, 0))
            return True, msg
        if "已取消" in str(msg):
            return False, msg

        try:
            assoc_ok, assoc_msg = self._print_office_associated(path, copies, printer)
        except Exception as exc:
            assoc_ok, assoc_msg = False, f"系统关联打印异常：{exc}"
        if assoc_ok:
            self._msg_q.put(("page_status_complete", path, "已通过系统关联程序提交"))
            self._msg_q.put(("file_progress", idx, total, path, copies, copies, 0))
            return True, f"{assoc_msg}（COM 失败：{msg}）"
        return False, f"{label} 打印失败：{msg}；关联打印也失败：{assoc_msg}"

    # ------------------------------------------------------------------
    # 图片打印引擎：Pillow 解码 + GDI 直发（份数/双面可控）
    # ------------------------------------------------------------------
    def _print_one_image(self, path, copies, duplex, idx=0, total=0, printer=None):
        """打印单张图片：等比缩放居中、逐份提交；返回 (成功, 说明)。"""
        self._msg_q.put(("page_status_init", path, "image", copies, 1))
        prn = printer or get_default_printer_name()
        if not prn:
            return self._print_image_associated_fallback(
                path, copies, "无法获取默认打印机", idx, total
            )
        try:
            from PIL import Image  # noqa: F401  提前确认依赖
        except Exception as exc:
            return self._print_image_associated_fallback(
                path, copies, f"缺少 Pillow：{exc}", idx, total
            )

        hdc = 0
        gdi = None
        job_open = False
        try:
            try:
                from PIL import Image
                with Image.open(path) as img:
                    iw, ih = img.size
            except Exception as exc:
                return False, f"图片无法打开：{exc}"
            if min(iw, ih) <= 0:
                return False, "图片尺寸无效"
            orientation = _orientation_for_page(iw, ih)
            gdi = _load_gdi()
            hdc = _open_printer_dc_impl(prn, bool(duplex), orientation=orientation)
            if not hdc:
                return False, f"无法连接打印机：{prn}"
            pw = gdi["GetDeviceCaps"](hdc, HORZRES)
            ph = gdi["GetDeviceCaps"](hdc, VERTRES)
            if min(pw, ph) <= 0:
                return False, "无法读取打印机可打印区域"
            # 只解码/缩放一次，多份复用同一份 DIB，避免重复占用内存
            wpx, hpx, data, bmi, _iw, _ih = _image_to_dib(path, pw, ph)
            dx = max(0, (pw - wpx) // 2)
            dy = max(0, (ph - hpx) // 2)
            total_copies = max(1, int(copies))
            for copy_no in range(1, total_copies + 1):
                while not self._pause_event.is_set():
                    if self._cancel_event.is_set():
                        return False, "已取消"
                    time.sleep(0.1)
                if self._cancel_event.is_set():
                    return False, "已取消"
                self._msg_q.put(("page_progress", path, copy_no, total_copies, 1, 1, "sending"))
                di = DOCINFOW()
                di.cbSize = ctypes.sizeof(DOCINFOW)
                di.lpszDocName = os.path.basename(path)
                if gdi["StartDocW"](hdc, ctypes.byref(di)) <= 0:
                    raise RuntimeError(f"StartDoc 失败，错误码 {ctypes.get_last_error()}")
                job_open = True
                if not gdi["StartPage"](hdc):
                    raise RuntimeError("StartPage 失败")
                gdi["StretchDIBits"](
                    hdc, dx, dy, wpx, hpx, 0, 0, wpx, hpx,
                    data, ctypes.byref(bmi), DIB_RGB_COLORS, SRCCOPY,
                )
                gdi["EndPage"](hdc)
                if gdi["EndDoc"](hdc) <= 0:
                    job_open = False
                    raise RuntimeError(f"EndDoc 失败，错误码 {ctypes.get_last_error()}")
                job_open = False
                self._msg_q.put(("page_progress", path, copy_no, total_copies, 1, 1, "sent"))
                self._msg_q.put((
                    "file_progress", idx, total, path, copy_no, total_copies, 1
                ))
            self._msg_q.put(("page_status_complete", path, "已提交打印机"))
            return True, f"已向 {prn} 提交 {total_copies} 份图片（每份 1 页）"
        except Exception as exc:
            if job_open and gdi and hdc:
                try:
                    gdi["AbortDoc"](hdc)
                except Exception:
                    pass
            return False, f"图片打印失败：{exc}"
        finally:
            if hdc and gdi:
                try:
                    gdi["DeleteDC"](hdc)
                except Exception:
                    pass

    def _print_image_associated_fallback(self, path, copies, reason, idx=0, total=0):
        try:
            assoc_ok, assoc_msg = self._print_office_associated(path, copies, None)
        except Exception as exc:
            assoc_ok, assoc_msg = False, f"关联打印异常：{exc}"
        if assoc_ok:
            self._msg_q.put(("page_status_complete", path, "已通过系统关联程序提交"))
            self._msg_q.put(("file_progress", idx, total, path, copies, copies, 1))
            return True, f"{assoc_msg}（图片直打不可用：{reason}）"
        return False, f"图片打印失败：{reason}；{assoc_msg}"

    def _print_one_pdf(self, path, copies, duplex, idx=0, total=0, printer=None):
        """打印单个 PDF。返回 (成功, 说明)。页面顺序保持原样。

        显式选择打印机时优先渲染直发，避免 Acrobat 静默打印到其他打印机。
        默认使用子进程隔离，避免 PDF 底层渲染异常影响主窗口。
        """
        pages = self._get_pdf_page_count(path)
        self._msg_q.put(("page_status_init", path, "pdf", copies, pages or 0))

        def _pdf_progress(copy_no, page_no, page_count, status, detail=""):
            self._msg_q.put(
                ("page_progress", path, copy_no, copies, page_no, page_count, status, detail)
            )

        # 方案一：Adobe Acrobat（可设置份数/双面，按文档页序打印）
        if not printer and not HAS_PDFIUM and self._try_acrobat_print(path, copies, duplex):
            note = "双面" if duplex else "单面"
            self._msg_q.put(("page_status_complete", path, "已提交打印机"))
            self._msg_q.put(
                ("file_progress", idx, total, path, copies, copies, pages)
            )
            return True, f"已通过 Adobe Acrobat 打印（{copies} 份，{note}）"

        # 方案二：pypdfium2 渲染 + GDI 直发打印机（不依赖 PDF 默认关联程序）。
        # 默认在独立子进程中执行：超复杂/异常 PDF 若触发底层 C 库崩溃，
        # 只丢失当前文件，不会再让整个软件闪退。
        iso = self._print_pdf_render_isolated(
            path, copies, duplex, printer,
            progress_callback=_pdf_progress,
        )
        if iso[0] != "unavailable":
            ok, msg = iso
            if ok:
                self._msg_q.put(("page_status_complete", path, "全部页面已提交打印机"))
                self._msg_q.put(
                    ("file_progress", idx, total, path, copies, copies, pages)
                )
                return True, msg
            return False, msg
        # 子进程机制不可用（极少数环境）：降级主进程渲染（带逐页保护）
        ok, msg = self._print_pdf_render(
            path, copies, duplex, printer,
            progress_callback=_pdf_progress,
        )
        if ok:
            self._msg_q.put(("page_status_complete", path, "全部页面已提交打印机"))
            self._msg_q.put(
                ("file_progress", idx, total, path, copies, copies, pages)
            )
            return True, msg

        # 方案三：系统默认 PDF 程序（仅当检测到关联存在时，避免 WinError 1155）
        if self._has_pdf_association():
            for i in range(copies):
                if self._cancel_event.is_set():
                    return False, "已取消"
                try:
                    os.startfile(path, "print")
                except OSError as e:
                    if getattr(e, "winerror", None) == 1155:
                        return False, (
                            "系统未设置 PDF 默认打开程序（WinError 1155），"
                            "且渲染打印引擎不可用。请检查 pypdfium2 是否安装，"
                            "或在 Windows 设置中为 .pdf 设置默认程序后重试。"
                        )
                    return False, f"调用系统打印失败：{e}"
                except Exception as e:
                    return False, f"调用系统打印失败：{e}"
                self._msg_q.put(
                    ("file_progress", idx, total, path, i + 1, copies, pages)
                )
                self._msg_q.put((
                    "page_status_copy", path, i + 1, copies, "started",
                    "关联程序已启动；打印队列未确认",
                ))
                if i < copies - 1:
                    time.sleep(1.5)
            time.sleep(2.0)
            m = f"已启动系统默认 PDF 程序（{copies} 份），打印队列未确认"
            if duplex:
                m += "；双面设置当前方案不支持，已忽略"
            return False, m

        # 两个引擎均不可用且无 PDF 关联：明确报告（不再静默 1155）
        return False, (
            "渲染打印失败（" + (msg or "未知错误") + "），且系统未设置 PDF 默认打开程序"
            "（WinError 1155 根因）。请安装 Adobe Acrobat 或 pypdfium2 依赖，"
            "或为 .pdf 配置默认打开程序后重试。"
        )

    def _get_pdf_page_count(self, path):
        """返回 PDF 页数；解析失败返回 None（不影响打印）。

        解析放到独立子进程执行：重型 PDF（超大内容流/超界矢量等）可能触发
        MuPDF / pypdf 底层 C 层崩溃，子进程隔离可避免主程序闪退。
        """
        import json
        import multiprocessing
        import tempfile
        import time

        token = "pdfcnt_%d_%d" % (os.getpid(), int(time.time() * 1000))
        result_file = os.path.join(tempfile.gettempdir(), token + ".result")
        try:
            proc = multiprocessing.Process(
                target=_count_pdf_pages_worker,
                args=(path, result_file),
                daemon=True,
            )
            proc.start()
        except Exception:
            return None

        deadline = time.time() + 60
        try:
            while proc.is_alive() and time.time() < deadline:
                time.sleep(0.1)
            if proc.is_alive():
                try:
                    proc.terminate()
                    proc.join(3)
                except Exception:
                    pass
                return None
            if proc.exitcode != 0:
                return None
            try:
                with open(result_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                return data.get("pages")
            except Exception:
                return None
        finally:
            try:
                os.remove(result_file)
            except Exception:
                pass

    def _try_acrobat_print(self, path, copies, duplex):
        """尝试用 Acrobat COM 打印（子进程隔离）；失败返回 False（调用方回退）。

        Acrobat COM 是 C 层组件：重型 PDF（超大内容流/超界矢量/未嵌入中文字体）
        打开时 C 层崩溃无法被 Python try/except 捕获。放入独立子进程后，
        崩溃只丢失当前文件，主程序不再闪退。
        """
        import json
        import multiprocessing
        import tempfile
        import time

        token = "acb_%d_%d" % (os.getpid(), int(time.time() * 1000))
        result_file = os.path.join(tempfile.gettempdir(), token + ".result")
        try:
            os.remove(result_file)
        except Exception:
            pass
        try:
            proc = multiprocessing.Process(
                target=_acrobat_print_worker,
                args=(path, int(copies), bool(duplex), result_file),
                daemon=True,
            )
            proc.start()
        except Exception:
            return False

        deadline = time.time() + 120
        try:
            while proc.is_alive():
                if self._cancel_event.is_set():
                    try:
                        proc.terminate()
                        proc.join(3)
                    except Exception:
                        pass
                    return False
                if time.time() > deadline:
                    try:
                        proc.terminate()
                        proc.join(3)
                    except Exception:
                        pass
                    return False
                time.sleep(0.2)

            if proc.exitcode != 0:
                return False
            try:
                with open(result_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                return bool(data.get("ok"))
            except Exception:
                return False
        finally:
            try:
                os.remove(result_file)
            except Exception:
                pass

    # ------------------------------------------------------------------
    # 渲染打印引擎：pypdfium2 渲染 + GDI 直发打印机
    # ------------------------------------------------------------------
    def _open_printer_dc(self, printer_name, duplex):
        """以指定打印机名创建打印机 HDC；duplex 为 True 时通过 DEVMODE 请求双面。

        返回 HDC（int）；失败返回 0。打印机名中文也可正确处理（Unicode API）。
        """
        return _open_printer_dc_impl(printer_name, duplex)

    def _print_pdf_render_isolated(self, path, copies, duplex, printer=None, dry_run=False,
                                   progress_callback=None, document_name=None):
        """将单个 PDF 的渲染打印放到独立子进程执行，隔离底层 C 库崩溃。

        重型/异常 PDF（超大内容流、坐标超界、未嵌入中文字体等）可能触发
        pypdfium2 / GDI 的 C 层崩溃；此类崩溃无法被 Python try/except 捕获，
        以前会导致整个软件闪退。子进程方案下最多丢失当前文件，主程序不受影响。

        返回：
          ("unavailable", 原因) —— 子进程机制不可用，调用方应降级主进程路径
          (True, 说明)  —— 全部页面提交完成
          (False, 说明) —— 打印失败/取消/子进程崩溃/超时
        """
        import json
        import multiprocessing
        import tempfile
        import time

        token = "pdfsub_%d_%d" % (os.getpid(), int(time.time() * 1000))
        base = tempfile.gettempdir()
        cancel_file = os.path.join(base, token + ".cancel")
        pause_file = os.path.join(base, token + ".pause")
        result_file = os.path.join(base, token + ".result")
        progress_file = os.path.join(base, token + ".progress")
        for f in (cancel_file, pause_file, result_file, progress_file):
            try:
                os.remove(f)
            except Exception:
                pass

        # 先同步暂停状态再启动，防止启动瞬间越过用户的暂停请求。
        if not self._pause_event.is_set():
            open(pause_file, "w").close()

        try:
            proc = multiprocessing.Process(
                target=_pdf_print_worker,
                args=(path, int(copies), bool(duplex), printer, dry_run,
                      cancel_file, pause_file, result_file, progress_file,
                      None, document_name),
                daemon=True,
            )
            proc.start()
        except Exception as e:
            return ("unavailable", "子进程启动失败：" + str(e))

        deadline = time.time() + PDF_SUBPROC_TIMEOUT
        try:
            while proc.is_alive():
                self._drain_page_progress(progress_file, progress_callback)
                if self._cancel_event.is_set():
                    try:
                        open(cancel_file, "w").close()
                    except Exception:
                        pass
                # Event 置位代表运行；清除才代表暂停（与 _toggle_pause 一致）。
                if not self._pause_event.is_set():
                    try:
                        open(pause_file, "w").close()
                    except Exception:
                        pass
                else:
                    try:
                        os.remove(pause_file)
                    except Exception:
                        pass
                if time.time() > deadline:
                    try:
                        proc.terminate()
                        proc.join(5)
                    except Exception:
                        pass
                    return False, "PDF 渲染打印超时（超过 900 秒），已终止该文件任务"
                time.sleep(0.2)

            if self._cancel_event.is_set():
                self._drain_page_progress(progress_file, progress_callback)
                return False, "已取消"
            self._drain_page_progress(progress_file, progress_callback)
            if proc.exitcode != 0:
                return False, f"PDF 渲染进程异常退出（退出码 {proc.exitcode}），请查看 pdf_batch_printer_print.log"
            data = None
            try:
                with open(result_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = None
            if data is None:
                return False, "PDF 渲染进程无结果输出（异常退出），已跳过该文件"
            return bool(data.get("ok")), str(data.get("msg", "渲染打印完成"))
        finally:
            for f in (cancel_file, pause_file, result_file, progress_file):
                try:
                    os.remove(f)
                except Exception:
                    pass

    def _print_pdf_render(self, path, copies, duplex, printer=None, progress_callback=None,
                          document_name=None):
        """子进程启动不可用时复用同一打印逻辑，保留暂停/取消与错误检查。"""
        import json
        import tempfile
        with tempfile.TemporaryDirectory(prefix="pdf_legacy_") as folder:
            result_file = os.path.join(folder, "result.json")
            progress_file = os.path.join(folder, "progress.jsonl")
            _pdf_print_worker(path, copies, duplex, printer, False, "", "", result_file,
                              progress_file, _control=(self._cancel_event, self._pause_event),
                              document_name=document_name)
            self._drain_page_progress(progress_file, progress_callback)
            with open(result_file, encoding="utf-8") as f:
                result = json.load(f)
            return bool(result["ok"]), result["msg"]

    def _drain_page_progress(self, progress_file, callback):
        """读取隔离打印子进程的 JSONL 页进度；回调只在主打印线程执行。"""
        if not callback or not progress_file:
            return
        offset = getattr(self, "_page_progress_offsets", {}).get(progress_file, 0)
        try:
            with open(progress_file, "r", encoding="utf-8") as f:
                f.seek(offset)
                for line in f:
                    try:
                        event = __import__("json").loads(line)
                        callback(
                            int(event.get("copy", 1)), int(event.get("page", 1)),
                            int(event.get("pages", 0)), str(event.get("status", "")),
                            str(event.get("detail", "")),
                        )
                    except Exception:
                        continue
                offset = f.tell()
            if not hasattr(self, "_page_progress_offsets"):
                self._page_progress_offsets = {}
            self._page_progress_offsets[progress_file] = offset
        except OSError:
            return

    # ------------------------------------------------------------ UI 消息
    def _poll_messages(self):
        try:
            while True:
                msg = self._msg_q.get_nowait()
                self._handle_message(msg)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_messages)

    def _handle_message(self, msg):
        kind = msg[0]
        if kind == "progress":
            _, idx, total, path, copies = msg
            self.progressbar.configure(value=0)
            self.progress_label.configure(
                text=f"正在打印：第 {idx} / {total} 个  —  {os.path.basename(path)}（{copies} 份）"
            )
        elif kind == "page_status_start":
            _, path, file_kind, copies = msg
            self._history_event(path, "file", status="started", detail=f"开始传输（{file_kind}，{copies} 份）")
            self._reset_page_status(path, file_kind, 0, copies)
        elif kind == "page_status_init":
            _, path, file_kind, copies, page_count = msg
            self._history_event(path, "file", pages=page_count, status="initialized",
                                detail=f"识别到 {page_count or '未知'} 页")
            self._reset_page_status(path, file_kind, page_count, copies)
        elif kind == "page_progress":
            if len(msg) == 7:
                _, path, copy_no, copies, page_no, page_count, status = msg
                detail = ""
            else:
                _, path, copy_no, copies, page_no, page_count, status, detail = msg
            self._update_page_status(
                path, copy_no, copies, page_no, page_count, status, detail
            )
            # Page callbacks arrive while one file is being transferred. Keep
            # the main bar moving within that file instead of waiting for the
            # whole copy to finish.
            active = getattr(self, "_active_progress_items", [])
            total_copies = int(getattr(self, "_active_progress_total_copies", 0) or 0)
            if active and total_copies and page_count:
                path_key = os.path.normcase(os.path.abspath(path))
                current_idx = next(
                    (i for i, item in enumerate(active)
                     if os.path.normcase(os.path.abspath(item.get("path", ""))) == path_key),
                    None,
                )
                if current_idx is not None:
                    before_copies = sum(
                        int(item.get("copies", 1) or 1) for item in active[:current_idx]
                    )
                    page_fraction = int(copy_no) - 1
                    page_fraction += (
                        int(page_no) / int(page_count)
                        if str(status).lower() == "sent"
                        else max(0, int(page_no) - 1) / int(page_count)
                    )
                    pct = int(round(100.0 * (before_copies + page_fraction) / total_copies))
                    self.progressbar.configure(value=max(0, min(100, pct)))
                    self.progress_label.configure(
                        text=(f"正在传输：{os.path.basename(path)}，"
                              f"第 {page_no}/{page_count} 页，第 {copy_no}/{copies} 份 — "
                              f"总进度 {max(0, min(100, pct))}%")
                    )
            self._history_event(path, "page", copy_no, page_no, page_count, status, detail)
        elif kind == "page_status_copy":
            _, path, copy_no, copies, status, detail = msg
            self._mark_page_copy(path, copy_no, copies, status, detail)
            page_count = int(getattr(self, "_page_status_page_count", 0) or 0)
            if page_count:
                # PowerPoint COM 只提供整份作业回调，但把该状态展开到每张幻灯片，
                # 这样历史记录仍可按“文件 -> 份数 -> 页”逐层核查。
                for page_no in range(1, page_count + 1):
                    self._history_event(path, "page", copy_no, page_no,
                                        page_count, status, detail)
            else:
                self._history_event(path, "copy", copy_no, None,
                                    page_count, status, detail)
        elif kind == "page_status_complete":
            _, path, detail = msg
            self._mark_file_pages(path, "sent", detail)
            self._history_event(path, "file", status="sent", detail=detail)
        elif kind == "page_status_file_error":
            _, path, detail = msg
            self._mark_file_error(path, detail, "failed")
            self._history_event(path, "file", status="failed", detail=detail)
        elif kind == "file_progress":
            _, idx, total, path, done, total_c, pages = msg
            items = self._items()
            active = getattr(self, "_active_progress_items", [])
            total_all = int(getattr(self, "_active_progress_total_copies", 0) or 0)
            if not active or not total_all:
                active = items
                total_all = sum(int(it.get("copies", 1) or 1) for it in active) or 1
            done_before = sum(
                int(it.get("copies", 1) or 1) for it in active[: max(0, idx - 1)]
            )
            done_total = done_before + done
            pct = int(round(100.0 * done_total / total_all))
            self.progressbar.configure(value=pct)
            page_txt = f"{pages} 页" if pages else "页数未知"
            self.progress_label.configure(
                text=f"正在打印：{os.path.basename(path)}（{page_txt}，"
                     f"已提交 {done}/{total_c} 份）— 总进度 {pct}%"
            )
        elif kind == "done":
            self._finish_printing(msg[1])
        elif kind == "cancelled":
            _, done, total = msg
            self.progress_label.configure(
                text=f"打印已取消：用户请求取消，已处理 {done} / {total} 个"
            )
            self.status_label.configure(text="已取消：用户点击“取消打印”")
            self._finish_printing(None)
        elif kind == "error":
            self._finish_printing(None)
            self.progress_label.configure(text=f"打印失败：{msg[1]}")
            self.status_label.configure(text="打印失败，详情见错误框")
            messagebox.showerror("打印出错", msg[1])
        elif kind == "log":
            self.status_label.configure(text=msg[1])
        elif kind == "archive_done":
            self._handle_archive_done(msg[1])
        elif kind == "bt_received":
            self._handle_bluetooth_received(msg[1])
        elif kind == "bt_unsupported":
            self._handle_bt_unsupported(msg[1])
        elif kind == "bt_status":
            self.status_label.configure(text=msg[1])
        elif kind == "bt_state":
            text, on = msg[1], bool(msg[2])
            device_text = msg[3] if len(msg) > 3 else None
            try:
                self.bt_status_label.configure(
                    text=text, foreground="#1a7f37" if on else "#c0392b"
                )
            except Exception:
                pass
            if not getattr(self, "_bt_open_busy", False):
                try:
                    self.btn_bt_on.configure(
                        text="关闭蓝牙" if on else "打开蓝牙"
                    )
                except Exception:
                    pass
            if device_text:
                try:
                    self._bt_device_full_text = device_text
                    self._bt_marquee_index = 0
                    self._bt_marquee_rendered = None
                    self.bt_device_label.configure(
                        text=device_text, foreground="#1a7f37" if on else "#666"
                    )
                except Exception:
                    pass
        elif kind == "bt_toggle_result":
            target_on, ok = bool(msg[1]), bool(msg[2])
            self._bt_open_busy = False
            text, on = _bluetooth_state_text()
            self._bt_state_last = text
            try:
                self.btn_bt_on.configure(
                    text="关闭蓝牙" if on else "打开蓝牙", state="normal"
                )
            except Exception:
                pass
            try:
                self.bt_status_label.configure(
                    text=text, foreground="#1a7f37" if on else "#c0392b"
                )
            except Exception:
                pass
            if ok or on == target_on:
                if target_on:
                    self.status_label.configure(
                        text="蓝牙已打开，可以勾选“接收手机蓝牙文件（自动入库）”了"
                    )
                else:
                    self.status_label.configure(text="蓝牙已关闭")
            else:
                if target_on:
                    opened = self._open_windows_bluetooth_settings()
                    if opened:
                        messagebox.showwarning(
                            "蓝牙未打开",
                            "未能自动打开蓝牙，已为你打开 Windows 蓝牙设置。\n\n"
                            "请在“设置 → 蓝牙和其他设备”中把蓝牙开关打开，"
                            "再回到本工具勾选“接收手机蓝牙文件（自动入库）”。",
                            parent=self.root,
                        )
                    else:
                        messagebox.showerror(
                            "打开蓝牙失败",
                            "自动打开蓝牙失败，也无法打开 Windows 蓝牙设置。\n\n"
                            "请手动打开“设置 → 蓝牙和其他设备”，把蓝牙开关打开。",
                            parent=self.root,
                        )
                else:
                    messagebox.showwarning(
                        "关闭蓝牙失败",
                        "未能自动关闭蓝牙。\n\n"
                        "请到 Windows「设置 → 蓝牙和其他设备」中手动关闭，"
                        "或稍后再点一次“关闭蓝牙”。",
                        parent=self.root,
                    )
        elif kind == "bt_receive_lost":
            # 蓝牙被系统关闭：自动停止接收并提示
            was_on = getattr(self, "_bt_receive_on", False)
            self._stop_bluetooth_receive()
            try:
                self.bt_receive_var.set(False)
            except Exception:
                pass
            if was_on:
                messagebox.showwarning(
                    "蓝牙已关闭",
                    "检测到本机蓝牙已关闭，蓝牙文件接收已自动停止。\n\n"
                    "请先在 Windows「设置 → 蓝牙和其他设备」中打开蓝牙，"
                    "再重新勾选“接收手机蓝牙文件（自动入库）”。",
                    parent=self.root,
                )
        elif kind == "scan_found":
            # 扫描线程逐条上报：实时逐条加入打印库，表格追加行并同步总数
            _, mode, folder, path = msg
            added, _dup, _tmp = self._add_files_common(
                [path], mode, sort_by_folder=False
            )
            if mode == self.mode and added:
                items = self._items()
                tree = self._tree()
                if tree is not None and len(tree.get_children()) == len(items) - 1:
                    # 常规追加：只插一行，避免扫描期间反复全量重建表格
                    item = items[-1]
                    values = self._row_values(len(items) - 1, item)
                    tag = ("bad",) if item.get("status") else ()
                    tree.insert(
                        "", "end", iid=str(len(items) - 1), values=values, tags=tag
                    )
                else:
                    self._refresh_list()
                self._update_count()
                self._update_all_copies_buttons()
                self.progress_label.configure(
                    text=f"扫描中：{os.path.basename(folder)} 已识别 {len(items)} 个文件，正在加入打印库…"
                )
        elif kind == "scanned":
            _, mode, folder, files = msg
            # 扫描结果无条件写入"发起扫描时"的模式库（mode 参数），
            # 即使扫描期间用户切换页签也不丢失、不错库；
            # 仅当结果属于当前激活页签时才刷新当前表格。
            added, dup, tmp = self._add_files_common(files, mode)
            # 扫描完成后按文件夹内顺序重整该页签，保证与资源管理器顺序一致
            if added:
                self._resort_view_by_folder(mode)
            if mode == self.mode and added:
                self._refresh_list()
            kind_txt = self._mode_title(mode).replace(" 批量打印", "").replace("（Word/图片）", "")
            total = len(self._views[mode]["items"])
            extra = f"，新增 {added} 个（重复跳过 {dup} 个）" if dup else ""
            if tmp:
                extra += f"（跳过 {tmp} 个 Office 临时文件）"
            tail = (
                "，已全部加入"
                if mode == self.mode
                else f"，已加入【{self._mode_title(mode)}】页签，请切换查看"
            )
            self.progress_label.configure(
                text=f"扫描完成：{os.path.basename(folder)} 识别 {len(files)} 个 {kind_txt}"
                     f"（当前打印库共 {total} 个文件）{extra}{tail}"
            )
            self.status_label.configure(
                text=f"扫描完成：当前打印库共 {total} 个文件"
            )
            # 完全识别完成后，后台校验该模式库内文件健康状态
            self._start_validation(mode)
        elif kind == "validated":
            _, mode, total_cnt, bad_cnt, bad_names = msg
            self.status_label.configure(
                text=f"校验完成：共 {total_cnt} 个文件，{bad_cnt} 个异常"
                if bad_cnt
                else f"校验完成：共 {total_cnt} 个文件，全部正常"
            )
            if mode == self.mode:
                self._refresh_list()
            if bad_cnt:
                messagebox.showwarning(
                    "发现异常文件",
                    f"【{self._mode_title(mode)}】校验完成：{total_cnt} 个文件中 "
                    f"发现 {bad_cnt} 个异常文件（已标红）：\n\n"
                    + "\n".join(f"• {n}" for n in bad_names)
                    + "\n\n异常文件将不会参与打印，请先修复或从列表移除。",
                )
        elif kind == "scan_error":
            self.status_label.configure(text="")
            messagebox.showerror("扫描失败", msg[1])

    def _finish_printing(self, results):
        self._running = False
        self._collapse_page_status()
        self._active_progress_items = []
        self._active_progress_copy_totals = []
        self._active_progress_total_copies = 0
        # 恢复打印前的默认打印机
        if getattr(self, "_prev_printer", None):
            try:
                win32print.SetDefaultPrinter(self._prev_printer)
            except Exception:
                pass
            self._prev_printer = None
        self.btn_start.configure(state="normal")
        for _m in self.MODES:
            for _b in self._views[_m]["buttons"]:
                _b.configure(state="normal")
        self.btn_pause.configure(state="disabled", text="暂停")
        self.btn_cancel.configure(state="disabled")
        self.status_label.configure(text="")
        self._on_select()
        if results is not None:
            ok_cnt = sum(1 for _, ok, _ in results if ok)
            finished_at = datetime.now().astimezone()
            for _path, _ok, _msg in results:
                item = next((x for x in self._items() if os.path.normcase(os.path.abspath(x.get("path", ""))) == os.path.normcase(os.path.abspath(_path))), None)
                self._append_transfer_history(
                    _path, _ok, _msg,
                    started=self._print_started_at,
                    finished=finished_at,
                    printer=self._print_printer,
                    copies=(item.get("copies", 1) if item else 1),
                )
            failed = [(os.path.basename(p), m) for p, ok, m in results if not ok]
            if failed:
                self._show_print_summary_dialog(ok_cnt, len(results), failed)
            else:
                self.progress_label.configure(
                    text=f"打印完成：成功 {ok_cnt} / {len(results)}"
                )
                messagebox.showinfo("打印完成", f"全部 {ok_cnt} 个文件已提交打印。")
        else:
            self.progress_label.configure(text="打印已取消")
        self._print_started_at = None
        self._print_printer = ""

    def _show_print_summary_dialog(self, ok_count, total_count, failed):
        """显示紧凑、可滚动的打印结果窗口，避免失败文件多时弹窗无限变高。"""
        dlg = tk.Toplevel(self.root)
        dlg.title("打印完成（部分失败）")
        dlg.transient(self.root)
        dlg.resizable(True, True)
        dlg.minsize(520, 260)
        dlg.geometry("680x380")
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)

        outer = ttk.Frame(dlg, padding=12)
        outer.pack(fill="both", expand=True)
        head = ttk.Frame(outer)
        head.pack(fill="x", pady=(0, 8))
        try:
            icon = tk.Label(head, text="⚠", foreground="#b77900",
                            font=("Segoe UI Symbol", 24, "bold"))
            icon.pack(side="left", padx=(0, 12))
        except Exception:
            pass
        ttk.Label(
            head,
            text=f"打印完成：成功 {ok_count} / {total_count}，失败 {len(failed)} 个。",
            font=("Microsoft YaHei UI", 11, "bold"),
        ).pack(side="left", anchor="center")

        box = ttk.LabelFrame(outer, text="失败明细（可滚动查看）")
        box.pack(fill="both", expand=True)
        text_frame = ttk.Frame(box)
        text_frame.pack(fill="both", expand=True, padx=6, pady=6)
        details = tk.Text(
            text_frame, wrap="word", height=12, width=86,
            font=("Microsoft YaHei UI", 10), relief="flat",
        )
        scroll = ttk.Scrollbar(text_frame, orient="vertical", command=details.yview)
        details.configure(yscrollcommand=scroll.set)
        details.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        for filename, reason in failed:
            details.insert("end", f"• {filename}\n  {reason}\n\n")
        details.configure(state="disabled")

        buttons = ttk.Frame(outer)
        buttons.pack(fill="x", pady=(10, 0))
        ttk.Button(buttons, text="确定", width=10,
                   command=dlg.destroy).pack(side="right")
        dlg.bind("<Escape>", lambda _event: dlg.destroy())
        dlg.bind("<Return>", lambda _event: dlg.destroy())
        dlg.grab_set()
        dlg.lift()
        dlg.focus_force()


def _count_pdf_pages_worker(path, result_file):
    """PDF 页数解析子进程入口（multiprocessing target）。

    fitz(MuPDF) / pypdf 解析重型 PDF（超大内容流等）可能触发底层 C 层崩溃，
    放入独立子进程后崩溃不影响主程序。结果以 JSON 写 result_file。
    """
    import json

    try:
        pages = None
        if _PDFPAGES_READER == "fitz":
            import fitz
            doc = fitz.open(path)
            try:
                pages = doc.page_count
            finally:
                doc.close()
        elif _PDFPAGES_READER == "pypdf":
            from pypdf import PdfReader
            pages = len(PdfReader(path).pages)
        with open(result_file, "w", encoding="utf-8") as f:
            json.dump({"pages": pages}, f, ensure_ascii=False)
    except Exception:
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                json.dump({"pages": None}, f, ensure_ascii=False)
        except Exception:
            pass


def _acrobat_print_worker(path, copies, duplex, result_file):
    """Acrobat COM 打印子进程入口（multiprocessing target）。

    Acrobat COM 是 C 层组件：打开重型 PDF（超大内容流/超界矢量/未嵌入
    中文字体）时 C 层崩溃无法被 Python 捕获，历史上导致主程序闪退。
    放入独立子进程后，崩溃只丢失当前文件，主程序不受影响。
    """
    import json

    try:
        import win32com.client
        app = win32com.client.Dispatch("AcroExch.App")
        avdoc = win32com.client.Dispatch("AcroExch.AVDoc")
        ok = False
        msg = ""
        try:
            if not avdoc.Open(path, ""):
                msg = "Acrobat 无法打开该 PDF"
            else:
                pd_doc = avdoc.GetPDDoc()
                if pd_doc is None:
                    avdoc.Close(True)
                    msg = "Acrobat 无法读取 PDF 文档对象"
                else:
                    jso = pd_doc.Object
                    try:
                        jso.print(
                            bUI=False, bSilent=True, nCopies=copies,
                            bDuplex=bool(duplex), bShrinkToFit=True,
                        )
                        ok = True
                    except Exception:
                        # 老版本接口：PrintPagesSilent（无法设置双面/份数）
                        page_count = pd_doc.GetNumPages()
                        avdoc.PrintPagesSilent(0, page_count - 1, copies, False, False)
                        ok = True
                    try:
                        pd_doc.Close()
                    except Exception:
                        pass
                    try:
                        avdoc.Close(True)
                    except Exception:
                        pass
        finally:
            try:
                app.Exit()
            except Exception:
                pass
        with open(result_file, "w", encoding="utf-8") as f:
            json.dump(
                {"ok": ok, "msg": msg or "已通过 Adobe Acrobat 打印"},
                f, ensure_ascii=False,
            )
    except Exception as e:
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                json.dump({"ok": False, "msg": f"Acrobat 打印失败：{e}"}, f, ensure_ascii=False)
        except Exception:
            pass


def _ppt_com_print_worker(path, copies, printer, result_file, progress_file):
    """PyInstaller frozen-mode PowerPoint COM worker; avoids launching the EXE as Python."""
    import json

    def _diagnostic_log(event, **fields):
        """Persist PPT/driver diagnostics beside the app so queue hand-off is auditable."""
        try:
            import sys
            from datetime import datetime
            base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else __file__)
            record = {"time": datetime.now().astimezone().isoformat(timespec="milliseconds"),
                      "event": event, **fields}
            with open(os.path.join(base, "pdf_batch_printer_ppt.log"), "a", encoding="utf-8") as f:
                f.write(json.dumps(record, ensure_ascii=False, default=str) + "\n")
        except Exception:
            pass

    def progress(copy_no, status, detail=""):
        try:
            with open(progress_file, "a", encoding="utf-8") as f:
                f.write(json.dumps({
                    "event": "copy", "copy": copy_no, "status": status,
                    "detail": detail,
                }, ensure_ascii=False) + "\n")
        except Exception:
            pass
        _diagnostic_log("copy_progress", path=path, printer=printer,
                        copy=copy_no, status=status, detail=detail)

    def job_summary(job):
        keys = ("JobId", "pDocument", "Status", "pStatus", "TotalPages",
                "PagesPrinted", "Size", "Submitted", "Time")
        return {key: job.get(key) for key in keys if key in job}

    def pdf_factory_windows(stem):
        """Return visible pdfFactory windows for this document, when available."""
        try:
            import win32gui
            hits = []
            stem = str(stem).lower()
            def visit(hwnd, _):
                try:
                    if not win32gui.IsWindowVisible(hwnd):
                        return True
                    title = str(win32gui.GetWindowText(hwnd) or "")
                    low = title.lower()
                    if "pdffactory pro" in low and stem in low:
                        hits.append(title)
                except Exception:
                    pass
                return True
            win32gui.EnumWindows(visit, None)
            return hits
        except Exception:
            return []

    def queue_jobs(prn):
        handle = None
        try:
            import win32print
            handle = win32print.OpenPrinter(prn)
            return win32print.EnumJobs(handle, 0, 99, 2), ""
        except Exception as exc:
            return None, f"{type(exc).__name__}: {exc}"
        finally:
            try:
                if handle is not None:
                    win32print.ClosePrinter(handle)
            except Exception:
                pass

    try:
        import win32com.client
        if not printer:
            raise RuntimeError("未指定目标打印机，无法确认打印队列")
        try:
            import win32print
            win32print.SetDefaultPrinter(printer)
        except Exception as e:
            raise RuntimeError(f"无法将默认打印机切换到 {printer}：{e}")
        dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
        app = dispatch("PowerPoint.Application")
        _diagnostic_log("powerpoint_started", path=path, printer=printer,
                        active_printer=str(getattr(app, "ActivePrinter", "")))
        try:
            pres, open_mode = _open_powerpoint_presentation(app, path)
            _diagnostic_log("presentation_opened", path=path, mode=open_mode,
                            slides=int(pres.Slides.Count))
            try:
                document = os.path.basename(path).lower()
                document_stem = os.path.splitext(document)[0]
                expected_pages = int(pres.Slides.Count)
                for copy_no in range(1, int(copies) + 1):
                    progress(copy_no, "sending")
                    before, queue_error = queue_jobs(printer)
                    if before is None:
                        detail = f"提交前读取队列失败：{queue_error}"
                        progress(copy_no, "unconfirmed", detail)
                        raise RuntimeError(f"无法读取 {printer} 的打印队列：{queue_error}")
                    before_ids = {int(j["JobId"]) for j in before if j.get("JobId") is not None}
                    _diagnostic_log("queue_before_print", path=path, printer=printer,
                                    copy=copy_no, jobs=[job_summary(j) for j in before])
                    pres.PrintOut()
                    _diagnostic_log("powerpoint_printout_returned", path=path,
                                    printer=printer, copy=copy_no)
                    found = None
                    last_queue_error = ""
                    observed_new = {}
                    deadline = time.time() + 150.0
                    while time.time() < deadline:
                        jobs, queue_error = queue_jobs(printer)
                        if jobs is None:
                            last_queue_error = queue_error
                            time.sleep(0.1)
                            continue
                        for job in jobs:
                            jid = job.get("JobId")
                            name = str(job.get("pDocument", "")).lower()
                            if jid is not None and int(jid) not in before_ids:
                                observed_new[int(jid)] = job_summary(job)
                            if (
                                jid is not None and int(jid) not in before_ids
                                and (document in name or document_stem in name)
                            ):
                                found = job
                                break
                        if found:
                            break
                        time.sleep(0.1)
                    if found is None:
                        if last_queue_error:
                            detail = f"打印后读取队列失败：{last_queue_error}"
                        else:
                            detail = "150 秒内未观察到文件名匹配的打印作业"
                            if observed_new:
                                detail += "；观察到但未确认关联的作业：" + " | ".join(
                                    f"JobId {jid} {item.get('pDocument', '')}"
                                    for jid, item in observed_new.items()
                                )
                        progress(copy_no, "unconfirmed", detail)
                        _diagnostic_log("queue_match_failed", path=path, printer=printer,
                                        copy=copy_no, new_jobs=list(observed_new.values()),
                                        queue_error=last_queue_error)
                        raise RuntimeError(f"第 {copy_no} 份未确认进入 {printer} 队列：{detail}")
                    found_id = int(found.get("JobId"))
                    last_summary = job_summary(found)
                    last_status = int(found.get("Status") or 0)
                    last_total = int(found.get("TotalPages") or 0)
                    last_printed = int(found.get("PagesPrinted") or 0)
                    last_progress_signature = None
                    progress(copy_no, "spooling", f"已观察到文件名匹配的作业（JobId {found_id}），等待 {expected_pages} 页完成传输")
                    _diagnostic_log("queue_match_confirmed", path=path, printer=printer,
                                    copy=copy_no, job=last_summary,
                                    observed_new_jobs=list(observed_new.values()))
                    complete = False
                    deadline = time.time() + 150.0
                    while time.time() < deadline:
                        jobs, queue_error = queue_jobs(printer)
                        if jobs is None:
                            last_queue_error = queue_error
                            time.sleep(0.2)
                            continue
                        current = next((j for j in jobs if j.get("JobId") is not None and int(j.get("JobId")) == found_id), None)
                        if current is None:
                            if last_total >= expected_pages:
                                complete = True
                                _diagnostic_log(
                                    "queue_job_consumed", path=path, printer=printer,
                                    copy=copy_no, job=last_summary,
                                    pdf_factory_windows=pdf_factory_windows(document_stem),
                                    detail=(
                                        f"队列作业已退出；已观察到全部 {last_total} 页进入 pdfFactory"
                                    ),
                                )
                                break
                            detail = (
                                f"JobId {found_id} 在完成全部页面前从队列消失；"
                                f"最后状态 {last_status}，页面 {last_printed}/{last_total}，目标 {expected_pages} 页"
                            )
                            _diagnostic_log("queue_job_disappeared", path=path, printer=printer,
                                            copy=copy_no, last_job=last_summary, detail=detail)
                            progress(copy_no, "unconfirmed", detail)
                            raise RuntimeError(f"第 {copy_no} 份未完成传输：{detail}")
                        last_summary = job_summary(current)
                        last_status = int(current.get("Status") or 0)
                        last_total = int(current.get("TotalPages") or 0)
                        last_printed = int(current.get("PagesPrinted") or 0)
                        signature = (last_status, last_total, last_printed)
                        if signature != last_progress_signature:
                            progress(copy_no, "spooling", f"JobId {found_id}：打印端口已接收 {last_total}/{expected_pages} 页")
                            _diagnostic_log("queue_job_snapshot", path=path, printer=printer,
                                            copy=copy_no, job=last_summary,
                                            pdf_factory_windows=pdf_factory_windows(document_stem))
                            last_progress_signature = signature
                        if last_status & (2 | 32 | 64 | 512 | 1024):
                            detail = f"JobId {found_id} 报告错误状态 {last_status}；页面 {last_printed}/{last_total}"
                            progress(copy_no, "unconfirmed", detail)
                            raise RuntimeError(f"第 {copy_no} 份传输失败：{detail}")
                        # pdfFactory is a virtual printer: PagesPrinted often stays 0
                        # and Status remains SPOOLING while the complete PDF is already
                        # received. TotalPages reaching the slide count is the reliable
                        # hand-off signal; do not wait for physical-printer counters.
                        if last_total >= expected_pages:
                            complete = True
                            break
                        time.sleep(0.2)
                    if not complete:
                        detail = (
                            f"JobId {found_id} 在 150 秒内未完成全部页面传输；"
                            f"最后状态 {last_status}，页面 {last_printed}/{last_total}，目标 {expected_pages} 页"
                        )
                        progress(copy_no, "unconfirmed", detail)
                        _diagnostic_log("queue_job_timeout", path=path, printer=printer,
                                        copy=copy_no, last_job=last_summary, detail=detail)
                        raise RuntimeError(f"第 {copy_no} 份传输未完成：{detail}")
                    progress(copy_no, "queued", f"JobId {found_id} 已完整传输 {expected_pages} 页到 pdfFactory")
                    _diagnostic_log("queue_transfer_complete", path=path, printer=printer,
                                    copy=copy_no, job=last_summary)
            finally:
                try:
                    pres.Close()
                except Exception:
                    pass
        finally:
            try:
                app.Quit()
            except Exception:
                pass
        mode_note = "，已使用 PowerPoint 修复打开" if open_mode == "repair" else ""
        message = f"已通过 PowerPoint 打印（{copies} 份{mode_note}）"
        _diagnostic_log("print_complete", path=path, printer=printer, message=message)
        with open(result_file, "w", encoding="utf-8") as f:
            json.dump({"ok": True, "msg": message}, f, ensure_ascii=False)
    except Exception as e:
        _diagnostic_log("print_failed", path=path, printer=printer,
                        error=f"{type(e).__name__}: {e}")
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                json.dump({"ok": False, "msg": f"PowerPoint COM 打印失败：{e}"}, f, ensure_ascii=False)
        except Exception:
            pass


def _wps_export_pdf_worker(path, pdf_path, result_file):
    """Export a presentation to PDF through WPS in an isolated process.

    WPS COM can remain blocked while a document is being repaired or rendered;
    keeping this worker separate lets the GUI enforce a timeout without
    risking the main process.  SaveAs format 32 is WPS's PDF export format.
    """
    import json as _json
    import time as _time

    app = None
    pres = None

    def write_result(ok, msg):
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                _json.dump({"ok": bool(ok), "msg": str(msg)}, f, ensure_ascii=False)
        except Exception:
            pass

    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception:
        pythoncom = None
    try:
        import win32com.client

        for stale in (pdf_path, result_file):
            try:
                os.remove(stale)
            except OSError:
                pass

        last_error = None
        dispatchers = []
        for factory_name in ("DispatchEx", "Dispatch"):
            factory = getattr(win32com.client, factory_name, None)
            if factory is not None and factory not in dispatchers:
                dispatchers.append(factory)
        # WPS is a single-instance COM server.  When its interactive window is
        # busy, CoCreateInstance returns RPC_E_CALL_REJECTED; retry briefly so
        # an open WPS document does not make the export path fail immediately.
        dispatch_deadline = _time.time() + 30.0
        while app is None and _time.time() < dispatch_deadline:
            for progid in _WPS_PRESENTATION_PROGIDS:
                for factory in dispatchers:
                    try:
                        app = factory(progid)
                        try:
                            app.Visible = False
                        except Exception:
                            pass
                        break
                    except Exception as exc:
                        last_error = exc
                        app = None
                if app is not None:
                    break
            if app is None:
                try:
                    pythoncom.PumpWaitingMessages()
                except Exception:
                    pass
                _time.sleep(0.5)
        if app is None:
            raise RuntimeError(
                "未检测到 WPS 演示 COM（尝试 KWPP.Application/WPP.Application/WPS.Application）："
                + str(last_error or "未知错误")
            )

        presentations = getattr(app, "Presentations")
        errors = []
        for opener in (
            lambda: presentations.Open(path, False, True, False),
            lambda: presentations.Open(path, True, False, False),
            lambda: presentations.Open(path, False, False, False),
            lambda: presentations.Open(path),
        ):
            for _attempt in range(3):
                try:
                    pres = opener()
                    break
                except Exception as exc:
                    errors.append(str(exc))
                    try:
                        pythoncom.PumpWaitingMessages()
                    except Exception:
                        pass
                    _time.sleep(0.5)
            if pres is not None:
                break
        if pres is None:
            raise RuntimeError("WPS 无法打开 PPT 文件：" + "；".join(errors[-2:]))

        # WPS builds expose different PDF-export methods.  Try the fixed-format
        # API first, then the PowerPoint-compatible SaveAs variants; some WPS
        # versions reject SaveAs(format=32) even though PrintOut works.
        export_errors = []
        exported = False
        for export_call in (
            lambda: pres.ExportAsFixedFormat(pdf_path, 2),
            lambda: pres.ExportAsFixedFormat(pdf_path, 2, 0, 0),
            lambda: pres.SaveAs(pdf_path, 32),
            lambda: pres.SaveAs(pdf_path, 17),
        ):
            try:
                export_call()
                deadline = _time.time() + 15.0
                while not os.path.isfile(pdf_path) and _time.time() < deadline:
                    _time.sleep(0.2)
                if os.path.isfile(pdf_path) and os.path.getsize(pdf_path) >= 128:
                    exported = True
                    break
            except Exception as exc:
                export_errors.append(str(exc))
        if not exported:
            raise RuntimeError("WPS 未生成有效 PDF：" + "；".join(export_errors[-4:]))
        write_result(True, "已通过 WPS 导出 PDF，母版图片已保留")
    except Exception as exc:
        write_result(False, f"WPS PDF 导出失败：{exc}")
    finally:
        try:
            if pres is not None:
                pres.Close()
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass


def _wps_com_print_worker(path, copies, printer, result_file, progress_file):
    """WPS 演示 COM 打印 worker；独立进程避免 WPS COM/打印驱动阻塞主界面。"""
    import json as _json
    import time as _time

    def write_result(ok, msg):
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                _json.dump({"ok": bool(ok), "msg": str(msg)}, f, ensure_ascii=False)
        except Exception:
            pass

    def progress(copy_no, status, detail=""):
        try:
            with open(progress_file, "a", encoding="utf-8") as f:
                f.write(_json.dumps({
                    "event": "copy", "copy": int(copy_no), "status": str(status),
                    "detail": str(detail),
                }, ensure_ascii=False) + "\n")
        except Exception:
            pass

    def queue_jobs(prn):
        handle = None
        try:
            import win32print
            handle = win32print.OpenPrinter(prn)
            return win32print.EnumJobs(handle, 0, 99, 2), ""
        except Exception as exc:
            return None, f"{type(exc).__name__}: {exc}"
        finally:
            try:
                if handle is not None:
                    import win32print
                    win32print.ClosePrinter(handle)
            except Exception:
                pass

    def open_presentation(app):
        presentations = getattr(app, "Presentations")
        errors = []
        for opener in (
            # WPS 演示的 Open 参数顺序与 PowerPoint 兼容层不同。
            lambda: presentations.Open(path, False, True, False),
            lambda: presentations.Open(path, True, False, False),
            lambda: presentations.Open(path, False, False, False),
            lambda: presentations.Open(path),
        ):
            for _attempt in range(3):
                try:
                    return opener()
                except Exception as exc:
                    errors.append(str(exc))
                    try:
                        import pythoncom
                        pythoncom.PumpWaitingMessages()
                    except Exception:
                        pass
                    _time.sleep(0.5)
        raise RuntimeError("WPS 无法打开该 PPT 文件：" + "；".join(errors[-2:]))

    app = None
    pres = None
    pythoncom = None
    try:
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pythoncom = None
        import win32com.client
        if not printer:
            raise RuntimeError("未指定目标打印机，无法确认打印队列")
        try:
            import win32print
            win32print.SetDefaultPrinter(printer)
        except Exception as exc:
            raise RuntimeError(f"无法将默认打印机切换到 {printer}：{exc}")
        last_error = None
        dispatchers = []
        for factory_name in ("DispatchEx", "Dispatch"):
            factory = getattr(win32com.client, factory_name, None)
            if factory is not None and factory not in dispatchers:
                dispatchers.append(factory)
        app = None
        for progid in _WPS_PRESENTATION_PROGIDS:
            for factory in dispatchers:
                try:
                    app = factory(progid)
                    try:
                        app.Visible = False
                    except Exception:
                        pass
                    break
                except Exception as exc:
                    last_error = exc
                    app = None
            if app is not None:
                break
        if app is None:
            raise RuntimeError(
                "未检测到 WPS 演示 COM（尝试 KWPP.Application/WPP.Application/WPS.Application）："
                + str(last_error or "未知错误")
            )
        try:
            pres = open_presentation(app)
            try:
                expected_pages = int(getattr(pres.Slides, "Count"))
            except Exception:
                expected_pages = 0
            document = os.path.basename(path).lower()
            document_stem = os.path.splitext(document)[0]
            for copy_no in range(1, int(copies) + 1):
                progress(copy_no, "sending", "WPS 演示正在提交整份 PPT")
                before, queue_error = queue_jobs(printer)
                if before is None:
                    detail = f"提交前读取队列失败：{queue_error}"
                    progress(copy_no, "unconfirmed", detail)
                    raise RuntimeError(detail)
                before_ids = {
                    int(j.get("JobId")) for j in before if j.get("JobId") is not None
                }
                try:
                    pres.PrintOut()
                except Exception as exc:
                    raise RuntimeError(f"WPS PrintOut 调用失败：{exc}")
                found = None
                observed = {}
                deadline = _time.time() + 20.0
                while _time.time() < deadline:
                    jobs, queue_error = queue_jobs(printer)
                    if jobs is None:
                        _time.sleep(0.2)
                        continue
                    for job in jobs:
                        jid = job.get("JobId")
                        if jid is None or int(jid) in before_ids:
                            continue
                        observed[int(jid)] = job
                        name = str(job.get("pDocument", "")).lower()
                        if document in name or document_stem in name:
                            found = job
                            break
                    if found is not None:
                        break
                    _time.sleep(0.2)
                if found is None:
                    detail = "20 秒内未观察到文件名匹配的新打印作业"
                    if observed:
                        detail += "；观察到其他新作业：" + " | ".join(
                            f"JobId {jid} {job.get('pDocument', '')}"
                            for jid, job in list(observed.items())[:5]
                        )
                    progress(copy_no, "unconfirmed", detail)
                    raise RuntimeError(detail)
                found_id = int(found.get("JobId"))
                progress(copy_no, "spooling", f"已观察到 WPS 作业进入队列（JobId {found_id}）")
                last_total = int(found.get("TotalPages") or 0)
                last_status = int(found.get("Status") or 0)
                complete = expected_pages <= 0
                deadline = _time.time() + 150.0
                while not complete and _time.time() < deadline:
                    jobs, queue_error = queue_jobs(printer)
                    if jobs is None:
                        _time.sleep(0.2)
                        continue
                    current = next(
                        (j for j in jobs if j.get("JobId") is not None and int(j.get("JobId")) == found_id),
                        None,
                    )
                    if current is None:
                        if last_total >= expected_pages:
                            complete = True
                            break
                        raise RuntimeError(
                            f"JobId {found_id} 在完成全部页面前从队列消失；页面 {last_total}/{expected_pages}"
                        )
                    last_total = int(current.get("TotalPages") or 0)
                    last_status = int(current.get("Status") or 0)
                    progress(copy_no, "spooling", f"JobId {found_id}：打印端口已接收 {last_total}/{expected_pages or '?'} 页")
                    if last_status & (2 | 32 | 64 | 512 | 1024):
                        raise RuntimeError(
                            f"JobId {found_id} 报告错误状态 {last_status}；页面 {last_total}/{expected_pages}"
                        )
                    if expected_pages <= 0 or last_total >= expected_pages:
                        complete = True
                        break
                    _time.sleep(0.2)
                if not complete:
                    raise RuntimeError(
                        f"JobId {found_id} 在 150 秒内未完成全部页面传输；页面 {last_total}/{expected_pages}"
                    )
                progress(copy_no, "queued", f"WPS 作业 JobId {found_id} 已完整传输 {expected_pages or last_total} 页")
                if copy_no < int(copies):
                    _time.sleep(1.0)
            write_result(True, f"已通过 WPS 演示打印（{copies} 份）")
        finally:
            try:
                if pres is not None:
                    pres.Close()
            except Exception:
                pass
    except Exception as exc:
        write_result(False, f"WPS 演示 COM 打印失败：{exc}")
    finally:
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass


def _office_com_print_worker(kind, path, copies, printer, result_file, progress_file,
                             dry_run=False):
    """Excel / Word COM 打印子进程入口（隔离 Office COM 崩溃，逐份提交）。

    kind = "excel" 时逐份、逐可见工作表调用 Worksheet.PrintOut()；
    kind = "word" 时逐份调用 Document.PrintOut(False)（前台等待提交完成）。
    依次尝试 Microsoft Office → WPS 的 ProgID；结果写入 result_file，进度写
    progress_file（JSONL，事件 {"event": "copy", "copy": n, "status": ..., "detail": ...}）。
    """
    import json

    pythoncom = None

    def _result(ok, msg):
        try:
            with open(result_file, "w", encoding="utf-8") as f:
                json.dump({"ok": bool(ok), "msg": str(msg)}, f, ensure_ascii=False)
        except Exception:
            pass

    def _progress(copy_no, status, detail=""):
        if not progress_file:
            return
        try:
            with open(progress_file, "a", encoding="utf-8") as f:
                f.write(json.dumps({
                    "event": "copy", "copy": int(copy_no),
                    "status": str(status), "detail": str(detail),
                }, ensure_ascii=False) + "\n")
        except Exception:
            pass

    label = "Excel" if kind == "excel" else "Word"
    app = None
    document = None
    try:
        try:
            import pythoncom as _pycom  # type: ignore
            pythoncom = _pycom
            pythoncom.CoInitialize()
        except Exception:
            pythoncom = None

        import win32com.client

        dispatch = getattr(win32com.client, "DispatchEx", win32com.client.Dispatch)
        progids = (
            ("Excel.Application", "Ket.Application", "KET.Application")
            if kind == "excel"
            else ("Word.Application", "KWps.Application", "KWPS.Application")
        )

        # 打印目标：Office 的 ActivePrinter 需要 "打印机 on 端口" 格式，
        # 优先显式设置；失败时依赖父进程已经切换好的系统默认打印机。
        active_printer = ""
        if printer:
            try:
                import win32print
                handle = win32print.OpenPrinter(printer)
                try:
                    info = win32print.GetPrinter(handle, 2)
                    port = str(info.get("pPortName") or "").strip()
                finally:
                    win32print.ClosePrinter(handle)
                if port:
                    active_printer = f"{printer} on {port}"
            except Exception:
                active_printer = ""

        errors = []
        for progid in progids:
            try:
                app = dispatch(progid)
                break
            except Exception as exc:
                errors.append(f"{progid}: {exc}")
                app = None
        if app is None:
            _result(False, f"未找到可用的 {label} 打印引擎（Office/WPS COM 均不可用）")
            return

        for attr, value in (("Visible", False), ("DisplayAlerts", False),
                            ("AskToUpdateLinks", False), ("ScreenUpdating", False)):
            try:
                setattr(app, attr, value)
            except Exception:
                pass
        if active_printer:
            try:
                app.ActivePrinter = active_printer
            except Exception:
                pass

        total = max(1, int(copies))
        if kind == "excel":
            # 位置参数：UpdateLinks=0（不更新外部链接）、ReadOnly=True
            workbook = app.Workbooks.Open(path, 0, True)
            try:
                sheets = []
                for sheet in workbook.Worksheets:
                    try:
                        if int(sheet.Visible) == -1:   # xlSheetVisible
                            sheets.append(sheet)
                    except Exception:
                        continue
                if not sheets:
                    _result(False, "工作簿没有可打印的可见工作表")
                    return
                if dry_run:
                    _result(True, f"dry-run：Excel 可读取（{len(sheets)} 个可见工作表）")
                    return
                for copy_no in range(1, total + 1):
                    _progress(copy_no, "sending",
                              f"正在提交 Excel 打印（{len(sheets)} 个可见工作表）")
                    for sheet in sheets:
                        sheet.PrintOut()
                    _progress(copy_no, "queued", f"已提交第 {copy_no}/{total} 份")
            finally:
                try:
                    workbook.Close(False)
                except Exception:
                    pass
        else:
            # 位置参数：ConfirmConversions=False、ReadOnly=True、AddToRecentFiles=False
            document = app.Documents.Open(path, False, True, False)
            try:
                if dry_run:
                    try:
                        pages = int(document.ComputeStatistics(2))
                    except Exception:
                        pages = 0
                    _result(True, f"dry-run：Word 可读取（约 {pages or '未知'} 页）")
                    return
                for copy_no in range(1, total + 1):
                    _progress(copy_no, "sending", "正在提交 Word 打印")
                    # Background=False：等待本次打印提交到后台队列后再继续
                    document.PrintOut(False)
                    _progress(copy_no, "queued", f"已提交第 {copy_no}/{total} 份")
            finally:
                try:
                    document.Close(False)
                except Exception:
                    pass

        _result(True, f"已通过 {label} 打印（{total} 份）")
    except Exception as exc:
        _result(False, f"{label} COM 打印失败：{exc}")
    finally:
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            if pythoncom is not None:
                pythoncom.CoUninitialize()
        except Exception:
            pass


def _pdf_print_worker(path, copies, duplex, printer, dry_run, cancel_file, pause_file,
                      result_file, progress_file="", _control=None, document_name=None):
    """隔离渲染/GDI 打印。dry-run 校验全部页面；失败或取消中止作业，不漏页报成功。"""
    import json

    hdc = None
    doc = None
    gdi = None
    job_open = False
    stage = "打开 PDF"
    page_count = 0
    program_path = sys.executable if getattr(sys, "frozen", False) else __file__
    log_path = os.path.join(os.path.dirname(os.path.abspath(program_path)),
                            "pdf_batch_printer_print.log")

    def _log(message):
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(time.strftime("[%Y-%m-%d %H:%M:%S] ") + str(message) + "\n")
        except Exception:
            pass

    def _result(ok, message):
        _log(message)
        with open(result_file, "w", encoding="utf-8") as f:
            json.dump({"ok": bool(ok), "msg": str(message)}, f, ensure_ascii=False)

    def _progress(copy_no, page_no, status, detail=""):
        if not progress_file:
            return
        try:
            with open(progress_file, "a", encoding="utf-8") as f:
                f.write(json.dumps({
                    "copy": int(copy_no), "page": int(page_no),
                    "pages": int(page_count),
                    "status": str(status), "detail": str(detail),
                }, ensure_ascii=False) + "\n")
        except Exception:
            pass

    def _cancelled():
        return (_control[0].is_set() if _control else
                bool(cancel_file and os.path.exists(cancel_file)))

    def _wait_ready():
        while True:
            if _cancelled():
                raise RuntimeError("已取消")
            paused = (not _control[1].is_set() if _control else
                      bool(pause_file and os.path.exists(pause_file)))
            if not paused:
                return
            time.sleep(0.1)

    try:
        if not HAS_PDFIUM:
            raise RuntimeError("未安装 pypdfium2 渲染引擎（pip install pypdfium2）")
        copies = int(copies)
        if copies < 1:
            raise ValueError("打印份数必须大于 0")
        doc = pdfium.PdfDocument(path)
        page_count = len(doc)
        if not page_count:
            raise ValueError("PDF 页数为 0")
        first_page = doc[0]
        try:
            page_orientation = _orientation_for_page(*first_page.get_size())
        finally:
            first_page.close()
        if dry_run:
            scale = RENDER_DPI_CAP / 72.0
            pw = ph = 0
            prn = "dry-run"
        else:
            prn = printer or get_default_printer_name()
            if not prn:
                raise RuntimeError("无法获取默认打印机")
            stage = "连接打印机 " + prn
            gdi = _load_gdi()
            hdc = _open_printer_dc_impl(
                prn, bool(duplex), orientation=page_orientation
            )
            if not hdc:
                raise RuntimeError("无法打开打印机")
            dpix = gdi["GetDeviceCaps"](hdc, LOGPIXELSX)
            dpiy = gdi["GetDeviceCaps"](hdc, LOGPIXELSY)
            pw = gdi["GetDeviceCaps"](hdc, HORZRES)
            ph = gdi["GetDeviceCaps"](hdc, VERTRES)
            if min(dpix, dpiy, pw, ph) <= 0:
                raise RuntimeError("无法读取打印机页面参数")
            scale = min(dpix, dpiy, RENDER_DPI_CAP) / 72.0
        _log(f"开始 {os.path.basename(path)}；{page_count} 页；打印机 {prn}")
        doc_name = os.path.basename(str(document_name or path)) or os.path.basename(path)
        printed = 0
        for copy_idx in range(1 if dry_run else copies):
            _wait_ready()
            if not dry_run:
                stage = "StartDoc"
                di = DOCINFOW()
                di.cbSize = ctypes.sizeof(DOCINFOW)
                di.lpszDocName = doc_name
                if gdi["StartDocW"](hdc, ctypes.byref(di)) <= 0:
                    raise RuntimeError(f"StartDoc 失败，错误码 {ctypes.get_last_error()}")
                job_open = True
            for pg_idx in range(page_count):
                _wait_ready()
                page = doc[pg_idx]
                try:
                    _progress(copy_idx + 1, pg_idx + 1, "sending")
                    stage = f"第 {copy_idx + 1} 份第 {pg_idx + 1}/{page_count} 页渲染"
                    wpx, hpx, data, bmi = _render_page_dib(page, scale)
                    if not dry_run:
                        _wait_ready()
                        fit = min(pw / wpx, ph / hpx)
                        dw, dh = max(1, int(wpx * fit)), max(1, int(hpx * fit))
                        dx, dy = (pw - dw) // 2, (ph - dh) // 2
                        stage = f"第 {pg_idx + 1} 页 StartPage"
                        if gdi["StartPage"](hdc) <= 0:
                            raise RuntimeError("StartPage 失败")
                        stage = f"第 {pg_idx + 1} 页 StretchDIBits"
                        buf = ctypes.create_string_buffer(data, len(data))
                        res = gdi["StretchDIBits"](
                            hdc, dx, dy, dw, dh, 0, 0, wpx, hpx,
                            buf, ctypes.byref(bmi), DIB_RGB_COLORS, SRCCOPY,
                        )
                        if res in (0, -1):
                            raise RuntimeError(f"绘制页面失败，返回 {res}，错误码 {ctypes.get_last_error()}")
                        stage = f"第 {pg_idx + 1} 页 EndPage"
                        if gdi["EndPage"](hdc) <= 0:
                            raise RuntimeError(f"EndPage 失败，错误码 {ctypes.get_last_error()}")
                    printed += 1
                    _progress(copy_idx + 1, pg_idx + 1, "sent")
                    _log(f"{stage} 完成；位图 {wpx}x{hpx} / 32bpp")
                    del data
                finally:
                    page.close()
            if not dry_run:
                _wait_ready()
                stage = "EndDoc"
                if gdi["EndDoc"](hdc) <= 0:
                    raise RuntimeError(f"EndDoc 失败，错误码 {ctypes.get_last_error()}")
                job_open = False
        note = "双面" if duplex else "单面"
        msg = (f"dry-run 全部 {printed}/{page_count} 页渲染及 DIB 校验成功"
               if dry_run else f"已向 {prn} 提交 {copies} 份，共 {printed} 页（{note}）")
        _result(True, msg)
    except Exception as exc:
        try:
            _progress(copy_idx + 1, pg_idx + 1, "failed", f"{stage}：{exc}")
        except Exception:
            pass
        if job_open and hdc and gdi:
            try:
                gdi["AbortDoc"](hdc)
            except Exception:
                pass
            job_open = False
        _result(False, f"{stage}：{exc}；该文件未完整提交，请查看打印日志")
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        if hdc and gdi:
            try:
                gdi["DeleteDC"](hdc)
            except Exception:
                pass


def _run_selftest(app, root):
    """自检：验证弹窗场景、异常场景、测试页场景与状态显示（打包前冒烟测试）。

    不真正弹出系统对话框/打印机，用桩替代 _choose_printer / _open_printer_dc / _load_gdi，
    并屏蔽 messagebox 弹窗，逐项断言状态栏文本与消息盒记录。
    """
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    results = []
    msg_boxes = []

    def check(name, cond, detail=""):
        results.append((name, bool(cond), detail))

    check(
        "PDF 页面方向识别",
        _orientation_for_page(841.85, 595.25) == "landscape"
        and _orientation_for_page(595.25, 841.85) == "portrait",
        "A4 横向/纵向页面按宽高比识别",
    )

    mod = sys.modules[__name__]
    mod.messagebox.showinfo = lambda *a, **k: msg_boxes.append(("info", a[1] if len(a) > 1 else ""))
    mod.messagebox.showerror = lambda *a, **k: msg_boxes.append(("error", a[1] if len(a) > 1 else ""))
    mod.messagebox.showwarning = lambda *a, **k: msg_boxes.append(("warning", a[1] if len(a) > 1 else ""))
    mod.messagebox.askyesno = lambda *a, **k: True

    # 校验线程由独立场景（17/18/22）同步验证，这里桩掉避免后台线程干扰其它场景
    app._start_validation = lambda mode: None

    # 场景0：自绘打印对话框组件可用性
    # （Win8+ 新式打印对话框不回调 lpfnPrintHook/lpfnSetupHook，测试按钮
    # 无法注入系统对话框，因此改为自绘打印对话框提供"空白页打印测试"按钮；
    # 这里验证打印机枚举与自绘入口存在）
    _pd_ok, _pd_err = True, ""
    try:
        printers = app._enum_printer_names()
        if not isinstance(printers, list):
            _pd_ok = False
            _pd_err = f"枚举结果异常: {printers!r}"
        elif not printers:
            _pd_err = "未枚举到任何打印机（系统无打印机或枚举失败）"
        if not callable(getattr(app, "_open_custom_print_dialog", None)):
            _pd_ok = False
            _pd_err = "缺少 _open_custom_print_dialog 入口"
    except Exception as e:
        _pd_ok = False
        _pd_err = str(e)
    check("自绘对话框组件可用性", _pd_ok, _pd_err)

    # 场景0b：多打印机枚举模拟（多台本地+网络打印机，含中文名/Unicode）
    # 用桩替换 EnumPrinters 返回 3 台不同编码的打印机，验证枚举完整性、
    # 中文名正确解码、去重，以及默认选中系统默认打印机。
    _mp_ok, _mp_err = True, ""
    if HAS_WIN32PRINT:
        import win32print as _wp

        _orig_enum = _wp.EnumPrinters
        fake_printers = [
            (0, "SHARP MX-3148NC", "SHARP MX-3148NC", ""),
            (0, "pdfFactory Pro", "pdfFactory Pro", ""),
            (0, "Microsoft Print to PDF", "Microsoft Print to PDF", ""),
        ]
        try:
            _wp.EnumPrinters = lambda *a, **k: fake_printers
            got = app._enum_printer_names()
        finally:
            _wp.EnumPrinters = _orig_enum
        expected = ["SHARP MX-3148NC", "pdfFactory Pro", "Microsoft Print to PDF"]
        if got != expected:
            _mp_ok = False
            _mp_err = f"枚举结果异常: {got!r}"
        else:
            # 默认选中：系统默认打印机在列表 -> 选中它；不在列表 -> 回退首项
            # _printer_ready 桩为全部可用，聚焦测试选择/回退逻辑本身
            _orig_ready = app._printer_ready
            app._printer_ready = staticmethod(lambda name: (True, ""))
            _orig_getdef = get_default_printer_name
            try:
                mod.get_default_printer_name = lambda: "SHARP MX-3148NC"
                try:
                    picked = app._pick_default_printer(got)
                finally:
                    mod.get_default_printer_name = _orig_getdef
                if picked != "SHARP MX-3148NC":
                    _mp_ok = False
                    _mp_err = f"默认选中异常(在列表): {picked!r}"
                mod.get_default_printer_name = lambda: "已删除的打印机"
                try:
                    picked2 = app._pick_default_printer(got)
                finally:
                    mod.get_default_printer_name = _orig_getdef
                if picked2 != got[0]:
                    _mp_ok = False
                    _mp_err = f"默认选中异常(不在列表): {picked2!r}"
            finally:
                app._printer_ready = _orig_ready
            if _mp_ok and not _mp_err:
                _mp_err = f"枚举到 {len(got)} 台: {got}"
    else:
        _mp_ok = False
        _mp_err = "win32print 不可用，无法模拟多打印机枚举"
    check("多打印机枚举场景", _mp_ok, _mp_err)

    # 场景0c：打印机可用性检测（FPP 虚拟端口判不可用；TCP/IP 端口判连通）
    _prc_ok, _prc_err = True, ""
    if HAS_WIN32PRINT:
        import win32print as _wp2

        _orig_wp = mod.win32print
        try:
            # 模拟 pdfFactory：端口 FPP8:，PDF/GDI 链路正常 -> 判可用并提示虚拟打印机类型
            mod.win32print = type(
                "FW", (),
                {
                    "OpenPrinter": lambda self, n: object(),
                    "GetPrinter": lambda self, h, lv: {"pPortName": "FPP8:"},
                    "ClosePrinter": lambda self, h: None,
                },
            )()
            ok_fpp, reason_fpp = app._printer_ready("pdfFactory Pro")
            if not ok_fpp or "虚拟 PDF 打印机" not in reason_fpp:
                _prc_ok = False
                _prc_err = f"pdfFactory FPP 端口应判可用并提示虚拟类型: ok={ok_fpp} reason={reason_fpp!r}"
            # 模拟 SHARP：TCP/IP 端口 10.10.81.12_2，应判可用（真实连通性探测）
            mod.win32print = type(
                "FW", (),
                {
                    "OpenPrinter": lambda self, n: object(),
                    "GetPrinter": lambda self, h, lv: {"pPortName": "10.10.81.12_2"},
                    "ClosePrinter": lambda self, h: None,
                },
            )()
            ok_ip, reason_ip = app._printer_ready("SHARP MX-3148NC")
            if not ok_ip:
                _prc_ok = False
                _prc_err = f"TCP/IP 在线端口应判可用: reason={reason_ip!r}"
        finally:
            mod.win32print = _orig_wp
    else:
        _prc_ok = False
        _prc_err = "win32print 不可用，无法模拟打印机可用性检测"
    check("打印机可用性检测场景", _prc_ok, _prc_err)

    # 场景1：弹窗失败 -> 错误框 + 状态栏显示原因（绝不能当作取消）
    app._choose_printer = lambda: ("error", "模拟弹窗失败：测试原因")
    app._open_print_dialog_impl()
    check(
        "弹窗异常场景",
        "弹窗失败" in app.status_label.cget("text") and any(b[0] == "error" for b in msg_boxes),
        app.status_label.cget("text"),
    )

    # 场景2：用户取消 -> 状态栏明确显示取消原因
    app._choose_printer = lambda: ("cancel", None)
    app._open_print_dialog_impl()
    check(
        "取消场景",
        "已取消：未选择打印机" in app.status_label.cget("text"),
        app.status_label.cget("text"),
    )

    # 场景3：文件列表为空仍走弹窗确认 -> 明确提示无文件，不启动打印
    app._choose_printer = lambda: ("ok", "PDF 打印机")
    app._items().clear()
    app._open_print_dialog_impl()
    check(
        "空文件弹窗场景",
        "文件列表为空" in app.status_label.cget("text") and not app._running,
        app.status_label.cget("text"),
    )

    # 场景4：空白页测试成功（桩 GDI 全成功）
    fake_gdi = {
        "StartDocW": lambda *a, **k: 1,
        "StartPage": lambda *a, **k: True,
        "EndPage": lambda *a, **k: True,
        "EndDoc": lambda *a, **k: True,
        "DeleteDC": lambda *a, **k: True,
    }
    mod._load_gdi = lambda: fake_gdi
    app._open_printer_dc = lambda printer_name, duplex: 12345
    # 模拟自绘打印对话框内"空白页打印测试"按钮：直接传当前所选打印机名
    app._print_blank_test_page("PDF 打印机")
    check(
        "测试页成功场景",
        "空白页测试成功" in app.status_label.cget("text"),
        app.status_label.cget("text"),
    )

    # 场景5：空白页测试失败（无法连接打印机）-> 状态栏显示原因
    app._open_printer_dc = lambda printer_name, duplex: 0
    app._print_blank_test_page("PDF 打印机")
    check(
        "测试页失败场景",
        "空白页测试失败" in app.status_label.cget("text"),
        app.status_label.cget("text"),
    )

    # 场景6：正常打印启动（替换 worker 不真实打印；打印机可用性桩为可用）
    app._worker = lambda files_with_copies, duplex, printer=None: None
    _orig_ready6 = app._printer_ready
    app._printer_ready = staticmethod(lambda name: (True, ""))
    app._items().clear()
    app._items().append({"path": "D:/selftest/示例.pdf", "kind": "pdf", "copies": 1})
    app._choose_printer = lambda: ("ok", "PDF 打印机")
    app._open_print_dialog_impl()
    check(
        "正常打印启动场景",
        app._running and str(app.btn_start.cget("state")) == "disabled",
        f"running={app._running}",
    )
    app._running = False
    app._printer_ready = _orig_ready6
    app._finish_printing([])

    # 场景7：模式B（PPT）引擎可用性预检与 worker 分派（桩替换 COM 打印）
    app._items().clear()
    app._items().append({"path": "D:/selftest/示例.pptx", "kind": "ppt", "copies": 2})
    mod._has_powerpoint_com = lambda: True
    # Keep the self-test deterministic on machines with WPS installed; the
    # production path exercises WPS export/printing separately.
    mod._has_wps_com = lambda: False
    app._print_ppt_com = lambda path, copies, printer=None: (True, "已通过 PowerPoint 打印（2 份）")
    app._get_ppt_slide_count = lambda path: 5
    msg_log = []
    app._msg_q.put = lambda m: msg_log.append(m)
    ok, msg = app._print_one_ppt("D:/selftest/示例.pptx", 2)
    file_prog = [m for m in msg_log if m[0] == "file_progress"]
    check(
        "PPT COM 打印场景",
        ok and file_prog and file_prog[0][5] == 2 and file_prog[0][6] == 5,
        f"ok={ok} msg={msg} file_prog={file_prog[:1] if file_prog else 'none'}",
    )
    # 无 PowerPoint 且无关联 -> 明确失败提示
    mod._has_powerpoint_com = lambda: False
    app._print_ppt_com = lambda path, copies, printer=None: (False, "PowerPoint COM 打印失败：无 PowerPoint")
    app._has_ppt_association = lambda: False
    ok2, msg2 = app._print_one_ppt("D:/selftest/示例.pptx", 1)
    check(
        "PPT 无引擎场景",
        not ok2 and "PowerPoint" in msg2,
        f"ok={ok2} msg={msg2}",
    )
    # 场景8：混合模式扫描识别两类文件
    app.mode = "mixed"
    app._items().clear()
    added, dup, _tmp = app._add_files_common(
        ["D:/selftest/a.pdf", "D:/selftest/b.pptx", "D:/selftest/c.PPT"]
    )
    kinds = sorted(it["kind"] for it in app._items())
    check(
        "混合模式识别场景",
        added == 3 and kinds == ["pdf", "ppt", "ppt"],
        f"added={added} dup={dup} kinds={kinds}",
    )
    app.mode = "pdf"

    # ---------------------------------------------------------------- 场景9~11
    # 界面不同步修复专项：页签切换绑定 / 扫描写入 / 表格刷新 / 多模式各自保留

    def _clear_all_views():
        for _m in app.MODES:
            app._views[_m]["items"].clear()
            app._views[_m]["known"].clear()
            _t = app._views[_m]["tree"]
            if _t is not None:
                _t.delete(*_t.get_children())

    # 场景9：扫描期间切换页签 -> 扫描结果仍写入"发起扫描时"的模式库（不丢失、不错库），
    # 且进度提示明确标注结果所属页签；切回该页签后表格实时显示。
    _clear_all_views()
    app.mode = "pdf"   # 用户已在扫描完成前切到 PDF 页签
    app._handle_message((
        "scanned", "mixed", "OK图纸归档139项目",
        ["D:/selftest/x1.pdf", "D:/selftest/x2.pptx", "D:/selftest/x3.pdf"],
    ))
    check(
        "扫描切换归属场景",
        len(app._views["mixed"]["items"]) == 3
        and len(app._views["pdf"]["items"]) == 0
        and len(app._views["ppt"]["items"]) == 0,
        f"mixed={len(app._views['mixed']['items'])} pdf={len(app._views['pdf']['items'])}",
    )
    check(
        "扫描提示标注场景",
        "混合" in app.progress_label.cget("text")
        and "请切换查看" in app.progress_label.cget("text"),
        app.progress_label.cget("text"),
    )
    # 模拟真实切回 mixed 页签（第 3 个打印库页签，index=2）
    app.notebook.select(2)
    app._on_mode_changed()
    check(
        "切回页签显示场景",
        len(app._views["mixed"]["tree"].get_children()) == 3,
        f"rows={len(app._views['mixed']['tree'].get_children())}",
    )

    # 场景10：五模式独立库切换各自保留、互不污染，表格内容与库一致
    _clear_all_views()
    app._views["pdf"]["items"].append({"path": "D:/selftest/p1.pdf", "kind": "pdf", "copies": 1})
    app._views["pdf"]["known"].add("d:/selftest/p1.pdf")
    app._views["ppt"]["items"].append({"path": "D:/selftest/s1.pptx", "kind": "ppt", "copies": 2})
    app._views["ppt"]["known"].add("d:/selftest/s1.pptx")
    app._views["excel"]["items"].append({"path": "D:/selftest/e1.xlsx", "kind": "excel", "copies": 1})
    app._views["excel"]["known"].add("d:/selftest/e1.xlsx")
    app._views["other"]["items"].append({"path": "D:/selftest/o1.png", "kind": "image", "copies": 1})
    app._views["other"]["known"].add("d:/selftest/o1.png")
    app._views["mixed"]["items"].append({"path": "D:/selftest/m1.pdf", "kind": "pdf", "copies": 1})
    app._views["mixed"]["known"].add("d:/selftest/m1.pdf")
    for _m, _tabidx in (("pdf", 0), ("ppt", 1), ("mixed", 2), ("excel", 3), ("other", 4)):
        app.notebook.select(_tabidx)
        app._on_mode_changed()
        _t = app._views[_m]["tree"]
        _rows = _t.get_children()
        _vals = _t.item(_rows[0], "values") if _rows else ()
        check(
            f"页签独立保留场景-{_m}",
            len(_rows) == 1 and os.path.basename(app._views[_m]["items"][0]["path"]) in _vals,
            f"rows={len(_rows)} vals={_vals}",
        )

    # 场景11：扫描完成时仍在原页签 -> 当前表格立即刷新，提示不写"请切换查看"
    _clear_all_views()
    app.mode = "mixed"
    app._handle_message((
        "scanned", "mixed", "demo",
        ["D:/selftest/m1.pdf", "D:/selftest/m2.pptx"],
    ))
    check(
        "扫描即时刷新场景",
        len(app._views["mixed"]["tree"].get_children()) == 2
        and "请切换查看" not in app.progress_label.cget("text"),
        f"rows={len(app._views['mixed']['tree'].get_children())} text={app.progress_label.cget('text')}",
    )
    app.mode = "pdf"

    # ---------------------------------------------------------------- 场景12~16
    # 扫描顺序与总数同步修复专项：自然排序多数字 / 子目录顺序 / 移除清空总数同步

    import tempfile
    import shutil as _shutil

    # 场景12：同一目录内文件按自然排序（A1 < A2 < A10），与资源管理器一致
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        for _n in ("A10.pdf", "A2.pdf", "A1.pdf", "A19.pdf", "A0.pdf", "B1.pdf"):
            open(os.path.join(_tmp, _n), "w").close()
        app.mode = "pdf"
        _order = list(app._iter_files_sorted(_tmp, (".pdf",)))
        _base = [os.path.basename(p) for p in _order]
        check(
            "自然排序多数字场景",
            _base == ["A0.pdf", "A1.pdf", "A2.pdf", "A10.pdf", "A19.pdf", "B1.pdf"],
            f"order={_base}",
        )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景13：根目录文件优先，子文件夹按名称自然排序后递归
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        open(os.path.join(_tmp, "root2.pdf"), "w").close()
        open(os.path.join(_tmp, "root1.pdf"), "w").close()
        for _d, _f in (
            ("sub10", "s1.pdf"), ("sub2", "s10.pdf"),
            ("sub1", "s2.pdf"), ("sub1", "s1.pdf"),
        ):
            _dp = os.path.join(_tmp, _d)
            os.makedirs(_dp, exist_ok=True)
            open(os.path.join(_dp, _f), "w").close()
        app.mode = "pdf"
        _order = list(app._iter_files_sorted(_tmp, (".pdf",)))
        _rel = [os.path.relpath(p, _tmp).replace("\\", "/") for p in _order]
        check(
            "子目录自然排序递归场景",
            _rel == [
                "root1.pdf", "root2.pdf",
                "sub1/s1.pdf", "sub1/s2.pdf",
                "sub2/s10.pdf",
                "sub10/s1.pdf",
            ],
            f"order={_rel}",
        )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景13b：文件顺序与 Windows 资源管理器“名称”列完全一致
    # 期望顺序为本机资源管理器实际显示顺序（UIA 实测）：
    # 数字按数值、符号按 Windows 规则（` < · < -），中文排在拉丁字母之后。
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        _exp_names = [
            "L4-S5-2.pdf", "L4-S5`S5-2.pdf", "L4-S5·.pdf",
            "2_file.pdf", "10_file.pdf", "A_file.pdf",
            "aaa.pdf", "zzz.pdf", "微信图片_1.pdf",
        ]
        for _n in _exp_names:
            open(os.path.join(_tmp, _n), "w").close()
        app.mode = "pdf"
        _base = [os.path.basename(p) for p in app._iter_files_sorted(_tmp, (".pdf",))]
        _expected = [
            "2_file.pdf", "10_file.pdf", "A_file.pdf", "aaa.pdf",
            "L4-S5`S5-2.pdf", "L4-S5·.pdf", "L4-S5-2.pdf",
            "zzz.pdf", "微信图片_1.pdf",
        ]
        check(
            "资源管理器名称顺序场景",
            _base == _expected,
            f"order={_base}",
        )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景13c：同时拖入多个文件夹时按“先加入先扫描”串行入库，不再多线程插队
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        _fa = os.path.join(_tmp, "A文件夹")
        _fb = os.path.join(_tmp, "B文件夹")
        os.makedirs(_fa)
        os.makedirs(_fb)
        for _n in ("A1.pdf", "A2.pdf", "A3.pdf"):
            open(os.path.join(_fa, _n), "w").close()
        for _n in ("B1.pdf", "B2.pdf", "B3.pdf"):
            open(os.path.join(_fb, _n), "w").close()
        _clear_all_views()
        app.mode = "pdf"
        app.notebook.select(0)
        app._on_mode_changed()
        # 自检早期的场景 7 把 _msg_q.put 换成了记录用桩；这里恢复真实队列，
        # 才能验证后台扫描线程 -> 消息 -> 列表入库的完整顺序。
        _orig_msg_put = app._msg_q.put
        app._msg_q.put = queue.Queue.put.__get__(app._msg_q, queue.Queue)
        try:
            app._handle_dropped_paths([_fa, _fb])
            _deadline = time.time() + 20
            while time.time() < _deadline:
                app.root.update()
                time.sleep(0.03)
                if len(app._views["pdf"]["items"]) >= 6 and app._scan_queue.empty():
                    break
            for _ in range(40):
                app.root.update()
                time.sleep(0.02)
        finally:
            app._msg_q.put = _orig_msg_put
        _names = [os.path.basename(it["path"]) for it in app._views["pdf"]["items"]]
        check(
            "多文件夹串行扫描顺序场景",
            _names == ["A1.pdf", "A2.pdf", "A3.pdf", "B1.pdf", "B2.pdf", "B3.pdf"],
            f"order={_names}",
        )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)
        _clear_all_views()

    # 场景14：移除选中 / 清空列表 后总数标签同步减少，行号重排
    app.mode = "pdf"
    app._views["pdf"]["items"].clear()
    app._views["pdf"]["known"].clear()
    app._add_files_common(
        ["D:/selftest/a1.pdf", "D:/selftest/a2.pdf", "D:/selftest/a3.pdf"]
    )
    app._refresh_list()
    _t = app._views["pdf"]["tree"]
    check(
        "总数初始显示场景",
        "3 个文件" in app.count_label.cget("text"),
        app.count_label.cget("text"),
    )
    _t.selection_set(_t.get_children()[1])   # 选中第 2 行（iid="1"）
    app._remove_selected()
    check(
        "移除同步总数场景",
        len(app._views["pdf"]["items"]) == 2
        and "2 个文件" in app.count_label.cget("text")
        and len(_t.get_children()) == 2,
        f"items={len(app._views['pdf']['items'])} label={app.count_label.cget('text')}",
    )
    app._clear_list()
    check(
        "清空同步总数场景",
        len(app._views["pdf"]["items"]) == 0
        and "0 个文件" in app.count_label.cget("text")
        and len(_t.get_children()) == 0,
        f"items={len(app._views['pdf']['items'])} label={app.count_label.cget('text')}",
    )

    # 场景15：扫描完成提示给出当前打印库总数
    app.mode = "pdf"
    app._views["pdf"]["items"].clear()
    app._views["pdf"]["known"].clear()
    app._handle_message((
        "scanned", "pdf", "图纸归档",
        ["D:/selftest/p1.pdf", "D:/selftest/p2.pdf", "D:/selftest/p3.pdf"],
    ))
    check(
        "扫描完成提示总数场景",
        "共 3 个" in app.progress_label.cget("text")
        and "共 3 个" in app.status_label.cget("text"),
        f"progress={app.progress_label.cget('text')} status={app.status_label.cget('text')}",
    )

    # 场景16：扫描逐条上报时总数实时增加、表格逐行追加
    app.mode = "pdf"
    app._views["pdf"]["items"].clear()
    app._views["pdf"]["known"].clear()
    _t = app._views["pdf"]["tree"]
    _t.delete(*_t.get_children())
    app._handle_message(("scan_found", "pdf", "图纸", "D:/selftest/p1.pdf"))
    app._handle_message(("scan_found", "pdf", "图纸", "D:/selftest/p2.pdf"))
    check(
        "扫描逐条实时总数场景",
        len(app._views["pdf"]["items"]) == 2
        and "2 个文件" in app.count_label.cget("text")
        and len(_t.get_children()) == 2
        and "扫描中" in app.progress_label.cget("text"),
        f"items={len(app._views['pdf']['items'])} label={app.count_label.cget('text')}",
    )

    # ---------------------------------------------------------------- 场景17~22
    # 文件校验与属性列专项：~$ 临时文件排除 / 0字节损坏标记 / 大小日期格式化 /
    # 新列渲染 / 校验汇总

    # 场景17：Office 临时锁定文件（~$ 开头）从扫描与入库中排除
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        open(os.path.join(_tmp, "~$test.pptx"), "w").close()
        open(os.path.join(_tmp, "~$normal.docx"), "w").close()
        open(os.path.join(_tmp, "real.pdf"), "w").close()
        app.mode = "pdf"
        _order = list(app._iter_files_sorted(_tmp, (".pdf", ".pptx", ".docx")))
        _base = [os.path.basename(p) for p in _order]
        check(
            "扫描排除临时文件场景",
            _base == ["real.pdf"],
            f"order={_base}",
        )
        app.mode = "pdf"
        app._views["pdf"]["items"].clear()
        app._views["pdf"]["known"].clear()
        _added, _dup, _tmpn = app._add_files_common(
            [os.path.join(_tmp, "~$tmp.pdf"), os.path.join(_tmp, "real.pdf")]
        )
        check(
            "入库排除临时文件场景",
            _added == 1 and _tmpn == 1,
            f"added={_added} dup={_dup} tmp={_tmpn}",
        )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景18：0字节 / 扩展名与内容不符 / 损坏 PDF / 正常 PDF 标记
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        _p_zero = os.path.join(_tmp, "zero.pdf")
        open(_p_zero, "w").close()
        _p_ext = os.path.join(_tmp, "fake.pdf")
        with open(_p_ext, "wb") as f:
            f.write(b"this is not a pdf at all")
        _p_bad = os.path.join(_tmp, "corrupt.pdf")
        with open(_p_bad, "wb") as f:
            f.write(b"%PDF-1.4\n%%%%%% broken content, no objects")
        _p_good = os.path.join(_tmp, "good.pdf")
        _good_ok = False
        try:
            from pypdf import PdfWriter
            w = PdfWriter()
            w.add_blank_page(width=100, height=100)
            with open(_p_good, "wb") as f:
                w.write(f)
            _good_ok = True
        except Exception:
            _good_ok = False
        _s_zero = app._validate_item({"path": _p_zero, "kind": "pdf"})
        _s_ext = app._validate_item({"path": _p_ext, "kind": "pdf"})
        _s_bad = app._validate_item({"path": _p_bad, "kind": "pdf"})
        check(
            "0字节文件标记场景",
            _s_zero == "异常：0字节",
            f"status={_s_zero}",
        )
        check(
            "扩展名不符标记场景",
            _s_ext == "异常：扩展名与内容不符",
            f"status={_s_ext}",
        )
        check(
            "损坏PDF标记场景",
            _s_bad == ("异常：文件损坏" if _PDFPAGES_READER == "pypdf" else ""),
            f"status={_s_bad} reader={_PDFPAGES_READER}",
        )
        if _good_ok:
            _s_good = app._validate_item({"path": _p_good, "kind": "pdf"})
            check(
                "正常PDF标记场景",
                _s_good == "",
                f"status={_s_good}",
            )
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景19：大小人性化格式化（B / KB 千分位 / MB）
    check(
        "大小格式化场景",
        app._fmt_size(None) == "—"
        and app._fmt_size(0) == "0 B"
        and app._fmt_size(3498 * 1024) == "3,498 KB"
        and app._fmt_size(round(150 * 1024 * 1024)) == "150.0 MB",
        f"{app._fmt_size(None)}|{app._fmt_size(0)}|{app._fmt_size(3498 * 1024)}|{app._fmt_size(round(150 * 1024 * 1024))}",
    )

    # 场景20：修改日期格式 YYYY/MM/DD HH:MM
    import re as _re
    _m0 = app._fmt_mtime(0)
    check(
        "日期格式化场景",
        app._fmt_mtime(None) == "—"
        and _re.match(r"^\d{4}/\d{2}/\d{2} \d{2}:\d{2}$", _m0) is not None,
        f"mtime={_m0}",
    )

    # 场景21：新列渲染（序号/文件名/(类型)/大小/修改日期/份数/状态）
    app.mode = "pdf"
    _it = {
        "path": "D:/selftest/z.pdf",
        "kind": "pdf",
        "copies": 2,
        "size": 3498 * 1024,
        "mtime": 1700000000,
        "status": "异常：0字节",
    }
    _vals_pdf = app._row_values(0, _it)
    check(
        "PDF模式新列渲染场景",
        len(_vals_pdf) == 6
        and _vals_pdf[2] == "3,498 KB"
        and _re.match(r"^\d{4}/\d{2}/\d{2} \d{2}:\d{2}$", _vals_pdf[3]) is not None
        and _vals_pdf[4] == "2"
        and _vals_pdf[5] == "异常：0字节",
        f"vals={_vals_pdf}",
    )
    app.mode = "mixed"
    _it2 = dict(_it, path="D:/selftest/z.pptx", kind="ppt")
    _vals_mixed = app._row_values(0, _it2)
    check(
        "混合模式新列渲染场景",
        len(_vals_mixed) == 7 and _vals_mixed[2] == "PPT",
        f"vals={_vals_mixed}",
    )
    app.mode = "pdf"
    app._views["pdf"]["items"].clear()
    app._views["pdf"]["known"].clear()
    app._views["pdf"]["items"].append(_it)
    app._refresh_list()
    _t = app._views["pdf"]["tree"]
    _row_tags = _t.item(_t.get_children()[0], "tags")
    check(
        "异常行标红场景",
        "bad" in _row_tags,
        f"tags={_row_tags}",
    )

    # 场景22：校验完成汇总提示（状态栏 + 弹窗）
    app.mode = "pdf"
    app._handle_message(("validated", "pdf", 5, 2, ["a.pdf", "b.pdf"]))
    _s1 = app.status_label.cget("text")
    _warn = any(m[0] == "warning" and "2 个异常" in m[1] for m in msg_boxes)
    app._handle_message(("validated", "pdf", 3, 0, []))
    _s2 = app.status_label.cget("text")
    check(
        "校验汇总异常场景",
        "共 5 个文件，2 个异常" in _s1 and _warn,
        f"status={_s1} warn={_warn}",
    )
    check(
        "校验汇总正常场景",
        "共 3 个文件，全部正常" in _s2,
        f"status={_s2}",
    )

    # 场景23：PDF 渲染子进程隔离机制（本轮核心改动：防异常 PDF 触发底层崩溃闪退）
    _tmp = tempfile.mkdtemp(prefix="pdfselftest_")
    try:
        _p_iso_good = os.path.join(_tmp, "iso_good.pdf")
        _iso_good = False
        try:
            from pypdf import PdfWriter
            _w = PdfWriter()
            _w.add_blank_page(width=200, height=200)
            _w.add_blank_page(width=100, height=100)
            with open(_p_iso_good, "wb") as f:
                _w.write(f)
            _iso_good = True
        except Exception:
            _iso_good = False
        if _iso_good:
            _iso_res = app._print_pdf_render_isolated(_p_iso_good, 1, False, printer=None, dry_run=True)
            check(
                "PDF子进程dry-run正常渲染场景",
                _iso_res[0] is True and "dry-run" in _iso_res[1],
                f"res={_iso_res}",
            )
            _p_iso_bad = os.path.join(_tmp, "iso_bad.pdf")
            with open(_p_iso_bad, "wb") as f:
                f.write(b"%PDF-1.4\n%%%%%% broken content, no objects")
            _iso_res2 = app._print_pdf_render_isolated(_p_iso_bad, 1, False, printer=None, dry_run=True)
            check(
                "PDF子进程损坏文件容错场景",
                _iso_res2[0] is False,
                f"res={_iso_res2}",
            )
        # isolated 机制不可用 -> 降级主进程 legacy（带逐页保护）
        _orig_iso = app._print_pdf_render_isolated
        _orig_acr = app._try_acrobat_print
        _orig_pages = app._get_pdf_page_count
        _orig_render = app._print_pdf_render
        app._print_pdf_render_isolated = lambda *a, **k: ("unavailable", "mock")
        app._try_acrobat_print = lambda *a, **k: False
        app._get_pdf_page_count = lambda *a, **k: 3
        app._print_pdf_render = lambda *a, **k: (True, "legacy ok")
        _p_fallback = os.path.join(_tmp, "fallback.pdf")
        open(_p_fallback, "w").close()
        _r_fb = app._print_one_pdf(_p_fallback, 1, False, 0, 1, "MOCK_PRINTER")
        check(
            "PDF子进程不可用降级场景",
            _r_fb[0] is True and "legacy" in _r_fb[1],
            f"res={_r_fb}",
        )
        # isolated 返回失败 -> 不降级（避免主进程再次触发底层崩溃闪退）
        app._print_pdf_render_isolated = lambda *a, **k: (False, "渲染进程异常退出")
        _r_fail = app._print_one_pdf(_p_fallback, 1, False, 0, 1, "MOCK_PRINTER")
        check(
            "PDF子进程失败不降级场景",
            _r_fail[0] is False and "异常退出" in _r_fail[1],
            f"res={_r_fail}",
        )
        app._print_pdf_render_isolated = _orig_iso
        app._try_acrobat_print = _orig_acr
        app._get_pdf_page_count = _orig_pages
        app._print_pdf_render = _orig_render
    finally:
        _shutil.rmtree(_tmp, ignore_errors=True)

    # 场景24：逐页状态显示失败原因、PPT 整份语义，以及任务结束自动折叠。
    app._reset_page_status("D:/selftest/status.pdf", "pdf", 2, 1)
    app._update_page_status(
        "D:/selftest/status.pdf", 1, 1, 2, 2, "failed", "EndPage 失败，错误码 5"
    )
    _status_rows = app.page_status_tree.get_children()
    _status_values = app.page_status_tree.item(_status_rows[-1], "values") if _status_rows else ()
    check(
        "逐页失败原因显示场景",
        "EndPage 失败，错误码 5" in str(_status_values)
        and "failed" in app.page_status_tree.item(_status_rows[-1], "tags"),
        f"values={_status_values}",
    )
    app._reset_page_status("D:/selftest/status.pptx", "ppt", 2, 1)
    app._mark_page_copy(
        "D:/selftest/status.pptx", 1, 1, "queued", "已观察到作业进入队列（JobId 42）"
    )
    _ppt_values = app.page_status_tree.item(
        app.page_status_tree.get_children()[0], "values"
    )
    check(
        "PPT 整份作业状态场景",
        "PowerPoint 不提供逐页回调" in str(_ppt_values)
        and "JobId 42" in str(_ppt_values),
        f"values={_ppt_values}",
    )
    app._mark_file_pages(
        "D:/selftest/status.pptx", "sent", "通过 WPS 导出 PDF 后打印"
    )
    _sent_values = app.page_status_tree.item(
        app.page_status_tree.get_children()[0], "values"
    )
    check(
        "成功状态不误报取消场景",
        "已完成传输" in str(_sent_values)
        and "已取消" not in str(_sent_values)
        and "已完成传输" in str(app.page_status_summary.cget("text")),
        f"values={_sent_values} summary={app.page_status_summary.cget('text')}",
    )
    app._active_progress_items = [{"path": "D:/selftest/status.pptx", "copies": 1}]
    app._active_progress_total_copies = 1
    app.progressbar.configure(maximum=100, value=0)
    app._handle_message((
        "page_progress", "D:/selftest/status.pptx", 1, 1, 1, 2, "sending", ""
    ))
    _page_values = app.page_status_tree.item(
        app.page_status_tree.get_children()[0], "values"
    )
    check(
        "单文件页级进度场景",
        "正在传输" in str(_page_values)
        and "第 1/2 页" in str(app.progress_label.cget("text"))
        and int(float(app.progressbar.cget("value"))) == 0,
        f"values={_page_values} label={app.progress_label.cget('text')} value={app.progressbar.cget('value')}",
    )
    app._active_progress_items = [
        {"path": "D:/selftest/status.pptx", "copies": 1},
        {"path": "D:/selftest/next.pdf", "copies": 1},
    ]
    app._active_progress_total_copies = 2
    app._handle_message((
        "file_progress", 1, 2, "D:/selftest/status.pptx", 1, 1, 2
    ))
    check(
        "总进度百分比口径场景",
        int(float(app.progressbar.cget("maximum"))) == 100
        and int(float(app.progressbar.cget("value"))) == 50,
        f"maximum={app.progressbar.cget('maximum')} value={app.progressbar.cget('value')}",
    )
    app._finish_printing(None)
    check(
        "任务结束自动折叠场景",
        not app.page_status_body.winfo_manager(),
        "页面状态明细应在任务结束后折叠",
    )

    # ---------------------------------------------------------------- 场景25~26
    # 份数写列修复 + 本批次全部文件份数批量加减专项
    #
    # 回归背景：旧代码 _adjust_selected 写死 tree.set(iid, "#3", ...)。
    # 混合模式列顺序为 序号/#1 文件名/#2 类型/#3 大小/#4 修改日期/#5
    # 份数/#6 状态/#7，点击「＋」会把份数写进"类型"列（截图 BUG：
    # 类型格显示 2、份数格仍是 1）；PDF/PPT 模式 #3 是"大小"列。
    def _fill_view(mode, rows):
        view = app._views[mode]
        view["items"][:] = rows
        view["known"].clear()
        for row in rows:
            view["known"].add(os.path.normcase(row["path"]))
        _tabidx = {
            "pdf": 0, "ppt": 1, "mixed": 2,
            "excel": 3, "other": 4, "all": 5,
        }[mode]
        app.notebook.select(_tabidx)
        app._on_mode_changed()

    _clear_all_views()
    _fill_view("mixed", [
        {"path": "D:/selftest/c1.pdf", "kind": "pdf", "copies": 1,
         "size": 1024, "mtime": 0, "status": ""},
        {"path": "D:/selftest/c2.pptx", "kind": "ppt", "copies": 1,
         "size": 2048, "mtime": 0, "status": ""},
    ])
    _mt = app._views["mixed"]["tree"]
    _mt.selection_set(_mt.get_children()[0])
    app._on_select()
    app._inc_selected()          # 混合模式：选中行 +1，只能写"份数"列
    _row_vals = _mt.item(_mt.get_children()[0], "values")
    check(
        "份数写入份数列场景（混合模式）",
        _row_vals[2] == "PDF" and _row_vals[5] == "2"
        and app._views["mixed"]["items"][0]["copies"] == 2,
        f"type={_row_vals[2]!r} copies={_row_vals[5]!r} "
        f"model={app._views['mixed']['items'][0]['copies']}",
    )

    # 全部文件份数 +1：两行都要 +1，且只改"份数"列
    app._adjust_all(+1)
    _all_vals = [_mt.item(iid, "values") for iid in _mt.get_children()]
    check(
        "全部文件份数+1场景",
        [v[5] for v in _all_vals] == ["3", "2"]
        and [v[2] for v in _all_vals] == ["PDF", "PPT"]
        and [it["copies"] for it in app._views["mixed"]["items"]] == [3, 2],
        f"copies={[v[5] for v in _all_vals]} kinds={[v[2] for v in _all_vals]}",
    )
    check(
        "全部份数按钮状态场景",
        str(app.btn_all_dec.cget("state")) == "normal"
        and str(app.btn_all_inc.cget("state")) == "normal",
        f"dec={app.btn_all_dec.cget('state')} inc={app.btn_all_inc.cget('state')}",
    )

    # 全部文件份数 -1 连续点击：下限夹紧到 1，不出现 0/负数
    app._adjust_all(-1)
    app._adjust_all(-1)
    app._adjust_all(-1)
    _floor_vals = [_mt.item(iid, "values")[5] for iid in _mt.get_children()]
    check(
        "全部文件份数下限保护场景",
        _floor_vals == ["1", "1"]
        and [it["copies"] for it in app._views["mixed"]["items"]] == [1, 1]
        and "下限 1" in app.status_label.cget("text"),
        f"copies={_floor_vals} status={app.status_label.cget('text')}",
    )

    # 全部文件份数 +1：上限夹紧到 99
    app._views["mixed"]["items"][0]["copies"] = 98
    app._views["mixed"]["items"][1]["copies"] = 99
    app._refresh_list()
    app._adjust_all(+1)
    _ceil_vals = [_mt.item(iid, "values")[5] for iid in _mt.get_children()]
    check(
        "全部文件份数上限保护场景",
        _ceil_vals == ["99", "99"]
        and [it["copies"] for it in app._views["mixed"]["items"]] == [99, 99]
        and "上限 99" in app.status_label.cget("text"),
        f"copies={_ceil_vals} status={app.status_label.cget('text')}",
    )

    # PDF 模式（无"类型"列）同样只能写"份数"列，"大小"列不能被覆盖
    _fill_view("pdf", [
        {"path": "D:/selftest/c3.pdf", "kind": "pdf", "copies": 1,
         "size": 1024, "mtime": 0, "status": ""},
    ])
    _pt = app._views["pdf"]["tree"]
    _pt.selection_set(_pt.get_children()[0])
    app._inc_selected()
    _pvals = _pt.item(_pt.get_children()[0], "values")
    check(
        "份数写入份数列场景（PDF 模式）",
        _pvals[2] == "1 KB" and _pvals[4] == "2"
        and app._views["pdf"]["items"][0]["copies"] == 2,
        f"size={_pvals[2]!r} copies={_pvals[4]!r}",
    )
    app._adjust_all(+1)
    check(
        "PDF模式全部份数+1场景",
        [app._views["pdf"]["items"][0]["copies"]] == [3]
        and _pt.item(_pt.get_children()[0], "values")[4] == "3"
        and _pt.item(_pt.get_children()[0], "values")[2] == "1 KB",
        f"vals={_pt.item(_pt.get_children()[0], 'values')}",
    )

    # 份数列缺失时兜底返回 0，任何写回路径都跳过，绝不回退到固定 #3
    _tmp_tree = ttk.Treeview(app.root, columns=("a", "b"))
    check(
        "份数列缺失兜底场景",
        app._copies_column(_tmp_tree) == 0,
        f"col={app._copies_column(_tmp_tree)}",
    )
    _tmp_tree.destroy()

    # 打印中 / 空打印库：全部份数按钮必须禁用
    _clear_all_views()
    app._refresh_list()
    check(
        "全部份数按钮空库禁用场景",
        str(app.btn_all_dec.cget("state")) == "disabled"
        and str(app.btn_all_inc.cget("state")) == "disabled",
        f"dec={app.btn_all_dec.cget('state')} inc={app.btn_all_inc.cget('state')}",
    )
    app._views["pdf"]["items"].append(
        {"path": "D:/selftest/c4.pdf", "kind": "pdf", "copies": 1,
         "size": 1024, "mtime": 0, "status": ""}
    )
    app._refresh_list()
    app._running = True
    app._on_select()
    _running_disabled = (
        str(app.btn_all_dec.cget("state")) == "disabled"
        and str(app.btn_all_inc.cget("state")) == "disabled"
    )
    app._running = False
    app._on_select()
    check(
        "全部份数按钮打印中禁用/恢复场景",
        _running_disabled
        and str(app.btn_all_dec.cget("state")) == "normal"
        and str(app.btn_all_inc.cget("state")) == "normal",
        f"dec={app.btn_all_dec.cget('state')} inc={app.btn_all_inc.cget('state')}",
    )
    _clear_all_views()
    app.mode = "pdf"
    app.notebook.select(0)
    app._on_mode_changed()

    # ---------------------------------------------------------------- 场景26~27
    # 应用名称 / 图标 / 使用说明窗口专项
    check(
        "应用名称与图标场景",
        bool(APP_NAME) and bool(APP_VERSION)
        and APP_TITLE.startswith(APP_NAME)
        and app.root.title() == APP_TITLE
        and bool(_resource_path("app_icon.ico"))
        and str(app.help_button.cget("text")) == "使用说明",
        f"title={app.root.title()!r} "
        f"icon={_resource_path('app_icon.ico') or 'missing'} "
        f"help_btn={app.help_button.cget('text')!r}",
    )

    _clock_date, _clock_time = mod.PDFBatchPrinterApp._clock_display_text()
    check(
        "顶部液晶时钟场景",
        bool(app.clock_canvas.winfo_exists())
        and len(app.clock_canvas.find_all()) > 0
        and bool(re.match(r"^\d{4}-\d{2}-\d{2}$", _clock_date))
        and bool(re.match(r"^\d{2}:\d{2}:\d{2}$", _clock_time))
        and bool(app.printer_label.winfo_exists()),
        f"items={len(app.clock_canvas.find_all())} "
        f"date={_clock_date} time={_clock_time} "
        f"printer={app.printer_label.cget('text')!r}",
    )

    _help_ok, _help_err = True, ""
    try:
        app._open_help_dialog()
        _dlg = getattr(app, "_help_window", None)
        if _dlg is None or not _dlg.winfo_exists():
            _help_ok, _help_err = False, "未创建使用说明窗口"
        else:
            _nbs = [c for c in _dlg.winfo_children() if isinstance(c, ttk.Notebook)]
            _tab_count = len(_nbs[0].tabs()) if _nbs else 0
            _tab_titles = []
            if _nbs:
                _tab_titles = [
                    str(_nbs[0].tab(i, "text"))
                    for i in range(_tab_count)
                ]
            if not _nbs or _tab_count != len(_HELP_SECTIONS):
                _help_ok = False
                _help_err = f"页签数异常: {_tab_count} != {len(_HELP_SECTIONS)}"
            elif "联系作者" not in _tab_titles:
                _help_ok = False
                _help_err = f"缺少联系作者页签: {_tab_titles}"
            else:
                _help_err = f"页签={_tab_titles}"
            _dlg.destroy()
            app._help_window = None
    except Exception as exc:
        _help_ok, _help_err = False, f"{type(exc).__name__}: {exc}"
    check("使用说明窗口场景", _help_ok, _help_err)
    check(
        "联系作者二维码资源场景",
        bool(_resource_path("wechat_qr.png")),
        _resource_path("wechat_qr.png") or "missing",
    )

    # ---------------------------------------------------------------- 场景28
    # “打开打印队列”按钮：修复旧实现 os.startfile("control","printers") 的
    # WinError 1155；验证优先打开目标打印机队列、无打印机时回退、全部失败提示。
    # 先验证冻结/打包模式下 subprocess 子进程调用可用（打开队列依赖它）。
    _sp_ok, _sp_err = True, ""
    try:
        _sp = mod.subprocess.Popen(
            ["cmd.exe", "/c", "exit 0"],
            stdin=mod.subprocess.DEVNULL,
            stdout=mod.subprocess.DEVNULL,
            stderr=mod.subprocess.DEVNULL,
            creationflags=getattr(mod.subprocess, "CREATE_NO_WINDOW", 0),
        )
        _sp_rc = _sp.wait(timeout=10)
        if _sp_rc != 0:
            _sp_ok, _sp_err = False, f"exit code {_sp_rc}"
    except Exception as exc:
        _sp_ok, _sp_err = False, f"{type(exc).__name__}: {exc}"
    check("子进程调用可用场景", _sp_ok, _sp_err)

    class _FakePopen:
        calls = []
        fail = False

        def __init__(self, argv, **kwargs):
            _FakePopen.calls.append(list(argv))
            if _FakePopen.fail:
                raise OSError("模拟启动失败")

    _orig_popen = mod.subprocess.Popen
    _orig_enum_printers = app._enum_printer_names
    _orig_default_printer = mod.get_default_printer_name
    try:
        mod.subprocess.Popen = _FakePopen
        app._enum_printer_names = lambda: ["SHARP MX-3148NC"]
        app._last_printer = "SHARP MX-3148NC"
        _FakePopen.calls = []
        _FakePopen.fail = False
        _queue_ok = app._open_print_queue()
        _queue_argv = _FakePopen.calls[0] if _FakePopen.calls else []
        check(
            "打印队列按钮打开设备队列场景",
            _queue_ok
            and _queue_argv[:3] == ["rundll32.exe", "printui.dll,PrintUIEntry", "/o"]
            and "SHARP MX-3148NC" in _queue_argv
            and "已打开打印队列" in app.status_label.cget("text"),
            f"ok={_queue_ok} argv={_queue_argv} "
            f"status={app.status_label.cget('text')}",
        )

        app._last_printer = ""
        mod.get_default_printer_name = lambda: None
        _FakePopen.calls = []
        app._open_print_queue()
        _fallback_argv = _FakePopen.calls[0] if _FakePopen.calls else []
        check(
            "打印队列无打印机回退场景",
            _fallback_argv[:2] == ["explorer.exe", "shell:PrintQueue"],
            f"argv={_fallback_argv}",
        )

        _FakePopen.fail = True
        _box_before = len(msg_boxes)
        _queue_ok3 = app._open_print_queue()
        _err_boxes = [m for m in msg_boxes[_box_before:] if m[0] == "error"]
        check(
            "打印队列全部失败提示场景",
            (not _queue_ok3)
            and bool(_err_boxes)
            and "打印机和扫描仪" in _err_boxes[-1][1],
            f"ok={_queue_ok3} box={_err_boxes[-1][1][:90] if _err_boxes else None}",
        )
    finally:
        mod.subprocess.Popen = _orig_popen
        app._enum_printer_names = _orig_enum_printers
        mod.get_default_printer_name = _orig_default_printer
        app._last_printer = ""

    # ---------------------------------------------------------------- 场景29~33
    # 新格式（Excel/Word/图片）、粘贴、蓝牙接收、Office/图片打印引擎专项
    import zipfile

    _fx_dir = tempfile.mkdtemp(prefix="pdffix_")
    try:
        _fx_pdf = os.path.join(_fx_dir, "样本.pdf")
        with open(_fx_pdf, "wb") as f:
            f.write(b"%PDF-1.4\n% fake")
        _fx_xlsx = os.path.join(_fx_dir, "表格.xlsx")
        with zipfile.ZipFile(_fx_xlsx, "w") as z:
            z.writestr("[Content_Types].xml", "<Types/>")
        _fx_docx = os.path.join(_fx_dir, "文档.docx")
        with zipfile.ZipFile(_fx_docx, "w") as z:
            z.writestr("[Content_Types].xml", "<Types/>")
        _fx_doc = os.path.join(_fx_dir, "旧文档.doc")
        with open(_fx_doc, "wb") as f:
            f.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        _fx_xls = os.path.join(_fx_dir, "旧表格.xls")
        with open(_fx_xls, "wb") as f:
            f.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        _fx_png = os.path.join(_fx_dir, "图片.png")
        try:
            from PIL import Image as _FxImage
            _FxImage.new("RGB", (40, 30), (200, 30, 30)).save(_fx_png)
        except Exception:
            with open(_fx_png, "wb") as f:
                f.write(b"\x89PNG\r\n\x1a\n" + b"\x00" * 64)
        _fx_bad_png = os.path.join(_fx_dir, "坏图.png")
        with open(_fx_bad_png, "wb") as f:
            f.write(b"not an image")
        _fx_bad_xlsx = os.path.join(_fx_dir, "假表格.xlsx")
        with open(_fx_bad_xlsx, "wb") as f:
            f.write(b"not a zip")
        _fx_txt = os.path.join(_fx_dir, "说明.txt")
        with open(_fx_txt, "w", encoding="utf-8") as f:
            f.write("unsupported")

        check(
            "六模式与新格式识别场景",
            tuple(app.MODES) == ("pdf", "ppt", "mixed", "excel", "other", "all")
            and len(app.notebook.tabs()) == len(app.MODES) + 1
            and app._exts_for_mode("excel") == (".xlsx", ".xls")
            and app._exts_for_mode("other")
            == (".doc", ".docx", ".png", ".jpg", ".jpeg", ".bmp")
            and set(app._exts_for_mode("all")) == set(SUPPORTED_EXTS)
            and app._kind_of("a.xlsx") == "excel"
            and app._kind_of("a.DOCX") == "word"
            and app._kind_of("a.JPG") == "image"
            and app._kind_label("excel") == "Excel"
            and app._kind_label("word") == "Word"
            and app._kind_label("image") == "图片",
            f"MODES={app.MODES} tabs={len(app.notebook.tabs())} "
            f"exts={app._exts_for_mode('excel')}",
        )

        _statuses = {
            "xlsx": app._validate_item({"path": _fx_xlsx, "kind": "excel"}),
            "docx": app._validate_item({"path": _fx_docx, "kind": "word"}),
            "doc": app._validate_item({"path": _fx_doc, "kind": "word"}),
            "xls": app._validate_item({"path": _fx_xls, "kind": "excel"}),
            "png": app._validate_item({"path": _fx_png, "kind": "image"}),
            "bad_png": app._validate_item({"path": _fx_bad_png, "kind": "image"}),
            "bad_xlsx": app._validate_item({"path": _fx_bad_xlsx, "kind": "excel"}),
        }
        check(
            "新格式文件校验场景",
            _statuses["xlsx"] == ""
            and _statuses["docx"] == ""
            and _statuses["doc"] == ""
            and _statuses["xls"] == ""
            and _statuses["png"] == ""
            and _statuses["bad_png"] == "异常：扩展名与内容不符"
            and _statuses["bad_xlsx"] == "异常：扩展名与内容不符",
            f"statuses={_statuses}",
        )
        app.mode = "other"
        _other_vals = app._row_values(0, {
            "path": "D:/selftest/a.png", "kind": "image",
            "copies": 1, "size": 1024, "mtime": 0, "status": "",
        })
        check(
            "其他格式页签类型列渲染场景",
            len(_other_vals) == 7 and _other_vals[2] == "图片",
            f"vals={_other_vals}",
        )

        # 场景30：粘贴（Ctrl+V）——按类型自动加入对应页签
        _clear_all_views()
        app.mode = "pdf"
        app.notebook.select(0)
        app._on_mode_changed()
        app._clipboard_file_paths = lambda: [_fx_pdf, _fx_xlsx, _fx_png, _fx_txt]
        app._paste_files()
        check(
            "粘贴按类型自动入库场景",
            len(app._views["pdf"]["items"]) == 1
            and len(app._views["excel"]["items"]) == 1
            and len(app._views["other"]["items"]) == 1
            and "粘贴成功" in app.status_label.cget("text")
            and "未加入 1 个" in app.status_label.cget("text"),
            f"pdf={len(app._views['pdf']['items'])} "
            f"excel={len(app._views['excel']['items'])} "
            f"other={len(app._views['other']['items'])} "
            f"status={app.status_label.cget('text')}",
        )
        _added_again, _per_again, _skip_again, _dup_again = app._import_paths_smart(
            [_fx_pdf], jump=False, source="粘贴"
        )
        check(
            "粘贴重复去重场景",
            _added_again == 0 and _dup_again == 1,
            f"added={_added_again} dup={_dup_again} per={_per_again}",
        )
        _clear_all_views()
        _added3, _per3, _skip3, _ = app._import_paths_smart(
            [_fx_docx, _fx_xls], jump=False, source="蓝牙导入"
        )
        check(
            "智能路由按类型入库场景",
            _added3 == 2 and _per3.get("excel") == 1 and _per3.get("other") == 1,
            f"added={_added3} per={_per3} skipped={_skip3}",
        )

        # 场景30b：粘贴其他格式时自动跳到对应页签 + 右键菜单 + 添加文件夹扫描
        _clear_all_views()
        app.mode = "pdf"
        app.notebook.select(0)
        app._on_mode_changed()
        app._clipboard_file_paths = lambda: [_fx_xlsx, _fx_png]
        app._paste_files()
        check(
            "粘贴自动跳转页签场景",
            app.mode == "excel"
            and len(app._views["excel"]["items"]) == 1
            and len(app._views["other"]["items"]) == 1
            and "自动切换" in app.status_label.cget("text"),
            f"mode={app.mode} excel={len(app._views['excel']['items'])} "
            f"other={len(app._views['other']['items'])} "
            f"status={app.status_label.cget('text')}",
        )
        _menu = app._create_context_menu()
        _menu_labels = []
        for _mi in range(_menu.index("end") + 1):
            if _menu.type(_mi) == "separator":
                continue
            _menu_labels.append(str(_menu.entrycget(_mi, "label")))
        _menu.destroy()
        check(
            "右键菜单项场景",
            any("粘贴" in x for x in _menu_labels)
            and any("添加文件" in x for x in _menu_labels)
            and any("添加文件夹" in x for x in _menu_labels)
            and any("清空列表" in x for x in _menu_labels)
            and any("全部清空" in x for x in _menu_labels),
            f"labels={_menu_labels}",
        )
        _folder_files = list(app._iter_files_sorted(_fx_dir, mod.SUPPORTED_EXTS))
        check(
            "添加文件夹递归扫描场景",
            any(p.endswith(".xlsx") for p in _folder_files)
            and any(p.endswith(".docx") for p in _folder_files)
            and any(p.endswith(".png") for p in _folder_files),
            f"files={[os.path.basename(p) for p in _folder_files]}",
        )

        # 场景30c：全部清空（所有页签）与打印中拦截
        _clear_all_views()
        for _m, _name in (
            ("pdf", "a.pdf"), ("ppt", "b.pptx"), ("mixed", "c.pdf"),
            ("excel", "d.xlsx"), ("other", "e.png"),
        ):
            app._add_files_common([os.path.join(_fx_dir, _name)], _m)
        _total_before = sum(len(app._views[m]["items"]) for m in app.MODES)
        _clear_ok = app._clear_all_libraries()
        check(
            "全部清空所有页签场景",
            _clear_ok
            and _total_before == 5
            and all(len(app._views[m]["items"]) == 0 for m in app.MODES)
            and all(
                len(app._views[m]["tree"].get_children()) == 0
                for m in app.MODES
            )
            and "已清空全部打印库（共 5 个文件）" in app.status_label.cget("text"),
            f"before={_total_before} ok={_clear_ok} "
            f"left={[len(app._views[m]['items']) for m in app.MODES]} "
            f"status={app.status_label.cget('text')}",
        )
        app._running = True
        _clearing_ok = app._clear_all_libraries()
        app._running = False
        check(
            "全部清空打印中拦截场景",
            _clearing_ok is False,
            f"ok={_clearing_ok} status={app.status_label.cget('text')}",
        )

        # 场景30d：右键菜单常驻复用 + 菜单命令真正生效
        # 修复“右键菜单能弹出、点了没反应”：旧实现每次 tk_popup 后立即
        # destroy 菜单对象，Windows 下 tk_popup 立即返回，导致原生菜单还在
        # 但 Tcl 命令已销毁、点击无效。改为常驻复用同一个菜单实例。
        _menu_a = app._get_context_menu()
        _menu_b = app._get_context_menu()
        _menu_reused = _menu_a is _menu_b and bool(_menu_a.winfo_exists())
        _all_clear_idx = None
        for _mi in range(_menu_a.index("end") + 1):
            if _menu_a.type(_mi) != "separator" and "全部清空" in str(
                _menu_a.entrycget(_mi, "label")
            ):
                _all_clear_idx = _mi
        _clear_all_views()
        app._add_files_common([os.path.join(_fx_dir, "menu_a.pdf")], "pdf")
        _menu_before = len(app._views["pdf"]["items"])
        if _all_clear_idx is not None:
            _menu_a.invoke(_all_clear_idx)
        _menu_after = len(app._views["pdf"]["items"])
        check(
            "右键菜单常驻与命令生效场景",
            _menu_reused and _menu_before == 1 and _menu_after == 0,
            f"reused={_menu_reused} before={_menu_before} "
            f"after={_menu_after} idx={_all_clear_idx}",
        )

        # 场景30e：右键菜单 / 右侧按钮“打开文件所在文件夹”
        _menu_labels = []
        _menu = app._get_context_menu()
        for _mi in range(_menu.index("end") + 1):
            try:
                if _menu.type(_mi) != "separator":
                    _menu_labels.append(str(_menu.entrycget(_mi, "label")))
            except Exception:
                pass
        _btn_labels = [b.cget("text") for b in app._views["pdf"]["buttons"]]
        check(
            "打开所在文件夹入口场景",
            "打开文件所在文件夹" in _menu_labels
            and "打开所在文件夹" in _btn_labels,
            f"menu={_menu_labels} btn={_btn_labels}",
        )

        _open_calls = []
        _orig_popen_fo = mod.subprocess.Popen

        class _FakePopenOpenFolder:
            def __init__(self, *args, **kwargs):
                _open_calls.append(list(args[0]) if args else [])

        mod.subprocess.Popen = _FakePopenOpenFolder
        try:
            _clear_all_views()
            app.mode = "pdf"
            app.notebook.select(0)
            app._on_mode_changed()
            app._add_files_common([_fx_pdf], "pdf")
            app._refresh_list()
            _t = app._views["pdf"]["tree"]
            _t.selection_set(_t.get_children()[0])
            _open_ok = app._open_containing_folder()
            _open_status = app.status_label.cget("text")
            _t.selection_remove(*_t.selection())
            _none_ok = app._open_containing_folder()
            _none_status = app.status_label.cget("text")
        finally:
            mod.subprocess.Popen = _orig_popen_fo
        check(
            "打开所在文件夹命令场景",
            _open_ok is True
            and _none_ok is False
            and any("explorer" in str(c) for c in _open_calls)
            and "已打开所在文件夹" in _open_status
            and "请先" in _none_status,
            f"ok={_open_ok} none={_none_ok} calls={_open_calls[:1]} "
            f"status={_open_status} none_status={_none_status}",
        )

        # 场景30f：所有页签按“文件夹内文件顺序”重新排序
        _clear_all_views()
        app.mode = "pdf"
        app.notebook.select(0)
        app._on_mode_changed()
        app._add_files_common([
            r"D:\排序测试\B文件夹\b.pdf",
            r"D:\排序测试\A文件夹\z.pdf",
            r"D:\排序测试\A文件夹\a.pdf",
        ], "pdf")
        # 再往 Excel 页签放两条乱序，验证按钮会把“所有页签”都重排
        app._add_files_common([
            r"D:\排序测试\D文件夹\d.xlsx",
            r"D:\排序测试\C文件夹\c.xlsx",
        ], "excel", sort_by_folder=False)
        app._resort_all_views_by_folder()
        _folder_sorted = [
            os.path.basename(it["path"]) for it in app._views["pdf"]["items"]
        ]
        # 模拟“拖入的文件夹全部重复、没有新增文件”的情况：
        # 旧版只有新增时才排序，导致要手动点一次排序；这里验证默认也会重排。
        app._views["pdf"]["items"].reverse()
        app._add_files_common([r"D:\排序测试\A文件夹\a.pdf"], "pdf")
        _folder_sorted_dup = [
            os.path.basename(it["path"]) for it in app._views["pdf"]["items"]
        ]
        _excel_sorted = [
            os.path.basename(it["path"]) for it in app._views["excel"]["items"]
        ]
        _menu_labels2 = []
        for _mi in range(_menu.index("end") + 1):
            try:
                if _menu.type(_mi) != "separator":
                    _menu_labels2.append(str(_menu.entrycget(_mi, "label")))
            except Exception:
                pass
        _tab_btn_texts = [
            str(b.cget("text"))
            for b in app._views["pdf"].get("buttons", [])
        ]
        check(
            "按文件夹顺序排序场景",
            _folder_sorted == ["a.pdf", "z.pdf", "b.pdf"]
            and _folder_sorted_dup == ["a.pdf", "z.pdf", "b.pdf"]
            and _excel_sorted == ["c.xlsx", "d.xlsx"]
            and "按文件夹排序" in _tab_btn_texts
            and any("按文件夹顺序重新排序" in x for x in _menu_labels2),
            f"pdf={_folder_sorted} pdf_dup={_folder_sorted_dup} "
            f"excel={_excel_sorted} "
            f"tab_buttons={_tab_btn_texts} menu={_menu_labels2}",
        )

        # 场景30f：压缩包导入（ZIP 只解一层、名称排序、过滤不支持/嵌套/越界路径）
        _arc_root = tempfile.mkdtemp(prefix="pdfselftest_arc_")
        _arc_calls = []
        _orig_warn_arc = mod.messagebox.showwarning
        _orig_info_arc = mod.messagebox.showinfo
        _orig_err_arc = mod.messagebox.showerror
        try:
            _zip_path = os.path.join(_arc_root, "图纸包.zip")
            with zipfile.ZipFile(_zip_path, "w") as _zf:
                _zf.writestr("b_工位图.pdf", b"%PDF-1.4\n")
                _zf.writestr("a_表格.xlsx", b"x")
                _zf.writestr("子目录/图片.png", b"png")
                _zf.writestr("说明.txt", "unsupported")
                _zf.writestr("内层包.zip", b"PK")
                _zf.writestr("../越界.pdf", b"%PDF")
            _arc = mod._extract_archive_files(_zip_path)
            _arc_names = []
            for _p in _arc["files"]:
                _arc_names.append(
                    os.path.relpath(_p, _arc["temp_dir"]).replace("\\", "/")
                )
            check(
                "压缩包解压排序与过滤场景",
                _arc_names == ["a_表格.xlsx", "b_工位图.pdf", "子目录/图片.png"]
                and _arc["unsupported"] == 1
                and any("内层包.zip" in x for x in _arc["nested"])
                and any("越界" in x for x in _arc["errors"]),
                f"names={_arc_names} unsupported={_arc['unsupported']} "
                f"nested={_arc['nested']} errors={_arc['errors'][:2]}",
            )

            _clear_all_views()
            app.mode = "pdf"
            app.notebook.select(0)
            app._on_mode_changed()
            _arc_keys = [
                os.path.normcase(os.path.abspath(_zip_path))
                + "|" + os.path.relpath(_p, _arc["temp_dir"])
                for _p in _arc["files"]
            ]
            _arc_payload = {
                "files": list(_arc["files"]),
                "keys": _arc_keys,
                "unsupported": _arc["unsupported"],
                "nested": list(_arc["nested"]),
                "errors": list(_arc["errors"]),
                "failures": [],
                "temp_dirs": [_arc["temp_dir"]],
                "archives": [_zip_path],
            }
            mod.messagebox.showwarning = (
                lambda *a, **k: _arc_calls.append(("warn", a[0] if a else ""))
            )
            mod.messagebox.showinfo = (
                lambda *a, **k: _arc_calls.append(("info", a[0] if a else ""))
            )
            mod.messagebox.showerror = (
                lambda *a, **k: _arc_calls.append(("err", a[0] if a else ""))
            )
            app._handle_message(("archive_done", _arc_payload))
            _all_items = app._views["all"]["items"]
            check(
                "压缩包导入到所有格式混合场景",
                len(_all_items) == 3
                and app.mode == "all"
                and any("压缩包内还有压缩包" in str(x) for x in _arc_calls),
                f"all={len(_all_items)} mode={app.mode} "
                f"calls={[c[0] for c in _arc_calls]}",
            )
            # 同一压缩包再粘贴一次：按“压缩包+内部路径”去重
            app._handle_message(("archive_done", _arc_payload))
            check(
                "压缩包重复粘贴去重场景",
                len(app._views["all"]["items"]) == 3
                and "重复跳过 3" in app.status_label.cget("text"),
                f"all={len(app._views['all']['items'])} "
                f"status={app.status_label.cget('text')}",
            )
            app._cleanup_archive_temp_dirs()
        finally:
            mod.messagebox.showwarning = _orig_warn_arc
            mod.messagebox.showinfo = _orig_info_arc
            mod.messagebox.showerror = _orig_err_arc
            shutil.rmtree(_arc_root, ignore_errors=True)
            app._archive_temp_dirs = []

        check(
            "7-Zip 检测场景",
            isinstance(mod._find_7zip(), str),
            repr(mod._find_7zip()),
        )

        # 场景30g：装有 7-Zip 时，7z 压缩包也能解压导入
        _seven = mod._find_7zip()
        if _seven:
            _7z_root = tempfile.mkdtemp(prefix="pdfselftest_7z_")
            _7z_ok, _7z_info = False, ""
            try:
                _7z_src = os.path.join(_7z_root, "七z测试.pdf")
                open(_7z_src, "wb").write(b"%PDF-1.4\n")
                _7z_path = os.path.join(_7z_root, "测试包.7z")
                _proc = subprocess.run(
                    [_seven, "a", "-bd", _7z_path, _7z_src],
                    capture_output=True, text=True, timeout=120,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                _7z_result = mod._extract_archive_files(_7z_path)
                _7z_names = [os.path.basename(p) for p in _7z_result["files"]]
                _7z_ok = (
                    _proc.returncode == 0
                    and _7z_names == ["七z测试.pdf"]
                    and not _7z_result["error"]
                )
                _7z_info = (
                    f"rc={_proc.returncode} names={_7z_names} "
                    f"error={_7z_result['error'][:80]}"
                )
                for _d in [_7z_result.get("temp_dir") or ""]:
                    if _d:
                        shutil.rmtree(_d, ignore_errors=True)
            except Exception as exc:
                _7z_info = f"{type(exc).__name__}: {exc}"
            finally:
                shutil.rmtree(_7z_root, ignore_errors=True)
            check("7z 压缩包解压场景", _7z_ok, _7z_info)
        else:
            check("7z 压缩包解压场景（未安装 7-Zip 跳过）", True, "7-Zip 未安装")

        # 场景30h：打开临时目录 / 清理临时文件按钮
        _orig_arc_root = mod.ARCHIVE_TEMP_ROOT
        _orig_startfile = mod.os.startfile
        _orig_askyesno = mod.messagebox.askyesno
        _tmp_arc_root = tempfile.mkdtemp(prefix="pdfselftest_arcroot_")
        _temp_open_calls = []
        try:
            mod.ARCHIVE_TEMP_ROOT = os.path.join(
                _tmp_arc_root, "PDFBatchPrinter_Archives"
            )
            _temp_sub = os.path.join(mod.ARCHIVE_TEMP_ROOT, "zip_1")
            os.makedirs(_temp_sub, exist_ok=True)
            _temp_file = os.path.join(_temp_sub, "temp.pdf")
            with open(_temp_file, "wb") as _f:
                _f.write(b"%PDF-1.4\n")
            mod.os.startfile = lambda p: _temp_open_calls.append(p)
            _temp_open_ok = app._open_archive_temp_dir()
            _clear_all_views()
            app.mode = "all"
            app.notebook.select(5)
            app._on_mode_changed()
            app._add_files_common(
                [_temp_file], "all", archive_keys=["zip_1|temp.pdf"]
            )
            app._refresh_list()
            mod.messagebox.askyesno = lambda *a, **k: True
            _temp_clean_ok = app._clean_archive_temp_files_ui()
            _temp_clean_status = app.status_label.cget("text")
            check(
                "临时目录打开与清理场景",
                _temp_open_ok is True
                and any(
                    os.path.normcase(p) == os.path.normcase(mod.ARCHIVE_TEMP_ROOT)
                    for p in _temp_open_calls
                )
                and _temp_clean_ok is True
                and len(app._views["all"]["items"]) == 0
                and not os.path.isdir(mod.ARCHIVE_TEMP_ROOT)
                and "已清理临时文件" in _temp_clean_status,
                f"open={_temp_open_ok} calls={_temp_open_calls} "
                f"clean={_temp_clean_ok} "
                f"items={len(app._views['all']['items'])} "
                f"exists={os.path.isdir(mod.ARCHIVE_TEMP_ROOT)} "
                f"status={_temp_clean_status}",
            )
        finally:
            mod.ARCHIVE_TEMP_ROOT = _orig_arc_root
            mod.os.startfile = _orig_startfile
            mod.messagebox.askyesno = _orig_askyesno
            shutil.rmtree(_tmp_arc_root, ignore_errors=True)
            app._archive_temp_dirs = []

        # 场景31：所有格式混合页签 + 蓝牙状态 / 开关 / 自动入库 / 格式报警
        _clear_all_views()
        _tab_titles = [
            app.notebook.tab(i, "text")
            for i in range(len(app.notebook.tabs()))
        ]
        check(
            "所有格式混合页签位置场景",
            "all" in app.MODES
            and app.MODES.index("all") == len(app.MODES) - 1
            and len(_tab_titles) >= 2
            and _tab_titles[-2].startswith("所有格式混合")
            and _tab_titles[-1] == "传输记录",
            f"modes={app.MODES} tabs={_tab_titles}",
        )

        # 31b：在“所有格式混合”页签粘贴多种格式，全部留在本页签
        _clear_all_views()
        app.mode = "all"
        app.notebook.select(5)
        app._on_mode_changed()
        _added, _per, _skip, _dup = app._import_paths_smart(
            [_fx_pdf, _fx_png, _fx_xlsx], jump=True, source="粘贴"
        )
        check(
            "所有格式混合导入场景",
            _added == 3
            and len(app._views["all"]["items"]) == 3
            and app.mode == "all",
            f"added={_added} per={_per} items={len(app._views['all']['items'])} "
            f"mode={app.mode}",
        )

        # 31c：蓝牙收到的文件统一进“所有格式混合”页签
        _clear_all_views()
        app.mode = "pdf"
        app.notebook.select(0)
        app._on_mode_changed()
        app._handle_bluetooth_received([_fx_png, _fx_xlsx])
        check(
            "蓝牙接收自动入库场景",
            len(app._views["all"]["items"]) == 2 and app.mode == "all",
            f"all={len(app._views['all']['items'])} mode={app.mode}",
        )

        # 31d：蓝牙状态标签刷新
        app._handle_message(("bt_state", "蓝牙：已开启（测试蓝牙）", True))
        check(
            "蓝牙状态标签场景",
            "已开启" in app.bt_status_label.cget("text"),
            app.bt_status_label.cget("text"),
        )

        # 31d2：已连接蓝牙设备名称 + 设备类型显示 / CoD 类型识别
        app._handle_message((
            "bt_state", "蓝牙：已开启", True,
            "已连接蓝牙：测试手机（手机）",
        ))
        check(
            "蓝牙已连接设备显示场景",
            "测试手机" in app.bt_device_label.cget("text")
            and "（手机）" in app.bt_device_label.cget("text"),
            app.bt_device_label.cget("text"),
        )
        check(
            "蓝牙设备类型识别场景",
            mod._bluetooth_device_type_label(0x240404) == "耳机"
            and mod._bluetooth_device_type_label(0x5A020C) == "手机"
            and mod._bluetooth_device_type_label(0x0005C0) == "键盘鼠标",
            f"{mod._bluetooth_device_type_label(0x240404)}/"
            f"{mod._bluetooth_device_type_label(0x5A020C)}/"
            f"{mod._bluetooth_device_type_label(0x0005C0)}",
        )
        check(
            "蓝牙已连接设备枚举场景",
            isinstance(mod._bluetooth_connected_devices(), list),
            repr(mod._bluetooth_connected_devices()),
        )

        # 31e：蓝牙收到不支持的格式 -> 弹窗说明原因
        _warn_box = {}
        _orig_warn = mod.messagebox.showwarning

        def _fake_warn(title, msg, **kwargs):
            _warn_box["title"] = title
            _warn_box["msg"] = msg

        mod.messagebox.showwarning = _fake_warn
        try:
            app._handle_bt_unsupported([("D:/selftest/x.zip", "不支持的格式：.zip")])
        finally:
            mod.messagebox.showwarning = _orig_warn
        check(
            "蓝牙格式不支持报警场景",
            ".zip" in _warn_box.get("msg", "")
            and "不支持的格式" in _warn_box.get("msg", ""),
            str(_warn_box)[:200],
        )

        # 31f：蓝牙接收开关：开启启动监视，关闭停止
        _bt_started, _bt_stopped, _bt_calls = False, False, []
        try:
            _orig_state = mod._bluetooth_state_text
            _orig_bt_watch = app._start_bluetooth_watch
            _orig_popen_bt = mod.subprocess.Popen
            _orig_fsq = app._fsquirt_path

            class _BTFakePopen:
                def __init__(self, *args, **kwargs):
                    self.pid = 0
                    _bt_calls.append(list(args[0]) if args else [])

                def poll(self):
                    return None

                def terminate(self):
                    pass

            mod._bluetooth_state_text = lambda: ("蓝牙：已开启（测试蓝牙）", True)
            app._start_bluetooth_watch = lambda folders: _bt_calls.append(["watch"])
            mod.subprocess.Popen = _BTFakePopen
            app._fsquirt_path = lambda: sys.executable
            app._bt_receive_on = False
            app.bt_receive_var.set(True)
            app._on_bt_receive_toggle()
            _bt_started = app._bt_receive_on and any(
                "watch" in str(c) for c in _bt_calls
            )
            app._bt_receiver_proc = None
            app.bt_receive_var.set(False)
            app._on_bt_receive_toggle()
            _bt_stopped = not app._bt_receive_on
        except Exception as exc:
            _bt_calls.append(f"error: {exc}")
        finally:
            try:
                mod._bluetooth_state_text = _orig_state
                app._start_bluetooth_watch = _orig_bt_watch
                mod.subprocess.Popen = _orig_popen_bt
                app._fsquirt_path = _orig_fsq
                app._bt_receiver_proc = None
                app._bt_receive_on = False
                app.bt_receive_var.set(False)
            except Exception:
                pass
        check(
            "蓝牙接收开关场景",
            _bt_started and _bt_stopped,
            f"started={_bt_started} stopped={_bt_stopped} calls={_bt_calls[:3]}",
        )

        # 31g：同一个按钮切换打开/关闭——关闭状态下点击 -> 打开
        _bt_toggle_calls = []
        _orig_bstate = mod._bluetooth_state_text
        _orig_set_state = mod._set_bluetooth_radio_state
        _orig_put = app._msg_q.put
        try:
            mod._bluetooth_state_text = lambda: ("蓝牙：已关闭", False)
            mod._set_bluetooth_radio_state = (
                lambda turn_on: _bt_toggle_calls.append(bool(turn_on)) or True
            )
            app._msg_q.put = lambda m: None  # 吞掉后台线程回执，手动喂结果
            app._bt_open_busy = False
            app._on_open_bluetooth()
            _busy_text = app.btn_bt_on.cget("text")
            time.sleep(0.3)   # 等后台线程调用完打桩的切换函数
            mod._bluetooth_state_text = lambda: ("蓝牙：已开启", True)
            app._handle_message(("bt_toggle_result", True, True))
        finally:
            mod._bluetooth_state_text = _orig_bstate
            mod._set_bluetooth_radio_state = _orig_set_state
            app._msg_q.put = _orig_put
            app._bt_open_busy = False
        check(
            "打开/关闭蓝牙切换场景",
            _bt_toggle_calls == [True]
            and "正在打开" in _busy_text
            and app.btn_bt_on.cget("text") == "关闭蓝牙"
            and "蓝牙已打开" in app.status_label.cget("text"),
            f"calls={_bt_toggle_calls} busy_text={_busy_text} "
            f"btn={app.btn_bt_on.cget('text')} status={app.status_label.cget('text')}",
        )

        # 31h：开启状态下点击 -> 关闭；回执后按钮变回“打开蓝牙”
        _orig_bstate = mod._bluetooth_state_text
        try:
            mod._bluetooth_state_text = lambda: ("蓝牙：已关闭", False)
            app._handle_message(("bt_toggle_result", False, True))
        finally:
            mod._bluetooth_state_text = _orig_bstate
        check(
            "关闭蓝牙回执场景",
            app.btn_bt_on.cget("text") == "打开蓝牙"
            and str(app.btn_bt_on.cget("state")) == "normal"
            and not app._bt_open_busy
            and "蓝牙已关闭" in app.status_label.cget("text"),
            f"text={app.btn_bt_on.cget('text')} state={app.btn_bt_on.cget('state')} "
            f"busy={app._bt_open_busy} status={app.status_label.cget('text')}",
        )

        # 场景32：Excel/Word 打印分派（COM 成功 / COM 失败转关联兜底）
        _clear_all_views()
        _orig_iso = app._print_office_com_isolated
        _orig_assoc = app._print_office_associated
        try:
            app._print_office_com_isolated = (
                lambda kind, path, copies, printer=None, progress_callback=None:
                (True, "已通过 Excel 打印（COM）")
            )
            _e_ok, _e_msg = app._print_one_excel(_fx_xlsx, 2, 1, 1, "MOCK")
            app._print_office_com_isolated = lambda *a, **k: (False, "COM 不可用")
            app._print_office_associated = (
                lambda path, copies, printer=None: (True, "已通过关联程序提交")
            )
            _w_ok, _w_msg = app._print_one_word(_fx_docx, 1, 1, 1, "MOCK")
        finally:
            app._print_office_com_isolated = _orig_iso
            app._print_office_associated = _orig_assoc
        check(
            "Excel/Word 打印分派场景",
            _e_ok and "Excel" in _e_msg and _w_ok and "关联" in _w_msg,
            f"excel=({_e_ok},{_e_msg}) word=({_w_ok},{_w_msg})",
        )

        # 场景33：图片解码直打位图 + 无效打印机提示
        _img_ok, _img_err = False, ""
        try:
            _wpx, _hpx, _data, _bmi, _iw, _ih = mod._image_to_dib(_fx_png, 1000, 800)
            _img_ok = (
                _wpx <= 1000 and _hpx <= 800
                and len(_data) == _wpx * _hpx * 4
                and _bmi.bmiHeader.biWidth == _wpx
                and _bmi.bmiHeader.biBitCount == 32
            )
            _img_err = f"{_wpx}x{_hpx} bytes={len(_data)}"
        except Exception as exc:
            _img_err = f"{type(exc).__name__}: {exc}"
        check("图片解码直打位图场景", _img_ok, _img_err)
        _img_fb_ok, _img_fb_msg = app._print_one_image(
            _fx_png, 1, False, 1, 1, "不存在的测试打印机"
        )
        check(
            "图片无效打印机提示场景",
            (not _img_fb_ok) and "无法连接打印机" in _img_fb_msg,
            f"res=({_img_fb_ok},{_img_fb_msg})",
        )
    finally:
        import shutil as _fx_shutil
        _fx_shutil.rmtree(_fx_dir, ignore_errors=True)

    failed = [r for r in results if not r[1]]
    report = "\n".join(
        ["=" * 44]
        + [
            ("PASS  " if ok else "FAIL  ") + name + (("  |  " + detail) if detail else "")
            for name, ok, detail in results
        ]
        + ["=" * 44, "SELFTEST " + ("OK" if not failed else "FAILED")]
    )
    try:
        sys.stdout.write(report + "\n")
    except Exception:
        pass
    try:
        import tempfile
        report_path = os.path.join(
            tempfile.gettempdir(), "PDFBatchPrinter_PPTQueueDiagnostics_selftest.log"
        )
        with open(report_path, "w", encoding="utf-8") as f:
            f.write(report + "\n")
    except Exception:
        pass
    root.destroy()


def _install_global_excepthooks():
    """安装全局异常钩子：未捕获异常写入同目录日志并弹窗提示。

    PyInstaller windowed 模式（无控制台）下未捕获异常会静默退出，看起来
    就像"闪退"，无法定位原因。这里把主线程 / Tk 回调 / 工作线程的异常
    全部落盘并弹窗，保证任何 Python 层问题都可追溯。
    """
    try:
        log_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
        log_path = os.path.join(log_dir, "pdf_batch_printer_error.log")
    except Exception:
        log_path = "pdf_batch_printer_error.log"

    def _log_exc(etype, value, tb):
        msg = "".join(traceback.format_exception(etype, value, tb))
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(time.strftime("[%Y-%m-%d %H:%M:%S] ") + msg + "\n")
        except Exception:
            pass
        try:
            root = tk._default_root
            if root is not None:
                root.after(
                    0,
                    lambda: messagebox.showerror(
                        "程序异常",
                        "发生未捕获异常，详情已写入日志：\n"
                        + log_path
                        + "\n\n"
                        + msg[-1200:],
                    ),
                )
        except Exception:
            pass

    sys.excepthook = _log_exc

    def _thread_hook(args):
        _log_exc(args.exc_type, args.exc_value, args.exc_traceback)

    try:
        threading.excepthook = _thread_hook
    except Exception:
        pass

    try:
        _orig_report = tk.Tk.report_callback_exception

        def _report(self, exc, val, tb):
            _log_exc(exc, val, tb)
            try:
                _orig_report(self, exc, val, tb)
            except Exception:
                pass

        tk.Tk.report_callback_exception = _report
    except Exception:
        pass


def main():
    # PyInstaller 打包后 multiprocessing 子进程必须走 freeze_support 引导，
    # 否则 spawn 出的 PDF 渲染子进程会重复启动 GUI 主程序。
    try:
        import multiprocessing as _mp
        _mp.freeze_support()
    except Exception:
        pass
    _install_global_excepthooks()
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
        messagebox.showwarning(
            "拖拽不可用",
            "未安装 tkinterdnd2，拖拽功能不可用；仍可通过“添加文件”按钮选择 PDF。"
            "安装命令：pip install tkinterdnd2",
        )
    app = PDFBatchPrinterApp(root)

    # 自检模式：仅验证窗口可正常构建后立即退出（用于打包前冒烟测试）
    if "--selftest" in sys.argv:
        root.after(600, _run_selftest, app, root)
    root.mainloop()


if __name__ == "__main__":
    main()
