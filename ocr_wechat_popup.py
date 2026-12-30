# -*- coding: utf-8 -*-
"""
PC微信【服务通知独立小窗口】OCR识别推送服务

特点：
- 直接定位标题为“服务通知”的独立窗口；
- 截图后 OCR，不依赖微信内部控件；
- 交易单号只保存在内存中，不写入任何文件；
- 已处理交易单号上限 5000 条；
- 不保存消息日志、调试日志、截图或去重文件。

运行：
    py -u ocr_wechat_popup.py

诊断：
    py -u ocr_wechat_popup.py --dump
    py -u ocr_wechat_popup.py --shot
    py -u ocr_wechat_popup.py --ocr-once

可选参数：
    --title 服务通知
    --poll 2.0
    --scale 2.0
    --crop-left 0
    --crop-top 0
    --crop-right 0
    --crop-bottom 0
"""
import sys
import time
import json
import re
import hashlib
import threading
import argparse
import ctypes
import ctypes.wintypes
import urllib.request
from collections import deque
from pathlib import Path

import uiautomation as auto
import mss
from PIL import Image
from rapidocr_onnxruntime import RapidOCR

try:
    import win32gui
    import win32ui
    import win32con
except ImportError:
    win32gui = None
    win32ui = None
    win32con = None

from config import FEE_APP_URL, FEE_APP_TOKEN

# 内存去重集合上限。
# 超过后按插入顺序淘汰最早的单号，避免长期运行占用过多内存。
MAX_SEEN_TRADE_NO = 5000

# 通知标题和商户标题均可在 notify_config.json 中追加。
DEFAULT_NOTICE_TITLES = [
    "收款到账通知",
    "收款成功通知",
    "到账通知",
    "交易提醒",
]

DEFAULT_MERCHANT_TITLES = [
    "浩普商服通",
    "通联好老板",
]

CONFIG_PATH = Path(__file__).resolve().parent / "notify_config.json"


def load_notify_config():
    """
    读取通知类型配置。

    配置文件示例：
    {
      "notice_titles": ["收款到账通知", "收款成功通知"],
      "merchant_titles": ["浩普商服通", "通联好老板"]
    }

    文件不存在、字段缺失或格式错误时，使用内置默认值。
    """
    notice_titles = list(DEFAULT_NOTICE_TITLES)
    merchant_titles = list(DEFAULT_MERCHANT_TITLES)

    try:
        if CONFIG_PATH.exists():
            raw = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))

            custom_notices = raw.get("notice_titles")
            if isinstance(custom_notices, list):
                notice_titles = [
                    str(item).strip()
                    for item in custom_notices
                    if str(item).strip()
                ]

            custom_merchants = raw.get("merchant_titles")
            if isinstance(custom_merchants, list):
                merchant_titles = [
                    str(item).strip()
                    for item in custom_merchants
                    if str(item).strip()
                ]
    except Exception as e:
        print(f"读取 notify_config.json 失败，使用默认配置：{e}")

    # 去重并保持顺序。
    notice_titles = list(dict.fromkeys(notice_titles))
    merchant_titles = list(dict.fromkeys(merchant_titles))

    return notice_titles, merchant_titles


NOTICE_TITLES, MERCHANT_TITLES = load_notify_config()

_lock = threading.Lock()
_seen_trade_no = set()
_seen_order = deque()

_ocr_engine = None


def log(msg):
    """只输出到控制台，不写文件。"""
    print(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | {msg}", flush=True)


def get_ocr():
    global _ocr_engine
    if _ocr_engine is None:
        _ocr_engine = RapidOCR()
    return _ocr_engine


def is_wechat_notification_window(name, cls):
    """排除 CMD、PowerShell 等终端窗口，只接受微信独立聊天/通知窗口。"""
    text = f"{name} {cls}".lower()
    invalid_classes = (
        "consolewindowclass",
        "terminalwindow",
        "casia",
        "cmd.exe",
        "powershell",
    )
    if any(item in text for item in invalid_classes):
        return False

    # 微信独立聊天窗口的常见类名；其他微信窗口也允许通过标题命中。
    return "mmui::" in cls.lower() or "wechat" in text or "微信" in name


def find_popup_window(title_keyword="服务通知"):
    """查找标题包含指定关键词的顶层窗口，优先精确匹配微信窗口。"""
    try:
        root = auto.GetRootControl()
        windows = root.GetChildren() or []

        exact_wechat = None
        exact_other = None
        partial_wechat = None
        partial_other = None

        for win in windows:
            try:
                name = win.Name or ""
                cls = win.ClassName or ""
                rect = win.BoundingRectangle

                if rect.width() <= 0 or rect.height() <= 0:
                    continue

                wechat_window = is_wechat_notification_window(name, cls)

                if name == title_keyword:
                    if wechat_window and exact_wechat is None:
                        exact_wechat = win
                    elif exact_other is None:
                        exact_other = win
                    continue

                if title_keyword in name:
                    if wechat_window and partial_wechat is None:
                        partial_wechat = win
                    elif partial_other is None:
                        partial_other = win
            except Exception:
                continue

        selected = exact_wechat or exact_other or partial_wechat or partial_other
        if selected is not None:
            try:
                rect = selected.BoundingRectangle
                # log(
                #     f"命中窗口：title={selected.Name!r}, "
                #     f"class={selected.ClassName!r}, "
                #     f"rect=({rect.left},{rect.top},{rect.width()},{rect.height()})"
                # )
            except Exception:
                log("命中窗口")
        return selected
    except Exception as e:
        log(f"查找服务通知窗口异常：{e}")
        return None


def bring_window_to_front(win):
    """尝试把服务通知窗口提到前台，减少遮挡。"""
    try:
        win.SetTopmost(True)
        time.sleep(0.15)
        win.SetTopmost(False)
        time.sleep(0.15)
        return True
    except Exception as e:
        log(f"窗口置顶失败：{e}")
        return False


def get_window_handle(win):
    """尽量从 UIA 控件取得 Win32 窗口句柄。"""
    try:
        handle = getattr(win, "NativeWindowHandle", None)
        if handle:
            return int(handle)
    except Exception:
        pass

    try:
        return int(win.NativeWindowHandle)
    except Exception:
        return None


def capture_window_win32(win, crop=(0, 0, 0, 0), scale=1.0):
    """
    使用 PrintWindow 截取窗口客户区。

    相比屏幕坐标截图，窗口被遮挡或最小化时仍有机会取得画面；
    但部分使用硬件加速的窗口可能得到黑屏，此时会回退到 mss。
    """
    if win32gui is None or win32ui is None or win32con is None:
        return None

    hwnd = get_window_handle(win)
    if not hwnd or not win32gui.IsWindow(hwnd):
        return None

    try:
        # 最小化窗口先恢复到非最小化状态，但不抢焦点、不置顶。
        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE)

        left, top, right, bottom = win32gui.GetClientRect(hwnd)
        width = right - left
        height = bottom - top
        if width <= 10 or height <= 10:
            return None

        hwnd_dc = win32gui.GetWindowDC(hwnd)
        mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
        save_dc = mfc_dc.CreateCompatibleDC()
        bitmap = win32ui.CreateBitmap()
        bitmap.CreateCompatibleBitmap(mfc_dc, width, height)
        save_dc.SelectObject(bitmap)

        # 部分 pywin32 版本没有 win32gui.PrintWindow，直接调用 user32.dll。
        # PW_RENDERFULLCONTENT 对 Chromium/微信等现代窗口兼容性更好。
        user32 = ctypes.windll.user32
        user32.PrintWindow.argtypes = [
            ctypes.wintypes.HWND,
            ctypes.wintypes.HDC,
            ctypes.c_uint
        ]
        user32.PrintWindow.restype = ctypes.c_bool
        result = user32.PrintWindow(
            hwnd,
            save_dc.GetSafeHdc(),
            0x00000002
        )
        if not result:
            result = user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 0)

        bmp_info = bitmap.GetInfo()
        bmp_bits = bitmap.GetBitmapBits(True)
        img = Image.frombuffer(
            "RGB",
            (bmp_info["bmWidth"], bmp_info["bmHeight"]),
            bmp_bits,
            "raw",
            "BGRX",
            0,
            1
        )

        win32gui.DeleteObject(bitmap.GetHandle())
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)

        crop_left, crop_top, crop_right, crop_bottom = crop
        if crop_left or crop_top or crop_right or crop_bottom:
            img = img.crop((
                crop_left,
                crop_top,
                max(crop_left + 1, img.width - crop_right),
                max(crop_top + 1, img.height - crop_bottom)
            ))

        if img.width <= 10 or img.height <= 10:
            return None

        if scale and abs(scale - 1.0) > 0.01:
            img = img.resize(
                (int(img.width * scale), int(img.height * scale)),
                Image.Resampling.LANCZOS
            )

        # log(
        #     f"Win32后台截图：hwnd={hwnd}, "
        #     f"原始={width}x{height}, OCR图={img.width}x{img.height}"
        # )
        return img
    except Exception as e:
        log(f"Win32后台截图失败，回退屏幕截图：{e}")
        return None


def capture_window(win, crop=(0, 0, 0, 0), scale=1.0):
    """优先 Win32 后台截图，失败后回退 mss 屏幕截图。"""
    img = capture_window_win32(win, crop=crop, scale=scale)
    if img is not None:
        return img

    rect = win.BoundingRectangle
    left, top = rect.left, rect.top
    width, height = rect.width(), rect.height()

    crop_left, crop_top, crop_right, crop_bottom = crop

    left += crop_left
    top += crop_top
    width -= crop_left + crop_right
    height -= crop_top + crop_bottom

    if width <= 10 or height <= 10:
        log(f"裁剪后截图区域过小：w={width}, h={height}")
        return None

    with mss.MSS() as sct:
        area = {
            "top": top,
            "left": left,
            "width": width,
            "height": height
        }
        grab = sct.grab(area)
        img = Image.frombytes(
            "RGB",
            grab.size,
            grab.bgra,
            "raw",
            "BGRX"
        )

    if scale and abs(scale - 1.0) > 0.01:
        new_size = (
            max(1, int(img.width * scale)),
            max(1, int(img.height * scale))
        )
        img = img.resize(new_size, Image.Resampling.LANCZOS)

    # log(
    #     f"屏幕截图区域：left={left}, top={top}, "
    #     f"原始={width}x{height}, OCR图={img.width}x{img.height}"
    # )
    return img


def extract_lines(ocr_result):
    """把 OCR 结果整理成按 y、x 坐标排序的文本行，并保留坐标。"""
    text_list = []

    for box, txt, score in ocr_result:
        try:
            xs = [float(point[0]) for point in box]
            ys = [float(point[1]) for point in box]
            x = min(xs)
            y = min(ys)
            x2 = max(xs)
            y2 = max(ys)
            cx = (x + x2) / 2.0
            cy = (y + y2) / 2.0
            height = max(1.0, y2 - y)
        except Exception:
            x = y = x2 = y2 = cx = cy = 0.0
            height = 1.0
        text_list.append({
            "y": y,
            "x": x,
            "x2": x2,
            "y2": y2,
            "cx": cx,
            "cy": cy,
            "height": height,
            "text": (txt or "").strip(),
            "score": score,
        })

    text_list.sort(key=lambda item: (item["y"], item["x"]))
    return text_list


def find_value_by_position(items, label_item, label=""):
    """
    按 OCR 坐标找字段值。

    通联卡片有时把“人民币”识别在“交易币种:”上一行，而不是同一行或下一行。
    这里优先选择标签右侧、同一行的文本；其次选择标签附近的上/下一行。
    """
    if not label_item:
        return ""

    label_y = label_item["cy"]
    label_x2 = label_item["x2"]
    label_h = label_item["height"]
    # 标签本身的 OCR 框可能被识别得很宽，甚至覆盖到值的位置。
    # 以标签左边界作为横向参考，避免“人民币”因 x 坐标落在标签框内被排除。
    label_x = label_item["x"]
    candidates = []

    for item in items:
        text = item.get("text", "")
        if not text or item is label_item:
            continue
        if clean_text(text) in {
            "交易币种", "交易时间", "交易类型", "交易金额", "付款金额",
            "商户名称", "支付方式", "交易单号", "交易备注", "摘要", "备注"
        }:
            continue

        dy = item["cy"] - label_y
        # 同一行右侧：允许 OCR 框有少量垂直偏差。
        if abs(dy) <= max(10.0, label_h * 0.55) and item["x"] >= label_x2 - 20:
            distance = abs(item["x"] - label_x2) + abs(dy) * 0.2
            candidates.append((0, distance, text))
        # 标签上一行或下一行：允许值在标签上方，如“人民币 / 交易币种:”。
        # 这里按值的左边界判断，避免标签 OCR 框过宽时把右侧值排除。
        elif abs(dy) <= max(120.0, label_h * 5.0) and item["x"] >= label_x:
            distance = abs(dy) + abs(item["x"] - label_x) * 0.05
            candidates.append((1, distance, text))

    if not candidates:
        return ""

    # 币种值可能位于标签上方较远的位置；优先在“上一行”范围内寻找有效币种，
    # 避免把下一行的“交易时间”等字段标签误当成币种。
    above_currency = []
    for item in items:
        text = item.get("text", "")
        if text not in {
            "人民币", "CNY", "RMB", "美元", "USD", "港币", "HKD",
            "欧元", "EUR", "日元", "JPY"
        }:
            continue
        dy = item["cy"] - label_y
        if (
            item is not label_item
            and item["x"] >= label_x
            and dy < 0
            and abs(dy) <= max(320.0, label_h * 14.0)
        ):
            distance = abs(dy) + abs(item["x"] - label_x) * 0.05
            above_currency.append((distance, text))
    if above_currency:
        above_currency.sort(key=lambda item: item[0])
        return above_currency[0][1]

    candidates.sort(key=lambda item: (item[0], item[1]))
    return candidates[0][2]


def clean_text(text):
    """清理 OCR 文本中的常见空格和冒号。"""
    return re.sub(r"\s+", "", text or "")


def is_amount(text):
    """
    判断是否为金额，例如 ￥80、¥80.00、80.00元。

    金额必须以货币符号、数字或“元”为主体，不能只因为商户名称里
    含有数字就判定为金额。
    """
    if not text:
        return False

    value = text.strip()
    value = value.replace("，", ",").replace(" ", "")

    # 优先识别完整金额：￥80、¥80.00、80.00元、80.00。
    if re.fullmatch(
        r"[￥¥]\s*\d{1,9}(?:\.\d{1,2})?\s*元?",
        value
    ):
        return True

    if re.fullmatch(
        r"\d{1,9}(?:\.\d{1,2})?\s*元",
        value
    ):
        return True

    # 纯数字金额只接受最多两位小数；商户名称通常不是纯数字。
    if re.fullmatch(r"\d{1,9}(?:\.\d{1,2})?", value):
        return True

    return False


def is_trade_no(text):
    """
    判断是否为交易单号。
    微信交易单号通常是较长的字母数字组合，且不应包含中文。
    """
    if not text:
        return False
    value = text.strip()
    if re.search(r"[一-龥]", value):
        return False
    return bool(re.fullmatch(r"[A-Za-z0-9\-]{12,40}", value))


def is_time(text):
    """判断是否为交易时间。"""
    if not text:
        return False
    return bool(
        re.search(
            r"\d{4}[-/年]\d{1,2}[-/月]\d{1,2}.*?\d{1,2}:\d{2}(?::\d{2})?",
            text
        )
    )


def normalize_amount(text):
    """从 OCR 文本中提取标准金额，例如 ￥80、¥80.00。"""
    match = re.search(
        r"[￥¥]\s*(\d{1,9}(?:\.\d{1,2})?)|"
        r"(\d{1,9}(?:\.\d{1,2})?)\s*元?",
        text or ""
    )
    if not match:
        return text.strip()

    number = match.group(1) or match.group(2)
    return number


def normalize_trade_no(text):
    """去除交易单号中的空格和常见 OCR 分隔符。"""
    return re.sub(r"[\s\-_]", "", text or "").upper()


def normalize_time(text):
    """保留交易时间中的日期时间主体。"""
    match = re.search(
        r"\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?\s*"
        r"\d{1,2}:\d{2}(?::\d{2})?",
        text or ""
    )
    if not match:
        return text.strip()

    value = match.group(0)
    value = value.replace("年", "-").replace("月", "-").replace("日", "")
    value = value.replace("/", "-")
    return re.sub(r"\s+", " ", value).strip()


def is_unread_badge(text):
    """识别微信会话列表中的未读角标，例如“1条新消息”“入 1条新消息”。"""
    if not text:
        return False
    value = clean_text(text)
    return bool(
        re.fullmatch(r"(?:入)?\d+条新消息", value)
        or "条新消息" in value
    )


def is_valid_merchant(text):
    """商户名称不能是金额、单号、时间、字段名、未读角标或按钮文字。"""
    if not text or len(text) < 2:
        return False
    if is_amount(text) or is_trade_no(text) or is_time(text):
        return False
    if is_unread_badge(text):
        return False

    normalized = clean_text(text)
    invalid = {
        "付款金额",
        "商户名称",
        "支付方式",
        "交易单号",
        "交易时间",
        "交易币种",
        "交易类型",
        "交易金额",
        "摘要",
        "进入小程序查看",
        "小程序>",
        "小程序",
        "查看详情",
        "好老板",
        "交易查询",
        "服务",
    }
    invalid.update(NOTICE_TITLES)
    return normalized not in invalid


def is_valid_currency(text):
    """交易币种只接受常见币种，避免把下一个字段标签误识别为币种。"""
    if not text:
        return False
    value = clean_text(text)
    return value in {
        "人民币", "CNY", "RMB", "美元", "USD", "港币", "HKD",
        "欧元", "EUR", "日元", "JPY"
    }


def is_valid_payment_method(text):
    """支付方式只接受常见支付渠道，避免把商户名称写入。"""
    if not text:
        return False
    value = clean_text(text)
    return any(
        keyword in value
        for keyword in ("微信支付", "支付宝", "银行卡", "余额", "云闪付")
    )


def split_label_value(line):
    """
    从同一行中拆分“字段名：字段值”。

    必须按原始文本的字符位置切分，不能先删除所有空格后再切片，
    否则 OCR 把“付款金额 ￥80”识别成“付款金额￥80”时仍可处理，
    但遇到字段名中间被 OCR 插入空格的情况也能保留原值。
    """
    raw = line.strip()

    labels = [
        "付款金额",
        "交易金额",
        "商户名称",
        "支付方式",
        "交易类型",
        "交易单号",
        "交易时间",
        "交易币种",
        "交易备注",
        "备注",
        "摘要",
    ]

    for label in labels:
        # 字段标签后可能只有冒号，值在下一行；此时返回空值，
        # 让后续分行解析逻辑继续处理。
        pattern = re.compile(
            r"^\s*" + re.escape(label) + r"\s*[：:]?\s*(.*)$"
        )
        match = pattern.match(raw)
        if match:
            return label, match.group(1).strip()

    return None, None


def parse_summary(text, data):
    """
    从“交易备注”摘要中补充交易单号、实收金额和商户备注。

    示例：
    交易备注：16座1904，实收金额：￥60.00，交易单号：...
    """
    if not text:
        return

    # 摘要可能被 OCR 拆成多行，调用方传入的是当前行；
    # 这里只处理当前文本中能确认的字段。
    if not data.get("付款金额"):
        amount_match = re.search(
            r"实收金额\s*[:：]?\s*[￥¥]?\s*"
            r"(\d{1,9}(?:\.\d{1,2})?)",
            text
        )
        if amount_match:
            data["付款金额"] = amount_match.group(1)

    if not data.get("交易单号"):
        trade_match = re.search(
            r"交易单号\s*[:：]?\s*([A-Za-z0-9\-]{12,40})",
            text
        )
        if trade_match and is_trade_no(trade_match.group(1)):
            data["交易单号"] = normalize_trade_no(trade_match.group(1))

    remark_match = re.search(
        r"交易备注\s*[:：]?\s*(.+?)(?:[，,]\s*实收金额|$)",
        text
    )
    if not remark_match:
        # OCR 可能只识别出“备注”，或“交易备注”标签被拆分。
        remark_match = re.search(
            r"(?:交易)?备注\s*[:：]?\s*(.+?)(?:[，,]\s*实收金额|$)",
            text
        )
    if remark_match:
        remark = remark_match.group(1).strip()
        if remark:
            # 摘要里的“交易备注”通常是房号/订单说明，
            # 不作为商户名称，也不覆盖已有商户名称。
            data["交易备注"] = remark
    elif not data.get("交易备注"):
        # 当调用方已经去掉“交易备注”标签，只传入备注正文时，
        # 直接保存正文，避免无标签文本无法匹配正则。
        plain = text.strip()
        if (
            plain
            and not plain.startswith(("交易时间", "交易币种", "交易类型"))
            and not is_amount(plain)
            and not is_time(plain)
        ):
            data["交易备注"] = plain


def find_next_value(lines, index):
    """
    从字段标签的下一行寻找字段值。
    跳过字段标签、未读角标、按钮和通知标题。
    """
    invalid_labels = {
        "付款金额",
        "交易金额",
        "商户名称",
        "支付方式",
        "交易类型",
        "交易单号",
        "交易时间",
        "交易币种",
        "摘要",
        "进入小程序查看",
        "小程序>",
        "查看详情",
    }
    invalid_labels.update(NOTICE_TITLES)

    for j in range(index + 1, min(index + 4, len(lines))):
        value = lines[j].strip()
        if not value:
            continue

        normalized = clean_text(value)
        if normalized in invalid_labels or is_unread_badge(value):
            continue

        return value

    return ""


def find_notice_title(line):
    """返回当前 OCR 行命中的通知标题。"""
    for title in NOTICE_TITLES:
        if title and title in line:
            return title
    return ""


def parse_notification_lines(lines, title_keyword="", items=None):
    """
    从 OCR 行中解析最后一条收款通知。

    修复点：
    1. 字段名和值在同一行时直接取同行值；
    2. 字段名和值分行时取下一行；
    3. 金额必须符合金额格式，避免把商户名称误当成金额；
    4. 交易单号必须符合长字母数字格式；
    5. 商户名称优先取“商户名称”标签后的文本；
    6. 通知标题和商户标题支持 notify_config.json 追加；
    7. 传入 OCR 坐标时，可识别值位于标签上一行的布局。
    """
    title_indexes = [
        i for i, line in enumerate(lines)
        if find_notice_title(line)
    ]

    if not title_indexes:
        return None

    start = title_indexes[-1]
    notice_title = find_notice_title(lines[start]) or NOTICE_TITLES[0]
    end = len(lines)

    for idx in title_indexes:
        if idx > start:
            end = idx
            break

    block = lines[start:end]

    # 保留 OCR 坐标，用于处理“值在标签上一行”的特殊布局。
    # 调用方未传入坐标时，仅使用文本行解析。
    coordinate_items = []
    if items:
        block_set = set(block)
        for item in items:
            text = item.get("text", "") if isinstance(item, dict) else str(item)
            if text in block_set:
                coordinate_items.append(item)

    # 通知标题上方的商户名可能位于上一条卡片的末尾，
    # 因此从整段 OCR 文本中向前查找最近一个非字段文本。
    title1 = ""
    for candidate in reversed(lines[:start]):
        candidate = candidate.strip()
        if (
            candidate
            and not is_amount(candidate)
            and not is_trade_no(candidate)
            and not is_time(candidate)
            and not is_unread_badge(candidate)
            and not clean_text(candidate).startswith(
                ("付款金额", "商户名称", "支付方式", "交易单号", "交易时间")
            )
            and not find_notice_title(candidate)
        ):
            title1 = candidate
            break

    data = {
        "title1": "",
        "title2": notice_title,
        "付款金额": "",
        "商户名称": "",
        "支付方式": "",
        "交易单号": "",
        "交易时间": "",
        "交易备注": "",
        "交易币种": ""
    }

    # 先处理同一行的“标签+值”。
    for idx, line in enumerate(block):
        label, value = split_label_value(line)
        if not label or not value:
            continue

        if label in ("付款金额", "交易金额"):
            # 只有金额格式成立才写入，避免商户名称或单号误入。
            if value and is_amount(value):
                data["付款金额"] = normalize_amount(value)
        elif label == "商户名称":
            if value and is_valid_merchant(value):
                data["商户名称"] = value
        elif label in ("支付方式", "交易类型"):
            if value and is_valid_payment_method(value):
                data["支付方式"] = value
        elif label == "交易单号":
            if value and is_trade_no(value):
                data["交易单号"] = normalize_trade_no(value)
        elif label == "交易时间":
            if value and is_time(value):
                data["交易时间"] = normalize_time(value)
        elif label in ("摘要", "交易备注", "备注"):
            if value:
                parse_summary(value, data)
        elif label == "交易币种":
            if value and is_valid_currency(value):
                data["交易币种"] = value

    # 再处理字段名和值分行的情况。
    for idx, line in enumerate(block):
        normalized = clean_text(line)
        # 去掉冒号，避免“交易币种:”无法匹配字段名。
        normalized = normalized.rstrip("：:")
        label, inline_value = split_label_value(line)

        if label in ("付款金额", "交易金额") and not data["付款金额"]:
            value = inline_value or find_next_value(block, idx)
            if is_amount(value):
                data["付款金额"] = normalize_amount(value)

        elif label == "商户名称" and not data["商户名称"]:
            value = inline_value or find_next_value(block, idx)
            if is_valid_merchant(value):
                data["商户名称"] = value

        elif label in ("支付方式", "交易类型") and not data["支付方式"]:
            value = inline_value or find_next_value(block, idx)
            if is_valid_payment_method(value):
                data["支付方式"] = value

        elif label == "交易单号" and not data["交易单号"]:
            value = inline_value or find_next_value(block, idx)
            if is_trade_no(value):
                data["交易单号"] = normalize_trade_no(value)

        elif label == "交易时间" and not data["交易时间"]:
            value = inline_value or find_next_value(block, idx)
            if is_time(value):
                data["交易时间"] = normalize_time(value)

        elif label in ("摘要", "交易备注", "备注"):
            summary_parts = []
            if inline_value:
                summary_parts.append(inline_value)
            for next_idx in range(idx + 1, min(idx + 5, len(block))):
                next_line = block[next_idx].strip()
                if not next_line:
                    continue
                if clean_text(next_line) in {
                    "交易币种",
                    "交易时间",
                    "交易类型",
                    "交易金额",
                    "付款金额",
                    "商户名称",
                    "支付方式",
                    "交易单号",
                    "交易备注",
                    "备注",
                    "摘要",
                    "查看详情",
                } or find_notice_title(next_line):
                    break
                summary_parts.append(next_line)
            parse_summary(" ".join(summary_parts), data)

        elif normalized in ("付款金额", "交易金额") and not data["付款金额"]:
            value = find_next_value(block, idx)
            if is_amount(value):
                data["付款金额"] = normalize_amount(value)

        elif normalized == "商户名称" and not data["商户名称"]:
            value = find_next_value(block, idx)
            if is_valid_merchant(value):
                data["商户名称"] = value

        elif normalized in ("支付方式", "交易类型") and not data["支付方式"]:
            value = find_next_value(block, idx)
            if is_valid_payment_method(value):
                data["支付方式"] = value

        elif normalized == "交易单号" and not data["交易单号"]:
            value = find_next_value(block, idx)
            if is_trade_no(value):
                data["交易单号"] = normalize_trade_no(value)

        elif normalized == "交易时间" and not data["交易时间"]:
            value = find_next_value(block, idx)
            if is_time(value):
                data["交易时间"] = normalize_time(value)

        elif normalized in ("摘要", "交易备注", "备注"):
            # 摘要可能跨多行，合并当前标签后的连续文本，直到下一个字段或按钮。
            summary_parts = []
            for next_idx in range(idx + 1, min(idx + 5, len(block))):
                next_line = block[next_idx].strip()
                if not next_line:
                    continue
                if clean_text(next_line) in {
                    "交易币种",
                    "交易时间",
                    "交易类型",
                    "交易金额",
                    "付款金额",
                    "商户名称",
                    "支付方式",
                    "交易单号",
                    "交易备注",
                    "备注",
                    "摘要",
                    "查看详情",
                } or find_notice_title(next_line):
                    break
                summary_parts.append(next_line)
            parse_summary(" ".join(summary_parts), data)

        elif normalized == "交易币种" and not data["交易币种"]:
            # 优先按坐标识别：通联卡片可能把“人民币”放在标签上一行。
            value = ""
            if coordinate_items:
                label_item = next(
                    (
                        item for item in coordinate_items
                        if clean_text(item.get("text", "")).rstrip("：:") == normalized
                    ),
                    None
                )
                value = find_value_by_position(
                    coordinate_items, label_item, "交易币种"
                )
            if not is_valid_currency(value):
                value = find_next_value(block, idx)
            if is_valid_currency(value):
                data["交易币种"] = value

    # 优先使用从整段文本中找到的商户标题；
    # 若 OCR 把商户名和通知标题识别到同一行，则提取标题前缀。
    if not title1:
        title_line = lines[start].strip()
        for title in NOTICE_TITLES:
            if title in title_line:
                prefix = title_line.split(title, 1)[0].strip()
                if (
                    prefix
                    and not is_amount(prefix)
                    and not is_trade_no(prefix)
                    and not is_unread_badge(prefix)
                ):
                    title1 = prefix
                    break

    # 窗口标题通常就是商户名称。配置中的商户标题只作为最后兜底，
    # 不能把“1条新消息”等未读角标当作商户名称。
    configured_merchant = ""
    for merchant in MERCHANT_TITLES:
        # 通联窗口的标题可能只出现在窗口标题栏，而不一定出现在 OCR 文本中。
        # 当 OCR 未识别到有效商户名时，优先使用命令行指定的窗口标题，
        # 再回退到配置中的商户标题。
        if merchant and (
            merchant in "\n".join(lines)
            or merchant == title_keyword
        ):
            configured_merchant = merchant
            break

    if not configured_merchant and title_keyword:
        configured_merchant = title_keyword

    merchant_name = data.get("商户名称", "")
    if not is_valid_merchant(merchant_name):
        merchant_name = ""

    if not merchant_name:
        if is_valid_merchant(title1):
            merchant_name = title1
        elif configured_merchant:
            merchant_name = configured_merchant

    data["title1"] = merchant_name
    data["商户名称"] = merchant_name

    # 金额和交易时间是去重的核心字段。缺少任意一项时不推送，
    # 避免截图不完整时把同一条消息的残片当成新交易。
    if not data["付款金额"] or not data["交易时间"]:
        return None

    # 交易备注可能被 OCR 拆成多行，这里再合并一次；
    # 但不要把“交易时间:”等下一个字段标签带入备注。
    if not data.get("交易备注"):
        remark_parts = []
        in_summary = False
        for line in block:
            label, value = split_label_value(line)
            normalized = clean_text(line)
            if label == "摘要" or normalized == "摘要":
                in_summary = True
                if value:
                    remark_parts.append(value)
                continue
            if in_summary:
                if label or normalized in {
                    "交易币种", "交易时间", "交易类型", "交易金额",
                    "付款金额", "商户名称", "支付方式", "交易单号",
                    "查看详情"
                } or find_notice_title(line):
                    break
                if line.strip():
                    remark_parts.append(line.strip())
        if remark_parts:
            parse_summary(" ".join(remark_parts), data)

    # 规范化金额：统一保留两位小数，避免 491、491.0、491.00 被当成不同记录。
    try:
        data["付款金额"] = f"{float(data['付款金额']):.2f}"
    except ValueError:
        return None

    # 去重规则：
    # 1. 有真实交易单号时，优先使用交易单号；
    # 2. 没有单号时，只使用“金额 + 交易时间”生成哈希。
    # 不把商户、备注、支付方式加入键，避免 OCR 截断或角标变化导致重复推送。
    if data["交易单号"]:
        data["去重键"] = "TRADE_NO:" + data["交易单号"]
    else:
        raw_key = f"{data['付款金额']}|{data['交易时间']}"
        data["去重键"] = "AMOUNT_TIME:" + hashlib.md5(
            raw_key.encode("utf-8")
        ).hexdigest()

    return data


def ocr_parse_card(img, always_log=False, title_keyword=""):
    """
    OCR 解析收款卡片。

    always_log 只用于 --ocr-once 手动诊断。
    正式轮询时不输出 OCR 原始文本，避免重复通知刷屏。
    """
    try:
        ocr = get_ocr()
        res, _ = ocr(img)

        if not res:
            if always_log:
                log("OCR 返回空结果")
            return None, []

        text_list = extract_lines(res)
        lines = [item["text"] for item in text_list]

        if always_log:
            log("OCR 原始识别结果：")
            for i, item in enumerate(text_list):
                log(
                    f"  [{i}] x={item['x']:.1f}, y={item['y']:.1f}, "
                    f"score={item['score']:.3f}, text={item['text']!r}"
                )

        data = parse_notification_lines(
            lines,
            title_keyword=title_keyword,
            items=text_list
        )

        if data is None:
            if always_log:
                log("未解析出有效收款卡片，可能缺少收款通知或交易单号")
            return None, lines

        if always_log:
            log(
                f"字段解析结果：{json.dumps(data, ensure_ascii=False)}"
            )

        return data, lines
    except Exception as e:
        log(f"ocr_parse_card 异常：{e}")
        return None, []


def format_ocr_text(data):
    lines = [
        data["title1"],
        data["title2"],
        f"付款金额\t{data['付款金额']}",
        f"商户名称\t{data['商户名称']}",
        f"支付方式\t{data['支付方式']}",
        f"交易单号\t{data['交易单号'] or '未显示'}",
        f"交易时间\t{data['交易时间']}",
    ]
    if data.get("交易备注"):
        lines.append(f"交易备注\t{data['交易备注']}")
    if data.get("交易币种"):
        lines.append(f"交易币种\t{data['交易币种']}")
    return "\n".join(lines)


def forward_to_fee_app(package, title, text):
    if not FEE_APP_URL:
        log("FEE_APP_URL为空，跳过推送")
        return False

    try:
        payload = json.dumps(
            {"package": package, "title": title, "text": text},
            ensure_ascii=False
        ).encode("utf-8")

        req = urllib.request.Request(
            FEE_APP_URL,
            data=payload,
            method="POST",
            headers={
                "Content-Type": "application/json",
                "X-Notify-Token": FEE_APP_TOKEN
            }
        )

        resp = urllib.request.urlopen(req, timeout=3).read()
        # 响应体不逐次打印，避免重复刷屏。
        return True
    except Exception as e:
        log(f"[OCR警告] 推送收费系统失败: {e}")
        return False


def is_duplicate(dedup_key):
    """
    使用内存 set 进行 O(1) 平均复杂度去重。

    达到上限后采用 FIFO 淘汰最早的键，而不是清空全部。
    这样可避免长期运行后，刚被淘汰的旧记录再次被推送。
    """
    with _lock:
        if dedup_key in _seen_trade_no:
            return True

        _seen_trade_no.add(dedup_key)

        if len(_seen_trade_no) > MAX_SEEN_TRADE_NO:
            # set 不保证顺序，因此用 deque 记录插入顺序。
            oldest = _seen_order.popleft()
            _seen_trade_no.discard(oldest)
            _seen_order.append(dedup_key)

        return False


def dump_window(title_keyword):
    print(f"查找标题包含 {title_keyword!r} 的窗口...")
    win = find_popup_window(title_keyword)

    if win is None:
        print("❌ 没有找到服务通知独立窗口。")
        print("请确认：窗口没有最小化、标题仍为“服务通知”，且脚本权限与微信一致。")
        return

    rect = win.BoundingRectangle
    print(
        f"✅ 窗口 title={win.Name!r}, class={win.ClassName!r}, "
        f"type={win.ControlTypeName!r}, "
        f"rect=({rect.left},{rect.top},{rect.width()},{rect.height()})"
    )

    print("\n直接子控件：")
    try:
        children = win.GetChildren() or []
        print(f"数量：{len(children)}")
        for i, child in enumerate(children):
            try:
                cr = child.BoundingRectangle
                print(
                    f"[{i}] class={child.ClassName!r}, "
                    f"type={child.ControlTypeName!r}, "
                    f"aid={child.AutomationId!r}, name={child.Name!r}, "
                    f"rect=({cr.left},{cr.top},{cr.width()},{cr.height()})"
                )
            except Exception as e:
                print(f"[{i}] 读取失败：{e}")
    except Exception as e:
        print(f"读取子控件失败：{e}")


def take_shot(title_keyword, crop, scale):
    win = find_popup_window(title_keyword)
    if win is None:
        print("❌ 没有找到服务通知窗口")
        return

    bring_window_to_front(win)
    img = capture_window(win, crop=crop, scale=scale)

    if img is None:
        print("❌ 截图失败")
        return

    # 不保存截图，只输出尺寸。
    print(f"✅ 截图成功，尺寸：{img.width}x{img.height}")


def ocr_once(title_keyword, crop, scale):
    win = find_popup_window(title_keyword)
    if win is None:
        print("❌ 没有找到服务通知窗口")
        return

    bring_window_to_front(win)
    img = capture_window(win, crop=crop, scale=scale)

    if img is None:
        print("❌ 截图失败")
        return

    data, lines = ocr_parse_card(
        img,
        always_log=True,
        title_keyword=title_keyword
    )

    print("\n==== OCR 文本行 ====")
    for i, line in enumerate(lines):
        print(f"[{i}] {line}")

    print("\n==== 解析结果 ====")
    if data:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print("未解析出有效收款卡片")


def main_loop(title_keyword, poll_interval, crop, scale):
    log("==== 服务通知独立窗口 OCR 推送服务启动 ====")
    log(f"窗口标题关键词：{title_keyword}")
    log(f"轮询间隔：{poll_interval}s")
    log(f"OCR放大倍数：{scale}")
    log(
        f"裁剪边距：left={crop[0]}, top={crop[1]}, "
        f"right={crop[2]}, bottom={crop[3]}"
    )
    log(f"内存去重上限：{MAX_SEEN_TRADE_NO} 条")
    log("不保存消息、日志、截图或去重文件")
    log(f"推送收费系统：{FEE_APP_URL or '未配置'}")
    log("优先使用 Win32 后台截图；窗口最小化时会尝试恢复但不抢焦点")
    log("Ctrl+C 退出\n")

    stats = {
        "round": 0,
        "no_window": 0,
        "no_image": 0,
        "no_ocr": 0,
        "success": 0,
        "duplicate": 0,
        "push_failed": 0
    }
    last_heartbeat = 0.0
    heartbeat_interval = 30.0

    while True:
        stats["round"] += 1

        try:
            win = find_popup_window(title_keyword)

            if win is None:
                stats["no_window"] += 1
                # 窗口未出现时不持续打印，避免 CMD 刷屏。
                time.sleep(poll_interval)
                continue

            # 不主动抢焦点，避免每轮把微信窗口置前。
            img = capture_window(win, crop=crop, scale=scale)

            if img is None:
                stats["no_image"] += 1
                # 截图失败只计入统计，不每轮打印。
                time.sleep(poll_interval)
                continue

            # 正式运行不打印 OCR 原文；只有手动 --ocr-once 才输出。
            card_data, _ = ocr_parse_card(
                img,
                always_log=False,
                title_keyword=title_keyword
            )

            if card_data is None:
                stats["no_ocr"] += 1
                # 同一窗口持续无有效卡片时保持静默，只在状态统计中体现。
                time.sleep(poll_interval)
                continue

            trade_no = card_data.get("交易单号", "")
            dedup_key = card_data.get("去重键", "")
            amount_time_key = (
                f"{card_data.get('付款金额', '')}|"
                f"{card_data.get('交易时间', '')}"
            )

            # 先判断是否重复。重复时不推送，也不写任何文件。
            if is_duplicate(dedup_key):
                stats["duplicate"] += 1
                # 重复通知完全静默，不打印单号，避免 CMD 持续刷屏。
                time.sleep(poll_interval)
                continue

            now = time.strftime("%Y-%m-%d %H:%M:%S")
            text_out = format_ocr_text(card_data)
            title_out = f"{card_data['title1']}-{card_data['title2']}"
            package = "pc.wechat.popup"

            # 只输出一行摘要，不再逐行打印 OCR 卡片全文。
            log(
                f"[新收款] {now} {title_out} "
                f"金额={card_data.get('付款金额', '')} "
                f"单号={trade_no or '未识别'}"
            )

            ok = forward_to_fee_app(package, title_out, text_out)

            if ok:
                stats["success"] += 1
                log(f"推送成功：{trade_no or amount_time_key}")
            else:
                stats["push_failed"] += 1
                log(f"推送失败，下一轮重试：{trade_no or amount_time_key}")
                # 推送失败时从内存集合移除，下一轮允许重试。
                with _lock:
                    _seen_trade_no.discard(dedup_key)
                    try:
                        _seen_order.remove(dedup_key)
                    except ValueError:
                        pass

        except Exception as e:
            # 异常也限频，避免同一错误每 2 秒刷屏。
            if stats["round"] == 1 or stats["round"] % 60 == 0:
                log(f"【主循环异常】{e}")

        now_ts = time.time()
        if now_ts - last_heartbeat >= heartbeat_interval:
            last_heartbeat = now_ts
            log(
                f"运行中：轮次={stats['round']}, "
                f"未找到窗口={stats['no_window']}, "
                f"截图失败={stats['no_image']}, "
                f"未解析卡片={stats['no_ocr']}, "
                f"成功={stats['success']}, "
                f"重复={stats['duplicate']}, "
                f"推送失败={stats['push_failed']}, "
                f"内存去重={len(_seen_trade_no)}"
            )

        time.sleep(poll_interval)


def parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("--title", default="服务通知", help="窗口标题关键词")
    parser.add_argument("--poll", type=float, default=2.0, help="轮询间隔秒数")
    parser.add_argument("--scale", type=float, default=2.0, help="OCR截图放大倍数")
    parser.add_argument("--crop-left", type=int, default=0)
    parser.add_argument("--crop-top", type=int, default=0)
    parser.add_argument("--crop-right", type=int, default=0)
    parser.add_argument("--crop-bottom", type=int, default=0)
    parser.add_argument("--dump", action="store_true", help="只打印窗口和子控件")
    parser.add_argument("--shot", action="store_true", help="只截一张图，不保存")
    parser.add_argument("--ocr-once", action="store_true", help="截图并执行一次OCR")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    crop = (
        args.crop_left,
        args.crop_top,
        args.crop_right,
        args.crop_bottom
    )

    if args.dump:
        dump_window(args.title)
    elif args.shot:
        take_shot(args.title, crop, args.scale)
    elif args.ocr_once:
        ocr_once(args.title, crop, args.scale)
    else:
        try:
            main_loop(
                args.title,
                args.poll,
                crop,
                args.scale
            )
        except KeyboardInterrupt:
            log("\nOCR识别服务已停止")
