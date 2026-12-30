# -*- coding: utf-8 -*-
"""
微信窗口控件扫描工具
用途：在找不到 chat_message_list 时，枚举微信窗口和控件树，
帮助确认当前微信版本的 AutomationId / ClassName / ControlType。

运行：
    py -u scan_wechat_ui.py
可选：
    py -u scan_wechat_ui.py --depth 8
    py -u scan_wechat_ui.py --keyword 服务通知
    py -u scan_wechat_ui.py --save wechat_tree.txt
"""
import sys
import time
import argparse
from collections import deque

import uiautomation as auto


def get_window_text(ctrl):
    try:
        return ctrl.Name or ""
    except Exception:
        return ""


def get_class_name(ctrl):
    try:
        return ctrl.ClassName or ""
    except Exception:
        return ""


def get_automation_id(ctrl):
    try:
        return ctrl.AutomationId or ""
    except Exception:
        return ""


def get_control_type(ctrl):
    try:
        return ctrl.ControlTypeName or ""
    except Exception:
        return ""


def get_rect(ctrl):
    try:
        r = ctrl.BoundingRectangle
        return f"({r.left},{r.top},{r.width()},{r.height()})"
    except Exception:
        return "unknown"


def match_keyword(text, keyword):
    if not keyword:
        return True
    return keyword.lower() in text.lower()


def is_wechat_window(win):
    title = get_window_text(win)
    cls = get_class_name(win)
    text = f"{title} {cls}".lower()
    return any(x in text for x in ["微信", "wechat", "weixin", "mmui"])


def scan_tree(root, max_depth=8, keyword="", max_nodes=5000):
    """BFS 扫描控件树，输出有 AutomationId、ClassName、Name 或 List 特征的节点。"""
    results = []
    queue = deque()
    queue.append((root, 0, ""))
    count = 0

    while queue and count < max_nodes:
        ctrl, depth, path = queue.popleft()
        count += 1

        try:
            name = get_window_text(ctrl)
            cls = get_class_name(ctrl)
            aid = get_automation_id(ctrl)
            ctype = get_control_type(ctrl)
            rect = get_rect(ctrl)
        except Exception as e:
            results.append(f"{'  ' * depth}[读取失败] {e}")
            continue

        haystack = " ".join([name, cls, aid, ctype])
        interesting = bool(aid) or bool(cls) or bool(name) or any(
            x in ctype for x in ["List", "Pane", "Window", "Edit", "Button", "Text"]
        )

        if interesting and match_keyword(haystack, keyword):
            line = (
                f"{'  ' * depth}"
                f"depth={depth} type={ctype!r} "
                f"class={cls!r} aid={aid!r} name={name!r} rect={rect}"
            )
            results.append(line)

        if depth < max_depth:
            try:
                children = ctrl.GetChildren() or []
            except Exception:
                children = []

            for child in children:
                queue.append((child, depth + 1, path))

    return results, count


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--depth", type=int, default=8, help="最大扫描深度，默认 8")
    parser.add_argument("--keyword", type=str, default="", help="只输出包含关键词的控件")
    parser.add_argument("--save", type=str, default="", help="把结果保存到文件")
    parser.add_argument("--all-windows", action="store_true", help="扫描所有顶层窗口，而不是只扫描微信窗口")
    args = parser.parse_args()

    print("=" * 80)
    print("微信控件扫描工具")
    print(f"扫描深度：{args.depth}")
    print(f"关键词过滤：{args.keyword or '无'}")
    print("=" * 80)

    # 先枚举顶层窗口
    top_windows = []
    try:
        for win in auto.GetRootControl().GetChildren() or []:
            title = get_window_text(win)
            cls = get_class_name(win)
            if title or cls:
                top_windows.append(win)
    except Exception as e:
        print(f"枚举顶层窗口失败：{e}")

    print(f"\n当前顶层窗口数量：{len(top_windows)}")
    for i, win in enumerate(top_windows):
        try:
            print(
                f"[{i}] title={get_window_text(win)!r} "
                f"class={get_class_name(win)!r} "
                f"type={get_control_type(win)!r} "
                f"rect={get_rect(win)}"
            )
        except Exception:
            pass

    targets = []
    if args.all_windows:
        targets = top_windows
    else:
        targets = [w for w in top_windows if is_wechat_window(w)]

    if not targets:
        print("\n没有识别到微信顶层窗口。")
        print("请确认微信已经打开；如果微信以管理员身份运行，本脚本也要以管理员身份运行。")
        print("也可以执行：py -u scan_wechat_ui.py --all-windows")
        return

    all_lines = []

    for win in targets:
        title = get_window_text(win)
        cls = get_class_name(win)
        print("\n" + "=" * 80)
        print(f"开始扫描窗口：title={title!r}, class={cls!r}, rect={get_rect(win)}")
        print("=" * 80)

        lines, scanned = scan_tree(
            win,
            max_depth=args.depth,
            keyword=args.keyword,
            max_nodes=5000
        )

        print(f"实际扫描节点数：{scanned}")
        print(f"输出匹配行数：{len(lines)}")
        print("-" * 80)

        for line in lines:
            print(line)
            all_lines.append(line)

    if args.save:
        try:
            with open(args.save, "w", encoding="utf-8") as f:
                f.write("\n".join(all_lines))
            print(f"\n结果已保存：{args.save}")
        except Exception as e:
            print(f"\n保存文件失败：{e}")

    print("\n扫描完成。")
    print("重点查找：chat_message_list、ChatAppReaderItemView、ListControl、mmui、服务通知。")


if __name__ == "__main__":
    main()
#（注：内容由AI生成）
