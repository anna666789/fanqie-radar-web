#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
番茄小说每日扫榜与黑马增量监控工具（本地化增强脚本 v1.1.0）
================================================================
底层采集基于开源项目 WindXRan/fanqie-radar（仅采集公开榜单元数据，不涉及正文下载）。
本脚本负责：读取最新两天 JSON 快照 -> 按「书名+作者」匹配算增量 -> 标记黑马 -> 导出三 Sheet Excel。

------------------------------------------------------------------
一、fanqie-radar 安装与命令行启动步骤
------------------------------------------------------------------
1) 准备 Python 3.9+（Windows 用 Anaconda / 官网安装包，Mac 用 brew install python）。
2) 安装本项目依赖：
       pip install openpyxl
3) 安装 fanqie-radar 采集器（命令与接口以该项目 README 为准，下列为文档推荐写法）：
       pip install git+https://github.com/WindXRan/fanqie-radar.git
4) 抓取当日榜单（在仓库根目录执行）：
       fanqie-radar-scrape
   抓取结果通常是若干 JSON 快照文件；本脚本的 --scrape 模式会自动调用它并挑出最新快照。

------------------------------------------------------------------
二、本脚本使用方法
------------------------------------------------------------------
   # 最简单：读取 ./data/today.json 与 ./data/yesterday.json，导出 Excel
   python fanqie_daily_report.py

   # 先抓取再生成（自动调用 fanqie-radar-scrape 并挑最新快照）
   python fanqie_daily_report.py --scrape

   # 自定义数据目录 / 输出 / 阈值
   python fanqie_daily_report.py --data-dir ./data --out 日报.xlsx \
       --word-limit 30 --delta-limit 2 --rank-jump 10

黑马算法：字数 <= 30万 且（在读日增量 >= 2万 或 排名跃升 >= 10 位）。
输出 Excel 含三个 Sheet：今日黑马飙升榜 / 全量榜单明细 / 高频热词统计。

------------------------------------------------------------------
三、每天早上 9 点自动运行（定时配置）
------------------------------------------------------------------
Windows（任务计划程序）：
   1. 打开「任务计划程序」->「创建基本任务」，名称填“番茄扫榜日报”。
   2. 触发器选「每天」，时间设为 09:00。
   3. 操作选「启动程序」，程序填 python 解释器绝对路径（如 C:\\Python311\\python.exe），
      参数填脚本绝对路径 D:\\fanqie-radar-web\\fanqie_daily_report.py，
      「起始位置(工作目录)」填 D:\\fanqie-radar-web。
   4. 完成。可先右键「运行」测试一次。

Mac / Linux（crontab）：
   crontab -e 加入下面一行（注意改成你自己的路径与 python）：
   0 9 * * * cd /Users/you/fanqie-radar-web && /usr/bin/python3 fanqie_daily_report.py --scrape >> daily.log 2>&1
   （Mac 若用 Homebrew Python，把 /usr/bin/python3 换成 $(which python3) 的实际路径。）

说明：线上 08:30 自动抓取由 GitHub Actions 完成（见 .github/workflows/daily_scrape.yml），
本地定时脚本适合在抓取被风控时手动兜底，或直接对已同步的 data/ 快照生成报表。
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import subprocess
import sys
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖 openpyxl，请先运行：pip install openpyxl")

# ---------------- 配置 ----------------
FIELD_ALIASES = {
    "rank":        ["rank", "排名", "当前排名", "book_rank", "ranking", "position"],
    "title":       ["title", "书名", "book_title", "book_name", "name", "作品名"],
    "author":      ["author", "作者", "book_author", "author_name"],
    "score":       ["score", "评分", "rating", "book_score", "grade"],
    "favorites":   ["favorites", "收藏", "收藏数", "collect", "collection", "favorite_count"],
    "words":       ["words", "字数", "word_count", "wordNum", "total_words", "length"],
    "readers":     ["readers", "当前在读", "在读", "reading", "reader_count", "read_count", "onread"],
    "publish_date":["publish_date", "上架时间", "上架日期", "publishDate", "create_time", "online_time"],
    "tags":        ["tags", "标签", "tag", "labels", "keywords"],
    "desc":        ["desc", "简介", "description", "intro", "summary", "book_desc"],
    "url":         ["url", "链接", "作品链接", "直达链接", "link", "book_url", "detail_url"],
    "channel":     ["channel", "频道", "site", "category_channel"],
    "list_type":   ["list_type", "榜单", "榜单类型", "list", "rank_type", "chart"],
}

HOT_WORDS_LIB = [
    "重生", "空间", "种田", "团宠", "甜宠", "萌宝", "系统", "神豪", "爽文", "打脸",
    "玄学", "算命", "读心术", "马甲", "宅斗", "美食", "权谋", "追妻火葬场", "古言",
    "替嫁", "先婚后爱", "穿书", "养崽", "反转", "悬疑", "诡异", "无限流", "灵异",
    "女强", "法医", "逆袭", "寒门", "灵气复苏", "升级", "仵作", "经商", "年代",
    "流放", "虐渣",
]


# ---------------- 工具函数 ----------------
def to_int(v, default=0):
    """把 '12.3万' / '1,234' / 12345 之类的值转成整数。"""
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip().replace(",", "").replace("+", "")
    try:
        if "万" in s:
            return int(float(s.replace("万", "")) * 10000)
        if "w" in s.lower():
            return int(float(s.lower().replace("w", "")) * 10000)
        return int(float(s))
    except ValueError:
        return default


def pick(record, key):
    """按别名从一条记录里取值。"""
    for alias in FIELD_ALIASES[key]:
        if alias in record and record[alias] not in (None, ""):
            return record[alias]
    return None


def normalize(record):
    """把任意字段命名的记录归一到标准结构。"""
    tags = pick(record, "tags")
    if isinstance(tags, str):
        tags = [t.strip() for t in tags.replace("/", ",").replace("、", ",").split(",") if t.strip()]
    elif not isinstance(tags, list):
        tags = []
    return {
        "rank":         to_int(pick(record, "rank")),
        "title":        str(pick(record, "title") or "").strip(),
        "author":       str(pick(record, "author") or "").strip(),
        "score":        pick(record, "score") or 0,
        "favorites":    to_int(pick(record, "favorites")),
        "words":        to_int(pick(record, "words")),
        "readers":      to_int(pick(record, "readers")),
        "publish_date": str(pick(record, "publish_date") or "—"),
        "tags":         tags,
        "desc":         str(pick(record, "desc") or ""),
        "url":          str(pick(record, "url") or "#"),
        "channel":      str(pick(record, "channel") or "未分类"),
        "list_type":    str(pick(record, "list_type") or "榜单"),
    }


def extract_books(raw):
    """兼容 [..] / {'books':[..]} / {'data':[..]} / 按榜单分组的 dict。"""
    if isinstance(raw, list):
        return raw
    if isinstance(raw, dict):
        for k in ("books", "data", "list", "results", "items", "records"):
            if isinstance(raw.get(k), list):
                return raw[k]
        # 按榜单名 -> 列表 的分组结构
        merged = []
        for v in raw.values():
            if isinstance(v, list):
                merged.extend(v)
        return merged
    return []


def load_snapshot(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        raw = json.load(f)
    books = [normalize(r) for r in extract_books(raw)]
    updated = raw.get("updatedAt") or raw.get("update_time") if isinstance(raw, dict) else None
    return books, updated


def pick_two_snapshots(data_dir, explicit_today=None, explicit_yday=None):
    """确定今日/昨日快照路径。优先用显式参数，否则按修改时间取最新两份 json。"""
    if explicit_today and explicit_yday:
        return explicit_today, explicit_yday
    t = os.path.join(data_dir, "today.json")
    y = os.path.join(data_dir, "yesterday.json")
    if os.path.exists(t) and os.path.exists(y):
        return t, y
    files = [p for p in glob.glob(os.path.join(data_dir, "*.json"))
             if os.path.basename(p) not in ("config.json", "ads.json", "yesterday.json")]
    files.sort(key=os.path.getmtime, reverse=True)
    if len(files) < 2:
        return (files[0] if files else None), None
    return files[0], files[1]


def scrape_latest(data_dir):
    """调用 fanqie-radar-scrape，并把最新生成的 json 复制为 today.json。"""
    print("→ 调用 fanqie-radar-scrape 抓取当日榜单…")
    try:
        subprocess.run(["fanqie-radar-scrape"], check=False)
    except FileNotFoundError:
        print("! 未找到 fanqie-radar-scrape，跳过抓取，使用现有快照。")
        return None
    import shutil
    candidates = [p for p in glob.glob("**/*.json", recursive=True)
                  if os.path.basename(p) not in ("today.json", "yesterday.json", "config.json", "ads.json")]
    if not candidates:
        print("! 未发现新 JSON 快照。")
        return None
    latest = max(candidates, key=os.path.getmtime)
    os.makedirs(data_dir, exist_ok=True)
    # 先把旧 today 备份为 yesterday
    t = os.path.join(data_dir, "today.json")
    if os.path.exists(t):
        shutil.copy(t, os.path.join(data_dir, "yesterday.json"))
    shutil.copy(latest, t)
    print(f"✓ 已用 {latest} 更新 {t}")
    return t


def compute_delta(today, yesterday):
    """按「书名+作者」匹配，把昨日数据并进今日记录，计算增量与跃升。"""
    ymap = {(b["title"], b["author"]): b for b in yesterday}
    out = []
    for b in today:
        row = dict(b)
        prev = ymap.get((b["title"], b["author"]))
        if prev:
            row["reader_delta"] = b["readers"] - prev["readers"]
            row["rank_change"] = prev["rank"] - b["rank"]  # 正=跃升
        else:
            row["reader_delta"] = b["readers"]  # 新书：视为全部新增
            row["rank_change"] = 0
        out.append(row)
    return out


def mark_horse(rows, word_limit_wan, delta_limit_wan, rank_jump):
    word_lim = word_limit_wan * 10000
    delta_lim = delta_limit_wan * 10000
    for r in rows:
        r["is_horse"] = (r["words"] <= word_lim) and (
            r["reader_delta"] >= delta_lim or r["rank_change"] >= rank_jump
        )
    return rows


def count_hot_words(rows, top_n=15):
    freq = {}
    for r in rows:
        text = r["title"] + "".join(r["tags"])
        for w in HOT_WORDS_LIB:
            if w in text:
                freq[w] = freq.get(w, 0) + 1
        for t in r["tags"]:
            freq[t] = freq.get(t, 0) + 1
    return sorted(freq.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n]


# ---------------- Excel 导出 ----------------
HEAD_FILL = PatternFill("solid", fgColor="FF4D5E")
HORSE_FILL = PatternFill("solid", fgColor="FFE8EA")
RED_FONT = Font(color="C00000", bold=True)
GREEN_FONT = Font(color="1E8E3E", bold=True)
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD_FILL
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22


def write_detail_sheet(ws, rows, horse_only=False):
    headers = ["排名", "书名", "作者", "频道", "榜单", "评分", "收藏", "字数",
               "当前在读", "在读日增", "排名变化", "上架时间", "标签", "黑马"]
    ws.append(headers)
    data = [r for r in rows if r["is_horse"]] if horse_only else rows
    data = sorted(data, key=lambda r: (-r["reader_delta"], r["rank"]))
    for r in data:
        ws.append([
            r["rank"], r["title"], r["author"], r["channel"], r["list_type"], r["score"],
            r["favorites"], r["words"], r["readers"], r["reader_delta"], r["rank_change"],
            r["publish_date"], "/".join(r["tags"]), "🔥黑马" if r["is_horse"] else "",
        ])
        i = ws.max_row
        for c in range(1, len(headers) + 1):
            ws.cell(row=i, column=c).border = BORDER
        if r["is_horse"]:
            for c in range(1, len(headers) + 1):
                ws.cell(row=i, column=c).fill = HORSE_FILL
        # 涨红跌绿（中国习惯）
        cell_d = ws.cell(row=i, column=10)
        cell_d.font = RED_FONT if r["reader_delta"] >= 0 else GREEN_FONT
        cell_r = ws.cell(row=i, column=11)
        cell_r.font = RED_FONT if r["rank_change"] >= 0 else GREEN_FONT
    style_header(ws, len(headers))
    widths = [7, 26, 12, 9, 10, 7, 12, 11, 12, 11, 10, 13, 24, 9]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    return len(data)


def write_hot_sheet(ws, hot):
    ws.append(["热词", "出现频次", "排名"])
    for i, (word, n) in enumerate(hot, 1):
        ws.append([word, n, i])
    style_header(ws, 3)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 8


def export_excel(rows, out_path, hot):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "今日黑马飙升榜"
    n_horse = write_detail_sheet(ws1, rows, horse_only=True)

    ws2 = wb.create_sheet("全量榜单明细")
    write_detail_sheet(ws2, rows, horse_only=False)

    ws3 = wb.create_sheet("高频热词统计")
    write_hot_sheet(ws3, hot)

    wb.save(out_path)
    return n_horse


# ---------------- 主流程 ----------------
def main():
    ap = argparse.ArgumentParser(description="番茄扫榜日报：增量计算 + 黑马标记 + 三 Sheet Excel")
    ap.add_argument("--data-dir", default="./data", help="快照目录（默认 ./data）")
    ap.add_argument("--today", default=None, help="今日快照路径")
    ap.add_argument("--yesterday", default=None, help="昨日快照路径")
    ap.add_argument("--out", default="番茄扫榜日报.xlsx", help="输出 Excel 路径")
    ap.add_argument("--scrape", action="store_true", help="先调用 fanqie-radar-scrape 抓取")
    ap.add_argument("--word-limit", type=float, default=30, help="黑马字数上限（万字），默认 30")
    ap.add_argument("--delta-limit", type=float, default=2, help="单日在读增量阈值（万），默认 2")
    ap.add_argument("--rank-jump", type=int, default=10, help="排名跃升阈值（位），默认 10")
    args = ap.parse_args()

    if args.scrape:
        scrape_latest(args.data_dir)

    today_path, yday_path = pick_two_snapshots(args.data_dir, args.today, args.yesterday)
    if not today_path or not os.path.exists(today_path):
        sys.exit(f"未找到今日快照。请用 --today 指定，或先运行 fanqie-radar-scrape。目录：{args.data_dir}")

    today_books, updated = load_snapshot(today_path)
    yday_books, _ = load_snapshot(yday_path) if (yday_path and os.path.exists(yday_path)) else ([], None)

    rows = compute_delta(today_books, yday_books)
    rows = mark_horse(rows, args.word_limit, args.delta_limit, args.rank_jump)
    hot = count_hot_words(rows)

    n_horse = export_excel(rows, args.out, hot)

    print("=" * 56)
    print(f"  数据快照 : {today_path}")
    print(f"  数据时间 : {updated or '—'}")
    print(f"  书目总数 : {len(rows)}")
    print(f"  命中黑马 : {n_horse}（字数≤{args.word_limit}万 且（日增≥{args.delta_limit}万 或 跃升≥{args.rank_jump}位））")
    print(f"  高频热词 : {', '.join(w for w, _ in hot[:8])} …")
    print(f"  报表输出 : {os.path.abspath(args.out)}")
    print("=" * 56)


if __name__ == "__main__":
    main()
