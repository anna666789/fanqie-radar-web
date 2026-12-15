#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把 fanqie-radar 采集器抓下来的真实榜单快照，转换成「安娜·番茄扫版工作台」
网页能直接读取的 data/today.json 格式。

采集器输出（多个文件，按榜单分）：
  data/fanqie_{gender}_{type}_ranks_YYYYMMDD.json
  结构：{ date, rank_type, categories:[ {name, books:[ {title,author,reads,intro,cover,url,bookid,status,category} ]} ] }

网页需要（单一 today.json）：
  { updatedAt, source, books:[
      {rank,title,author,channel,listType,score,favorites,words,readers,readerDelta,
       rankChange,publishDate,tags,url,desc} ] }

增量（readerDelta / rankChange）由本脚本对比"昨天的 today.json"自动算出。
"""
import os, sys, re, json, glob, datetime

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
TODAY = os.path.join(DATA_DIR, "today.json")

# 采集器文件名 -> 频道/榜单类型
GENDER_MAP = {"female": "女频", "male": "男频"}
TYPE_MAP = {"new": "新书榜", "read": "阅读榜", "peak": "巅峰榜", "completed": "完结池"}


def parse_number(s):
    """'24.7万' / '247411' / '12.3万' -> int。容错处理中文数字单位。"""
    if s is None:
        return 0
    if isinstance(s, (int, float)):
        return int(s)
    s = str(s).strip().replace(",", "")
    m = re.match(r"^([\d.]+)\s*万$", s)
    if m:
        try:
            return int(float(m.group(1)) * 10000)
        except ValueError:
            return 0
    m = re.match(r"^([\d.]+)\s*亿$", s)
    if m:
        try:
            return int(float(m.group(1)) * 100000000)
        except ValueError:
            return 0
    m = re.match(r"^(\d+)", s)
    return int(m.group(1)) if m else 0


def load_yesterday_index():
    """读取当前 today.json，建立 书名|作者 -> (rank, readers) 索引，用于算增量。"""
    idx = {}
    if not os.path.exists(TODAY):
        return idx
    try:
        with open(TODAY, "r", encoding="utf-8") as f:
            old = json.load(f)
        for b in old.get("books", []):
            key = (b.get("title", ""), b.get("author", ""))
            idx[key] = (int(b.get("rank", 0) or 0), int(b.get("readers", 0) or 0))
    except Exception as e:
        print(f"[警告] 读取旧 today.json 失败，本次增量将为 0：{e}")
    return idx


def channel_listtype_from_name(path):
    """从文件名 fanqie_female_read_ranks_20261215.json 解析出 (女频, 阅读榜)。"""
    name = os.path.basename(path)
    gender = "男频"  # 默认
    ltype = "阅读榜"
    for g, zh in GENDER_MAP.items():
        if f"_{g}_" in name:
            gender = zh
            break
    for t, zh in TYPE_MAP.items():
        if f"_{t}_" in name or f"_{t}rank" in name:
            ltype = zh
            break
    return gender, ltype


def infer_words(item, readers):
    """采集器通常不给字数，用章节数估算（≈2250字/章），否则按在读粗估。仅用于网页'字数上限'筛选。"""
    chapters = item.get("chapters")
    if chapters:
        try:
            w = int(chapters) * 2250
            if w > 0:
                return max(30000, min(w, 3000000))
        except (ValueError, TypeError):
            pass
    est = readers // 60 if readers else 150000
    return max(50000, min(est, 2000000))


def convert():
    # 找采集器抓下来的所有榜单文件（排除我们自己的 today/yesterday）
    raw_files = sorted(glob.glob(os.path.join(DATA_DIR, "fanqie_*_ranks_*.json")))
    if not raw_files:
        print("[错误] 未找到采集器快照 fanqie_*_ranks_*.json，本次不转换。")
        return False

    yidx = load_yesterday_index()
    books = []
    seen = set()  # 按 书名|作者 去重（不同榜单可能重复上榜）

    for path in raw_files:
        channel, ltype = channel_listtype_from_name(path)
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
        except Exception as e:
            print(f"[警告] 跳过无法解析的文件 {path}: {e}")
            continue

        date_str = str(raw.get("date", ""))
        rank_type = raw.get("rank_type", ltype)
        rank_in_list = 0
        for cat in raw.get("categories", []):
            cat_name = cat.get("name", "")
            for item in cat.get("books", []):
                title = (item.get("title") or "").strip()
                author = (item.get("author") or "").strip()
                if not title:
                    continue
                key = (title, author)
                if key in seen:
                    continue
                seen.add(key)
                rank_in_list += 1

                readers = parse_number(item.get("reads"))
                prev_rank, prev_readers = yidx.get(key, (0, readers))
                reader_delta = readers - prev_readers if prev_readers else 0
                # 排名变化必须在全局按在读重排后，用最终名次对比；此处只记录昨日名次

                # 标签：用题材分类 + 榜单类型；简介里抓取常见关键词做补充
                tags = [t for t in [cat_name, rank_type] if t]
                desc = item.get("intro", "") or ""
                for kw in ["重生", "空间", "种田", "团宠", "甜宠", "萌宝", "系统", "神豪",
                           "爽文", "打脸", "玄学", "算命", "读心术", "马甲", "宅斗", "权谋",
                           "古言", "替嫁", "穿书", "悬疑", "灵异", "女强", "逆袭", "经商"]:
                    if kw in desc and kw not in tags:
                        tags.append(kw)
                    if len(tags) >= 5:
                        break

                pub = ""
                if len(date_str) == 8 and date_str.isdigit():
                    pub = f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:]}"
                else:
                    pub = date_str or "—"

                books.append({
                    "rank": rank_in_list,
                    "title": title,
                    "author": author,
                    "channel": channel,
                    "listType": ltype,
                    "score": 0,
                    "favorites": 0,
                    "words": infer_words(item, readers),
                    "readers": readers,
                    "readerDelta": reader_delta,
                    "rankChange": 0,  # 排序后统一用最终名次重算
                    "publishDate": pub,
                    "tags": tags[:5],
                    "url": item.get("url", "") or "",
                    "desc": re.sub(r"\s+", " ", desc).strip()[:120],
                    "_prevRank": prev_rank,  # 临时字段，排序后删除
                })

    if not books:
        print("[错误] 采集器文件里没解析出任何书，本次不覆盖 today.json。")
        return False

    # 按在读人数降序排一次，重排名次，让榜单更符合"扫榜"直觉
    books.sort(key=lambda b: b["readers"], reverse=True)
    for i, b in enumerate(books, 1):
        b["rank"] = i
        # 排名变化 = 昨日最终名次 - 今日最终名次（正数=上升/黑马）
        prev = b.pop("_prevRank", 0)
        b["rankChange"] = (prev - i) if prev else 0

    updated = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    out = {
        "updatedAt": updated,
        "source": "fanqie-radar 真实榜单",
        "books": books,
    }
    with open(TODAY, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    # 同时写一份 yesterday.json（网页端读取用；增量已在 today 内算好，这里给同样结构避免报错）
    yday = {"updatedAt": updated, "books": [
        {"title": b["title"], "author": b["author"], "rank": b["rank"], "readers": b["readers"]}
        for b in books
    ]}
    with open(os.path.join(DATA_DIR, "yesterday.json"), "w", encoding="utf-8") as f:
        json.dump(yday, f, ensure_ascii=False, indent=2)

    print(f"[成功] 已生成 today.json：{len(books)} 本真实书籍，来源 {len(raw_files)} 个榜单文件。")
    print(f"        频道分布：", end="")
    from collections import Counter
    c = Counter(b["channel"] for b in books)
    print(", ".join(f"{k} {v}本" for k, v in c.items()))
    return True


if __name__ == "__main__":
    sys.exit(0 if convert() else 1)
