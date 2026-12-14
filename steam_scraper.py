#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Steam 评论抓取脚本（2026-10 起的 IUserReviewsService 接口）
==========================================================
接口: https://api.steampowered.com/IUserReviewsService/GetAppReviews/v1/
     参数用 input_json 传入，匿名可用、无需 API Key。

设计要点
--------
* filter=2（按最近更新排序）才能用 cursor 翻到底；filter=1 翻不到底。
* **必须走 HTTP/1.1**：部分代理对 HTTP/2 的 TLS 重协商有兼容问题，
  urllib 默认就是 1.1，脚本不再另开 HTTP/2。
* 代理：读环境变量 HTTPS_PROXY / https_proxy，或用 --proxy 显式指定。
* 增量落盘：每抓一页 flush 并追加写 CSV，中途断开不丢已抓数据。
* 断点续抓：游标存在 `<out>.cursor`，已抓 recommendationid 从 CSV 读回，
  重跑同一 --out 会跳过已抓评论、从上次游标继续。
* 礼貌抓取：每页之间随机 sleep（默认 0.6~1.4s）。

用法
----
    # 单款游戏，抓 1500 条中文评论
    python steam_scraper.py --appid 4115450 --target 1500

    # 只抓不推荐（补差评样本）
    python steam_scraper.py --appid 4115450 --target 800 --review-type 2 --out data/steam_negative.csv

    # 抓全量直到翻到底（target=0）
    python steam_scraper.py --appid 2358720 --target 0 --out data/wukong_all.csv

    # 走代理
    python steam_scraper.py --appid 4115450 --proxy http://127.0.0.1:7890

字段（13 列）：recommendationid, game_appid, language, voted_up, playtime_min,
playtime_hours, timestamp_created, date, votes_up, votes_funny,
weighted_vote_score, steam_purchase, review
"""
import argparse
import csv
import datetime
import json
import os
import random
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

API = "https://api.steampowered.com/IUserReviewsService/GetAppReviews/v1/"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

# Steam 商城按北京时间展示日期，统计口径统一用 +08:00
TZ = datetime.timezone(datetime.timedelta(hours=8))

FIELDS = ["recommendationid", "game_appid", "language", "voted_up",
          "playtime_min", "playtime_hours", "timestamp_created", "date",
          "votes_up", "votes_funny", "weighted_vote_score",
          "steam_purchase", "review"]


def cursor_path(out_csv):
    """游标文件名。读写必须走同一个函数，否则断点续抓会失效。"""
    return out_csv + ".cursor"


def build_opener(proxy=None):
    """强制 HTTP/1.1 的 opener；proxy 为空时读 HTTPS_PROXY 环境变量。"""
    proxy = proxy or os.environ.get("HTTPS_PROXY") or os.environ.get("https_proxy")
    handlers = []
    if proxy:
        handlers.append(urllib.request.ProxyHandler({"http": proxy, "https": proxy}))
    handlers.append(urllib.request.HTTPSHandler(context=ssl.create_default_context()))
    return urllib.request.build_opener(*handlers)


def format_date(ts):
    if not ts:
        return ""
    return datetime.datetime.fromtimestamp(ts, TZ).strftime("%Y-%m-%d")


class SteamScraper:
    def __init__(self, appid, out, lang="schinese", filter_code=2, review_type=0,
                 min_playtime=30, proxy=None, sleep_min=0.6, sleep_max=1.4,
                 verbose=True):
        self.appid = appid
        self.out = out
        self.lang = lang
        self.filter_code = filter_code
        self.review_type = review_type
        self.min_playtime = min_playtime
        self.sleep_min = sleep_min
        self.sleep_max = sleep_max
        self.verbose = verbose
        self.opener = build_opener(proxy)
        self.done = set()
        self.cursor = "*"
        self.total = 0
        self.total_matching = 0
        self.page = 0

    # ---------- 网络 ----------
    def fetch_page(self, cursor, num=100, retries=8):
        payload = {
            "appid": self.appid,
            "filter": self.filter_code,          # 2=最近更新（能翻到底）
            "languages": [self.lang] if self.lang != "all" else ["all"],
            "purchase_type": 1,                  # 1=全部购买类型
            "review_type": self.review_type,     # 0=全部 1=仅推荐 2=仅不推荐
            "num_per_page": num,
            "cursor": cursor,
            "filter_offtopic_activity": False,
        }
        url = API + "?" + urllib.parse.urlencode(
            {"input_json": json.dumps(payload, ensure_ascii=False)})
        last = None
        for attempt in range(retries):
            try:
                req = urllib.request.Request(
                    url, headers={"User-Agent": UA, "Accept": "application/json"})
                with self.opener.open(req, timeout=40) as resp:
                    body = json.load(resp)
                r = body.get("response", {})
                return r.get("reviews", []), r.get("cursor"), r.get("total_matching", 0)
            except urllib.error.HTTPError as e:
                last = f"HTTP {e.code}"
                if e.code == 429:
                    wait = min(60, 5 * (2 ** attempt)) + random.random() * 2
                    print(f"  [429] 限速，等待 {wait:.0f}s 后重试 ({attempt + 1}/{retries})",
                          flush=True)
                    time.sleep(wait)
                    continue
                print(f"  [{last}] {attempt + 1}/{retries}", flush=True)
                time.sleep(3)
            except Exception as e:                    # 网络中断/JSON 解析失败
                last = f"{type(e).__name__}: {e}"
                print(f"  [ERR] {last} ({attempt + 1}/{retries})", flush=True)
                time.sleep(4)
        raise RuntimeError(f"连续 {retries} 次失败，最后一次错误：{last}；"
                           "请检查网络/代理，或换 --proxy 节点")

    # ---------- 断点 ----------
    def load_state(self):
        cur_file = cursor_path(self.out)
        if os.path.exists(cur_file):
            try:
                self.cursor = (open(cur_file, encoding="utf-8").read().strip() or "*")
            except OSError:
                self.cursor = "*"
        if os.path.exists(self.out):
            try:
                with open(self.out, encoding="utf-8-sig", newline="") as f:
                    for row in csv.DictReader(f):
                        rid = row.get("recommendationid", "")
                        if rid:
                            self.done.add(rid)
            except OSError:
                pass
        self.total = len(self.done)

    def save_cursor(self, cursor):
        tmp = cursor_path(self.out) + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(cursor)
        os.replace(tmp, cursor_path(self.out))   # 原子写，断电不会写坏

    # ---------- 主循环 ----------
    def run(self, target=1500, max_pages=0, max_stale_pages=3):
        os.makedirs(os.path.dirname(os.path.abspath(self.out)) or ".", exist_ok=True)
        self.load_state()
        print(f"已有 {self.total} 条，cursor={self.cursor[:16]}…，"
              f"目标 {target or '全量'} 条", flush=True)

        new_file = not os.path.exists(self.out)
        f = open(self.out, "a", encoding="utf-8-sig", newline="")
        writer = csv.DictWriter(f, fieldnames=FIELDS)
        if new_file:
            writer.writeheader()

        stale = 0
        try:
            while target <= 0 or self.total < target:
                self.page += 1
                if max_pages and self.page > max_pages:
                    print(f"达到页数上限 {max_pages}，停止（重跑可继续）", flush=True)
                    break
                reviews, nxt, tm = self.fetch_page(self.cursor)
                self.total_matching = tm or self.total_matching
                added = 0
                for rev in reviews:
                    rid = str(rev.get("recommendationid", "") or "")
                    if not rid or rid in self.done:
                        continue
                    author = rev.get("author") or {}
                    playtime = author.get("playtime_at_review")
                    if playtime is None:
                        playtime = author.get("playtime_forever", 0)
                    if playtime is not None and playtime < self.min_playtime:
                        continue
                    ts = rev.get("timestamp_created", 0) or 0
                    writer.writerow({
                        "recommendationid": rid,
                        "game_appid": self.appid,
                        "language": rev.get("language", ""),
                        "voted_up": "推荐" if rev.get("voted_up") else "不推荐",
                        "playtime_min": playtime or 0,
                        "playtime_hours": round((playtime or 0) / 60, 1),
                        "timestamp_created": ts,
                        "date": format_date(ts),
                        "votes_up": rev.get("votes_up", 0),
                        "votes_funny": rev.get("votes_funny", 0),
                        "weighted_vote_score": rev.get("weighted_vote_score", 0),
                        "steam_purchase": "是" if rev.get("steam_purchase") else "否",
                        "review": (rev.get("review") or "").replace("\r", " ").replace("\n", " "),
                    })
                    self.done.add(rid)
                    added += 1
                    self.total += 1
                    if target > 0 and self.total >= target:
                        break
                f.flush()
                print(f"页 {self.page}: 本页 {len(reviews)} 条，新增 {added} 条，"
                      f"累计 {self.total} 条 / 接口匹配总量 {self.total_matching}", flush=True)

                if not reviews:
                    stale += 1
                    if stale >= max_stale_pages:
                        print("连续空页，认为已翻到底", flush=True)
                        break
                elif added == 0:
                    stale += 1
                    if stale >= max_stale_pages:
                        print("连续若干页无新增（可能全是已抓/被过滤），停止", flush=True)
                        break
                else:
                    stale = 0
                if not nxt or nxt == self.cursor:
                    print("cursor 不再前进，抓取结束", flush=True)
                    break
                # 先把游标落盘，再判断是否达标：这样下次重跑不会重复请求同一页
                self.cursor = nxt
                self.save_cursor(nxt)
                if target > 0 and self.total >= target:
                    break
                time.sleep(random.uniform(self.sleep_min, self.sleep_max))
        finally:
            f.close()
        print(f"完成：共 {self.total} 条 -> {self.out}", flush=True)
        return self.total


def main():
    ap = argparse.ArgumentParser(description="Steam 评论抓取（IUserReviewsService 新接口）")
    ap.add_argument("--appid", type=int, required=True, help="游戏 AppID")
    ap.add_argument("--target", type=int, default=1500,
                    help="目标条数，0=一直翻到底（默认 1500）")
    ap.add_argument("--lang", default="schinese", help="schinese / english / all")
    ap.add_argument("--out", default="data/reviews.csv", help="输出 CSV")
    ap.add_argument("--filter", type=int, default=2, help="2=最近更新（默认，能翻到底） 1=最有用")
    ap.add_argument("--review-type", type=int, default=0, help="0=全部 1=仅推荐 2=仅不推荐")
    ap.add_argument("--min-playtime", type=int, default=30,
                    help="最低评论时游戏时长（分钟），默认 30，过滤秒评；0=不过滤")
    ap.add_argument("--proxy", default="", help="HTTP(S) 代理，如 http://127.0.0.1:7890")
    ap.add_argument("--sleep-min", type=float, default=0.6)
    ap.add_argument("--sleep-max", type=float, default=1.4)
    ap.add_argument("--max-pages", type=int, default=0, help="最多抓多少页，0=不限")
    args = ap.parse_args()

    s = SteamScraper(
        appid=args.appid, out=args.out, lang=args.lang, filter_code=args.filter,
        review_type=args.review_type, min_playtime=args.min_playtime,
        proxy=args.proxy or None, sleep_min=args.sleep_min, sleep_max=args.sleep_max)
    try:
        s.run(target=args.target, max_pages=args.max_pages)
    except KeyboardInterrupt:
        print(f"\n已中断，已抓 {s.total} 条保存在 {args.out}；重跑同一命令会续抓",
              flush=True)
        sys.exit(130)


if __name__ == "__main__":
    main()
