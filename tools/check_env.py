# -*- coding: utf-8 -*-
"""环境自检：Python 版本、依赖、数据目录与 CSV 表头。

    python tools/check_env.py
    python tools/check_env.py --data-dir D:/reviews

退出码 0 = 可以跑；1 = 有阻塞问题。
"""
import argparse
import csv
import glob
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APPIDS = {4115450: "影之刃零", 2358720: "黑神话：悟空", 2277560: "明末：渊虚之羽"}
REQUIRED_COLS = ["recommendationid", "game_appid", "language", "voted_up",
                 "playtime_min", "playtime_hours", "timestamp_created", "date",
                 "votes_up", "votes_funny", "weighted_vote_score",
                 "steam_purchase", "review"]
BLOCKERS = []


def ok(msg):
    print(f"  [OK] {msg}")


def warn(msg):
    print(f"  [!!] {msg}")


def fail(msg):
    print(f"  [NG] {msg}")
    BLOCKERS.append(msg)


def check_python():
    print("1) Python")
    v = sys.version_info
    print(f"  解释器：{sys.executable}")
    print(f"  版本  ：{v.major}.{v.minor}.{v.micro}")
    if (v.major, v.minor) < (3, 10):
        fail("需要 Python ≥ 3.10（当前 %d.%d）" % (v.major, v.minor))
    else:
        ok("版本满足 ≥ 3.10")


def check_deps():
    print("2) 依赖")
    try:
        import openpyxl
        ok(f"openpyxl {openpyxl.__version__}")
    except ImportError:
        fail("缺 openpyxl：pip install -r requirements.txt")
    try:
        import jieba
        ok(f"jieba {getattr(jieba, '__version__', '?')}")
    except ImportError:
        warn("缺 jieba：高频词会退化为 2-gram，与论文里的词表不可比"
             "（pip install jieba 后可复现）")


def count_rows(path):
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            return sum(1 for _ in csv.DictReader(f))
    except Exception:
        return -1


def check_data(data_dir):
    print(f"3) 数据目录：{os.path.abspath(data_dir)}")
    if not os.path.isdir(data_dir):
        warn("目录不存在，将按空数据处理（可用 --sample 生成样本）")
        return
    total = 0
    for appid, name in APPIDS.items():
        for suffix in ("all", "negative"):
            path = os.path.join(data_dir, f"{appid}_{suffix}.csv")
            if not os.path.exists(path):
                (warn if suffix == "all" else ok)(f"缺 {appid}_{suffix}.csv（{name}）"
                                                  if suffix == "all" else f"{appid}_negative.csv 可选，未提供")
                continue
            rows = count_rows(path)
            total += max(rows, 0)
            # 表头检查
            with open(path, encoding="utf-8-sig", newline="") as f:
                head = next(csv.reader(f), [])
            missing = [c for c in REQUIRED_COLS if c not in head]
            if missing:
                fail(f"{appid}_{suffix}.csv 缺列：{', '.join(missing)}")
            elif rows <= 0:
                warn(f"{appid}_{suffix}.csv 没有数据行")
            else:
                ok(f"{appid}_{suffix}.csv  {rows} 行，表头完整")
    if total == 0:
        warn("没有任何可用数据行：用 --sample 生成样本，或参考 data/README.md 放真实 CSV")
    else:
        print(f"  合计 {total} 行")


def check_products():
    print("4) 脚本完整性")
    need = ["steam_scraper.py", "quality_filter.py", "v8_engine.py", "v8_config.py",
            "build_v8.py", "build_clean.py", "analyze_multi.py", "analyze_reviews.py"]
    missing = [n for n in need if not os.path.exists(os.path.join(ROOT, n))]
    if missing:
        fail("缺脚本：" + ", ".join(missing))
    else:
        ok(f"8 个脚本齐全（工作目录 {ROOT}）")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", default="data")
    args = ap.parse_args()

    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    print("=" * 62)
    print("环境检查")
    print("=" * 62)
    check_python()
    check_deps()
    check_data(args.data_dir)
    check_products()
    print("-" * 62)
    if BLOCKERS:
        print(f"有 {len(BLOCKERS)} 个阻塞问题，见上面的 [NG] 行")
        return 1
    print("可以开跑：python tools/run_all.py" +
          ("" if glob.glob(os.path.join(args.data_dir, "*_all.csv")) else " --sample"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
