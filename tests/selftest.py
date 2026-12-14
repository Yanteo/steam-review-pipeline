# -*- coding: utf-8 -*-
"""端到端自检：不联网，验证 抓取断点 / 清洗 / 编码 / 三个 Excel 生成器。

    python tests/selftest.py

全部通过时退出码 0。CI 里也跑这一份。
"""
import os
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

PY = sys.executable
FAILS = []


def check(name, cond, detail=""):
    print(("  [OK] " if cond else "  [NG] ") + name + (f"  {detail}" if detail and not cond else ""))
    if not cond:
        FAILS.append(name)


def run(script, *args):
    cmd = [PY, os.path.join(ROOT, script)] + list(args)
    p = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if p.returncode != 0:
        print(p.stdout)
        print(p.stderr)
    return p


def test_quality_filter():
    print("1) quality_filter 三级分类")
    from quality_filter import grade
    cases = {
        "好玩": "低信息", "牛逼": "低信息", "666": "无效", "": "无效", "👍": "无效",
        "武器很帅": "有效", "战斗爽！": "有效", "武侠新巅峰": "有效",
        "小西天的雪原太震撼了": "有效", "闪退": "有效",
    }
    for text, want in cases.items():
        got, why = grade(text)
        check(f"grade({text!r}) == {want}", got == want, f"实际 {got} / {why}")


def test_scraper_resume(tmp):
    print("2) steam_scraper 断点续抓（本地伪造分页，不联网）")
    from steam_scraper import SteamScraper, cursor_path, format_date

    out = os.path.join(tmp, "scraper_out", "reviews.csv")
    s = SteamScraper(appid=4115450, out=out, min_playtime=30)
    pages = {
        "*": ([{"recommendationid": "1", "author": {"playtime_at_review": 120},
                "timestamp_created": 1767213000, "review": "画面很好", "voted_up": True,
                "language": "schinese", "votes_up": 3, "votes_funny": 0,
                "weighted_vote_score": "0.5", "steam_purchase": True},
               {"recommendationid": "2", "author": {"playtime_at_review": 5},
                "timestamp_created": 1767213000, "review": "秒评", "voted_up": True,
                "language": "schinese", "votes_up": 0, "votes_funny": 0,
                "weighted_vote_score": "0.1", "steam_purchase": True}], "CUR1", 500),
        "CUR1": ([{"recommendationid": "3", "author": {"playtime_at_review": 300},
                   "timestamp_created": 1767213000, "review": "战斗手感好", "voted_up": False,
                   "language": "schinese", "votes_up": 1, "votes_funny": 0,
                   "weighted_vote_score": "0.2", "steam_purchase": True}], "CUR2", 500),
    }
    seen_cursors = []

    def fake_fetch(cursor, num=100, retries=8):
        seen_cursors.append(cursor)
        return pages.get(cursor, ([], cursor, 500))

    s.fetch_page = fake_fetch
    s.run(target=2, max_pages=5)
    check("游标文件与读取路径一致", os.path.exists(cursor_path(out)),
          f"期望 {cursor_path(out)}")

    import csv as _csv
    with open(out, encoding="utf-8-sig", newline="") as fh:
        ids = {row["recommendationid"] for row in _csv.DictReader(fh)}
    check("min_playtime=30 过滤秒评", "2" not in ids and {"1", "3"} <= ids,
          f"实际 {sorted(ids)}")

    # 第二次运行应从 CUR2 续抓（说明游标既写了也读回来了）
    s2 = SteamScraper(appid=4115450, out=out, min_playtime=30)
    s2.fetch_page = fake_fetch
    seen_cursors.clear()
    s2.run(target=99, max_pages=1)
    check("重跑从上次游标续抓", seen_cursors[:1] == ["CUR2"],
          f"首次请求游标={seen_cursors[:1]}")
    # 时区：1767213000 = 2026-01-01 00:30 (+08) / 2025-12-31 16:30 UTC
    check("日期按 +08:00 计算", format_date(1767213000) == "2026-01-01",
          f"实际 {format_date(1767213000)}")


def test_engine_and_builders(tmp):
    print("3) 编码引擎 + 三个 Excel 生成器")
    data_dir = os.path.join(tmp, "data")
    p = run("tools/make_sample_data.py", "--out-dir", data_dir, "--per-game", "120")
    check("生成样本数据", p.returncode == 0)
    if p.returncode != 0:
        return

    from v8_engine import run as engine_run
    data = engine_run(data_dir)
    total_c = sum(len(v["comments"]) for v in data.values())
    total_e = sum(len(v["codes"]) for v in data.values())
    check("编码产出非空", total_e > 0, f"comments={total_c} codes={total_e}")
    mention = any(c["mention"] == "是" for v in data.values() for c in v["comments"])
    check("场景预筛命中", mention)
    strengths = {c["strength"] for v in data.values() for c in v["codes"]}
    check("强度覆盖 1-5 区间", strengths and min(strengths) >= 1 and max(strengths) <= 5,
          f"实际 {sorted(strengths)}")

    outs = {
        "build_v8": os.path.join(tmp, "v8.xlsx"),
        "build_clean": os.path.join(tmp, "clean.xlsx"),
        "analyze_multi": os.path.join(tmp, "multi.xlsx"),
        "analyze_reviews": os.path.join(tmp, "one.xlsx"),
    }
    for script, out in outs.items():
        p = run(f"{script}.py", "--data-dir", data_dir, "--out", out)
        check(f"{script}.py 运行成功", p.returncode == 0, p.stderr[-300:] if p.returncode else "")
        check(f"{script} 产物存在", os.path.exists(out))

    if os.path.exists(outs["build_v8"]):
        from openpyxl import load_workbook
        wb = load_workbook(outs["build_v8"])
        need = ["怎么用", "①游戏总表", "②场景表", "③符号表", "④评论表", "⑤编码表", "⑥结果表", "⑦自动明细", "⑧结论"]
        check("v8 工作簿 9 张表齐全", all(n in wb.sheetnames for n in need),
              f"实际 {wb.sheetnames}")
        ws6 = wb["⑥结果表"]
        formulas = sum(1 for row in ws6.iter_rows() for c in row
                       if isinstance(c.value, str) and c.value.startswith("="))
        check("⑥结果表含公式", formulas >= 10, f"公式数 {formulas}")
        ws4 = wb["④评论表"]
        check("④评论表行数 > 0", ws4.max_row > 4, f"max_row={ws4.max_row}")
        ws5 = wb["⑤编码表"]
        check("⑤编码表行数 > 0", ws5.max_row > 4, f"max_row={ws5.max_row}")


def main():
    tmp = os.path.join(ROOT, "build", "selftest")
    if os.path.isdir(tmp):
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(tmp, exist_ok=True)
    print(f"工作目录：{tmp}\n")
    test_quality_filter()
    test_scraper_resume(tmp)
    test_engine_and_builders(tmp)
    print()
    if FAILS:
        print(f"失败 {len(FAILS)} 项：" + "、".join(FAILS))
        return 1
    print("全部自检通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
