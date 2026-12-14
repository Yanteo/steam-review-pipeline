# -*- coding: utf-8 -*-
"""
把三款游戏的 Steam 评论 CSV 合并、去重、清洗，
生成一份「三款游戏对比数据集」Excel：说明 / 评论明细 / 分游戏统计 / 高频词对比 / 每款游戏单独统计。
"""
import argparse
import csv, os, re, sys
from collections import Counter

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference
except ImportError:
    sys.exit("缺少 openpyxl：先执行 pip install -r requirements.txt")

try:
    import jieba
    HAS_JIEBA = True
except ImportError:
    HAS_JIEBA = False
    print("[提示] 未安装 jieba，高频词将退化为 2-gram 切分，与安装后的结果不可比。",
          file=sys.stderr)

# ============ 配置 ============
GAME_META = {
    "影之刃零": {"appid": 4115450, "note": "Phantom Blade Zero，2026-10-28 发售"},
    "黑神话悟空": {"appid": 2358720, "note": "Black Myth: Wukong，2024-08-20 发售"},
    "明末渊虚之羽": {"appid": 2277560, "note": "WUCHANG: Fallen Feathers，2025-07-24 发售"},
}


def build_games(data_dir):
    return {name: {"appid": meta["appid"], "note": meta["note"],
                   "files": [os.path.join(data_dir, f"{meta['appid']}_all.csv"),
                             os.path.join(data_dir, f"{meta['appid']}_negative.csv")]}
            for name, meta in GAME_META.items()}


GAMES = build_games("data")
OUT_XLSX = "data/三款游戏_Steam评论数据集.xlsx"

STOP = set("""的 了 和 是 我 就 都 而 及 与 着 或 一个 没有 这 那 有 在 也 很 到 说 要 去 你 他 她 它
我们 你们 他们 这个 那个 什么 怎么 因为 所以 但是 如果 虽然 可以 已经 还是 真的 感觉 觉得 游戏 一款
玩 玩了 玩到 就是 不是 这样 那样 一下 一点 这些 那些 自己 别人 大家 时候 之后 之前 现在
把 被 给 让 从 对 向 往 用 以 及 等 更 最 太 挺 蛮 还 又 再 也 只 才 就 啊 吧 呢 吗 嘛 哦 嗯
其实 不过 而且 并且 然后 另外 反正 总之 比如 例如 特别 非常 比较 稍微 有点 一些 很多 好多 大量
戏 玩过 这部 这次 里面 个人 只能 应该 可能 推荐 不推荐 评价 评论 还是 但是 而且 虽然 虽然
""".split())


def xl_color(css):
    return "FF" + css.removeprefix("#").upper()


XL_PRIMARY = xl_color("#4472C4")
XL_DARK = xl_color("#2F5597")
XL_LIGHT = xl_color("#D9E2F3")
XL_WHITE = xl_color("#FFFFFF")
thin = Side(style="thin", color=xl_color("#BFBFBF"))
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def title(ws, row, text, ncol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=14, bold=True, color=XL_WHITE)
    c.fill = PatternFill("solid", fgColor=XL_DARK)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 28


def header(ws, row, cols):
    for j, h in enumerate(cols, 1):
        c = ws.cell(row, j, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=XL_WHITE)
        c.fill = PatternFill("solid", fgColor=XL_PRIMARY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 24


def tokenize(text):
    text = re.sub(r"[^\u4e00-\u9fff]", " ", text)
    if HAS_JIEBA:
        return [w.strip() for w in jieba.cut(text)
                if len(w.strip()) >= 2 and w.strip() not in STOP and not w.strip().isspace()]
    return [text[i:i+2] for i in range(len(text) - 1)
                if text[i:i+2].strip() and text[i:i+2] not in STOP]


def load_all():
    """返回 {游戏名: [行...]}，全局按 recommendationid 去重。"""
    seen = set()
    data = {g: [] for g in GAMES}
    for g, cfg in GAMES.items():
        for p in cfg["files"]:
            if not os.path.exists(p):
                continue
            with open(p, encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    rid = r.get("recommendationid", "")
                    if not rid or rid in seen:
                        continue
                    txt = (r.get("review") or "").strip()
                    if len(txt) < 2:
                        continue
                    seen.add(rid)
                    r["_game"] = g
                    data[g].append(r)
    return data


def stat_of(rows):
    rec = Counter(r.get("voted_up") for r in rows)
    total = len(rows)
    pos, neg = rec.get("推荐", 0), rec.get("不推荐", 0)
    hours = sorted(float(r.get("playtime_hours", 0)) for r in rows)
    dates = [r.get("date", "") for r in rows if r.get("date")]
    return {
        "total": total, "pos": pos, "neg": neg,
        "pos_rate": pos / total if total else 0,
        "avg_h": sum(hours) / len(hours) if hours else 0,
        "med_h": hours[len(hours)//2] if hours else 0,
        "dmin": min(dates) if dates else "", "dmax": max(dates) if dates else "",
    }


def main():
    global GAMES, OUT_XLSX
    ap = argparse.ArgumentParser(description="三款游戏评论对比数据集")
    ap.add_argument("--data-dir", default="data", help="CSV 目录")
    ap.add_argument("--out", default=OUT_XLSX, help="输出 xlsx")
    args = ap.parse_args()
    GAMES = build_games(args.data_dir)
    OUT_XLSX = args.out
    os.makedirs(os.path.dirname(os.path.abspath(OUT_XLSX)), exist_ok=True)

    data = load_all()
    all_rows = [r for rows in data.values() for r in rows]
    grand_total = len(all_rows)
    print(f"三款游戏合并去重后：{grand_total} 条")
    for g, rows in data.items():
        print(f"  {g}: {len(rows)} 条")
    if grand_total == 0:
        sys.exit("没有数据")

    wb = Workbook()
    wb.properties.title = "三款游戏 Steam 评论对比数据集"

    # ---------- Sheet1 说明 ----------
    ws0 = wb.active
    ws0.title = "说明"
    title(ws0, 1, "三款游戏 Steam 评论对比数据集｜说明", 3)
    notes = [
        ("数据来源", "Steam 官方新接口 IUserReviewsService/GetAppReviews（2026-10 启用；旧 appreviews 已停用）"),
        ("采集时间", "2026-12-13"),
        ("目标游戏", "；".join(f"{g}(AppID {cfg['appid']}，{cfg['note']})" for g, cfg in GAMES.items())),
        ("有效条数", f"合计 {grand_total} 条；" + "；".join(f"{g} {len(data[g])} 条" for g in GAMES)),
        ("语言", "简体中文（schinese）"),
        ("时长过滤", "已剔除评论时游戏时长 < 30 分钟的疑似无效/刷评样本"),
        ("样本构成", "主干按「最近更新」排序抓取 + 不推荐游戏补抓「仅不推荐」样本；明末本体好评率约 51%，无需额外补差评"),
        ("字段说明", "游戏=所属游戏；评论ID=Steam推荐ID；voted_up=推荐/不推荐；playtime_hours=评论时游戏时长；votes_up=有用票；weighted_vote_score=加权有用分；review=评论原文"),
        ("用于研究", "可作为各游戏「④评论表」底表：先粗标「提到场景 是/否」，再逐条拆入⑤编码表；三款游戏可直接对比。"),
        ("注意", "本数据集为目的性抽样（非全量随机抽样），论文中请如实说明抽样方式。"),
    ]
    header(ws0, 3, ["项目", "说明", ""])
    for i, (k, v) in enumerate(notes):
        r = 4 + i
        ws0.cell(r, 1, k).font = Font(name="微软雅黑", size=10, bold=True)
        ws0.cell(r, 2, v).font = Font(name="微软雅黑", size=10)
        for j in (1, 2):
            ws0.cell(r, j).border = BORDER
            ws0.cell(r, j).alignment = Alignment(vertical="center", wrap_text=True)
        ws0.row_dimensions[r].height = 42
    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 110
    ws0.sheet_view.showGridLines = False

    # ---------- Sheet2 评论明细 ----------
    ws1 = wb.create_sheet("评论明细")
    cols = ["序号", "游戏", "评论ID", "日期", "推荐吗", "时长(h)", "有用票", "加权分", "评论原文"]
    title(ws1, 1, "评论明细（三款游戏合并，每行一条，可筛选/编码）", len(cols))
    header(ws1, 2, cols)
    all_rows.sort(key=lambda r: (r.get("_game", ""), r.get("date", "")), reverse=True)
    for i, r in enumerate(all_rows, 1):
        rr = 2 + i
        vals = [i, r["_game"], r["recommendationid"], r.get("date", ""), r.get("voted_up", ""),
                float(r.get("playtime_hours", 0)), int(float(r.get("votes_up", 0))),
                round(float(r.get("weighted_vote_score", 0)), 3), r.get("review", "")]
        for j, v in enumerate(vals, 1):
            c = ws1.cell(rr, j, v)
            c.font = Font(name="微软雅黑", size=10)
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(j == 9),
                                    horizontal="center" if j in (1, 2, 3, 4, 5, 6, 7, 8) else "left")
        color = xl_color("#006100") if r.get("voted_up") == "推荐" else xl_color("#9C0006")
        ws1.cell(rr, 5).font = Font(name="微软雅黑", size=10, color=color)
    ws1.freeze_panes = "C3"
    ws1.auto_filter.ref = f"A2:I{2+len(all_rows)}"
    widths = [7, 14, 16, 12, 10, 10, 9, 9, 90]
    for j, w in enumerate(widths, 1):
        ws1.column_dimensions[get_column_letter(j)].width = w
    ws1.sheet_view.showGridLines = False

    # ---------- Sheet3 分游戏统计 ----------
    ws2 = wb.create_sheet("分游戏统计")
    title(ws2, 1, "三款游戏描述性统计与对比", 7)
    header(ws2, 3, ["游戏", "有效评论", "推荐数", "不推荐数", "好评率", "平均时长(h)", "评论时间跨度"])
    stats = {g: stat_of(data[g]) for g in GAMES}
    for i, g in enumerate(GAMES):
        r = 4 + i
        s = stats[g]
        vals = [g, s["total"], s["pos"], s["neg"], round(s["pos_rate"], 4),
                round(s["avg_h"], 1), f"{s['dmin']} ~ {s['dmax']}"]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            c.font = Font(name="微软雅黑", size=10, bold=(j == 1))
            c.border = BORDER
            c.alignment = Alignment(horizontal="center" if j != 7 else "left", vertical="center")
        ws2.cell(r, 5).number_format = "0.0%"
    # 合计行
    r = 4 + len(GAMES)
    ws2.cell(r, 1, "合计/平均").font = Font(name="微软雅黑", size=10, bold=True)
    ws2.cell(r, 2, sum(s["total"] for s in stats.values()))
    ws2.cell(r, 3, sum(s["pos"] for s in stats.values()))
    ws2.cell(r, 4, sum(s["neg"] for s in stats.values()))
    tot_pos = sum(s["pos"] for s in stats.values()); tot_all = sum(s["total"] for s in stats.values())
    ws2.cell(r, 5, round(tot_pos / tot_all if tot_all else 0, 4)).number_format = "0.0%"
    ws2.cell(r, 6, round(sum(s["avg_h"]*s["total"] for s in stats.values())/tot_all if tot_all else 0, 1))
    for j in range(1, 8):
        ws2.cell(r, j).border = BORDER
        ws2.cell(r, j).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(r, j).fill = PatternFill("solid", fgColor=XL_LIGHT)

    # 好评率柱状图
    bar = BarChart()
    bar.title = "三款游戏评论好评率对比"
    bar.y_axis.title = "好评率"
    bar.y_axis.numFmt = "0%"
    bar.y_axis.scaling.max = 1
    data_ref = Reference(ws2, min_col=5, min_row=3, max_row=3+len(GAMES))
    cats_ref = Reference(ws2, min_col=1, min_row=4, max_row=3+len(GAMES))
    bar.add_data(data_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.height = 8; bar.width = 14
    ws2.add_chart(bar, "A10")
    # 评论量柱状图
    bar2 = BarChart()
    bar2.title = "三款游戏有效评论量对比"
    bar2.y_axis.title = "条数"
    data_ref2 = Reference(ws2, min_col=2, min_row=3, max_row=3+len(GAMES))
    bar2.add_data(data_ref2, titles_from_data=True)
    bar2.set_categories(cats_ref)
    bar2.height = 8; bar2.width = 14
    ws2.add_chart(bar2, "I10")
    for col, w in zip("ABCDEFG", [16, 12, 12, 12, 12, 14, 26]):
        ws2.column_dimensions[col].width = w
    ws2.sheet_view.showGridLines = False

    # ---------- Sheet4 高频词对比 ----------
    ws3 = wb.create_sheet("高频词对比")
    title(ws3, 1, "各游戏推荐 / 不推荐评论高频词对照（jieba 分词，去停用词）", 8)
    col_names = []
    for g in GAMES:
        col_names += [f"{g}·推荐", "词频", f"{g}·不推荐", "词频"]
    header(ws3, 3, col_names)
    top_words = {}
    for g in GAMES:
        wp, wn = Counter(), Counter()
        for r in data[g]:
            tgt = wp if r.get("voted_up") == "推荐" else wn
            tgt.update(tokenize(r.get("review", "")))
        top_words[g] = (wp.most_common(25), wn.most_common(25))
    for i in range(25):
        r = 4 + i
        col = 1
        for g in GAMES:
            tp, tn = top_words[g]
            if i < len(tp):
                ws3.cell(r, col, tp[i][0]); ws3.cell(r, col+1, tp[i][1])
            if i < len(tn):
                ws3.cell(r, col+2, tn[i][0]); ws3.cell(r, col+3, tn[i][1])
            for j in range(col, col+4):
                ws3.cell(r, j).border = BORDER
                ws3.cell(r, j).font = Font(name="微软雅黑", size=10)
            col += 4
    for col in range(1, 13):
        ws3.column_dimensions[get_column_letter(col)].width = 18 if col % 4 in (1, 3) else 8
    ws3.sheet_view.showGridLines = False

    wb.save(OUT_XLSX)
    print(f"已生成：{OUT_XLSX}")
    for g in GAMES:
        s = stats[g]
        print(f"{g}: 推荐 {s['pos']} / 不推荐 {s['neg']} / 好评率 {s['pos_rate']:.1%} / 平均 {s['avg_h']:.1f}h")
        print(f"  推荐高频词: {[w for w,_ in top_words[g][0][:8]]}")
        print(f"  不推荐高频词: {[w for w,_ in top_words[g][1][:8]]}")


if __name__ == "__main__":
    main()
