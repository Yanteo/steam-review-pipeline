# -*- coding: utf-8 -*-
"""
生成「清洗版」三款游戏 Steam 评论数据集：
- 说明：清洗规则与分级定义
- 有效评论（清洗后）：仅保留「有效」级，作为六表法编码底表
- 全部评论（含分级）：全量 + 质量等级，便于追溯
- 清洗统计：每款游戏清洗前后对比
- 高频词对比：基于有效评论
"""
import argparse
import csv, os, re, sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from quality_filter import grade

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

# 游戏元信息 -> 运行时可换数据目录
GAME_META = {
    "影之刃零": {"appid": 4115450, "note": "Phantom Blade Zero，2026-10-28 发售"},
    "黑神话悟空": {"appid": 2358720, "note": "Black Myth: Wukong，2024-08-20 发售"},
    "明末渊虚之羽": {"appid": 2277560, "note": "WUCHANG: Fallen Feathers，2025-07-24 发售"},
}

OUT_XLSX = "data/三款游戏_Steam评论数据集_清洗版.xlsx"


def build_games(data_dir):
    """按 <data-dir>/<appid>_all.csv + <appid>_negative.csv 约定拼路径。"""
    out = {}
    for name, meta in GAME_META.items():
        out[name] = {
            "appid": meta["appid"],
            "note": meta["note"],
            "files": [os.path.join(data_dir, f"{meta['appid']}_all.csv"),
                      os.path.join(data_dir, f"{meta['appid']}_negative.csv")],
        }
    return out


GAMES = build_games("data")

STOP = set("""的 了 和 是 我 就 都 而 及 与 着 或 一个 没有 这 那 有 在 也 很 到 说 要 去 你 他 她 它
我们 你们 他们 这个 那个 什么 怎么 因为 所以 但是 如果 虽然 可以 已经 还是 真的 感觉 觉得 游戏 一款
玩 玩了 玩到 就是 不是 这样 那样 一下 一点 这些 那些 自己 别人 大家 时候 之后 之前 现在
把 被 给 让 从 对 向 往 用 以 及 等 更 最 太 挺 蛮 还 又 再 也 只 才 就 啊 吧 呢 吗 嘛 哦 嗯
其实 不过 而且 并且 然后 另外 反正 总之 比如 例如 特别 非常 比较 稍微 有点 一些 很多 好多 大量
戏 玩过 这部 这次 里面 个人 只能 应该 可能 推荐 不推荐 评价 评论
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
    seen = set()
    data = {g: [] for g in GAMES}
    raw_count = Counter()
    for g, cfg in GAMES.items():
        for p in cfg["files"]:
            if not os.path.exists(p):
                continue
            with open(p, encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    rid = r.get("recommendationid", "")
                    if not rid or rid in seen:
                        continue
                    t = (r.get("review") or "").strip()
                    seen.add(rid)
                    raw_count[g] += 1
                    gr, why = grade(t)
                    r["_game"] = g
                    r["_grade"] = gr
                    r["_why"] = why
                    r["_len"] = len(t)
                    data[g].append(r)
    return data, raw_count


def stat_of(rows):
    rec = Counter(r.get("voted_up") for r in rows)
    total = len(rows)
    pos, neg = rec.get("推荐", 0), rec.get("不推荐", 0)
    hours = sorted(float(r.get("playtime_hours", 0)) for r in rows)
    dates = [r.get("date", "") for r in rows if r.get("date")]
    return {"total": total, "pos": pos, "neg": neg,
            "pos_rate": pos / total if total else 0,
            "avg_h": sum(hours) / len(hours) if hours else 0,
            "dmin": min(dates) if dates else "", "dmax": max(dates) if dates else ""}


def write_detail(wb, sheet_name, rows, title_text):
    ws = wb.create_sheet(sheet_name)
    cols = ["序号", "游戏", "质量", "判定依据", "评论ID", "日期", "推荐吗", "时长(h)", "有用票", "字数", "评论原文"]
    title(ws, 1, title_text, len(cols))
    header(ws, 2, cols)
    rows = sorted(rows, key=lambda r: (r.get("_game", ""), r.get("date", "")), reverse=True)
    for i, r in enumerate(rows, 1):
        rr = 2 + i
        vals = [i, r["_game"], r["_grade"], r["_why"], r["recommendationid"], r.get("date", ""),
                r.get("voted_up", ""), float(r.get("playtime_hours", 0)), int(float(r.get("votes_up", 0))),
                r["_len"], r.get("review", "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(rr, j, v)
            c.font = Font(name="微软雅黑", size=10)
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(j == 11),
                                    horizontal="center" if j in (1,2,3,5,6,7,8,9,10) else "left")
        ws.cell(rr, 7).font = Font(name="微软雅黑", size=10,
                                   color=xl_color("#006100") if r.get("voted_up") == "推荐" else xl_color("#9C0006"))
        if r["_grade"] != "有效":
            ws.cell(rr, 3).font = Font(name="微软雅黑", size=10, color=xl_color("#9C0006"))
    ws.freeze_panes = "E3"
    ws.auto_filter.ref = f"A2:K{2+len(rows)}"
    widths = [7, 14, 8, 14, 16, 12, 9, 9, 9, 7, 88]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.sheet_view.showGridLines = False
    return ws


def main():
    global GAMES, OUT_XLSX
    ap = argparse.ArgumentParser(description="生成三款游戏评论数据集（清洗版）")
    ap.add_argument("--data-dir", default="data", help="CSV 目录")
    ap.add_argument("--out", default=OUT_XLSX, help="输出 xlsx")
    args = ap.parse_args()
    GAMES = build_games(args.data_dir)
    OUT_XLSX = args.out
    os.makedirs(os.path.dirname(os.path.abspath(OUT_XLSX)), exist_ok=True)

    data, raw_count = load_all()
    valid = {g: [r for r in rows if r["_grade"] == "有效"] for g, rows in data.items()}
    all_rows = [r for rows in data.values() for r in rows]
    valid_rows = [r for rows in valid.values() for r in rows]
    print(f"全量 {len(all_rows)} 条 -> 有效 {len(valid_rows)} 条")
    for g in GAMES:
        c = Counter(r["_grade"] for r in data[g])
        print(f"  {g}: {raw_count[g]} -> 有效 {c['有效']} / 低信息 {c['低信息']} / 无效 {c['无效']}")

    wb = Workbook()
    wb.properties.title = "三款游戏 Steam 评论数据集（清洗版）"

    # Sheet1 说明
    ws0 = wb.active
    ws0.title = "说明"
    title(ws0, 1, "三款游戏 Steam 评论数据集（清洗版）｜说明", 3)
    notes = [
        ("数据来源", "Steam 官方新接口 IUserReviewsService/GetAppReviews（2026-10 启用；旧 appreviews 已停用）"),
        ("采集时间", "2026-12-13"),
        ("目标游戏", "；".join(f"{g}(AppID {cfg['appid']})" for g, cfg in GAMES.items())),
        ("清洗目的", "剔除纯标点/数字/表情、以及「好玩」「牛逼」「666」等无具体信息的短评，使每条评论都能支撑场景叙事与文化价值的主题编码。"),
        ("三级分类", "有效=含具体维度描述（场景/画面/战斗/剧情/文化等）或字数充足；低信息=泛泛情感短评（好玩/牛逼/还行等）；无效=纯标点、纯数字/字母/emoji、空评论。"),
        ("判定规则", "① 无中文字符→无效；② 去标点后命中泛泛短评词表→低信息；③ 含任一评价维度词→有效；④ 中文≤2字→低信息；⑤ 中文≤4字且无维度词→低信息；其余→有效。"),
        ("清洗结果", f"全量 {len(all_rows)} 条 → 有效 {len(valid_rows)} 条（剔除 {len(all_rows)-len(valid_rows)} 条低信息/无效评论）"),
        ("工作表用法", "「有效评论（清洗后）」= 推荐用于六表法编码的底表；「全部评论（含分级）」= 全量数据+质量等级，便于追溯与复核判定。"),
        ("字段说明", "质量=有效/低信息/无效；判定依据=命中的规则；其余字段同原数据集（游戏、评论ID、日期、推荐吗、时长、有用票、字数、评论原文）。"),
        ("抽样说明", "目的性抽样（主干按最近更新 + 补抓差评），非全量随机抽样，论文中请如实说明。"),
        ("复核建议", "自动分级为规则判定，建议对「有效」表中≤8字的短评做一次人工抽检（约5%），确认边界样本判定合理。"),
    ]
    header(ws0, 3, ["项目", "说明", ""])
    for i, (k, v) in enumerate(notes):
        r = 4 + i
        ws0.cell(r, 1, k).font = Font(name="微软雅黑", size=10, bold=True)
        ws0.cell(r, 2, v).font = Font(name="微软雅黑", size=10)
        for j in (1, 2):
            ws0.cell(r, j).border = BORDER
            ws0.cell(r, j).alignment = Alignment(vertical="center", wrap_text=True)
        ws0.row_dimensions[r].height = 44
    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 110
    ws0.sheet_view.showGridLines = False

    # Sheet2 有效评论
    write_detail(wb, "有效评论（清洗后）", valid_rows, f"有效评论（清洗后，共 {len(valid_rows)} 条，可直接作为④评论表底表）")
    # Sheet3 全部评论含分级
    write_detail(wb, "全部评论（含分级）", all_rows, f"全部评论（含质量分级，共 {len(all_rows)} 条，便于追溯）")

    # Sheet4 清洗统计
    ws3 = wb.create_sheet("清洗统计")
    title(ws3, 1, "清洗前后对比与各游戏统计（基于有效评论）", 9)
    header(ws3, 3, ["游戏", "清洗前", "有效", "低信息", "无效", "剔除率", "有效好评率", "平均时长(h)", "评论跨度"])
    stats = {g: stat_of(valid[g]) for g in GAMES}
    for i, g in enumerate(GAMES):
        r = 4 + i
        c = Counter(x["_grade"] for x in data[g])
        s = stats[g]
        vals = [g, raw_count[g], c["有效"], c["低信息"], c["无效"],
                round(1-c["有效"]/raw_count[g], 4) if raw_count[g] else 0,
                round(s["pos_rate"], 4), round(s["avg_h"], 1), f"{s['dmin']} ~ {s['dmax']}"]
        for j, v in enumerate(vals, 1):
            cell = ws3.cell(r, j, v)
            cell.font = Font(name="微软雅黑", size=10, bold=(j == 1))
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="left" if j == 9 else "center", vertical="center")
        ws3.cell(r, 6).number_format = "0.0%"
        ws3.cell(r, 7).number_format = "0.0%"
    r = 4 + len(GAMES)
    tot_raw = sum(raw_count.values()); tot_valid = len(valid_rows)
    allgrade = Counter(x["_grade"] for x in all_rows)
    vals = ["合计/平均", tot_raw, tot_valid, allgrade["低信息"], allgrade["无效"],
            round(1-tot_valid/tot_raw, 4),
            round(sum(stats[g]["pos"] for g in GAMES)/tot_valid, 4),
            round(sum(stats[g]["avg_h"]*stats[g]["total"] for g in GAMES)/tot_valid, 1), ""]
    for j, v in enumerate(vals, 1):
        cell = ws3.cell(r, j, v)
        cell.font = Font(name="微软雅黑", size=10, bold=True)
        cell.border = BORDER
        cell.fill = PatternFill("solid", fgColor=XL_LIGHT)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(r, 6).number_format = "0.0%"
    ws3.cell(r, 7).number_format = "0.0%"

    bar = BarChart()
    bar.title = "清洗前后评论量对比"
    bar.y_axis.title = "条数"
    d1 = Reference(ws3, min_col=2, max_col=3, min_row=3, max_row=3+len(GAMES))
    cats = Reference(ws3, min_col=1, min_row=4, max_row=3+len(GAMES))
    bar.add_data(d1, titles_from_data=True)
    bar.set_categories(cats)
    bar.height = 8; bar.width = 14
    ws3.add_chart(bar, "A10")
    for col, w in zip("ABCDEFGHI", [16, 11, 10, 11, 10, 11, 13, 14, 26]):
        ws3.column_dimensions[col].width = w
    ws3.sheet_view.showGridLines = False

    # Sheet5 高频词对比（有效评论）
    ws4 = wb.create_sheet("高频词对比")
    cols_names = []
    for g in GAMES:
        cols_names += [f"{g}·推荐", "词频", f"{g}·不推荐", "词频"]
    title(ws4, 1, "有效评论高频词对照（jieba 分词，去停用词）", len(cols_names))
    header(ws4, 3, cols_names)
    words = {}
    for g in GAMES:
        wp, wn = Counter(), Counter()
        for r in valid[g]:
            (wp if r.get("voted_up") == "推荐" else wn).update(tokenize(r.get("review", "")))
        words[g] = (wp.most_common(25), wn.most_common(25))
    for i in range(25):
        r = 4 + i
        col = 1
        for g in GAMES:
            tp, tn = words[g]
            if i < len(tp):
                ws4.cell(r, col, tp[i][0]); ws4.cell(r, col+1, tp[i][1])
            if i < len(tn):
                ws4.cell(r, col+2, tn[i][0]); ws4.cell(r, col+3, tn[i][1])
            for j in range(col, col+4):
                ws4.cell(r, j).border = BORDER
                ws4.cell(r, j).font = Font(name="微软雅黑", size=10)
            col += 4
    for col in range(1, 13):
        ws4.column_dimensions[get_column_letter(col)].width = 18 if col % 4 in (1,3) else 8
    ws4.sheet_view.showGridLines = False

    wb.save(OUT_XLSX)
    print(f"已生成：{OUT_XLSX}")
    for g in GAMES:
        tp, tn = words[g]
        print(f"{g}: 有效 {stats[g]['total']} 条 | 推荐高频 {[w for w,_ in tp[:6]]} | 不推荐高频 {[w for w,_ in tn[:6]]}")


if __name__ == "__main__":
    main()
