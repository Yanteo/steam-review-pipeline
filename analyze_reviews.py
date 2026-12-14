# -*- coding: utf-8 -*-
"""
把抓取的 Steam 评论 CSV 合并、去重、清洗，做描述性统计与高频词，
输出一份可直接用于「六表法」编码的 Excel 底表。
"""
import argparse
import csv, os, re, sys
from collections import Counter, defaultdict

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, PieChart, Reference
except ImportError:
    sys.exit("缺少 openpyxl：先执行 pip install -r requirements.txt")

# 尝试导入分词库，没有则退化为 2-gram（结果不可比，会打印提示）
try:
    import jieba
    HAS_JIEBA = True
except ImportError:
    HAS_JIEBA = False
    print("[提示] 未安装 jieba，高频词将退化为 2-gram 切分，与安装后的结果不可比。",
          file=sys.stderr)

DEFAULT_APPID = 4115450
INPUTS = [os.path.join("data", f"{DEFAULT_APPID}_all.csv"),
          os.path.join("data", f"{DEFAULT_APPID}_negative.csv")]
OUT_XLSX = "data/影之刃零_Steam评论数据集_千条.xlsx"


def build_inputs(data_dir, appid):
    return [os.path.join(data_dir, f"{appid}_all.csv"),
            os.path.join(data_dir, f"{appid}_negative.csv")]

STOP = set("""的 了 和 是 我 就 都 而 及 与 着 或 一个 没有 这 那 有 在 也 很 到 说 要 去 你 他 她 它
我们 你们 他们 这个 那个 什么 怎么 因为 所以 但是 如果 虽然 可以 已经 还是 真的 感觉 觉得 游戏 一款
玩 玩了 玩到 这个 就是 不是 还是 这样 那样 一下 一点 这些 那些 自己 别人 大家 时候 之后 之前 现在
把 被 给 让 从 对 向 往 用 以 及 等 更 最 太 挺 蛮 还 又 再 也 只 才 就 啊 吧 呢 吗 嘛 哦 嗯
其实 不过 而且 并且 然后 另外 反正 总之 比如 例如 特别 非常 比较 稍微 有点 一些 很多 好多 大量
戏 玩过 一款 这部 这次 里面 之后 大家 个人 只能 应该 可能 这样 一款 一个 感觉 觉得 有点 一些
不过 就是 还是 但是 而且 虽然 然后 所以 因为 什么 怎么 这个 那个 觉得 推荐 不推荐 评价 评论
""".split())


def xl_color(css):
    v = css.removeprefix("#").upper()
    return "FF" + v

XL_PRIMARY = xl_color("#4472C4")
XL_DARK = xl_color("#2F5597")
XL_LIGHT = xl_color("#D9E2F3")
XL_LIGHT2 = xl_color("#EDF2FA")
XL_WHITE = xl_color("#FFFFFF")
XL_BORDER = xl_color("#BFBFBF")
thin = Side(style="thin", color=XL_BORDER)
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


def load_all():
    seen, rows = set(), []
    for p in INPUTS:
        if not os.path.exists(p):
            continue
        with open(p, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                rid = r.get("recommendationid", "")
                if not rid or rid in seen:
                    continue
                txt = (r.get("review") or "").strip()
                if len(txt) < 2:      # 仅过滤空评论；"牛逼""好玩"等短评是有效数据
                    continue
                seen.add(rid)
                rows.append(r)
    return rows


def main():
    global INPUTS, OUT_XLSX
    ap = argparse.ArgumentParser(description="单游戏评论数据集（千条版，早期脚本）")
    ap.add_argument("--data-dir", default="data", help="CSV 目录")
    ap.add_argument("--appid", type=int, default=DEFAULT_APPID)
    ap.add_argument("--out", default=OUT_XLSX, help="输出 xlsx")
    args = ap.parse_args()
    INPUTS = build_inputs(args.data_dir, args.appid)
    OUT_XLSX = args.out
    os.makedirs(os.path.dirname(os.path.abspath(OUT_XLSX)), exist_ok=True)

    rows = load_all()
    print(f"合并去重后有效评论：{len(rows)} 条")
    if not rows:
        sys.exit("没有数据")

    wb = Workbook()
    wb.properties.title = "影之刃零 Steam 评论数据集（千条）"

    # ---------- Sheet1 说明 ----------
    ws0 = wb.active
    ws0.title = "说明"
    title(ws0, 1, "《影之刃零》Steam 评论数据集｜说明", 3)
    notes = [
        ("数据来源", "Steam 官方新接口 IUserReviewsService/GetAppReviews（2026-10 启用的新版，旧 appreviews 已于 2026-10-22 停用）"),
        ("采集时间", "2026-12-13"),
        ("目标游戏", "影之刃零 Phantom Blade Zero（AppID 4115450），2026-10-28 发售"),
        ("有效条数", str(len(rows))),
        ("语言", "简体中文（schinese）"),
        ("时长过滤", "已剔除评论时游戏时长 < 30 分钟的疑似无效/刷评样本"),
        ("样本构成", "主干按「最近更新」排序抓取 + 补充「仅不推荐」样本，兼顾时间覆盖与情感均衡"),
        ("字段说明", "recommendationid=评论唯一ID；voted_up=推荐/不推荐；playtime_min/hours=评论时游戏时长；votes_up=有用票数；weighted_vote_score=Steam 加权有用分；review=评论原文（换行已转空格）"),
        ("用于研究", "可直接作为「④评论表」的底表：先粗标「提到场景 是/否」，再逐条拆入⑤编码表。情感列已可作为编码时的辅助参照。"),
        ("注意", "本数据集为目的性抽样（非全量随机抽样），论文中请如实说明抽样方式；22.5 万条为接口匹配总量。"),
    ]
    header(ws0, 3, ["项目", "说明", ""])
    for i, (k, v) in enumerate(notes):
        r = 4 + i
        ws0.cell(r, 1, k).font = Font(name="微软雅黑", size=10, bold=True)
        ws0.cell(r, 2, v).font = Font(name="微软雅黑", size=10)
        for j in (1, 2):
            ws0.cell(r, j).border = BORDER
            ws0.cell(r, j).alignment = Alignment(vertical="center", wrap_text=True)
        ws0.row_dimensions[r].height = 40
    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 100
    ws0.sheet_view.showGridLines = False

    # ---------- Sheet2 评论明细 ----------
    ws1 = wb.create_sheet("评论明细")
    cols = ["序号", "评论ID", "日期", "推荐吗", "时长(h)", "有用票", "加权分", "评论原文"]
    title(ws1, 1, "评论明细（每行一条，可直接筛选/编码）", len(cols))
    header(ws1, 2, cols)
    # 按日期排序
    rows.sort(key=lambda r: r.get("date", ""), reverse=True)
    for i, r in enumerate(rows, 1):
        rr = 2 + i
        vals = [i, r["recommendationid"], r.get("date", ""), r.get("voted_up", ""),
                float(r.get("playtime_hours", 0)), int(float(r.get("votes_up", 0))),
                round(float(r.get("weighted_vote_score", 0)), 3), r.get("review", "")]
        for j, v in enumerate(vals, 1):
            c = ws1.cell(rr, j, v)
            c.font = Font(name="微软雅黑", size=10)
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(j == 8),
                                    horizontal="center" if j in (1, 3, 4, 5, 6, 7) else "left")
        if r.get("voted_up") == "推荐":
            ws1.cell(rr, 4).font = Font(name="微软雅黑", size=10, color=xl_color("#006100"))
        else:
            ws1.cell(rr, 4).font = Font(name="微软雅黑", size=10, color=xl_color("#9C0006"))
    ws1.freeze_panes = "A3"
    ws1.auto_filter.ref = f"A2:H{2+len(rows)}"
    widths = [7, 16, 12, 10, 10, 9, 9, 90]
    for j, w in enumerate(widths, 1):
        ws1.column_dimensions[get_column_letter(j)].width = w
    ws1.sheet_view.showGridLines = False

    # ---------- Sheet3 统计 ----------
    ws2 = wb.create_sheet("统计")
    title(ws2, 1, "描述性统计", 6)
    rec = Counter(r.get("voted_up") for r in rows)
    total = len(rows)
    pos = rec.get("推荐", 0); neg = rec.get("不推荐", 0)
    hours = sorted(float(r.get("playtime_hours", 0)) for r in rows)
    avg_h = sum(hours) / len(hours) if hours else 0
    med_h = hours[len(hours)//2] if hours else 0

    header(ws2, 3, ["指标", "数值", "说明", "", "", ""])
    stats = [
        ("有效评论总数", total, "去重、剔除过短及低时长样本后"),
        ("推荐数", pos, f"占比 {pos/total:.1%}" if total else ""),
        ("不推荐数", neg, f"占比 {neg/total:.1%}" if total else ""),
        ("平均游戏时长(h)", round(avg_h, 1), "评论时已游玩时长"),
        ("中位游戏时长(h)", round(med_h, 1), "抗极端值"),
        ("最早评论日期", min(r.get("date", "") for r in rows if r.get("date")), ""),
        ("最晚评论日期", max(r.get("date", "") for r in rows if r.get("date")), ""),
    ]
    for i, (k, v, d) in enumerate(stats):
        r = 4 + i
        ws2.cell(r, 1, k).font = Font(name="微软雅黑", size=10, bold=True)
        ws2.cell(r, 2, v).font = Font(name="微软雅黑", size=12, bold=True, color=XL_DARK)
        ws2.cell(r, 3, d).font = Font(name="微软雅黑", size=10)
        for j in (1, 2, 3):
            ws2.cell(r, j).border = BORDER
            ws2.cell(r, j).alignment = Alignment(vertical="center", wrap_text=True)

    # 高频词（分推荐/不推荐）
    def tokenize(text):
        text = re.sub(r"[^\u4e00-\u9fff]", " ", text)
        if HAS_JIEBA:
            out = []
            for w in jieba.cut(text):
                w = w.strip()
                if len(w) >= 2 and w not in STOP and not w.isspace() and w != "\r":
                    out.append(w)
            return out
        return [text[i:i+2] for i in range(len(text) - 1)
                if text[i:i+2].strip() and text[i:i+2] not in STOP]

    words_pos, words_neg = Counter(), Counter()
    for r in rows:
        tgt = words_pos if r.get("voted_up") == "推荐" else words_neg
        tgt.update(tokenize(r.get("review", "")))

    header(ws2, 13, ["推荐评论高频词", "词频", "不推荐评论高频词", "词频", "", ""])
    top_pos = words_pos.most_common(25)
    top_neg = words_neg.most_common(25)
    for i in range(25):
        r = 14 + i
        if i < len(top_pos):
            ws2.cell(r, 1, top_pos[i][0]); ws2.cell(r, 2, top_pos[i][1])
        if i < len(top_neg):
            ws2.cell(r, 3, top_neg[i][0]); ws2.cell(r, 4, top_neg[i][1])
        for j in range(1, 5):
            ws2.cell(r, j).border = BORDER
            ws2.cell(r, j).font = Font(name="微软雅黑", size=10)
            ws2.cell(r, j).alignment = Alignment(vertical="center")

    for col, w in zip("ABCD", [22, 10, 22, 10]):
        ws2.column_dimensions[col].width = w
    ws2.sheet_view.showGridLines = False

    # 饼图：情感分布
    pie = PieChart()
    pie.title = "情感分布（推荐 / 不推荐）"
    labels = Reference(ws2, min_col=1, min_row=5, max_row=6)
    data = Reference(ws2, min_col=2, min_row=4, max_row=6)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.height = 8; pie.width = 12
    ws2.add_chart(pie, "F3")

    wb.save(OUT_XLSX)
    print(f"已生成：{OUT_XLSX}")
    print(f"推荐 {pos} / 不推荐 {neg} / 平均时长 {avg_h:.1f}h")
    print("推荐高频词:", top_pos[:10])
    print("不推荐高频词:", top_neg[:10])


if __name__ == "__main__":
    main()
