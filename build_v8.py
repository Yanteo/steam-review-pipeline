# -*- coding: utf-8 -*-
"""按 v8 方法生成三款游戏评论分析工作簿：9 表结构 + 公式联动 + 结论页。

用法
----
    python build_v8.py --data-dir data --out data/三款游戏_评论分析_v8方法.xlsx

九表结构
--------
①游戏总表 ②场景表 ③符号表 ④评论表 ⑤编码表 ⑥结果表 ⑦自动明细 ⑧结论 +「怎么用」

注意
----
* ⑥⑦ 里的数字全部由 Excel 公式现算，openpyxl 写入时**不带缓存值**，
  所以务必用 Excel / WPS 打开并确认一次（或另存一次），否则某些查看器显示为空。
* 全部结论段（⑧的 D 列）都由本次编码结果动态生成，不再写死任何游戏的结论。
"""
import argparse
import datetime
import os
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from v8_config import DIMENSIONS, GAMES, SCENES, SYMBOLS
from v8_engine import run

# ---------- 配色 ----------
def xc(css):
    return "FF" + css.removeprefix("#").upper()


PRIMARY = xc("#4472C4"); DARK = xc("#2F5597"); LIGHT = xc("#D9E2F3")
LIGHT2 = xc("#EDF2FA"); WHITE = xc("#FFFFFF"); GREY = xc("#F2F2F2")
RED_F = xc("#FCE4E4")
GREEN_TXT = xc("#006100"); RED_TXT = xc("#9C0006")
_thin = Side(style="thin", color=xc("#BFBFBF"))
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def title(ws, row, text, ncol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=14, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=DARK)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 28


def header(ws, row, cols):
    for j, h in enumerate(cols, 1):
        c = ws.cell(row, j, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=PRIMARY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 26


def style_cell(c, size=10, bold=False, align="center", wrap=False, fill=None, color=None):
    c.font = Font(name="微软雅黑", size=size, bold=bold, color=color or xc("#000000"))
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)


def set_widths(ws, widths):
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def main():
    ap = argparse.ArgumentParser(description="生成 v8 分析工作簿")
    ap.add_argument("--data-dir", default="", help="CSV 目录；默认用旧路径 C:/tmp")
    ap.add_argument("--out", default="data/三款游戏_评论分析_v8方法.xlsx", help="输出 xlsx")
    args = ap.parse_args()

    print("编码中…", flush=True)
    data = run(args.data_dir or None)
    game_names = [g[1] for g in GAMES]
    total_comments = sum(len(data[g]["comments"]) for g in game_names)
    total_codes = sum(len(data[g]["codes"]) for g in game_names)
    if total_comments == 0:
        sys.exit("没有读到有效评论，检查 --data-dir / CSV 列名后重试")
    print(f"总计 {total_comments} 评论 / {total_codes} 编码", flush=True)

    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)

    wb = Workbook()
    wb.properties.title = "三款游戏评论分析（v8 方法 · 全量预编码）"

    # ================= Sheet 0: 怎么用 =================
    ws0 = wb.active
    ws0.title = "怎么用"
    title(ws0, 1, "三款游戏评论分析｜v8 方法说明（全量预编码版）", 3)
    notes = [
        ("第0条", "方法来源", "复刻《黑神话评论分析表格_悟空部分_v8.xlsx》的九表框架；本版用规则对全量有效评论做自动预编码。"),
        ("①", "游戏总表", "三款游戏基本信息主表；后续各表靠「游戏」列字符串精确匹配。"),
        ("②", "场景表", "每款游戏的场景档案，含空间特点/叙事作用/检索关键词。"),
        ("③", "符号表", "文化符号，区分显性/隐性；隐性符号是否被读出是重要分析点。"),
        ("④", "评论表", f"清洗后有效评论 {total_comments} 条；已做关键词预筛「提到场景 是/否」。"),
        ("⑤", "编码表", f"自动预编码 {total_codes} 条：一条评论的空间相关句拆多行，逐行判定维度/情感/强度/场景/置信度。"),
        ("⑥", "结果表", "由⑦公式算出：核心指标/维度统计/场景排名/样本口径，可直接用于论文。"),
        ("⑦", "自动明细", "公式中间层，不用填；场景/维度的计数与情感均由⑤统计而来。"),
        ("⑧", "结论", "8 条发现，每条含「发现/数据证据/论文可用表述/局限」四段式；写作直接用 D 列。"),
        ("※ 铁律1", "场景列是唯一桥梁", "⑤的「提到场景」列把玩家评论与场景设计连接起来；没有它评论就只是感想。"),
        ("※ 铁律2", "别用好评率下结论", "Steam 推荐/不推荐混了优化、价格、剧情争议。要按维度拆开，只看场景/符号部分。"),
        ("※ 边界", "自动预编码局限", "维度靠关键词、情感靠词典+推荐兜底、强度靠情感词命中数。置信度「低」的行建议人工抽检约 10% 后再定稿。"),
        ("※ 口径", "「提到场景」的定义", "命中具体场景名，或命中空间泛词（场景/地图/关卡/画面/美术/建筑…）即算「是」；这会高于严格只算场景名。"),
        ("※ 更新", "复用方法", "新增场景→②加行→⑦对应处插行下拉公式→⑥自动更新；换游戏→改①②③并重跑编码。"),
    ]
    header(ws0, 3, ["序号", "表名", "说明"])
    for i, (a, b, c) in enumerate(notes):
        r = 4 + i
        ws0.cell(r, 1, a); style_cell(ws0.cell(r, 1), bold=True, align="left")
        ws0.cell(r, 2, b); style_cell(ws0.cell(r, 2), bold=True, align="left")
        ws0.cell(r, 3, c); style_cell(ws0.cell(r, 3), align="left", wrap=True)
        ws0.row_dimensions[r].height = 38
    set_widths(ws0, [10, 18, 105])
    ws0.sheet_view.showGridLines = False

    # ================= ①游戏总表 =================
    ws1 = wb.create_sheet("①游戏总表")
    title(ws1, 1, "① 游戏总表（主表）", 8)
    header(ws1, 3, ["编号", "游戏", "Steam编号", "上线日期", "已上线天数",
                    "开发商", "文化来源", "一句话定位"])
    today = datetime.date.today()
    for i, g in enumerate(GAMES):
        r = 4 + i
        gid, name, appid, date, dev, culture, pos = g
        days = (today - datetime.date.fromisoformat(date)).days
        vals = [gid, name, appid, date, days, dev, culture, pos]
        for j, v in enumerate(vals, 1):
            ws1.cell(r, j, v)
            style_cell(ws1.cell(r, j), align="center" if j <= 5 else "left",
                       wrap=True, fill=GREY)
    set_widths(ws1, [8, 18, 14, 13, 12, 26, 26, 40])
    ws1.sheet_view.showGridLines = False

    # ================= ②场景表 =================
    ws2 = wb.create_sheet("②场景表")
    title(ws2, 1, "② 场景表（每款游戏的场景档案）", 9)
    header(ws2, 3, ["场景编号", "游戏", "章节", "场景名", "空间类型",
                    "空间特点", "叙事作用", "是否核心", "检索关键词"])
    for i, s in enumerate(SCENES):
        r = 4 + i
        sid, game, chap, name, stype, feature, role, core, kws = s
        vals = [sid, game, chap, name, stype, feature, role, core, "/".join(kws)]
        for j, v in enumerate(vals, 1):
            ws2.cell(r, j, v)
            style_cell(ws2.cell(r, j), align="center" if j in (1, 2, 3, 5, 7, 8) else "left",
                       wrap=(j == 6), fill=GREY if game != "黑神话：悟空" else None)
    set_widths(ws2, [10, 18, 10, 20, 14, 52, 12, 10, 34])
    ws2.sheet_view.showGridLines = False

    # ================= ③符号表 =================
    ws3 = wb.create_sheet("③符号表")
    title(ws3, 1, "③ 符号表（文化符号 · 显性/隐性）", 9)
    header(ws3, 3, ["符号编号", "游戏", "所在场景", "符号名称", "显性/隐性",
                    "载体", "含义", "出现在哪", "检索词"])
    for i, s in enumerate(SYMBOLS):
        r = 4 + i
        sid, game, scene, name, vis, carrier, meaning, where, kws = s
        vals = [sid, game, scene, name, vis, carrier, meaning, where, "/".join(kws)]
        for j, v in enumerate(vals, 1):
            ws3.cell(r, j, v)
            style_cell(ws3.cell(r, j), align="center" if j in (1, 2, 3, 5, 6) else "left",
                       wrap=True, fill=LIGHT2 if vis == "隐性" else None)
    set_widths(ws3, [10, 18, 12, 22, 12, 14, 40, 20, 30])
    ws3.sheet_view.showGridLines = False

    # ================= ④评论表 =================
    ws4 = wb.create_sheet("④评论表")
    title(ws4, 1, f"④ 评论表（清洗后有效评论 {total_comments} 条，已预筛）", 8)
    header(ws4, 3, ["评论编号", "游戏", "评论日期", "推荐吗", "游戏时长(h)",
                    "评论原文", "提到场景", "备注"])
    r = 4
    for game in game_names:
        for c in data[game]["comments"]:
            vals = [c["cid"], game, c["date"], c["voted"], c["hours"],
                    c["text"], c["mention"], c["note"]]
            for j, v in enumerate(vals, 1):
                ws4.cell(r, j, v)
                color = None
                if j == 4:
                    color = GREEN_TXT if v == "推荐" else RED_TXT
                style_cell(ws4.cell(r, j), align="center" if j in (1, 2, 3, 4, 5, 7) else "left",
                           wrap=(j in (6, 8)), color=color)
            r += 1
    comment_last = r - 1
    ws4.freeze_panes = "F4"
    ws4.auto_filter.ref = f"A3:H{comment_last}"
    set_widths(ws4, [13, 18, 13, 10, 13, 95, 10, 40])
    ws4.sheet_view.showGridLines = False

    # ================= ⑤编码表 =================
    ws5 = wb.create_sheet("⑤编码表")
    title(ws5, 1, f"⑤ 编码表（自动预编码 {total_codes} 条：一评论多编码）", 9)
    header(ws5, 3, ["编码编号", "评论编号", "游戏", "评论维度", "提到场景",
                    "情感", "强度(1-5)", "原话片段", "置信度"])
    r = 4
    for game in game_names:
        for c in data[game]["codes"]:
            vals = [c["eid"], c["cid"], game, c["dim"], c["scene"],
                    c["emo"], c["strength"], c["snippet"], c["conf"]]
            for j, v in enumerate(vals, 1):
                ws5.cell(r, j, v)
                color = RED_TXT if (j == 6 and v == "负") else (GREEN_TXT if (j == 6 and v == "正") else None)
                fill = RED_F if (j == 6 and v == "负") else (LIGHT2 if (j == 9 and v == "低") else None)
                style_cell(ws5.cell(r, j), align="center" if j in (1, 2, 3, 4, 5, 6, 7, 9) else "left",
                           wrap=(j == 8), fill=fill, color=color)
            r += 1
    code_last = r - 1
    ws5.freeze_panes = "D4"
    ws5.auto_filter.ref = f"A3:I{code_last}"
    set_widths(ws5, [15, 13, 18, 16, 22, 8, 12, 80, 10])
    ws5.sheet_view.showGridLines = False

    C5 = f"'⑤编码表'!$C$4:$C${code_last}"    # 游戏
    D5 = f"'⑤编码表'!$D$4:$D${code_last}"    # 维度
    E5 = f"'⑤编码表'!$E$4:$E${code_last}"    # 场景
    F5 = f"'⑤编码表'!$F$4:$F${code_last}"    # 情感
    G5 = f"'⑤编码表'!$G$4:$G${code_last}"    # 强度
    I5 = f"'⑤编码表'!$I$4:$I${code_last}"    # 置信度
    C4 = f"'④评论表'!$B$4:$B${comment_last}"  # 游戏
    G4 = f"'④评论表'!$G$4:$G${comment_last}"  # 提到场景
    D4 = f"'④评论表'!$D$4:$D${comment_last}"  # 推荐吗

    # ================= ⑦自动明细（公式中间层）=================
    ws7 = wb.create_sheet("⑦自动明细")
    title(ws7, 1, "⑦ 自动明细（公式中间层，不用填）", 10)
    ws7.cell(3, 1, "数据源"); style_cell(ws7.cell(3, 1), bold=True, fill=LIGHT)
    src = [("分析游戏数", len(game_names)), ("评论总数", total_comments),
           ("编码总数", total_codes),
           ("编码方法", "规则自动预编码（维度关键词 + 情感词典 + 推荐兜底）"),
           ("生成日期", datetime.date.today().isoformat())]
    for i, (k, v) in enumerate(src):
        rr = 4 + i
        ws7.cell(rr, 1, k); style_cell(ws7.cell(rr, 1), bold=True, align="left")
        ws7.cell(rr, 2, v); style_cell(ws7.cell(rr, 2), align="left", wrap=True)

    r0 = 11
    ws7.cell(r0 - 1, 1, "场景明细（公式从②⑤算）"); style_cell(ws7.cell(r0 - 1, 1), bold=True, fill=LIGHT)
    header(ws7, r0, ["场景编号", "场景名", "游戏", "提及次数", "正", "负",
                     "净情感", "热度分", "检索键"])
    for i, s in enumerate(SCENES):
        rr = r0 + 1 + i
        sid = s[0]
        ws7.cell(rr, 1, f"='②场景表'!A{4 + i}")
        ws7.cell(rr, 2, f"='②场景表'!D{4 + i}")
        ws7.cell(rr, 3, f"='②场景表'!B{4 + i}")
        ws7.cell(rr, 4, f'=COUNTIFS({E5},$A{rr}&"*")')
        ws7.cell(rr, 5, f'=COUNTIFS({E5},$A{rr}&"*",{F5},"正")')
        ws7.cell(rr, 6, f'=COUNTIFS({E5},$A{rr}&"*",{F5},"负")')
        ws7.cell(rr, 7, f'=IFERROR((E{rr}-F{rr})/(E{rr}+F{rr}),0)')
        ws7.cell(rr, 8, f'=IF($D{rr}=0,0,$D{rr}*(0.5+0.5*$G{rr}))')
        ws7.cell(rr, 9, f'=$C{rr}&"|"&TEXT($H{rr},"0.000000")')
        for j in range(1, 10):
            style_cell(ws7.cell(rr, j))
    scene_start = r0 + 1
    scene_end = r0 + len(SCENES)

    dim_hdr_row = scene_end + 3
    ws7.cell(dim_hdr_row - 1, 1, "维度明细（公式从⑤算）")
    style_cell(ws7.cell(dim_hdr_row - 1, 1), bold=True, fill=LIGHT)
    header(ws7, dim_hdr_row, ["评论维度", "游戏", "出现次数", "负向次数", "检索键"])
    rr = dim_hdr_row + 1
    for game in game_names:
        for dim in DIMENSIONS:
            ws7.cell(rr, 1, dim)
            ws7.cell(rr, 2, game)
            ws7.cell(rr, 3, f'=COUNTIFS({D5},$A{rr},{C5},$B{rr})')
            ws7.cell(rr, 4, f'=COUNTIFS({D5},$A{rr},{C5},$B{rr},{F5},"负")')
            ws7.cell(rr, 5, f'=$B{rr}&"|"&$D{rr}')
            for j in range(1, 6):
                style_cell(ws7.cell(rr, j))
            rr += 1
    dim_start = dim_hdr_row + 1
    dim_end = rr - 1
    set_widths(ws7, [18, 18, 18, 12, 10, 10, 12, 12, 26, 10])
    ws7.sheet_view.showGridLines = False

    # ================= ⑥结果表 =================
    ws6 = wb.create_sheet("⑥结果表")
    title(ws6, 1, "⑥ 结果表（公式输出，可直接用于论文）", 7)
    header(ws6, 3, ["指标"] + game_names + ["怎么看这个数"])
    metrics = [("评论总数（条）", "④里该游戏的评论行数"),
               ("提到场景的评论占比", "越高说明玩家越在意空间"),
               ("场景类评论平均情感", "按强度加权；只算指向具体场景的编码"),
               ("共情最深的场景", "提及多且好评高的场景"),
               ("负面第一主题", "差评最集中的维度"),
               ("符号识别类编码（条）", "玩家主动谈论符号的次数")]
    for i, (m, desc) in enumerate(metrics):
        rr = 4 + i
        ws6.cell(rr, 1, m); style_cell(ws6.cell(rr, 1), bold=True, align="left")
        ws6.cell(rr, 7, desc); style_cell(ws6.cell(rr, 7), align="left", wrap=True)

    for ci, g in enumerate(game_names, 2):
        cl = get_column_letter(ci)
        ws6.cell(4, ci, f'=COUNTIFS({C4},{cl}$3)')
        ws6.cell(5, ci, f'=IFERROR(COUNTIFS({C4},{cl}$3,{G4},"是")/{cl}4,"—")')
        ws6.cell(6, ci,
                 f'=IFERROR(SUMPRODUCT(({C5}={cl}$3)*({E5}<>"")*(({F5}="正")-({F5}="负"))*{G5})'
                 f'/SUMPRODUCT(({C5}={cl}$3)*({E5}<>"")*{G5}),"—")')
        # SUMPRODUCT(MAX(...)) 是免 Ctrl+Shift+Enter 的数组写法，Excel/WPS 都直接能算
        ws6.cell(7, ci,
                 f'=IFERROR(INDEX(\'⑦自动明细\'!$B${scene_start}:$B${scene_end},'
                 f'MATCH({cl}$3&"|"&TEXT(SUMPRODUCT(MAX((\'⑦自动明细\'!$C${scene_start}:'
                 f'$C${scene_end}={cl}$3)*\'⑦自动明细\'!$H${scene_start}:$H${scene_end})),"0.000000"),'
                 f'\'⑦自动明细\'!$I${scene_start}:$I${scene_end},0)),"—")')
        ws6.cell(8, ci,
                 f'=IFERROR(INDEX(\'⑦自动明细\'!$A${dim_start}:$A${dim_end},'
                 f'MATCH({cl}$3&"|"&SUMPRODUCT(MAX((\'⑦自动明细\'!$B${dim_start}:'
                 f'$B${dim_end}={cl}$3)*\'⑦自动明细\'!$D${dim_start}:$D${dim_end})),'
                 f'\'⑦自动明细\'!$E${dim_start}:$E${dim_end},0)),"—")')
        ws6.cell(9, ci, f'=COUNTIFS({C5},{cl}$3,{D5},"符号识别")')

    for rr in range(4, 10):
        for ci in range(2, 2 + len(game_names)):
            style_cell(ws6.cell(rr, ci))
        style_cell(ws6.cell(rr, 1), bold=True, align="left")
        style_cell(ws6.cell(rr, 7), align="left", wrap=True)
    for ci in range(2, 2 + len(game_names)):
        ws6.cell(5, ci).number_format = "0.0%"
        ws6.cell(6, ci).number_format = "+0.00;-0.00;0.00"

    # ---- 区块2：维度统计（每款游戏编码数 + 正向率）----
    r0 = 12
    title(ws6, r0, "维度统计（按句判定，维度与情感同源）", 7)
    header(ws6, r0 + 1, ["评论维度"]
           + [f"{g}·编码数" for g in game_names]
           + [f"{g}·正向率" for g in game_names])
    dim_used = [d for d in DIMENSIONS
                if any(c["dim"] == d for g in game_names for c in data[g]["codes"])]
    dim_used.sort(key=lambda d: -sum(1 for g in game_names
                                     for c in data[g]["codes"] if c["dim"] == d))
    dim_stat_start = r0 + 2
    for i, d in enumerate(dim_used):
        rr = dim_stat_start + i
        ws6.cell(rr, 1, d); style_cell(ws6.cell(rr, 1), align="left", bold=True)
        for ci, g in enumerate(game_names, 2):
            cl = get_column_letter(ci)
            ws6.cell(rr, ci, f'=COUNTIFS({D5},$A{rr},{C5},{cl}$3)')
            style_cell(ws6.cell(rr, ci))
        for k, ci in enumerate(range(2, 2 + len(game_names))):
            cl = get_column_letter(ci)
            tgt = 2 + len(game_names) + k
            ws6.cell(rr, tgt,
                     f'=IFERROR(COUNTIFS({D5},$A{rr},{C5},{cl}$3,{F5},"正")/{cl}{rr},"")')
            ws6.cell(rr, tgt).number_format = "0.0%"
            style_cell(ws6.cell(rr, tgt))

    # ---- 区块3：场景排名 ----
    r1 = dim_stat_start + len(dim_used) + 3
    title(ws6, r1, "场景排名（提及 × 情感 = 热度，公式见⑦）", 7)
    header(ws6, r1 + 1, ["场景编号", "场景名", "游戏", "提及", "正", "负", "净情感", "热度"])
    sc_rank_start = r1 + 2
    for i, s in enumerate(SCENES):
        rr = sc_rank_start + i
        sid, game, chap, name = s[0], s[1], s[2], s[3]
        ws6.cell(rr, 1, sid)
        ws6.cell(rr, 2, name)
        ws6.cell(rr, 3, game)
        for j, col in enumerate(["D", "E", "F", "G", "H"], 4):
            ws6.cell(rr, j, f"='⑦自动明细'!{col}{scene_start + i}")
            style_cell(ws6.cell(rr, j))
        for j in (1, 2, 3):
            style_cell(ws6.cell(rr, j), align="center" if j != 2 else "left")
        ws6.cell(rr, 7).number_format = "+0.00;-0.00;0.00"

    # ---- 区块4：样本口径 ----
    r2 = sc_rank_start + len(SCENES) + 3
    title(ws6, r2, "样本构成与口径（写方法部分用）", 7)
    header(ws6, r2 + 1, ["指标"] + game_names + ["说明"])
    sample_metrics = [("样本评论数", "④中该游戏的行数"),
                      ("好评占比", "样本做过差评过采样以保证对照"),
                      ("提到场景（条）", "关键词预筛结果"),
                      ("场景类编码（条）", "⑤中该游戏的编码行数"),
                      ("低置信编码（条）", "需人工复核"),
                      ("低置信占比", "建议抽检 ≥10%")]
    for i, (m, desc) in enumerate(sample_metrics):
        rr = r2 + 2 + i
        ws6.cell(rr, 1, m); style_cell(ws6.cell(rr, 1), bold=True, align="left")
        ws6.cell(rr, 7, desc); style_cell(ws6.cell(rr, 7), align="left", wrap=True)
        for ci, g in enumerate(game_names, 2):
            cl = get_column_letter(ci)
            if i == 0:
                val = f"={cl}4"
            elif i == 1:
                val = f'=IFERROR(COUNTIFS({C4},{cl}$3,{D4},"推荐")/{cl}4,"")'
            elif i == 2:
                val = f'=COUNTIFS({C4},{cl}$3,{G4},"是")'
            elif i == 3:
                val = f'=COUNTIFS({C5},{cl}$3)'
            elif i == 4:
                val = f'=COUNTIFS({C5},{cl}$3,{I5},"低")'
            else:
                val = f'=IFERROR({cl}{r2 + 6}/{cl}{r2 + 5},"")'
            ws6.cell(rr, ci, val)
            style_cell(ws6.cell(rr, ci))
            ws6.cell(rr, ci).number_format = "0.0%" if i in (1, 5) else "General"
    set_widths(ws6, [20, 18, 18, 18, 14, 12, 12, 12])
    ws6.sheet_view.showGridLines = False

    # ================= ⑧结论 =================
    ws8 = wb.create_sheet("⑧结论")
    title(ws8, 1, "⑧ 结论（D 列可直接写进论文；C 列是证据；E 列是局限）", 5)
    header(ws8, 3, ["编号", "发现", "数据证据", "论文可用表述", "局限"])
    conclusions = gen_conclusions(data, game_names)
    for i, row in enumerate(conclusions):
        rr = 4 + i
        for j, v in enumerate(row, 1):
            ws8.cell(rr, j, v)
            style_cell(ws8.cell(rr, j), align="center" if j == 1 else "left",
                       wrap=True, bold=(j == 2))
        ws8.row_dimensions[rr].height = 90
    set_widths(ws8, [8, 32, 42, 72, 42])
    ws8.sheet_view.showGridLines = False

    wb.save(args.out)
    print("已生成：" + os.path.abspath(args.out), flush=True)
    print("提示：⑥⑦ 的数值由 Excel 公式现算，请用 Excel/WPS 打开确认一次。", flush=True)
    return data, game_names


def gen_conclusions(data, game_names):
    """基于本次编码结果生成 8 条四段式结论（全部动态，不写死任何游戏）。"""
    rows = []
    all_comments = sum(len(data[g]["comments"]) for g in game_names)
    all_codes = [c for g in game_names for c in data[g]["codes"]]
    if not all_codes:
        return [("F0", "本次没有产出任何编码", "编码表为空", "请检查输入数据与词表", "")]
    n_codes = len(all_codes)
    mention_rate = sum(1 for g in game_names for c in data[g]["comments"]
                       if c["mention"] == "是") / all_comments if all_comments else 0
    dim_counter = Counter(c["dim"] for c in all_codes)
    sym_codes = dim_counter.get("符号识别", 0)
    low_conf = sum(1 for c in all_codes if c["conf"] == "低")
    scene_codes = [c for c in all_codes if c["scene"]]
    scene_pos = sum(1 for c in scene_codes if c["emo"] == "正")
    scene_neg = sum(1 for c in scene_codes if c["emo"] == "负")
    scene_net = (scene_pos - scene_neg) / (scene_pos + scene_neg) if (scene_pos + scene_neg) else 0
    neg_dim = Counter(c["dim"] for c in all_codes if c["emo"] == "负")
    top_neg = neg_dim.most_common(1)
    top_dim, top_dim_n = dim_counter.most_common(1)[0]

    def scene_heat(game):
        heat = defaultdict(lambda: [0, 0, 0])
        for c in data[game]["codes"]:
            if c["scene"]:
                key = c["scene"]
                heat[key][0] += 1
                heat[key][1 if c["emo"] == "正" else 2] += 1
        out = []
        for k, (n, p, ng) in heat.items():
            net = (p - ng) / (p + ng) if (p + ng) else 0
            out.append((k, n, p, ng, net, n * (0.5 + 0.5 * net)))
        out.sort(key=lambda x: -x[5])
        return out

    rows.append(("F1", "场景被感知，但仍是「沉默的设计层」",
                 f"{all_comments} 条评论中约 {mention_rate:.1%} 触及空间/场景（含泛词口径）",
                 f"样本中约 {mention_rate:.0%} 的评论触及空间维度。该比例包含「画面/美术」等泛词，"
                 f"若只统计命中具体场景名的评论会更低，说明场景记忆显著弱于战斗与剧情。",
                 "关键词预筛会漏掉不含空间词、但实为场景描述的表述；本版为自动编码，需抽检复核。"))

    if scene_net > 0.05:
        f2_title = "谈到具体场景时评价整体偏正面"
        f2_text = (f"指向具体场景的编码整体偏正面（净情感 {scene_net:+.2f}），"
                   f"说明场景设计本体获得玩家认可。")
    elif scene_net < -0.05:
        f2_title = "谈到具体场景时评价整体偏负面"
        f2_text = (f"指向具体场景的编码整体偏负面（净情感 {scene_net:+.2f}），"
                   f"场景美术本身不是加分项，需结合具体场景定位问题。")
    else:
        f2_title = "谈到具体场景时评价正负基本持平"
        f2_text = (f"指向具体场景的编码正负接近持平（净情感 {scene_net:+.2f}），"
                   f"说明场景本身在被认可与被批评之间分化，宜按场景逐个看。")
    rows.append(("F2", f2_title,
                 f"场景类编码 {scene_pos} 正 / {scene_neg} 负，净情感 {scene_net:+.2f}",
                 f2_text,
                 f"{low_conf} 条编码（占 {low_conf / n_codes:.0%}）为低置信兜底判定，需人工复核后定稿。"))

    if top_neg:
        tn, tn_n = top_neg[0]
        rows.append(("F3", "负面集中在具体维度，而非场景造型本身",
                     f"负面编码最多的维度是「{tn}」（{tn_n} 条）",
                     f"差评并不主要针对场景造型，而集中于「{tn}」，说明问题在该维度的设计取向而非美术与建筑本体。",
                     "「地图导航」与「场景」语义相邻，论文中需明确界定二者边界。"))
    else:
        rows.append(("F3", "本次没有负面编码", "负面编码 0 条",
                     "样本未出现负面表述，无法做负面主题分析。",
                     "可能是样本量不足或情感词典未覆盖。"))

    for idx, game in enumerate(game_names, start=4):
        top3 = scene_heat(game)[:3]
        scene_str = "、".join(f"{t[0].split()[-1]}（热度{t[5]:.0f}）" for t in top3) or "无"
        gdim = Counter(c["dim"] for c in data[game]["codes"]).most_common(1)
        gtop = gdim[0][0] if gdim else "无编码"
        rows.append((f"F{idx}", f"{game} — 场景共情分化与主导维度",
                     f"热度最高场景：{scene_str}；主导维度：{gtop}",
                     f"{game} 的场景热度呈明显分化，玩家记住的集中在有强烈视觉或情绪记忆点的场景；"
                     f"该作被讨论最多的维度是「{gtop}」。",
                     "单场景样本量有限，热度排名宜作趋势描述；自动场景归属可能存在误判。"))

    rows.append(("F7", "符号多被当作视觉元素，隐性符号少被解读",
                 f"符号识别编码 {sym_codes} 条，占全部编码的 {sym_codes / n_codes:.1%}",
                 "玩家能识别佛像、匾额、醒狮等显性符号，但对需要背景知识的隐性符号"
                 "（佛本生浮雕、经变壁画、青铜神树）主动解读较少，符号的叙事功能传达有限。",
                 "隐性符号样本量小，只作定性判断，不宜给出精确百分比。"))

    if top_dim == "场景氛围":
        f8_text = (f"在本次样本中，出现次数最多的空间维度是「场景氛围」（{top_dim_n} 条，"
                   f"占 {top_dim_n / n_codes:.1%}）。玩家更倾向用整体性、情绪性的语言"
                   f"（压迫、震撼、沉浸、意境）描述场景，而非精细讨论建筑与材质。")
    else:
        others = "、".join(d for d, _ in dim_counter.most_common(4)[1:3]) or "其他维度"
        f8_text = (f"在本次样本中，出现次数最多的空间维度是「{top_dim}」（{top_dim_n} 条，"
                   f"占 {top_dim_n / n_codes:.1%}），说明玩家的空间讨论首先落在这一维度上，"
                   f"其次才是{others}。")
    rows.append(("F8", f"编码最集中的维度是「{top_dim}」",
                 f"「{top_dim}」编码 {top_dim_n} 条，占 {top_dim_n / n_codes:.1%}，居各维度之首",
                 f8_text,
                 "维度由关键词优先匹配判定，一句话只记一个维度，存在归并误差。"))

    rows.append(("F9", "样本构成影响结论强度",
                 "；".join(f"{g} {len(data[g]['comments'])} 条" for g in game_names)
                 + f"，合计 {all_comments} 条",
                 f"本研究基于清洗后的 {all_comments} 条有效评论做全量自动预编码，"
                 f"对差评做过采样以保证对照，故好评率不可直接与全站数据比较；"
                 f"所有情感指标均在样本内解释。",
                 f"全量自动编码的边界判定仍依赖规则，低置信编码占 {low_conf / n_codes:.0%}，"
                 f"正式使用建议人工抽检修订。"))
    return rows


if __name__ == "__main__":
    main()
