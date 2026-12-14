# -*- coding: utf-8 -*-
"""v8 自动预编码引擎：评论预筛 + 拆句编码（维度/情感/强度/场景/置信度）。

输入：`<data-dir>/<appid>_all.csv`、`<data-dir>/<appid>_negative.csv`
      （列名与 steam_scraper.py 输出一致）
输出：{游戏: {"comments": [...], "codes": [...]}}，交给 build_v8.py 落 Excel。
"""
import csv
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from quality_filter import grade
from v8_config import (GAMES, SCENES, SYMBOLS, DIMENSIONS, DIM_KEYWORDS,
                       SCENE_ALIASES, POS_WORDS, NEG_WORDS)

# ---------- 游戏 -> 编号 / appid ----------
GID = {g[1]: g[0] for g in GAMES}
APPID = {g[1]: g[2] for g in GAMES}

# 兼容旧布局：没有 --data-dir 时回落到这些路径（并在启动时告警）
LEGACY_INPUTS = {
    "黑神话：悟空": ["C:/tmp/wukong_all.csv", "C:/tmp/wukong_negative.csv"],
    "明末：渊虚之羽": ["C:/tmp/wuchang_all.csv", "C:/tmp/wuchang_negative.csv"],
    "影之刃零": ["C:/tmp/steam_all.csv", "C:/tmp/steam_negative.csv"],
}

# 空间泛词：命中即算「提到场景」，但没有具体场景名
SPACE_GENERIC = ["场景", "地图", "关卡", "视野", "地形", "空气墙", "引导", "画面", "美术",
                 "建筑", "空间", "探索", "氛围", "沉浸", "截图", "风景", "构图",
                 "场景设计", "地图设计"]

SPLIT_RE = re.compile(r"[。！？!?；;，,、\n\r]+")
DEGREE_WORDS = ["非常", "特别", "太", "超级", "巨", "极", "最", "真的", "确实", "完全", "绝对"]
NEG_PREFIX = "不没无别"

# ---------- 场景索引（按游戏隔离，避免「黑神话的评论命中影之刃零的场景」）----------
SID_GAME = {s[0]: s[1] for s in SCENES}


def _build_scene_index():
    per_game = {g[1]: {} for g in GAMES}
    for sid, game, chap, name, stype, feature, role, core, kws in SCENES:
        for kw in kws:
            per_game.setdefault(game, {}).setdefault(kw, (sid, name))
    for alias, sid in SCENE_ALIASES.items():
        game = SID_GAME.get(sid)
        if not game:
            continue
        name = next((s[3] for s in SCENES if s[0] == sid), sid)
        per_game.setdefault(game, {}).setdefault(alias, (sid, name))
    # 长词优先，避免「白蛇」先命中「白蛇馆」之类
    return {g: sorted(d.items(), key=lambda kv: -len(kv[0])) for g, d in per_game.items()}


SCENE_INDEX = _build_scene_index()

# ---------- 情感词典（去掉词表里误留的前导空格，英文按词边界匹配）----------
def _build_lexicon():
    pos, neg = [], []
    for w in POS_WORDS:
        w = (w or "").strip()
        if w:
            pos.append(w)
    for w in NEG_WORDS:
        w = (w or "").strip()
        if w:
            neg.append(w)
    return list(dict.fromkeys(pos)), list(dict.fromkeys(neg))


POS_LEX, NEG_LEX = _build_lexicon()
POS_RE = [(w, re.compile(rf"(?<![A-Za-z]){re.escape(w)}(?![A-Za-z])", re.I))
          for w in POS_LEX if re.fullmatch(r"[A-Za-z][A-Za-z ]*", w)]
NEG_RE = [(w, re.compile(rf"(?<![A-Za-z]){re.escape(w)}(?![A-Za-z])", re.I))
          for w in NEG_LEX if re.fullmatch(r"[A-Za-z][A-Za-z ]*", w)]
POS_CJK = [w for w in POS_LEX if re.search(r"[\u4e00-\u9fff]", w)]
NEG_CJK = [w for w in NEG_LEX if re.search(r"[\u4e00-\u9fff]", w)]
# 「不好」「没意思」这类否定：先统计否定式，再从正向里扣除
NEGATED_POS_RE = re.compile(rf"[{NEG_PREFIX}](?:{'|'.join(map(re.escape, ['好', '棒', '爽', '美', '赞', '强', '牛', '喜欢', '推荐']))})")


def _num(v, default=0.0):
    """CSV 里的数字字段可能是空串/None/带引号 -> 安全转换。"""
    try:
        if v is None or v == "":
            return default
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def _count_hits(sent):
    pos = neg = 0
    for w, rx in POS_RE:
        pos += len(rx.findall(sent))
    for w, rx in NEG_RE:
        neg += len(rx.findall(sent))
    for w in POS_CJK:
        pos += sent.count(w)
    for w in NEG_CJK:
        neg += sent.count(w)
    negated = len(NEGATED_POS_RE.findall(sent))
    if negated:
        pos = max(0, pos - negated)
        neg += negated
    return pos, neg


def match_scenes(text, game=None):
    """返回命中的 [(场景编号, 场景名, 命中词)]，按场景去重。

    game 给定时只在该游戏的场景表里匹配——否则「舞狮」会把黑神话的评论
    归到影之刃零的舞狮堂上。
    """
    entries = SCENE_INDEX.get(game, []) if game else \
        [kv for g in SCENE_INDEX for kv in SCENE_INDEX[g]]
    hits, seen = [], set()
    for kw, (sid, name) in entries:
        if sid in seen:
            continue
        if kw in text:
            seen.add(sid)
            hits.append((sid, name, kw))
    return hits


def split_sentences(text):
    parts = [s.strip() for s in SPLIT_RE.split(text) if s.strip()]
    return parts if parts else [text]


def judge_sentiment(sent, fallback=None):
    """返回 (情感, 强度 1-5, 置信度)。情感: 正/负。

    fallback: 整条评论的推荐与否，用于中性句兜底（标低置信、强度 1）。
    注意：中性句默认按「推荐」判正，是这套规则已知的乐观偏差，见 README。
    """
    pos, neg = _count_hits(sent)
    degree = sum(1 for w in DEGREE_WORDS if w in sent)
    excl = sent.count("!") + sent.count("！")

    if pos > neg:
        emo, hits = "正", pos
    elif neg > pos:
        emo, hits = "负", neg
    else:
        # 中性句：按整条评论的推荐与否兜底
        emo = "负" if fallback == "不推荐" else "正"
        hits = 0
        conf = "低"
        strength = 1
        return emo, strength, conf

    conf = "高" if hits >= 2 else "中"
    strength = 1 + min(3, hits) + min(1, degree) + (1 if excl >= 2 else 0)
    return emo, max(1, min(5, strength)), conf


DIM_PRIORITY = ["符号识别", "建筑还原", "视觉/截图欲", "地图导航", "空间探索", "材质细节",
                "场景氛围", "叙事系统", "风格统一性", "性能优化", "难度", "剧情改编", "画面表现"]


def judge_dimension(sent):
    """返回命中的维度（按优先级取第一个）。"""
    for dim in DIM_PRIORITY:
        for kw in DIM_KEYWORDS.get(dim, []):
            if kw in sent:
                return dim
    return None


def is_space_relevant(sent, game=None):
    if match_scenes(sent, game):
        return True
    for kw in SPACE_GENERIC:
        if kw in sent:
            return True
    for dim in ("符号识别", "建筑还原", "空间探索", "地图导航", "视觉/截图欲",
                "场景氛围", "风格统一性"):
        for kw in DIM_KEYWORDS.get(dim, []):
            if kw in sent:
                return True
    return False


def _excel_safe(text):
    """以 = + - @ 开头的文本会被 Excel 当公式，前置单引号。"""
    if text and text[0] in "=+-@":
        return "'" + text
    return text


def encode_comment(comment, game):
    """对一条评论编码，返回 (是否提到场景, 备注, [编码行...])"""
    text = comment["text"]
    scene_hits = match_scenes(text, game)
    generic_hits = [kw for kw in SPACE_GENERIC if kw in text]
    mentions_scene = bool(scene_hits or generic_hits)
    if scene_hits:
        note = "命中：" + "/".join(f"{sid} {name}" for sid, name, _ in scene_hits[:5])
    elif generic_hits:
        note = "仅泛词：" + "/".join(generic_hits[:4])
    else:
        note = ""

    codes = []
    for sent in split_sentences(text):
        if not is_space_relevant(sent, game):
            continue
        dim = judge_dimension(sent) or "场景氛围"
        emo, strength, conf = judge_sentiment(sent, comment["voted_up"])
        sent_hits = match_scenes(sent, game)
        scene = f"{sent_hits[0][0]} {sent_hits[0][1]}" if sent_hits else ""
        snippet = _excel_safe(sent[:80] + ("…" if len(sent) > 80 else ""))
        codes.append({"rid": comment["rid"], "game": game, "dim": dim, "scene": scene,
                      "emo": emo, "strength": strength, "snippet": snippet, "conf": conf})
    return mentions_scene, note, codes


def input_paths(data_dir=None):
    """返回 {游戏: [csv 路径...]}；给了 data_dir 就按 <appid>_all/_negative 约定找。"""
    if not data_dir:
        return {g: list(p) for g, p in LEGACY_INPUTS.items()}
    out = {}
    for game, appid in APPID.items():
        out[game] = [os.path.join(data_dir, f"{appid}_all.csv"),
                     os.path.join(data_dir, f"{appid}_negative.csv")]
    return out


def load_valid_comments(data_dir=None, verbose=True):
    """读取三款游戏有效评论，全局去重。返回 {game: [评论 dict...]}"""
    paths_map = input_paths(data_dir)
    seen = set()
    data = {g: [] for g in paths_map}
    missing = []
    for game, paths in paths_map.items():
        for p in paths:
            if not os.path.exists(p):
                missing.append(p)
                continue
            with open(p, encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    rid = str(r.get("recommendationid", "") or "").strip()
                    if not rid or rid in seen:
                        continue
                    seen.add(rid)
                    txt = (r.get("review") or "").strip()
                    if grade(txt)[0] != "有效":
                        continue
                    data[game].append({
                        "rid": rid,
                        "date": r.get("date", ""),
                        "voted_up": r.get("voted_up", ""),
                        "hours": round(_num(r.get("playtime_hours"), 0.0), 1),
                        "votes": int(_num(r.get("votes_up"), 0)),
                        "text": (txt.replace("\r", " ").replace("\n", " ")),
                    })
    if missing and verbose:
        print("[提示] 以下输入文件不存在，已跳过：", flush=True)
        for p in dict.fromkeys(missing):
            print(f"        {p}", flush=True)
        print("        用 --data-dir 指向实际 CSV 目录，或按 README 的命名约定准备数据。",
              flush=True)
    return data


def run(data_dir=None, verbose=True):
    data = load_valid_comments(data_dir, verbose=verbose)
    result = {}
    for game, comments in data.items():
        gid = GID.get(game, game[:1])
        rows, codes = [], []
        for i, c in enumerate(comments, 1):
            mention, note, cs = encode_comment(c, game)
            cid = f"{gid}-C{i:05d}"
            rows.append({
                "cid": cid, "game": game, "date": c["date"], "voted": c["voted_up"],
                "hours": c["hours"], "text": _excel_safe(c["text"]),
                "mention": "是" if mention else "否", "note": note,
            })
            for j, code in enumerate(cs, 1):
                code["eid"] = f"{gid}-E{i:05d}-{j:02d}"
                code["cid"] = cid
                codes.append(code)
        result[game] = {"comments": rows, "codes": codes}
        if verbose:
            print(f"{game}: 评论 {len(rows)} 条，提到场景 "
                  f"{sum(1 for r in rows if r['mention'] == '是')} 条，编码 {len(codes)} 条",
                  flush=True)
    if verbose and not any(v["comments"] for v in result.values()):
        print("[警告] 没有读到任何有效评论：检查 --data-dir 和 CSV 列名。", flush=True)
    return result


if __name__ == "__main__":
    import argparse
    from collections import Counter

    ap = argparse.ArgumentParser(description="v8 预编码（只打印统计，不写 Excel）")
    ap.add_argument("--data-dir", default="", help="CSV 目录，默认用旧路径 C:/tmp")
    args = ap.parse_args()
    r = run(args.data_dir or None)
    for g, v in r.items():
        print(g, "编码维度分布:", Counter(c["dim"] for c in v["codes"]).most_common(8))
        print("   情感分布:", Counter(c["emo"] for c in v["codes"]).most_common())
        print("   置信度分布:", Counter(c["conf"] for c in v["codes"]).most_common())
