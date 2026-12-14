# -*- coding: utf-8 -*-
"""生成与 steam_scraper.py 完全同格式的样本 CSV，便于无网络时跑通管线。

    python tools/make_sample_data.py --out-dir data --per-game 120

产出（列名与采集器一致，13 列）：
    data/<appid>_all.csv
    data/<appid>_negative.csv（仅当 --neg 时）
"""
import argparse
import csv
import os
import random
import time

FIELD_ORDER = ["recommendationid", "game_appid", "language", "voted_up",
               "playtime_min", "playtime_hours", "timestamp_created", "date",
               "votes_up", "votes_funny", "weighted_vote_score",
               "steam_purchase", "review"]

APPS = {
    4115450: "影之刃零",
    2358720: "黑神话：悟空",
    2277560: "明末：渊虚之羽",
}

# 场景相关（应判有效，且能命中场景关键词）
SCENE_TEXT = [
    "小西天的雪原太震撼了，金色佛国配上漫天飞雪，截图截个不停",
    "浮屠界那层层回廊绕得我头晕，上下层靠缺口连通，确实有压迫感",
    "盘丝洞岔路太多，没地图真的会迷路，空气墙也挡得莫名其妙",
    "火焰山焦土山道视野开阔，熔岩裂隙看着就危险，氛围拉满",
    "花果山回到起点那段空间闭环设计得很妙，水帘洞里还有彩蛋",
    "三星堆青铜神树那段，副本里的古蜀符号做得太考究了",
    "白帝城的城楼临江而建，夔门一开视野直接拉开，很有历史厚重感",
    "舞狮堂梅花桩那场戏，醒狮文化用得漂亮，节奏也刚好",
    "庞镇街巷层叠，蓝灯笼一点亮，市井气就出来了",
    "皮影戏台那一段光影叙事，算是我今年看过最好的演出",
]
# 非场景的有效评论（维度词但无场景名）
PLAIN_TEXT = [
    "战斗手感很好，连招衔接丝滑，打击反馈到位",
    "优化确实一般，3060 跑中等画质还掉帧，加载也慢",
    "剧情改编得还行，但后半段的叙事节奏明显赶工",
    "音乐和音效是天花板水平，配乐一响鸡皮疙瘩就起来了",
    "难度曲线有点劝退，第二个 boss 打了一晚上才过",
    "美术风格统一，国风配色很舒服，就是贴图精度不够",
]
# 低信息
LOW_TEXT = ["好玩", "牛逼", "爽！！！", "神作", "还行吧", "一般般", "太强了", "绝了"]
# 无效
BAD_TEXT = ["666", "1", "👍👍👍", "", "233", "..."]


def make_rows(appid, n, rng, negative_only=False):
    now = int(time.time())
    rows = []
    for i in range(n):
        kind = rng.choices(
            ["scene", "plain", "low", "bad", "scene_neg", "plain_neg"],
            weights=[30, 22, 18, 8, 14, 8])[0]
        if negative_only and not kind.endswith("_neg"):
            kind = "scene_neg"
        if kind.startswith("scene"):
            text = rng.choice(SCENE_TEXT)
        elif kind.startswith("plain"):
            text = rng.choice(PLAIN_TEXT)
        elif kind == "low":
            text = rng.choice(LOW_TEXT)
        else:
            text = rng.choice(BAD_TEXT)
        neg = kind.endswith("_neg") or rng.random() < 0.12
        if neg:
            text = text.replace("很好", "很差").replace("太震撼", "太失望")
        playtime = rng.choice([3, 8, 20, 45, 120, 300, 900])   # 前三个 <30 分钟
        ts = now - rng.randint(0, 40 * 86400)
        rows.append({
            "recommendationid": f"{appid}{i:06d}",
            "game_appid": appid,
            "language": "schinese" if rng.random() < 0.85 else "english",
            "voted_up": "不推荐" if neg else "推荐",
            "playtime_min": playtime,
            "playtime_hours": round(playtime / 60, 1),
            "timestamp_created": ts,
            "date": time.strftime("%Y-%m-%d", time.localtime(ts)),
            "votes_up": rng.randint(0, 40),
            "votes_funny": rng.randint(0, 8),
            "weighted_vote_score": round(rng.uniform(0, 1), 3),
            "steam_purchase": "是" if rng.random() < 0.9 else "否",
            "review": text,
        })
    return rows


def write_csv(path, rows):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELD_ORDER)
        w.writeheader()
        w.writerows(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", default="data")
    ap.add_argument("--per-game", type=int, default=120)
    ap.add_argument("--neg", type=int, default=40, help="每款游戏额外生成的差评样本数")
    ap.add_argument("--seed", type=int, default=20261213)
    args = ap.parse_args()

    rng = random.Random(args.seed)
    for appid, name in APPS.items():
        all_rows = make_rows(appid, args.per_game, rng)
        write_csv(os.path.join(args.out_dir, f"{appid}_all.csv"), all_rows)
        neg_rows = make_rows(appid, args.neg, rng, negative_only=True)
        for i, r in enumerate(neg_rows):
            r["recommendationid"] = f"{appid}9{i:05d}"
        write_csv(os.path.join(args.out_dir, f"{appid}_negative.csv"), neg_rows)
        print(f"{name} ({appid}): {len(all_rows)} + {len(neg_rows)} 条 -> {args.out_dir}")
    print("样本数据生成完毕，可直接运行 build_v8.py --data-dir", args.out_dir)


if __name__ == "__main__":
    main()
