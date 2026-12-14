# data 目录说明

**这个目录不会进仓库**（`.gitignore` 里排除了 `data/*`，只保留本文件和 `.gitkeep`）。
数据要么自己抓，要么按下面的命名把 CSV 放进来。

## 命名约定

`v8_engine.py` 按 **AppID** 找文件，名字错一个字符就找不到：

```
data/4115450_all.csv        data/4115450_negative.csv      影之刃零
data/2358720_all.csv        data/2358720_negative.csv      黑神话：悟空
data/2277560_all.csv        data/2277560_negative.csv      明末：渊虚之羽
```

- `_all.csv`：主干样本（全部评价）
- `_negative.csv`：补抓的「仅不推荐」样本（可选；缺了会提示"文件不存在已跳过"）

换游戏就改 `v8_config.py` 里的 `GAMES` 与 `v8_engine.py` 里的 `APPID`。

## CSV 格式

编码 **UTF-8 with BOM（utf-8-sig）**，首行表头，13 列，列名必须一致：

```
recommendationid, game_appid, language, voted_up, playtime_min, playtime_hours,
timestamp_created, date, votes_up, votes_funny, weighted_vote_score,
steam_purchase, review
```

| 列 | 说明 |
|---|---|
| `recommendationid` | 评论唯一 ID，去重靠它 |
| `voted_up` | 中文的「推荐」/「不推荐」（`quality_filter` 与结论页依赖这个值） |
| `playtime_hours` | 评论时游戏时长（小时），可带小数 |
| `date` | `YYYY-MM-DD`，已按 +08:00 计算 |
| `review` | 评论原文，换行已替换成空格 |

## 三种拿数据的办法

```bash
# 1) 抓（需要能访问 api.steampowered.com，国内多半要代理）
python steam_scraper.py --appid 4115450 --target 1500 --out data/4115450_all.csv

# 2) 造同格式样本（完全离线，用来跑通流程）
python tools/make_sample_data.py --out-dir data

# 3) 从别的机器拷过来：直接放进本目录，文件名按上面的约定
```

## 注意

- 不要把真实评论 CSV / xlsx 提交进仓库：里面含玩家 `author.steamid` 与评论文本。
- `*.cursor` 是断点续抓的游标文件，换机器后如果 CSV 也一起拷了，游标可一并拷，也可删掉重头翻（靠 `recommendationid` 去重不会重复入库）。
