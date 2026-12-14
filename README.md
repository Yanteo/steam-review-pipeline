# Steam 评论抓取与空间叙事分析（v8 方法）

[![CI](https://github.com/Yanteo/steam-review-pipeline/actions/workflows/ci.yml/badge.svg)](https://github.com/Yanteo/steam-review-pipeline/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![Python](https://img.shields.io/badge/python-3.10%2B-blue)

一套可直接复现的流水线：**抓 Steam 评论 → 三级清洗 → v8 规则预编码 → 生成九表工作簿与分析数据集**。

配套论文方法用「六表/九表」框架（游戏总表 / 场景表 / 符号表 / 评论表 / 编码表 / 结果表），
本仓库把这套表格的**数据准备与自动预编码**部分工程化，Excel 里的公式联动照旧保留。

```
① 抓取            ② 清洗            ③ 编码              ④ 交付
steam_scraper  →  quality_filter  →  v8_engine      →  build_v8
   ↓ CSV             ↓ 三级分类        ↓ 维度/情感/场景   ↓ 九表 + 结论
                  build_clean / analyze_multi / analyze_reviews（描述统计与数据集）
```

## 研究背景与数据规模

以三款国产动作游戏为对象，考察玩家在评论文本中如何感知与叙述**中式空间与文化符号**：

| 游戏 | AppID | 上线日期 | 接口匹配总量（简中） | 本体好评率 |
|---|---|---|---|---|
| 影之刃零 Phantom Blade Zero | 4115450 | 2026-10-28 | 约 22.5 万条 | ≈96% |
| 黑神话：悟空 Black Myth: Wukong | 2358720 | 2024-08-20 | 约 106 万条 | ≈96% |
| 明末：渊虚之羽 WUCHANG: Fallen Feathers | 2277560 | 2025-07-24 | 约 9.1 万条 | ≈51% |

抽样方式：主干按「最近更新」抓取 + 对高好评率作品补抓「仅不推荐」样本（保证好评/差评对照），
属于**目的性抽样**，样本好评率不可与全站数据直接比较。

清洗结果（`quality_filter.py` 三级分类）：

| 游戏 | 清洗前 | 有效 | 剔除率 |
|---|---|---|---|
| 影之刃零 | 4669 | 3475 | 25.6% |
| 黑神话：悟空 | 4456 | 2860 | 35.8% |
| 明末：渊虚之羽 | 4200 | 3410 | 18.8% |
| **合计** | **13325** | **9745** | **26.9%** |

清洗后的 9745 条有效评论进入 ④评论表，经拆句编码得到 ⑤编码表，再由 ⑥⑦ 的公式汇总成
场景热度排名、维度分布与情感净值，最后生成 ⑧结论。

---

## 目录与产出

| 脚本 | 作用 | 产出 |
|---|---|---|
| `steam_scraper.py` | 抓评论（IUserReviewsService 新接口，HTTP/1.1 + 断点续抓） | `data/<appid>_all.csv`、`data/<appid>_negative.csv`（13 列）、`<out>.cursor` |
| `quality_filter.py` | 三级质量分类：有效 / 低信息 / 无效 | 作为库被调用，`python quality_filter.py` 可跑自检 |
| `v8_engine.py` | 预编码：场景命中、维度、情感、强度、置信度 | 内存结构，交给 `build_v8.py` |
| `build_v8.py` | **最终交付**：九表工作簿 + 8~9 条四段式结论 | `data/三款游戏_评论分析_v8方法.xlsx` |
| `build_clean.py` | 清洗版数据集（说明/有效/全量分级/统计/高频词） | `data/三款游戏_Steam评论数据集_清洗版.xlsx` |
| `analyze_multi.py` | 三款游戏对比数据集（明细/统计/高频词） | `data/三款游戏_Steam评论数据集.xlsx` |
| `analyze_reviews.py` | 单游戏「千条版」数据集（早期脚本，保留兼容） | `data/影之刃零_Steam评论数据集_千条.xlsx` |
| `v8_config.py` | 场景表 / 符号表 / 维度词表 / 情感词表（**改规则只改这里**） | — |
| `tools/make_sample_data.py` | 生成同格式样本 CSV，无网络也能跑通全链路 | `data/<appid>_*.csv` |
| `tools/check_env.py` | 环境自检：Python 版本、依赖、数据目录、CSV 表头 | 控制台报告（退出码 0/1） |
| `tools/run_all.py` | **一条命令**跑完四个交付文件 | `data/*.xlsx` |
| `quickstart.bat` | Windows 双击：建 venv → 装依赖 → 自检 → 跑样本 | 同上 |
| `tests/selftest.py` | 端到端自检（含断点续抓、时区、强度区间、工作簿结构） | 控制台报告 |

## 安装

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate
pip install -r requirements.txt
```

要求 Python ≥ 3.10（CI 覆盖 3.10 与 3.12；脚本用到的 `str.removeprefix` 需 3.9+）。

## 快速开始（不需要网络）

```bash
python tools/make_sample_data.py --out-dir data        # 造样本
python build_v8.py --data-dir data --out data/v8.xlsx  # 出九表工作簿
python tests/selftest.py                               # 全链路自检
```

## 在另一台电脑上复现

### 方式 A：下载即用（不装 git）

1. 仓库页 **Code → Download ZIP**（或 Releases 里的 `v0.1.0`）
2. 解压到任意目录（路径带中文也没问题）
3. 双击 **`quickstart.bat`**：自动建 `.venv`、装依赖、环境自检、用样本数据跑完整条链路
4. 打开 `data\三款游戏_评论分析_v8方法.xlsx`，**用 Excel / WPS 打开一次**让 ⑥⑦ 的公式重算

### 方式 B：git clone

```bash
git clone https://github.com/Yanteo/steam-review-pipeline.git
cd steam-review-pipeline
python -m venv .venv
.venv\Scripts\activate          # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python tools/check_env.py       # 先自检
python tools/run_all.py --sample
```

### 换成你已有的真实数据

把 CSV 按 [`data/README.md`](data/README.md) 的命名放进 `data/`（`<appid>_all.csv` / `<appid>_negative.csv`），然后：

```bash
python tools/check_env.py       # 应逐个显示行数与「表头完整」
python tools/run_all.py         # 去掉 --sample
```

`tools/run_all.py` 会依次生成四个交付文件，并在结尾列出每个文件的大小：

```
build_v8.py        → 三款游戏_评论分析_v8方法.xlsx      主交付：九表 + 结论
build_clean.py     → 三款游戏_Steam评论数据集_清洗版.xlsx  数据附录
analyze_multi.py   → 三款游戏_Steam评论数据集.xlsx       描述统计
analyze_reviews.py → 影之刃零_Steam评论数据集_千条.xlsx   单游戏兼容版
```

### 目标机器需要什么

| 需要 | 要求 / 说明 |
|---|---|
| Python | **≥ 3.10**（安装时勾 `Add python.exe to PATH`） |
| 依赖 | `openpyxl`（必需）、`jieba`（强烈建议，否则高频词退化成 2-gram，结果不可比） |
| Excel / WPS | 打开 xlsx 触发公式重算；用纯解析库读永远只有公式字符串 |
| 网络 | **只有抓数据需要**；`api.steampowered.com` 国内通常要代理，脚本支持 `HTTPS_PROXY` 或 `--proxy` |
| 磁盘 | 仓库本身 < 1 MB；100 万条评论的 CSV 约 200~300 MB |

### 复现前自查表

- [ ] `python tools/check_env.py` 全部 `[OK]`，没有 `[NG]` 行
- [ ] `data/` 下三个 `<appid>_all.csv` 都在（或已用 `--sample` 生成）
- [ ] `python tests/selftest.py` 全部通过
- [ ] xlsx 用 Excel 打开后，⑥结果表的「共情最深的场景」「负面第一主题」有值（不是 `—` 或 `#VALUE!`）
- [ ] ⑧结论 C 列的数字与你论文里引用的数字一致

### 常见问题

| 现象 | 原因 | 处理 |
|---|---|---|
| `ModuleNotFoundError: openpyxl` | 依赖没装 | `pip install -r requirements.txt` |
| 高频词表跟论文不一致 | 没装 jieba，退化成了 2-gram | `pip install jieba` 后重跑 |
| xlsx 打开后 ⑥⑦ 是空的/公式 | openpyxl 不写缓存值 | 用 Excel/WPS 打开一次并保存 |
| `build_v8` 报"没有读到有效评论" | 文件名不符合 `<appid>_all.csv` | 见 `data/README.md` |
| 抓取返回 302 / 非 JSON | 出口 IP 被拦或代理不支持 HTTP/2 | 换节点，或 `--proxy http://127.0.0.1:7890` |
| 控制台中文乱码 | Windows 控制台是 GBK | `chcp 65001` 或改用 Windows Terminal |
| `pip install` 很慢 | 直连 PyPI 慢 | 加 `-i https://pypi.tuna.tsinghua.edu.cn/simple` |

## 真实抓取

接口：`https://api.steampowered.com/IUserReviewsService/GetAppReviews/v1/`
（2026-10 起替代旧 `store.steampowered.com/appreviews`，参数走 `input_json`，匿名、无需 Key）

```bash
# 影之刃零：1500 条中文评论
python steam_scraper.py --appid 4115450 --target 1500

# 补差评样本（保证好评/差评对照）
python steam_scraper.py --appid 4115450 --target 800 --review-type 2 --out data/4115450_negative.csv

# 全量（翻到底），走代理
python steam_scraper.py --appid 2358720 --target 0 --proxy http://127.0.0.1:7890

# 三款游戏一次性跑（PowerShell）
foreach ($id in 4115450,2358720,2277560) { python steam_scraper.py --appid $id --target 0 --out data/${id}_all.csv }
```

关键参数：

| 参数 | 取值 | 说明 |
|---|---|---|
| `filter` | `2`（默认） | 2=按最近更新，能翻到底；1=按最有用，**翻不到底** |
| `languages` | `["schinese"]` / `["all"]` | 由 `--lang` 控制 |
| `purchase_type` | `1` | 全部购买类型（写死） |
| `review_type` | `0/1/2` | 全部 / 仅推荐 / 仅不推荐（`--review-type`） |
| `num_per_page` | `100` | 单页上限 |
| `min_playtime` | `30`（默认） | 过滤「评论时游戏时长 < 30 分钟」的秒评，`0` 关闭 |

**抓取耗时**：100 条/页、每页随机 0.6~1.4s，单款 100 万条 ≈ 3~4 小时；本仓库三款合计约 4~5 小时。
中途随时 Ctrl+C，重跑同一 `--out` 会从上次游标续抓，已抓的 `recommendationid` 不会重复入库。

> 已知网络坑：部分代理对 HTTP/2 的 TLS 重协商兼容差。本脚本用 urllib，默认 HTTP/1.1，
> 并读取 `HTTPS_PROXY` / `--proxy`。若返回非 JSON，先换节点。

### 抓取脚本的四个可靠性设计

| 设计 | 做法 | 解决什么 |
|---|---|---|
| **游标翻页** | `filter=2` + 接口返回的 `cursor` 推进 | 只有「按最近更新」能翻到底；`filter=1`（最有用）会提前截断 |
| **增量落盘** | 每抓一页 `flush()` 后追加写 CSV | 中途断开/关机不丢已抓数据 |
| **礼貌抓取** | 每页随机 `sleep 0.6~1.4s` | 避免过速被限流（429）或误判为攻击 |
| **断点续抓** | 游标写 `<out>.cursor`；已抓 `recommendationid` 从 CSV 读回 | 重跑同一 `--out` 自动续抓，不重复入库 |

输出共 **13 个字段**：`recommendationid`、`game_appid`、`language`、`voted_up`、`playtime_min`、
`playtime_hours`、`timestamp_created`、`date`、`votes_up`、`votes_funny`、`weighted_vote_score`、
`steam_purchase`、`review`。

## 清洗规则（`quality_filter.py`）

| 等级 | 判定 | 处理 |
|---|---|---|
| 有效 | 命中维度词（场景/画面/战斗/剧情/文化/优化…），或描述充分 | 保留 |
| 低信息 | 纯情感短评（好玩/牛逼/还行）；中文 ≤2 字；中文 ≤4 字且无维度词 | 剔除 |
| 无效 | 空、纯标点/数字/字母/emoji | 剔除 |

词表：`DIM_WORDS`（维度词）、`VAGUE_EXACT`（泛泛短评）、`VAGUE_CHARS`（泛泛字）。
改完直接重跑，无需改代码。自检：`python quality_filter.py`。

## v8 编码与九表

`v8_engine.py` 对每条「有效评论」拆句，逐句判定：

- **提到场景**：命中该游戏场景表的关键词，或命中空间泛词（场景/地图/关卡/画面/美术/建筑…）
- **维度**：按 `DIM_KEYWORDS` 优先级取第一个命中（符号识别 > 建筑还原 > 视觉 > 导航 > 探索 > …）
- **情感**：正/负词命中数比较；中性句按整条评论的推荐与否兜底（标低置信）
- **强度**：1~5，按情感词命中数 + 程度副词 + 感叹号累加
- **置信度**：高（≥2 次命中）/ 中（1 次）/ 低（兜底）

`build_v8.py` 生成的九表：

| 表 | 内容 | 谁填 |
|---|---|---|
| ①游戏总表 | 游戏基本信息 | 静态 |
| ②场景表 | 场景档案 + 检索关键词 | 静态（`v8_config.py`） |
| ③符号表 | 文化符号，显性/隐性 | 静态（`v8_config.py`） |
| ④评论表 | 清洗后有效评论 + 提到场景 是/否 | 自动 |
| ⑤编码表 | 一评论多编码（维度/场景/情感/强度/置信度） | 自动 |
| ⑥结果表 | 核心指标、维度统计、场景排名、样本口径 | **Excel 公式** |
| ⑦自动明细 | 公式中间层 | **Excel 公式** |
| ⑧结论 | 8~9 条「发现/证据/论文表述/局限」 | 按本次数据动态生成 |

> ⚠️ ⑥⑦ 的数字由 Excel 公式现算，openpyxl 写入时不带缓存值。
> **请用 Excel / WPS 打开一次**（会自动重算并保存），否则某些预览器显示为空。

## 口径与已知偏差（写论文前请先看）

1. **「提到场景」含泛词**：命中「画面/美术/建筑」也算，因此比例高于「只算具体场景名」。
   论文里要么注明口径，要么把 `SPACE_GENERIC` 收窄。
2. **中性句默认判正**：情感词典打平时按评论推荐状态兜底，推荐=正。这是已知的乐观偏差，
   低置信行（⑤的置信度=低）建议人工抽检 **≥10%** 后定稿。
3. **强度 1~5 的分布**：命中越多强度越高，但兜底行恒为 1，不要把它当连续变量做回归。
4. **自动编码 ≠ 人工编码**：维度靠关键词、一句话只记一个维度，存在归并误差；
   结论页的表述由数据生成，但**具体论点仍需人工复核**后再写进论文。
5. **抽样说明**：本流水线是目的性抽样（主干按最近更新 + 补抓差评），不是全量随机抽样。
6. **jieba 可选**：未安装时高频词退化为 2-gram 切分，与安装后的词表**不可比**（脚本会打印提示）。
7. **词表比论文版多 5 个词**：`DIM_WORDS_EXTRA = 闪退 / 掉线 / 黑屏 / 崩溃 / 穿模`，
   会把这类短评分到「有效」，清洗后条数从 **9745 → 9748**（+3）。
   需要逐字复现论文口径时，跑之前设环境变量：

   ```bash
   QUALITY_STRICT=1 python build_clean.py --data-dir data   # Windows: set QUALITY_STRICT=1
   ```

   已验证：`QUALITY_STRICT=1` 得 13325 → **9745**，与论文完全一致。

## 数据与隐私

- 仓库**不包含**任何抓取数据：`data/` 下的 CSV / xlsx / db 全部在 `.gitignore` 中。
- 评论中的 `author.steamid` 是公开 ID；本流水线不抓取邮箱等个人信息。
- 采集请保持默认限速，别把出口 IP 打爆。

## License

[MIT](LICENSE)
