# -*- coding: utf-8 -*-
"""一条命令跑完全流程：校验环境 → （可选）造样本 → 生成四个交付文件。

用法
----
    # 用已经准备好的 data/*.csv
    python tools/run_all.py

    # 没有数据时，先生成同格式样本再跑（完全离线）
    python tools/run_all.py --sample

    # 指定输入/输出目录
    python tools/run_all.py --data-dir D:/reviews --out-dir D:/out
"""
import argparse
import glob
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APPIDS = [4115450, 2358720, 2277560]

PRODUCTS = [
    ("build_v8.py", "三款游戏_评论分析_v8方法.xlsx", "主交付：九表 + 结论"),
    ("build_clean.py", "三款游戏_Steam评论数据集_清洗版.xlsx", "数据附录：清洗前后对比"),
    ("analyze_multi.py", "三款游戏_Steam评论数据集.xlsx", "描述统计与高频词对比"),
    ("analyze_reviews.py", "影之刃零_Steam评论数据集_千条.xlsx", "单游戏千条版（兼容）"),
]


def run(script, *args):
    cmd = [sys.executable, os.path.join(ROOT, script)] + [str(a) for a in args]
    print("\n$ " + " ".join(cmd), flush=True)
    return subprocess.call(cmd, cwd=ROOT)


def has_data(data_dir):
    return any(glob.glob(os.path.join(data_dir, f"{a}_all.csv")) for a in APPIDS)


def main():
    ap = argparse.ArgumentParser(description="一条命令跑完评论分析全流程")
    ap.add_argument("--data-dir", default="data", help="输入 CSV 目录")
    ap.add_argument("--out-dir", default="", help="输出目录，默认与 --data-dir 相同")
    ap.add_argument("--sample", action="store_true", help="没有数据时先生成样本数据")
    ap.add_argument("--skip-clean", action="store_true", help="跳过两个描述统计数据集，只出主交付")
    args = ap.parse_args()

    data_dir = args.data_dir
    out_dir = args.out_dir or data_dir
    os.makedirs(out_dir, exist_ok=True)

    print("=" * 62)
    print("Steam 评论分析流水线")
    print("=" * 62)
    code = run("tools/check_env.py", "--data-dir", data_dir)
    if code != 0:
        print("\n环境检查未通过，先按上面的提示修好再跑。")
        return code

    if not has_data(data_dir):
        if args.sample:
            print("\n[提示] data 目录没有 <appid>_all.csv，先生成样本数据")
            code = run("tools/make_sample_data.py", "--out-dir", data_dir)
            if code != 0:
                return code
        else:
            print(f"\n[错误] {data_dir} 下没有 {APPIDS[0]}_all.csv 之类的输入文件。")
            print("       两种做法：")
            print("       1) 加 --sample 生成同格式样本，先跑通流程")
            print("       2) 按 data/README.md 的命名把真实 CSV 放进去")
            return 2

    products = PRODUCTS if not args.skip_clean else PRODUCTS[:1]
    failed = []
    for script, filename, _desc in products:
        out = os.path.join(out_dir, filename)
        code = run(script, "--data-dir", data_dir, "--out", out)
        if code != 0:
            failed.append(script)
    # build_v8 需要额外参数之外的默认值，上面已统一用 --data-dir/--out

    print("\n" + "=" * 62)
    print("产物")
    print("=" * 62)
    for _script, filename, desc in products:
        path = os.path.join(out_dir, filename)
        state = f"{os.path.getsize(path) / 1024:.0f} KB" if os.path.exists(path) else "缺失"
        print(f"  {'✔' if os.path.exists(path) else '✘'} {filename:42s} {state:>8s}  {desc}")
    print("\n注意：⑥⑦ 是 Excel 公式，请用 Excel / WPS 打开一次，数值才会算出来。")
    if failed:
        print("\n失败脚本：" + "、".join(failed))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
