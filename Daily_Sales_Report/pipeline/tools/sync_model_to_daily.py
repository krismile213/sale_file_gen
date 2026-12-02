# -*- coding: utf-8 -*-
"""sync_model_to_daily.py —— 按商品资料「型号」回填 14 本日销簿分析表的型号列

背景：
    分析表型号列（通常 B 列）历史上部分行填的是库存报告 product-name 截出来的
    商品名（如 "Ibywind for Xiaomi 18 Pro 5G Screen Protector,2-Pack..."），
    而实际需求是要绑定商品资料的「型号」（如 "Xiaomi 18 Pro 5G"）。
    现有 sync_product_master.py 只回填「商品分类/膜种类/品牌」，不碰型号列，
    故本工具专门处理型号列。

用法：
    python pipeline/tools/sync_model_to_daily.py                 # 只读清单（默认）
    python pipeline/tools/sync_model_to_daily.py --out r.txt     # 清单落文件
    python pipeline/tools/sync_model_to_daily.py --book 北美     # 只处理某本（文件名包含匹配）
    python pipeline/tools/sync_model_to_daily.py --apply --dry   # 演练：打印将写入，不落盘
    python pipeline/tools/sync_model_to_daily.py --apply         # 实际回填（自动备份 .bak_model_<时间戳>）

安全设计：
    · 默认只对照不写；--apply 才落盘
    · 写前整本备份（.bak_model_MMDD_HHMM），同一轮只备份一次
    · 跳过：资料无型号 / 目标格是公式 / 型号已一致
    · 幂等：回填后再跑应为 0 待改
    · SKU 匹配走 product_master（精确优先，去站点后缀回退）
"""
import os
import sys
import glob
import re
import shutil
import argparse
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(HERE, "..", "core")
sys.path.insert(0, CORE)

from openpyxl import load_workbook
import product_master as PM

DSR = os.path.join(os.path.dirname(os.path.dirname(HERE)), "1.每日销售数据表")  # ...\\Daily_Sales_Report\\1.每日销售数据表
DATA_FIRST_ROW = 7

# 型号列的表头标签（行5/行6），找不到时兜底按 B 列
MODEL_LABELS = ("型号",)


def norm(s):
    """规范化用于比较：忽略大小写/空格/标点差异"""
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def scan(book_filter=None):
    """扫描所有簿，返回 (plan, stats)；plan 元素 = (path, sheet, row, col, sku, old, new)
    大簿必须用 iter_rows(values_only=True)，禁止 read_only 下逐格 cell()。"""
    master = PM.load(force=True)
    plan = []
    stats = defaultdict(int)
    for p in sorted(glob.glob(os.path.join(DSR, "*库存销售表.xlsx"))):
        bn = os.path.basename(p)
        if book_filter and book_filter not in bn:
            continue
        wb = load_workbook(p, read_only=True, data_only=False)
        try:
            for sn in wb.sheetnames:
                if "分析表" not in sn:
                    continue
                ws = wb[sn]
                rows = list(ws.iter_rows(values_only=True))
                # 行5/行6 标签探测型号列（1-based）；找不到兜底 B 列
                mc = None
                for r in (5, 6):
                    hdr = rows[r - 1] if len(rows) >= r else ()
                    for c, v in enumerate(hdr, start=1):
                        if isinstance(v, str) and v.strip() in MODEL_LABELS:
                            mc = c
                            break
                    if mc:
                        break
                if mc is None:
                    stats["无型号列标签(跳过)"] += 1
                    continue
                # 行7起：A 列 SKU，型号列取值
                for i in range(DATA_FIRST_ROW - 1, len(rows)):
                    row = rows[i]
                    sku = row[0] if row else None
                    if sku is None or not str(sku).strip():
                        break  # 数据区到头
                    sku = str(sku).strip()
                    cur = row[mc - 1] if len(row) >= mc else None
                    if cur is None or (isinstance(cur, str) and cur.startswith("=")):
                        stats["空格/公式(跳过)"] += 1
                        continue
                    a = PM.attrs(sku, master)
                    model = (a or {}).get("model")
                    if not model:
                        stats["资料无型号(跳过)"] += 1
                        continue
                    if norm(cur) == norm(model):
                        stats["已一致"] += 1
                        continue
                    plan.append((p, sn, i + 1, mc, sku, cur, model))
                    stats["待改"] += 1
        finally:
            wb.close()
    return plan, dict(stats)


def apply_plan(plan, dry=False):
    """按簿分组写入；返回 (写入格数, 备份后缀)"""
    by_book = defaultdict(list)
    for p, sn, r, c, sku, old, new in plan:
        by_book[p].append((sn, r, c, sku, old, new))
    tag = "bak_model_" + __import__("time").strftime("%m%d_%H%M")
    written = 0
    for p, cells in by_book.items():
        if dry:
            print(f"[演练] {os.path.basename(p)}: {len(cells)} 格")
            written += len(cells)
            continue
        bak = f"{p}.{tag}"
        if not os.path.exists(bak):
            shutil.copy2(p, bak)
        wb = load_workbook(p)
        try:
            for sn, r, c, sku, old, new in cells:
                wb[sn].cell(row=r, column=c).value = new
            wb.save(p)
            written += len(cells)
            print(f"[写入] {os.path.basename(p)}: {len(cells)} 格  备份 {os.path.basename(p)}.{tag}")
        finally:
            wb.close()
    return written, tag


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--book", default=None)
    ap.add_argument("--out", default=None)
    ap.add_argument("--show", type=int, default=12, help="每本最多打印多少条明细")
    args = ap.parse_args()

    plan, stats = scan(args.book)
    print("=" * 70)
    print("日销表型号列 ← 商品资料「型号」  对照报告")
    print("商品资料源：", PM.find_path())
    print("统计：", stats)
    print("=" * 70)

    lines = []
    by_book = defaultdict(list)
    for row in plan:
        by_book[os.path.basename(row[0])].append(row)
    for bn in sorted(by_book):
        rows = by_book[bn]
        print(f"\n### {bn}  （{len(rows)} 格待改）")
        lines.append(f"\n## {bn}（{len(rows)}）")
        lines.append("SKU\t现值(商品名)\t应改为(商品资料型号)\tSheet\t行")
        for p, sn, r, c, sku, old, new in rows[:args.show]:
            line = f"{sku}\t{str(old)[:60]}\t{new}\t{sn}\t{r}"
            lines.append(line)
            print(f"  r{r} {sku}: {str(old)[:52]}  →  {new}")
        if len(rows) > args.show:
            print(f"  ... 其余 {len(rows)-args.show} 条见清单文件")
    print("\n总计待改：", len(plan))

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write("日销表型号列回填清单\n商品资料源：" + str(PM.find_path()) + "\n")
            f.write("统计：" + str(stats) + "\n")
            f.write("\n".join(lines))
        print("清单已写：", args.out)

    if args.apply:
        print("-" * 70)
        written, tag = apply_plan(plan, dry=args.dry)
        print(f"{'演练' if args.dry else '写入'}完成：{written} 格")
        if not args.dry:
            plan2, _ = scan(args.book)
            print(f"幂等复验：剩余待改 {len(plan2)} 格（应为 0）")
    else:
        print("\n（只读模式；加 --apply 才回填）")


if __name__ == "__main__":
    main()
