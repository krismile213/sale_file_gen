# -*- coding: utf-8 -*-
"""sync_manual_to_program.py —— 人工版商品资料 → 程序整合版（每周同步）

场景：用户每周四把人工最新版放到 `sale_file_gen/商品信息/商品资料.xlsx`，
每周五把其中「人工列」同步进 `商品信息/商品资料_程序整合版.xlsx`，
再跑三步刷新链（库存列 / 评级ASIN / 前台链接）补齐自动列。

只写人工列（表头前 16 列），程序版自动列（美客多/eMAG 链接与库存，17 列起）一律不碰。

用法：
    python pipeline/tools/sync_manual_to_program.py                 # 只对照，打印将变更，不写
    python pipeline/tools/sync_manual_to_program.py --apply         # 写回（写前自动备份 .bak_manual_<ts>）
    python pipeline/tools/sync_manual_to_program.py --apply --no-backup

列位按表头名探测（不写死列号）；主键写死 A 列（资料表有两个「SKU」表头）。
幂等：值相同不写；--apply 后重跑为 0 变更。程序版有、人工版无的 SKU 保留不动
（可能是程序自动建档或人工补录，交由人工裁决）。
"""
import os
import sys
import shutil
import argparse
from collections import defaultdict
from datetime import datetime

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))      # …\pipeline\tools
SALE = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))  # …\sale_file_gen
INFO = os.path.join(SALE, "商品信息")
MANUAL = os.path.join(INFO, "商品资料.xlsx")
PROGRAM = os.path.join(INFO, "商品资料_程序整合版.xlsx")
SHEET = "商品资料"

# 人工列（表头名，按顺序）——只同步这些；程序版 17 列起的自动列不碰
MANUAL_COLS = [
    "SKU", "ASIN", "英文品名", "参考成本价      (RMB)", "手机价格",
    "10月销量得分", "类型", "中文品名", "品牌", "系列", "供应商",
    "型号", "状态", "镜头膜", "SKU", "EAN码",
]


def s(v):
    return "" if v is None else str(v).strip()


def is_error(v):
    """公式错误值（#N/A / #REF! / #VALUE! …）不当作有效新值。"""
    return isinstance(v, str) and v.startswith("#") and v.endswith(("!", "A", "2", "0", "L"))


def is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def headers_of(ws, row=2):
    return [s(c.value) for c in ws[row]]


def find_col(hdr, name, occurrence=0):
    """按表头名找列号（0-based）；occurrence 用于两个同名「SKU」时取第 2 个。"""
    hit = [i for i, h in enumerate(hdr) if h == name]
    return hit[occurrence] if len(hit) > occurrence else None


def norm_header(h):
    """表头归一：成本列带空格/换行，去掉空白再比。"""
    return "".join(str(h).split())


def build_idx(hdr):
    """归一表头 -> 列号（first-wins，两个 SKU 取第一个=A 列主键）。"""
    out = {}
    for i, h in enumerate(hdr):
        n = norm_header(h)
        if n and n not in out:
            out[n] = i
    return out


def load_manual(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    next(it, None)                       # r1 评级说明
    hdr = next(it, None)                 # r2 表头
    idx = build_idx(hdr)
    sku_i = idx.get("SKU")
    if sku_i is None:
        wb.close()
        raise RuntimeError("人工版找不到 SKU 表头")
    rows = {}
    for r in it:
        sku = s(r[sku_i]) if sku_i < len(r) else ""
        if not sku:
            continue
        rows[sku] = r
    wb.close()
    return hdr, idx, rows


def main():
    ap = argparse.ArgumentParser(description="人工版商品资料 → 程序整合版（同步人工列）")
    ap.add_argument("--manual", default=MANUAL, help="人工版路径（只读）")
    ap.add_argument("--program", default=PROGRAM, help="程序整合版路径（写入）")
    ap.add_argument("--apply", action="store_true", help="真正写回；默认只对照")
    ap.add_argument("--no-backup", action="store_true", help="--apply 时不备份（默认备份）")
    args = ap.parse_args()

    if not os.path.isfile(args.manual):
        raise SystemExit(f"人工版不存在：{args.manual}")
    if not os.path.isfile(args.program):
        raise SystemExit(f"程序版不存在：{args.program}")

    m_hdr, m_idx, m_rows = load_manual(args.manual)
    p_hdr, p_idx, p_rows = {}, {}, {}
    wb = load_workbook(args.program)     # 普通模式：保留公式/样式
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb[wb.sheetnames[0]]
    p_hdr_all = headers_of(ws, 2)
    p_idx = build_idx(p_hdr_all)
    p_sku_i = p_idx.get("SKU")
    if p_sku_i is None:
        raise SystemExit("程序版找不到 SKU 表头")

    row_of = {}
    for r in range(3, ws.max_row + 1):
        sku = s(ws.cell(row=r, column=p_sku_i + 1).value)
        if sku:
            row_of[sku] = r

    # 待同步的人工列：两边表头都有的、归一后同名
    sync_cols = []
    for name in MANUAL_COLS:
        n = norm_header(name)
        mi = m_idx.get(n)
        pi = p_idx.get(n)
        if mi is None or pi is None:
            print(f"[跳过] 列 {name!r}：人工版={mi} 程序版={pi}")
            continue
        sync_cols.append((name, mi, pi))

    changes = []           # (sku, row, col, 表头, 旧值, 新值)
    skipped = defaultdict(int)
    new_skus = []
    for sku, mrow in m_rows.items():
        if sku not in row_of:
            new_skus.append(sku)
            continue
        r = row_of[sku]
        for name, mi, pi in sync_cols:
            nv = mrow[mi] if mi < len(mrow) else None
            cell = ws.cell(row=r, column=pi + 1)
            ov = cell.value
            # 保护 1：程序版该格是公式 → 不覆盖（如中文品名 =L&"..."，覆盖会切断联动）
            if is_formula(ov):
                skipped["程序版公式"] += 1
                continue
            # 保护 2：人工版是错误值 #N/A 等 → 不写入（会毁掉程序版正确值）
            if is_error(nv):
                skipped["人工版错误值"] += 1
                continue
            # 保护 3：人工版空 → 不清空程序版已有值
            if not s(nv):
                skipped["人工版空值"] += 1
                continue
            if s(ov) != s(nv):
                changes.append((sku, r, pi + 1, name, ov, nv))

    print(f"人工版 SKU {len(m_rows)} | 程序版 SKU {len(row_of)} | 同步列 {len(sync_cols)}")
    print(f"待改格 {len(changes)} | 人工版新 SKU（程序版无，本次不建行）{len(new_skus)}："
          + ("、".join(new_skus[:10]) if new_skus else "无"))
    if skipped:
        print("已跳过：" + "、".join(f"{k} {v}格" for k, v in skipped.items()))
    if changes:
        print("\n变更样例（前 20）：")
        for sku, r, c, name, ov, nv in changes[:20]:
            print(f"  {sku} 行{r} {name}: {s(ov)[:28]!r} → {s(nv)[:28]!r}")

    if not args.apply:
        print("\n[DRY-RUN] 未写任何文件。加 --apply 写回。")
        wb.close()
        return

    if changes:
        if not args.no_backup:
            bak = args.program + ".bak_manual_" + datetime.now().strftime("%Y%m%d_%H%M%S")
            shutil.copyfile(args.program, bak)
            print(f"[备份] → {os.path.basename(bak)}")
        for sku, r, c, name, ov, nv in changes:
            ws.cell(row=r, column=c).value = nv
        wb.save(args.program)
        print(f"[写入] {args.program} | 改 {len(changes)} 格")
    else:
        print("[幂等] 无变更，未写文件。")
    wb.close()


if __name__ == "__main__":
    main()
