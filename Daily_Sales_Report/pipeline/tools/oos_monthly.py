#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""断货月度台账 —— 按月统计「断货次数 / 断货天数 / 持续天数区间」

背景（2026-12-02 需求）
  现有「缺货台账」(oos_ledger.py) 产出的是**逐段**明细：哪个 SKU 哪天开始断、
  哪天结束。业务要的是**按月**的 KPI：
      · 这个月断了几次货
      · 这个月一共断了多少天
      · 每次断了多久（1-3 天 / 4-7 天 / 8-14 天 / 15-30 天 / 31 天以上）
  所以这里不重算断货区间，而是复用 oos_ledger.build_intervals() 的结果重新聚合。

两套口径（务必别混）
  ① 事件口径（按「段」）—— 一次断货算一次，归到**开始那个月**。
     断货次数、持续天数、天数分档都走这套；跨月段整段天数算在开始月。
  ② 日历口径（按「天」）—— 某月内有多少天处于断货状态，跨月段**按天拆开**。
     这是日销表「实时速度」减数（当月缺货天数）的口径，两者必须对得上。

数据源与可信度（重要）
  · 可售快照 CSV：2026-11-13 起（东八区日跑产出，覆盖全 SKU）
  · 历史缺货表：  2026-10-21 起（只含当时缺货的 SKU）
  · 两者都是**稀疏**的（中间有跳天，平均一周 3~5 天）。没数据的日子沿用上一
    状态推断 —— 所以「断货天数」是**推断值**，不是每天实测，会有 ±1~2 天误差。
  · 数据起始日之前的月份统计不出来（显示 0 不代表真没断过货）。
  · 沿用 oos_ledger 的 min_sold=1：近 30 天零销量的 SKU 不计（断不断货对
    速度没有影响，也会把「停售/清仓」的僵尸 SKU 算成断货）。
  · 「上架前」剔除（drop_prelaunch=True，2026-12-02 用户要求）：货还没到、还没开卖的
    空窗不算断货，从「首次可销售」之后才开始算；明细见「上架前剔除」页。

输出
  断货分析/亚马逊/缺货台账/断货月度台账_<YYYYMMDD>.xlsx
    · 月度汇总        站点/账号 × 月份（次数、天数、平均/最长、月末仍在断）
    · 全站按月        只按月合计 + 天数分档
    · 按月×天数区间   月份 × 分档 的段数矩阵
    · 区间明细        每段一行（可直接筛选导出）
    · 上架前剔除      被判定为「上架前空窗」而剔除的段（逐段可核对）
    · 说明            口径、数据源、可信度

用法
  python pipeline/tools/oos_monthly.py                    # 锚点=最新快照，近 6 个月
  python pipeline/tools/oos_monthly.py --day 20261202 --months 12
"""
import os
import sys
import argparse
import datetime as dt
from collections import defaultdict, Counter

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _HERE)
sys.path.insert(0, os.path.normpath(os.path.join(_HERE, "..", "core")))

import oos_ledger as L                                    # noqa: E402
import config as C                                        # noqa: E402
from openpyxl import Workbook                             # noqa: E402
from openpyxl.styles import Font, PatternFill, Alignment  # noqa: E402

HDR_BG = "4472C4"
SUB_BG = "D9E2F3"

# 持续天数分档（业务口径：短断货 vs 长断货的处理优先级完全不同）
BUCKETS = [("1-3天", 3), ("4-7天", 7), ("8-14天", 14),
           ("15-30天", 30), ("31天以上", 10 ** 9)]


def bucket(days):
    for name, hi in BUCKETS:
        if days <= hi:
            return name
    return BUCKETS[-1][0]


def month_split(start, end):
    """把 [start, end] 按自然月拆开 → [(YYYY-MM, 天数)]，跨月段的日历口径基础。"""
    out, cur = [], start
    while cur <= end:
        nxt = (cur.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
        seg_end = min(end, nxt - dt.timedelta(days=1))
        out.append((cur.strftime("%Y-%m"), (seg_end - cur).days + 1))
        cur = seg_end + dt.timedelta(days=1)
    return out


def month_end(ym):
    y, m = int(ym[:4]), int(ym[5:7])
    return dt.date(y + (1 if m == 12 else 0), 1 if m == 12 else m + 1, 1) - dt.timedelta(days=1)


def months_back(anchor, n):
    """anchor 所在月往前推 n-1 个月的 1 日（含当月共 n 个月）。"""
    idx = anchor.year * 12 + (anchor.month - 1) - (n - 1)
    return dt.date(idx // 12, idx % 12 + 1, 1)


# ------------------------------------------------------------------ 取数
def load(anchor, months):
    lo = months_back(anchor, months)
    ivals, stat = L.build_intervals(anchor, lo=lo, drop_prelaunch=True)
    days = stat.get("days") or []
    first_day = L._parse_day(days[0]) if days else lo      # 数据首日（缺货表 10-21）
    rows = []
    for (site, acct, sku), ivs in ivals.items():
        site = L.SITE_ALIAS.get(site, site)
        for start, end, src in ivs:
            e = end if end is not None else anchor - dt.timedelta(days=1)
            if start > e:                     # 锚点当天才断：上月窗口内无天数
                continue
            rows.append(dict(
                site=site, acct=acct, sku=sku, start=start, end=e,
                ongoing=(end is None), days=(e - start).days + 1,
                month=start.strftime("%Y-%m"),
                cross=start.strftime("%Y-%m") != e.strftime("%Y-%m"),
                # 起点落在数据首日 = 数据开始前就断着，不是当月「新发生」，不计次数
                truncated=(start <= first_day),
                split=month_split(start, e), src=src))
    rows.sort(key=lambda r: (r["site"], r["acct"], r["start"], r["sku"]))
    return rows, stat, lo, first_day


# ------------------------------------------------------------------ 聚合
def aggregate(rows):
    """→ (per, cal, skus, bym, cal_m, skus_m, mat)

    断货次数/持续天数/天数分档**只统计 start 晚于数据首日的段**；起点落在首日的
    段单独计「起点截断」——它们在数据开始前就断着，算成本月新增会严重虚高
    （实测 10 月 845 段里 365 段是这种）。日历口径的断货天数仍含它们（确实断了）。
    """
    per = defaultdict(lambda: dict(n=0, durs=[], ongoing=0, trunc=0))
    cal = defaultdict(int)                     # (site,acct,month) → 月内断货天数
    skus = defaultdict(set)                    # (site,acct,month) → SKU 集
    bym = defaultdict(lambda: dict(n=0, durs=[], b=Counter(), trunc=0))
    cal_m = defaultdict(int)
    skus_m = defaultdict(set)
    mat = defaultdict(Counter)                 # 月份 → 分档 → 段数

    for r in rows:
        k = (r["site"], r["acct"], r["month"])
        if r["truncated"]:
            per[k]["trunc"] += 1
            bym[r["month"]]["trunc"] += 1
        else:
            per[k]["n"] += 1
            per[k]["durs"].append(r["days"])
            bym[r["month"]]["n"] += 1
            bym[r["month"]]["durs"].append(r["days"])
            bk = bucket(r["days"])
            bym[r["month"]]["b"][bk] += 1
            mat[r["month"]][bk] += 1
        if r["ongoing"]:
            per[k]["ongoing"] += 1
        for m, d in r["split"]:
            cal[(r["site"], r["acct"], m)] += d
            cal_m[m] += d
            skus[(r["site"], r["acct"], m)].add(r["sku"])
            skus_m[m].add((r["site"], r["acct"], r["sku"]))
    return per, cal, skus, bym, cal_m, skus_m, mat


def _stat_cells(durs):
    n = len(durs)
    return (round(sum(durs) / n, 1) if n else 0), (max(durs) if n else 0)


# ------------------------------------------------------------------ 写表
def _head(ws, heads, widths, freeze="A2"):
    ws.append(heads)
    for c in range(1, len(heads) + 1):
        cell = ws.cell(1, c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=HDR_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    ws.freeze_panes = freeze
    ws.row_dimensions[1].height = 30


def write_xlsx(path, day, anchor, lo, rows, stat, months, first_day):
    per, cal, skus, bym, cal_m, skus_m, mat = aggregate(rows)
    all_months = sorted(set(bym) | set(cal_m))
    wb = Workbook()

    # ---------- 1 月度汇总（站点/账号 × 月份）----------
    ws = wb.active
    ws.title = "月度汇总"
    heads = ["站点", "账号", "月份", "新增断货次数", "起点截断段数", "涉及SKU数",
             "月内断货天数", "平均持续天数", "最长持续天数", "期末仍在断"]
    _head(ws, heads, (14, 11, 11, 14, 13, 12, 13, 13, 13, 12))
    keys = sorted({(s, a, m) for (s, a, m) in per} | {(s, a, m) for (s, a, m) in cal})
    # 预先按 (站点,账号,月) 归好，避免逐行扫全表
    # 「月末仍在断」的基准日：正常月取月末，**当月取锚点−1**（月还没过完，
    # 否则 12 月初会把 94 个正在断的 SKU 显示成 0）
    A_end = anchor - dt.timedelta(days=1)
    alive = defaultdict(int)                   # (site,acct,month) → 该月末仍在断的段数
    for r in rows:
        s, a = r["site"], r["acct"]
        m0 = r["start"].strftime("%Y-%m")
        for m in all_months:
            if m < m0:
                continue
            if r["end"] >= min(month_end(m), A_end):
                alive[(s, a, m)] += 1
    for s, a, m in keys:
        o = per.get((s, a, m), dict(n=0, durs=[], ongoing=0, trunc=0))
        avg, mx = _stat_cells(o["durs"])
        ws.append([s, a, m, o["n"], o["trunc"], len(skus.get((s, a, m), set())),
                   cal.get((s, a, m), 0), avg, mx, alive.get((s, a, m), 0)])
    ws.auto_filter.ref = ws.dimensions

    # ---------- 2 全站按月 ----------
    ws = wb.create_sheet("全站按月")
    heads = ["月份", "新增断货次数", "起点截断段数", "涉及SKU数", "月内断货天数",
             "平均持续天数", "最长持续天数"] + [b[0] for b in BUCKETS]
    _head(ws, heads, (11, 14, 13, 12, 13, 13, 13) + (11,) * len(BUCKETS))
    for m in all_months:
        o = bym.get(m, dict(n=0, durs=[], b=Counter(), trunc=0))
        avg, mx = _stat_cells(o["durs"])
        ws.append([m, o["n"], o["trunc"], len(skus_m.get(m, set())), cal_m.get(m, 0), avg, mx]
                  + [o["b"].get(b[0], 0) for b in BUCKETS])
    # 合计行（截断段不参与平均/分档）
    if rows:
        all_durs = [r["days"] for r in rows if not r["truncated"]]
        avg, mx = _stat_cells(all_durs)
        ws.append(["合计", sum(v["n"] for v in bym.values()),
                   sum(v["trunc"] for v in bym.values()),
                   len({(r["site"], r["acct"], r["sku"]) for r in rows}),
                   sum(cal_m.values()), avg, mx]
                  + [sum(v["b"].get(b[0], 0) for v in bym.values()) for b in BUCKETS])
        for c in range(1, len(heads) + 1):
            ws.cell(ws.max_row, c).font = Font(bold=True)
            ws.cell(ws.max_row, c).fill = PatternFill("solid", fgColor=SUB_BG)
    note = ws.max_row + 2
    ws.cell(note, 1, "注：「起点截断段数」= 断货起点落在数据首日"
                     f"（{first_day}），是此前就在断、首次被记录，不计入新增次数与天数分档。")
    ws.cell(note, 1).font = Font(italic=True, color="808080")

    # ---------- 3 按月×天数区间 ----------
    ws = wb.create_sheet("按月×天数区间")
    ws.append(["开始月份 \\ 持续天数"] + [b[0] for b in BUCKETS] + ["合计"])
    for c in range(1, len(BUCKETS) + 3):
        ws.cell(1, c).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, c).fill = PatternFill("solid", fgColor=HDR_BG)
        ws.cell(1, c).alignment = Alignment(horizontal="center", wrap_text=True)
    ws.column_dimensions["A"].width = 18
    for c in range(2, len(BUCKETS) + 3):
        ws.column_dimensions[ws.cell(1, c).column_letter].width = 11
    ws.freeze_panes = "B2"
    for m in all_months:
        ws.append([m] + [mat[m].get(b[0], 0) for b in BUCKETS] + [sum(mat[m].values())])
    if all_months:
        ws.append(["合计"] + [sum(mat[m].get(b[0], 0) for m in all_months) for b in BUCKETS]
                  + [sum(sum(mat[m].values()) for m in all_months)])
        for c in range(1, len(BUCKETS) + 3):
            ws.cell(ws.max_row, c).font = Font(bold=True)
            ws.cell(ws.max_row, c).fill = PatternFill("solid", fgColor=SUB_BG)
    ws.cell(ws.max_row + 2, 1, "注：只统计起点晚于数据首日的段；起点截断的段天数为下限、不可信，已剔除。")
    ws.cell(ws.max_row, 1).font = Font(italic=True, color="808080")

    # ---------- 4 区间明细 ----------
    ws = wb.create_sheet("区间明细")
    heads = ["站点", "账号", "SKU", "断货开始", "断货结束", "持续天数",
             "是否仍在断", "是否跨月", "开始月份", "起点截断", "数据源"]
    _head(ws, heads, (14, 11, 12, 12, 12, 10, 11, 10, 11, 10, 8))
    for r in rows:
        ws.append([r["site"], r["acct"], r["sku"], r["start"].strftime("%Y-%m-%d"),
                   r["end"].strftime("%Y-%m-%d"), r["days"],
                   "是" if r["ongoing"] else "", "是" if r["cross"] else "",
                   r["month"], "是" if r["truncated"] else "", r["src"]])
    ws.auto_filter.ref = ws.dimensions

    # ---------- 4.5 上架前剔除 ----------
    pre = stat.get("prelaunch") or []
    ws = wb.create_sheet("上架前剔除")
    heads = ["站点", "账号", "SKU", "空窗开始", "空窗结束", "天数", "剔除原因"]
    _head(ws, heads, (14, 11, 12, 12, 12, 8, 46))
    for site, acct, sku, s0, e0 in sorted(pre, key=lambda x: (x[0], x[1], x[3], x[2])):
        e1 = e0 if e0 is not None else anchor - dt.timedelta(days=1)
        ws.append([L.SITE_ALIAS.get(site, site), acct, sku,
                   s0.strftime("%Y-%m-%d"), e1.strftime("%Y-%m-%d"),
                   (e1 - s0).days + 1,
                   "首次可售之前：空窗当天近30天销量=0，结束于第一次观察到有货"])
    ws.auto_filter.ref = ws.dimensions
    ws.cell(ws.max_row + 2, 1, "注：这些段是「货还没到 / 第一次补货之前」的空窗，按口径不算断货，"
                               "已从全部次数、天数、分档中剔除。").font = Font(italic=True, color="808080")

    # ---------- 5 说明 ----------
    ws = wb.create_sheet("说明")
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 96
    lines = [
        ("生成日期", day + f"（锚点 {anchor}，统计窗口 {lo} ~ {anchor - dt.timedelta(days=1)}）"),
        ("统计窗口", f"近 {months} 个月（--months 可调）"),
        ("口径① 事件", "一次断货 = 一段连续「可售=0」区间，归到**开始月份**。断货次数、持续天数、天数分档走这套；跨月段整段天数算在开始月。"),
        ("口径② 日历", "月内断货天数 = 该月有多少天处于断货状态，跨月段按天拆开。与日销表「实时速度」的减数（当月缺货天数）同口径。"),
        ("当月为部分月", f"当月（{anchor.strftime('%Y-%m')}）只统计到锚点前一日 {A_end}，所以次数/天数都是**截至目前**的累计，不是整月；和上个完整月直接比会显得小，属正常。"),
        ("天数区间", "按每段持续天数分 5 档：1-3 / 4-7 / 8-14 / 15-30 / 31 天以上。短断货多为补货不及时，长断货多为断货未补或停售。"),
        ("起点截断", f"数据首日 {first_day} 当天开始的段，是「此前就在断、首次被记录」，不是当月新发生 → 单独计「起点截断段数」，不进新增次数/平均天数/天数分档。它们的持续天数是**下限**（真实起点更早）。"),
        ("上架前剔除", f"共剔除 {len(pre)} 段：某 SKU 的**首段**若①结束于「第一次观察到可售>0」之前（即第一次补货到货时才收口），"
                     "②段内最后一次仍缺货的报表里「今年累计销量」= 0，③空窗开始当天「近30天销量」= 0，"
                     "则说明这期间只是货没到、还没开卖，不算断货 —— 断货从「首次可销售」之后才开始算。"
                     "三个条件缺一不可（只用近30天会误杀「断货前卖过、30 天窗口刚好滑出」的真断货）。"
                     "明细见「上架前剔除」页。"),
        ("数据源·快照", f"{len(stat.get('snap_days', []))} 天：{', '.join(stat.get('snap_days', [])) or '无'}"),
        ("数据源·缺货表", f"{len(stat.get('hist_days', []))} 天：{', '.join(stat.get('hist_days', [])) or '无'}"),
        ("可信度提示", "两个数据源都是稀疏的（有跳天），无数据的日子沿用上一状态推断 → 断货天数为推断值，误差约 ±1~2 天。数据起始日（缺货表 2026-10-21 / 快照 2026-11-13）之前的月份统计不到。"),
        ("建议使用范围", "2026-12 起每日都有全 SKU 快照，状态判定最可靠，月度对比建议以 12 月为基准；10 月（只有缺货表、跳天最多）仅作参考。"),
        ("样本过滤", f"近 30 天零销量的 SKU 不计入（本次剔除 {stat.get('dropped_no_sales', 0)} 个）——它们断不断货对日均速度没有影响。"),
        ("仍在断", "「期末仍在断」= 到该月月底仍在断的段数；当月取锚点前一日为基准。结束日写锚点−1，与台账写回工作簿的口径一致。"),
        ("数据源标记", "「快照」= 从可售快照 CSV 判定（覆盖全 SKU，可信）；「缺货表」= 从每日缺货表判定（只含当时缺货的 SKU，跳天多）。"),
    ]
    for a, b in lines:
        ws.append([a, b])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
        ws.cell(ws.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=2, max_col=2):
        ws.row_dimensions[row[0].row].height = 32

    wb.save(path)
    return dict(months=all_months, n_seg=len(rows))


# ------------------------------------------------------------------ main
def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--day", default=None, help="锚点日 YYYYMMDD（默认最新快照）")
    ap.add_argument("--months", type=int, default=6, help="统计近几个月（默认 6）")
    a = ap.parse_args(argv)

    day = a.day
    if not day:
        snap_dir, d = C.latest_snapshot()
        day = d
    if not day:
        print("[月度台账] 找不到快照日，放弃")
        return 1
    anchor = L._parse_day(day)
    print(f"[月度台账] 锚点 {anchor}，近 {a.months} 个月")

    rows, stat, lo, first_day = load(anchor, a.months)
    print(f"[月度台账] 数据源：快照 {len(stat.get('snap_days', []))} 天 / "
          f"缺货表 {len(stat.get('hist_days', []))} 天；窗口 {lo} 起；数据首日 {first_day}")
    if not rows:
        print("[月度台账] 窗口内没有断货区间（不出表）")
        return 0
    trunc = sum(1 for r in rows if r["truncated"])
    print(f"[月度台账] {len(rows)} 段断货（起点截断 {trunc} 段，上架前剔除 "
          f"{len(stat.get('prelaunch') or [])} 段），涉及 "
          f"{len({(r['site'], r['acct'], r['sku']) for r in rows})} 个 SKU / "
          f"{len({(r['site'], r['acct']) for r in rows})} 个站点账号")

    os.makedirs(L.OUT_DIR, exist_ok=True)
    out = os.path.join(L.OUT_DIR, f"断货月度台账_{day}.xlsx")
    meta = write_xlsx(out, day, anchor, lo, rows, stat, a.months, first_day)
    print(f"[月度台账] 月份 {meta['months']}")
    print(f"[月度台账] 完成：{out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
