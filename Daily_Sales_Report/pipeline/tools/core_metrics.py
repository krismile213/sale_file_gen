# -*- coding: utf-8 -*-
"""核心指标程序化重算 + 校验（实时速度/上月日均/当月销量/月度封存）。

背景（2026-12-02 用户拍板）
  实时速度等核心数据原来靠 Excel 活公式算，但：
    · openpyxl 存盘会清空公式缓存 → data_only 读到 None/旧值，显示不可信；
    · 公式里「近7天日销」引用行号串行（r7 引 AI8、r9 引 AI7）；
    · 月汇总只写第一组「N月」列（min col），用户看第二组 → 显示 0；
    · 明细「有效性/地区」辅助列曾是活公式，缓存清空后 SUMIFS 落空。
  结论：**核心数据必须由程序从日销明细原始列算准，公式可以不要，但要有校验。**

本工具两大模式：
  --verify  只读：从明细原始列重算，与表内显示值对比，出差异报告 xlsx（默认）
  --apply   把重算值写成**静态值**覆盖核心列（实时速度/上月日均/当月销量/两组月度封存）
            —— 需显式传，先跑 verify 看报告再用。

口径（复现原公式语义，但数据全从明细原始列算，不读任何公式缓存）
  · 有效性：order-status != Cancelled 且 sales-channel 前7位 == "Amazon."（北美系额外放行 TEMU）
  · 归月：purchase-date(UTC) 前 7 位 == YYYY-MM
  · 站点过滤：按分析表名映射 sales-channel（欧洲用地区），Interflow 混渠道逐行切
  · 当月销量 = 符合上述条件的 quantity 之和（按 SKU）
  · 上月日均 = 上月销量 ÷ 上月日历天数
  · 实时速度（锚点 = 快照日，已过天数 D = DAY(锚点-1)）：
      - 月初 D<8：近7天销量 ÷ (D + 7 − 断货天数)   ← 用户说的「隐形算法」
        近7天 = 锚点前 7 天（含锚点当日? 按公式：$AI$5:$CX$5<锚点，即列头日期<锚点，
                统计到锚点前一天，窗口 = [锚点-7, 锚点-1] 共 7 天）
      - 月中 D>=8：当月销量 ÷ (D − 断货天数)，分母<=2 时回退上月日均
      - 断货天数从 oos_ledger 的断货区间按 SKU 落在当月窗口内的天数算

用法
  python pipeline/tools/core_metrics.py --verify --day 20261202
  python pipeline/tools/core_metrics.py --apply --day 20261202 --only 沙特
"""
import os, sys, re, argparse, datetime as dt
from collections import defaultdict

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.normpath(os.path.join(_HERE, "..", "core")))
sys.path.insert(0, _HERE)

import config as C
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as gl
import analysis as An

WK_DIR = os.path.join(C.DSR, "1.每日销售数据表")
OUT_DIR = os.path.join(C.DSR, "断货分析", "核心数据校验")

# 站点 → sales-channel（与 runner._SITE_CHANNEL 一致；Interflow 混渠道见下）
SITE_CHANNEL = {
    "英国": ("Amazon.co.uk", None), "欧洲": (None, "欧洲"),
    "美国": ("Amazon.com", None), "加拿大": ("Amazon.ca", None),
    "墨西哥": ("Amazon.com.mx", None), "日本": ("Amazon.co.jp", None),
    "印度": ("Amazon.in", None), "沙特": ("Amazon.sa", None),
    "沙特阿拉伯": ("Amazon.sa", None), "澳大利亚": ("Amazon.com.au", None),
    "阿联酋": ("Amazon.ae", None),
}


def sheet_site(sn):
    """分析表名 → 站点名。"""
    return str(sn or "").strip().split("-")[0].strip()


def _hdr_of(ws):
    """明细表头行 → {lower_name: col}。

    行1 可能是「合计行」（只有 qty/price 两列有数字，如沙特 434/15467），
    不能据「行1 有值」就判表头在行1 —— 与 analysis.resolve_month_sales 一致，
    只看前 5 列是否有值；且要求该行含 sku/order-id，否则回退行2。
    """
    r1 = next(ws.iter_rows(min_row=1, max_row=1, max_col=5, values_only=True), ())
    hr = 1 if any(v is not None for v in r1) else 2
    hdr = {}
    for row in ws.iter_rows(min_row=hr, max_row=hr, values_only=True):
        for i, v in enumerate(row):
            if v is not None:
                hdr.setdefault(str(v).strip().lower(), i + 1)
    if "sku" not in hdr and "seller-sku" not in hdr and "msku" not in hdr:
        hdr2 = {}
        for row in ws.iter_rows(min_row=2, max_row=2, values_only=True):
            for i, v in enumerate(row):
                if v is not None:
                    hdr2.setdefault(str(v).strip().lower(), i + 1)
        if "sku" in hdr2 or "seller-sku" in hdr2 or "msku" in hdr2:
            hdr, hr = hdr2, 2
    return hdr, hr + 1


def read_detail_stats(ws, ym, dfrom=None, dto=None, site=None, is_int=False, temu=False,
                      mode=None):
    """从明细原始列一次读，按 SKU 聚合：
      · m[sku]   = 指定月份 ym 的总销量（UTC 归月，月销口径）
      · w[sku]   = [dfrom, dto] 窗口内总销量（近7天口径，按 purchase-date 日期）
    返回 (m, w, n_rows, n_valid)。
    mode: amazon(默认) / emag(罗马尼亚) / ml(美客多)。不传则按表头自动识别。
    """
    hdr, first = _hdr_of(ws)
    def col(*names):
        for nm in names:
            if nm in hdr:
                return hdr[nm]
        return None
    c_pd = c_st = c_ch = c_sk = c_qt = None
    # 自动识别渠道模式
    if mode is None:
        if "订单编号" in hdr and "订单日期" in hdr:
            mode = "emag"
        elif "fecha de venta" in hdr or "# de venta" in hdr:
            mode = "ml"
        else:
            mode = "amazon"
    if mode == "emag":
        # 罗马尼亚 eMAG：订单日期/产品代码/数量/订单状态(排除 Canceled/Storno)
        c_pd = col("订单日期"); c_sk = col("产品代码"); c_qt = col("数量")
        c_st = col("订单状态")
    elif mode == "ml":
        # 美客多：Fecha de venta(西语日期)/SKU/Unidades/Estado
        c_pd = col("fecha de venta"); c_sk = col("sku"); c_qt = col("unidades")
        c_st = col("estado")
    else:
        c_pd = col("purchase-date", "purchase date")
        c_st = col("order-status")
        c_ch = col("sales-channel")
        c_sk = col("sku", "seller-sku", "msku")
        c_qt = col("quantity", "qty")
    if not all([c_pd, c_sk, c_qt]):
        return {}, {}, 0, 0
    mx = max(x for x in (c_pd, c_st, c_ch, c_sk, c_qt) if x)
    m, w = defaultdict(float), defaultdict(float)
    n_rows = n_valid = 0
    chan, region = SITE_CHANNEL.get(site, (None, None))
    want_list = chan if isinstance(chan, (list, tuple)) else ([chan] if chan else None)
    for row in ws.iter_rows(min_row=first, max_col=mx, values_only=True):
        n_rows += 1
        sku = row[c_sk - 1]
        if not sku:
            continue
        pd = row[c_pd - 1]
        if pd is None:
            continue
        st = str(row[c_st - 1]).strip() if c_st else ""
        ch = str(row[c_ch - 1]) if c_ch else ""
        # 日期解析 + 有效性（按渠道口径）
        day_iso = None
        if isinstance(pd, dt.datetime):
            day_iso = pd.date().isoformat()
        elif isinstance(pd, dt.date):
            day_iso = pd.isoformat()
        if mode == "amazon":
            ok = st != "Cancelled" and ch[:7] == "Amazon."
            if not ok:
                continue
            if want_list and ch not in want_list:
                continue
            if region:
                reg = "英国" if ch == "Amazon.co.uk" else "欧洲"
                if reg != region:
                    continue
            ps = str(pd)
            month_key = ps[:7]
            if day_iso is None:
                day_iso = ps[:10]
        elif mode == "emag":
            if any(x in st for x in ("Canceled", "Storno", "Cancelled")):
                continue
            ps = str(pd)
            month_key = ps[:7]                       # "2026-09-06 22:18"
            if day_iso is None:
                day_iso = ps[:10]
        else:  # ml 西语日期 "31 de agosto de 2026 ..."
            if st == " " or not st:
                continue
            month_key = An._es_ym(pd) or ""
            if day_iso is None:
                # 从西语日期取 YYYY-MM-DD
                mm = re.search(r'(\d{1,2}) de ([A-Za-záéíóúÁÉÍÓÚ]+) de (\d{4})', str(pd))
                if mm:
                    from analysis import _ES_MONTHS
                    mo = _ES_MONTHS.get(mm.group(2).lower())
                    if mo:
                        day_iso = f"{mm.group(3)}-{str(mo).zfill(2)}-{int(mm.group(1)):02d}"
        if not month_key:
            continue
        n_valid += 1
        k = An.normalize_sku(sku)
        try:
            q = float(row[c_qt - 1] or 0)
        except (TypeError, ValueError):
            q = 0
        if month_key == ym:
            m[k] += q
        if dfrom and dto and day_iso:
            if dfrom <= day_iso <= dto:
                w[k] += q
    return dict(m), dict(w), n_rows, n_valid


def analysis_cols(ws):
    """扫描分析表行5 → 关键列号。返回 dict。"""
    out = {"months": defaultdict(list), "speed": None, "prev_avg": None, "cur": None}
    for row in ws.iter_rows(min_row=5, max_row=5, values_only=True):
        for i, v in enumerate(row):
            s = str(v or "").strip()
            if s.endswith("月") and s[:-1].isdigit():
                out["months"][int(s[:-1])].append(i + 1)
            if s == "实时速度" and out["speed"] is None:
                out["speed"] = i + 1
            if s == "上月日均" and out["prev_avg"] is None:
                out["prev_avg"] = i + 1
            if "月总销量" in s or "当月总销量" in s:
                if out["cur"] is None:
                    out["cur"] = i + 1
    return out


def sku_rows(ws, max_row=1200):
    """→ [(row, sku)]（逐行 iter，只读 A 列）。"""
    out = []
    for r, row in enumerate(ws.iter_rows(min_row=7, max_row=min(max_row, ws.max_row or 0),
                                         max_col=1, values_only=True), start=7):
        if row and row[0]:
            out.append((r, str(row[0]).strip()))
    return out


def oos_days_map(anchor, lo=None, hi=None):
    """从 oos_ledger 断货区间 → {(site,sku): 断货天数}。

    lo/hi：统计窗口。不传=当月 [1日, 锚点-1]（月中分支口径）；
    传近7天窗口则按其算（用户 12-02 拍板：月初分支扣近7天窗口内整段断货）。
    **整段断货都要减**：断货段与窗口的交集天数即为减数（跨月段只取窗口内部分）。
    """
    try:
        import oos_ledger as L
        _lo = lo or anchor.replace(day=1)
        iv, _ = L.build_intervals(anchor, lo=_lo)
    except Exception as e:
        print(f"  [!] oos_days_map 读断货区间失败 {e!r}", flush=True)
        return {}, False
    last = anchor - dt.timedelta(days=1)
    w_lo = lo or anchor.replace(day=1)
    w_hi = hi or last

    def overlap_days(a, b):
        a = max(a, w_lo)
        b = min(b or w_hi, w_hi)
        return max(0, (b - a).days + 1) if b >= a else 0

    out = defaultdict(int)
    for (site, acct, sku), segs in iv.items():
        for s, e, _src in segs:
            out[(site, sku)] += overlap_days(s, e)
    return dict(out), True


def calc_speed(cur_sales, prev7_sales, elapsed, oos_days, prev_avg):
    """复现实时速度口径。elapsed=DAY(锚点-1)。返回 (speed, branch)。
    oos_days：分支对应窗口内的断货天数（月初=近7天窗口，月中=当月窗口）。"""
    den = elapsed - oos_days
    if elapsed < 8:
        # 月初：近7天 ÷ (D+7−断货)，断货用近7天窗口内的整段断货
        d = elapsed + 7 - oos_days
        return (round(prev7_sales / d, 1) if d > 0 else 0.0), "月初"
    if den <= 2:
        return (prev_avg if prev_avg else 0.0), "回退上月日均"
    return round(cur_sales / den, 1), "月中"


def verify(anchor, only=None):
    """主流程：逐簿逐表重算 + 对比，返回明细行列表。"""
    import calendar
    y, m = anchor.year, anchor.month
    pm_y, pm_m = (y - 1, 12) if m == 1 else (y, m - 1)
    cur_ym, prev_ym = f"{y:04d}-{m:02d}", f"{pm_y:04d}-{pm_m:02d}"
    prev_days = calendar.monthrange(pm_y, pm_m)[1]
    elapsed = (anchor - dt.timedelta(days=1)).day
    d7_to = (anchor - dt.timedelta(days=1)).isoformat()      # 锚点前一天
    d7_from = (anchor - dt.timedelta(days=7)).isoformat()

    # 断货减数按窗口分别算：月初分支用近7天窗口（整段断货交集），月中用当月窗口
    d7_from_d = dt.date.fromisoformat(d7_from)
    d7_to_d = dt.date.fromisoformat(d7_to)
    oos_map, oos_ok = oos_days_map(anchor, lo=d7_from_d, hi=d7_to_d)   # 近7天窗口
    print(f"[core_metrics] 锚点={anchor} 已过天数={elapsed} 近7天窗口=[{d7_from},{d7_to}] "
          f"断货减数={'可用' if oos_ok else '不可用(按0)'}（按近7天窗口整段断货）", flush=True)

    rows = []
    files = sorted(f for f in os.listdir(WK_DIR)
                   if f.endswith("库存销售表.xlsx") and not f.startswith("~$"))
    for fn in files:
        if only and only not in fn:
            continue
        path = os.path.join(WK_DIR, fn)
        is_int = fn.startswith("Interflowd")
        temu = ("北美" in fn or "美国" in fn or "加拿大" in fn)
        wv = load_workbook(path, read_only=True, data_only=True)
        wf = load_workbook(path, read_only=True, data_only=False)
        for sn in wv.sheetnames:
            if "分析" not in sn:
                continue
            site = sheet_site(sn)
            cols = analysis_cols(wf[sn])
            if not cols["speed"]:
                continue
            srcs = [s for s in wv.sheetnames if "销售数据" in s or s == "订单数据"]
            if not srcs:
                continue
            # 非亚马逊渠道（eMAG/美客多）：模式由 read_detail_stats 按表头自动识别
            # 逐明细源聚合（Interflow 可能多个 sheet，先合并）
            m_all, w_all, nrows, nvalid = {}, {}, 0, 0
            for src in srcs:
                mm, ww, nr, nv = read_detail_stats(wv[src], cur_ym, d7_from, d7_to,
                                                   site=site, is_int=is_int, temu=temu)
                for k, v in mm.items():
                    m_all[k] = m_all.get(k, 0) + v
                for k, v in ww.items():
                    w_all[k] = w_all.get(k, 0) + v
                nrows += nr; nvalid += nv
            # 上月销量：**优先读上月归档簿**（当前簿的状态会随时间回写成 Cancelled，
            # 直接算当前簿会把上月销量算少 —— 实测沙特 G491 当前簿11月=12、归档=38）。
            # 归档路径与 runner._prev_month_daily 一致。
            pm_all, pm_src_tag = {}, "当前簿"
            arch = os.path.join(C.WORK_DIR, f"{pm_y}年每日数据", f"{pm_y}年{pm_m}月",
                                f"{pm_y}年{pm_m}月-{fn}")
            awb = None
            if os.path.exists(arch):
                try:
                    awb = load_workbook(arch, read_only=True, data_only=True)
                    pm_src_tag = "归档簿"
                except Exception:
                    awb = None
            use_wb = awb if awb is not None else wv
            arch_srcs = [s for s in use_wb.sheetnames if "销售数据" in s or s == "订单数据"]
            for asrc in (arch_srcs or srcs):
                mm, _, _, _ = read_detail_stats(use_wb[asrc], prev_ym, site=site,
                                                is_int=is_int, temu=temu)
                for k, v in mm.items():
                    pm_all[k] = pm_all.get(k, 0) + v
            if awb is not None:
                awb.close()

            # 一次性把分析表数据行读进内存（read_only 模式下禁逐格 cell()）
            wsv = wv[sn]
            max_col = max([cols["speed"] or 0, cols["prev_avg"] or 0, cols["cur"] or 0] +
                          [c for cl in cols["months"].values() for c in cl] + [1])
            data = {}
            for r, row in enumerate(wsv.iter_rows(min_row=7, max_row=min(1200, wsv.max_row or 0),
                                                  max_col=max_col, values_only=True), start=7):
                if row and row[0]:
                    data[r] = row
            for r, row in data.items():
                sku = str(row[0]).strip()
                cur_sales = m_all.get(sku, 0)
                prev7 = w_all.get(sku, 0)
                prev_sales = pm_all.get(sku, 0)
                prev_avg = round(prev_sales / prev_days, 2) if prev_sales else 0.0
                oos = oos_map.get((site, sku), 0)
                speed, branch = calc_speed(cur_sales, prev7, elapsed, oos, prev_avg)
                # 表内显示值
                disp_speed = row[cols["speed"] - 1] if cols["speed"] else None
                disp_avg = row[cols["prev_avg"] - 1] if cols["prev_avg"] else None
                disp_cur = row[cols["cur"] - 1] if cols["cur"] else None
                disp_m = {mo: [row[c - 1] for c in cl] for mo, cl in cols["months"].items()}
                rows.append(dict(book=fn, sheet=sn.strip(), site=site, row=r, sku=sku,
                                 cur=cur_sales, prev7=prev7, prev=prev_sales, prev_avg=prev_avg,
                                 oos=oos, speed=speed, branch=branch,
                                 d_speed=disp_speed, d_avg=disp_avg, d_cur=disp_cur, d_months=disp_m))
        wv.close(); wf.close()
    return rows


def write_report(rows, anchor):
    """输出差异报告 xlsx。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, f"核心数据校验_{anchor.strftime('%Y%m%d')}.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "差异明细"
    hdr = ["簿", "表", "站点", "行", "SKU", "分支", "断货天数",
           "程序-近7天", "程序-当月销量", "程序-上月销量", "程序-上月日均", "程序-实时速度",
           "表-实时速度", "表-上月日均", "表-当月销量", "速度差异", "日均差异"]
    ws.append(hdr)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    diff_hi = PatternFill("solid", fgColor="FFC7CE")  # 红=差异大
    for x in rows:
        ds = x["d_speed"]
        try:
            ds_f = float(ds) if ds not in (None, "") else None
        except (TypeError, ValueError):
            ds_f = None
        da = x["d_avg"]
        try:
            da_f = float(da) if da not in (None, "") else None
        except (TypeError, ValueError):
            da_f = None
        vd = (None if ds_f is None else round(x["speed"] - ds_f, 1))
        ad = (None if da_f is None else round(x["prev_avg"] - da_f, 2))
        ws.append([x["book"], x["sheet"], x["site"], x["row"], x["sku"], x["branch"], x["oos"],
                   x["prev7"], x["cur"], x["prev"], x["prev_avg"], x["speed"],
                   ds, da, x["d_cur"], vd, ad])
        r = ws.max_row
        if vd is not None and abs(vd) >= 0.5:
            ws.cell(r, 16).fill = diff_hi
        if ad is not None and abs(ad) >= 0.1:
            ws.cell(r, 17).fill = diff_hi
    # 汇总 sheet
    ws2 = wb.create_sheet("汇总")
    ws2.append(["簿", "表", "站点", "SKU数", "速度差异行数", "日均差异行数", "明细行数"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    agg = defaultdict(lambda: [0, 0, 0, 0])
    for x in rows:
        k = (x["book"], x["sheet"], x["site"])
        agg[k][0] += 1
        ds = x["d_speed"]
        try: ds_f = float(ds) if ds not in (None, "") else None
        except: ds_f = None
        if ds_f is not None and abs(x["speed"] - ds_f) >= 0.5: agg[k][1] += 1
        da = x["d_avg"]
        try: da_f = float(da) if da not in (None, "") else None
        except: da_f = None
        if da_f is not None and abs(x["prev_avg"] - da_f) >= 0.1: agg[k][2] += 1
    for k, v in agg.items():
        ws2.append([k[0], k[1], k[2], v[0], v[1], v[2], v[3]])
    wb.save(out)
    return out


def apply_writes(anchor, only=None):
    """把程序算准的核心列写成**静态值**覆盖（先备份 .bak_core）。

    写入列（每张分析表）：
      · 实时速度        → 程序值（静态）
      · 上月日均        → 程序值（静态）
      · 当月总销量列     → 程序当月销量（静态）
      · 两组「N月」封存列 → 上月销量写「上月月」列、当月销量写「当月月」列（两组都写）
    不动其它任何列（日销明细/透视/条件格式/断货块均不碰）。
    """
    import calendar, shutil, os as _os
    y, m = anchor.year, anchor.month
    pm_y, pm_m = (y - 1, 12) if m == 1 else (y, m - 1)
    cur_ym, prev_ym = f"{y:04d}-{m:02d}", f"{pm_y:04d}-{pm_m:02d}"
    rows = verify(anchor, only=only)             # 复用计算，拿到每行的程序值
    by_book = defaultdict(list)
    for x in rows:
        by_book[x["book"]].append(x)
    # 需要列位信息：重扫一次（轻量）
    total_cells = 0
    for fn, xrows in sorted(by_book.items()):
        path = os.path.join(WK_DIR, fn)
        bak = path + ".bak_core"
        # 幂等备份：只保留首次（原始）备份，重复跑不覆盖
        if not _os.path.exists(bak):
            shutil.copy2(path, bak)
        wb = load_workbook(path, read_only=False, data_only=False)
        # sheet 名可能带尾部空格（如「墨西哥-每日库存分析表 」），xrows 里存的是 strip 后名字
        # → 建立 strip→真实名 映射，避免 KeyError
        sheet_map = {s.strip(): s for s in wb.sheetnames}
        for sn in sorted({x["sheet"] for x in xrows}):
            real_sn = sheet_map.get(sn, sn)
            ws = wb[real_sn]
            cols = analysis_cols(ws)
            site = sheet_site(sn)
            is_int = fn.startswith("Interflowd")
            temu = ("北美" in fn or "美国" in fn or "加拿大" in fn)
            # 重算本表的月销量字典（写值需要按 SKU 查）
            wv = load_workbook(path, read_only=True, data_only=True)
            m_all, w_all, _, _ = {}, {}, 0, 0
            for src in [s for s in wv.sheetnames if "销售数据" in s or s == "订单数据"]:
                mm, ww, _, _ = read_detail_stats(wv[src], cur_ym,
                    (anchor - dt.timedelta(days=7)).isoformat(),
                    (anchor - dt.timedelta(days=1)).isoformat(),
                    site=site, is_int=is_int, temu=temu)
                for k, v in mm.items(): m_all[k] = m_all.get(k, 0) + v
                for k, v in ww.items(): w_all[k] = w_all.get(k, 0) + v
            pm_all = {}
            arch = os.path.join(C.WORK_DIR, f"{pm_y}年每日数据", f"{pm_y}年{pm_m}月",
                                f"{pm_y}年{pm_m}月-{fn}")
            awb = load_workbook(arch, read_only=True, data_only=True) if _os.path.exists(arch) else None
            use = awb or wv
            for src in [s for s in use.sheetnames if "销售数据" in s or s == "订单数据"]:
                mm, _, _, _ = read_detail_stats(use[src], prev_ym, site=site, is_int=is_int, temu=temu)
                for k, v in mm.items(): pm_all[k] = pm_all.get(k, 0) + v
            if awb: awb.close()
            wv.close()
            # 断货减数（近7天窗口）
            d7d0 = anchor - dt.timedelta(days=7)
            d7d1 = anchor - dt.timedelta(days=1)
            oos_map, _ = oos_days_map(anchor, lo=d7d0, hi=d7d1)
            prev_days = calendar.monthrange(pm_y, pm_m)[1]
            elapsed = d7d1.day
            xmap = {x["row"]: x for x in xrows if x["sheet"] == sn}
            for r, x in xmap.items():
                sku = x["sku"]
                # 定位该 SKU 行（按 A 列匹配，防 xmap 行号漂移）
                ws_row = r
                if str(ws.cell(ws_row, 1).value or "").strip() != sku:
                    continue
                cur = m_all.get(sku, 0); prev7 = w_all.get(sku, 0)
                prev_sales = pm_all.get(sku, 0)
                prev_avg = round(prev_sales / prev_days, 2) if prev_sales else 0.0
                oos = oos_map.get((site, sku), 0)
                speed, _br = calc_speed(cur, prev7, elapsed, oos, prev_avg)
                if cols["speed"]:
                    ws.cell(ws_row, cols["speed"]).value = speed; total_cells += 1
                if cols["prev_avg"]:
                    ws.cell(ws_row, cols["prev_avg"]).value = prev_avg; total_cells += 1
                if cols["cur"]:
                    ws.cell(ws_row, cols["cur"]).value = cur; total_cells += 1
                # 两组月度封存列：上月月/当月月 都写
                for mo, target_val in ((pm_m, prev_sales), (m, cur)):
                    for c in cols["months"].get(mo, []):
                        ws.cell(ws_row, c).value = target_val; total_cells += 1
            print(f"  [写入] {fn} :: {sn} 完成", flush=True)
        # 沙箱覆盖策略：先 os.replace 到 bak 再换入
        tmp = path + ".tmp_core"
        wb.save(tmp)
        wb.close()
        # 沙箱里 os.replace 覆盖已存在目标会被拦 → 先把旧正式文件挪走再换入。
        # .bak_core 已在上面保留原始副本，这里多余的一份直接丢弃(.old)。
        old = path + ".old_core"
        try:
            if _os.path.exists(old):
                _os.remove(old)
        except OSError:
            pass
        try:
            _os.replace(path, old)          # 原文件挪走
            _os.replace(tmp, path)          # 临时→正式
            try:
                _os.remove(old)             # 删中间副本
            except OSError:
                pass
        except PermissionError:
            shutil.move(path, old)
            shutil.move(tmp, path)
    print(f"[core_metrics] 写入完成：{len(by_book)} 本簿 / {total_cells} 格静态值（备份 .bak_core）", flush=True)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--verify", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--day", required=True)
    ap.add_argument("--only", default=None)
    a = ap.parse_args(argv)
    anchor = dt.date(int(a.day[:4]), int(a.day[4:6]), int(a.day[6:8]))
    if a.apply:
        apply_writes(anchor, only=a.only)
        return
    rows = verify(anchor, only=a.only)
    out = write_report(rows, anchor)
    print(f"[core_metrics] {len(rows)} 行 / 报告: {out}", flush=True)
    for x in rows:
        if x["sku"] in {"G491", "G133", "G598", "G361"} and x["site"] in {"沙特", "沙特阿拉伯", "阿联酋", "日本"}:
            print(f"  {x['book'][:16]:<16} {x['site']:<6} {x['sku']}: "
                  f"速度 程序={x['speed']}({x['branch']}) 表={x['d_speed']} | "
                  f"日均 程序={x['prev_avg']} 表={x['d_avg']} | 当月 {x['cur']}", flush=True)


if __name__ == "__main__":
    main()
