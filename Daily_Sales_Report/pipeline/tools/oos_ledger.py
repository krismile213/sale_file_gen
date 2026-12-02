# -*- coding: utf-8 -*-
"""缺货台账（断货起止）自动维护 —— C 方案

背景
  日销表「实时速度」= 当月累计 ÷ (已过天数 − 当月缺货天数)。
  减数来自各簿「透视」表里那张**手工维护**的缺货起止表（型号/开始/结束/上月/当月）。
  实测该表自 2026-09-13 起没人再动 → 减数恒 0 → 断过货的 SKU 日均被低估、
  可售天数虚高、一级（可售天数+7 < 备货天数）漏判。
  实例：G593（应为 0.6，表里 0.3）、G588（15÷12=1.3，实际 11 月断过货）。

做法
  ① 每天落一份全站点「可售快照」CSV —— 由 shortage_report 顺手产出（零额外读盘）
  ② 从「快照历史 + 历史缺货表」回推每个 (站点, 账号, SKU) 的断货区间
  ③ 写回各簿缺货起止表的「开始时间 / 结束时间」两列；上月/当月天数是活公式，自动重算

表块几何不靠猜
  每张分析表的「实时速度」公式里就写着缺货表的引用区间，例如
      SUMPRODUCT((数据透视图!$B$14:$B$380=A7)*(数据透视图!$E$14:$F$380))
  → 表块 = 数据透视图 的 B 列(SKU) / E..F 列(上月..当月) / 第 14~380 行。
  单列区间给 SKU 列与容量上限，双列区间给「上月/当月」，于是
      sku_col = c1, 上月 = c1', 当月 = c1'+1, 结束 = c1'-1, 开始 = c1'-2
  这样 12 本簿里 6 种不同的列偏移（AD/T/AN 三种速度列、D/L/I/P 四种 SKU 列）全部自动适配。

关键口径（照抄日销表公式语义，别自己发明）
  · 分母是「已过天数」= DAY(锚点−1)，即统计到**锚点前一天**。
    所以「至今仍断」的结束时间要写 **锚点−1**，不能写锚点、更不能留空：
      · 写锚点  → 当月天数 = 锚点−开始+1，比分母窗口多算 1 天（G593 会得 0.75，不是 0.6）
      · 留空    → Excel 里 D−C+1 变成巨大负数，速度被压成 0.0（比不填更糟）
      · 写锚点−1 → 当月天数 = 结束−开始+1，正好落在分母窗口内（G593 = 3÷(12−7) = 0.6 ✓）
  · 只写「上月 1 日」之后的区间；更早的只作历史

用法
  python pipeline/tools/oos_ledger.py --scan               只读盘点（表块/容量/现状）
  python pipeline/tools/oos_ledger.py --backfill           回推 + 出复核表（不写簿）
  python pipeline/tools/oos_ledger.py --backfill --apply   写回（先备份 .oos_bak）
  python pipeline/tools/oos_ledger.py --extend --apply     日跑：延到锚点 + 补新断货
"""
import os, re, sys, csv, shutil, argparse, datetime as dt
from collections import defaultdict, Counter

_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.normpath(os.path.join(_HERE, "..", "core")))

import config as C                                        # noqa: E402
from openpyxl import load_workbook, Workbook              # noqa: E402
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci   # noqa: E402
from openpyxl.styles import Font, PatternFill, Alignment  # noqa: E402

WK_DIR = os.path.join(C.DSR, "1.每日销售数据表")
SHORT_DIR = os.path.join(C.DSR, "断货分析", "亚马逊", "每日缺货")
SNAP_BASE = C.SNAP_BASE
OUT_DIR = os.path.join(C.DSR, "断货分析", "亚马逊", "缺货台账")

SKIP_BOOKS = {"2美客多墨西哥空运装箱单20261021.xlsx",
              "5-2美客多墨西哥空运装箱单20261014.xlsx",
              "商品资料对照-差异清单.xlsx"}
SITE_ALIAS = {"澳洲": "澳大利亚", "沙特": "沙特阿拉伯",
              "墨西哥-美客多": "墨西哥", "墨西哥美客多": "墨西哥"}


# ------------------------------------------------------------------ 簿清单
def book_list():
    """→ [(文件名, 账号)]；只取含「透视」表的库存销售簿"""
    out = []
    for fn in sorted(os.listdir(WK_DIR)):
        if not fn.endswith(".xlsx") or fn.startswith("~$") or fn in SKIP_BOOKS:
            continue
        if fn.startswith("Interflowd"):
            acct = "interflow"
        elif "美客多" in fn:
            acct = "美客多"
        elif "罗马尼亚" in fn:
            acct = "eMAG"
        else:
            acct = "主账号"
        out.append((fn, acct))
    return out


# ------------------------------------------------------------------ 表块
_RE_REF = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fff]+))!"
                     r"\$?([A-Z]{1,2})\$?(\d+):\$?([A-Z]{1,2})\$?(\d+)")


def _arr_text(v):
    return getattr(v, "text", v)


def blocks_from_formula(wb):
    """从「实时速度」公式反解缺货表块几何。

    → [dict(sheet, sku_col, start_col, up_col, cur_col, r_lo, r_hi,
            hdr, first, last, site, site_col, speed_col)]
    """
    out, seen = [], set()
    for ws in wb.worksheets:
        if "分析表" not in ws.title:
            continue
        speed_col = None
        for c in range(1, min(ws.max_column, 260) + 1):
            v = ws.cell(5, c).value
            if isinstance(v, str) and "实时速度" in v:
                speed_col = c
                break
        if not speed_col:
            continue
        f = _arr_text(ws.cell(7, speed_col).value)
        if not isinstance(f, str):
            continue
        sku_ref = mon_ref = None
        sku_raw = mon_raw = None
        for m in _RE_REF.finditer(f):
            sheet = m.group(1) or m.group(2)
            if not sheet or sheet.startswith("每日销售") or "库存记录" in sheet:
                continue
            c1, r1, c2, r2 = m.group(3), int(m.group(4)), m.group(5), int(m.group(6))
            if c1 == c2 and sku_ref is None and r2 - r1 > 20:
                sku_ref = (sheet, ci(c1), r1, r2)
                sku_raw = m.group(0)
            elif c1 != c2 and ci(c2) == ci(c1) + 1 and mon_ref is None:
                mon_ref = (sheet, ci(c1), r1, r2)
                mon_raw = m.group(0)
        if not sku_ref or not mon_ref:
            continue
        if sku_ref[0] != mon_ref[0]:
            continue
        key = (sku_ref[0], sku_ref[1])
        if key in seen:
            continue
        seen.add(key)
        sh = wb[sku_ref[0]]
        sku_col, up_col = sku_ref[1], mon_ref[1]
        r_lo, r_hi = sku_ref[2], sku_ref[3]
        # 表头行 = r_lo - 1（区间首行即首条数据行）
        hdr = r_lo - 1
        last = hdr
        r = r_lo
        while r <= sh.max_row:
            v = sh.cell(r, sku_col).value
            if v is None or (isinstance(v, str) and not v.strip()):
                break
            last = r
            r += 1
        site = _site_of(sh, sku_col - 1, r_lo, last)
        out.append(dict(sheet=sku_ref[0], sku_col=sku_col,
                        start_col=up_col - 2, end_col=up_col - 1,
                        up_col=up_col, cur_col=up_col + 1,
                        r_lo=r_lo, r_hi=r_hi, hdr=hdr, first=r_lo, last=last,
                        site=site, site_col=sku_col - 1,
                        speed_col=speed_col, speed_sheet=ws.title,
                        sku_raw=sku_raw, mon_raw=mon_raw))
    return out


def _bump_ref_hi(txt, raw, new_hi):
    """把 `数据透视图!$B$8:$B$140` 的结尾行号换成 new_hi（其余一字不动）"""
    m = re.match(r"^(.*!\$?[A-Z]{1,2}\$?)(\d+)(:\$?[A-Z]{1,2}\$?)(\d+)$", raw)
    if not m:
        return txt, 0
    pat = re.compile(r"(\$?[A-Z]{1,2}\$?%s:\$?[A-Z]{1,2}\$?)%s(?!\d)"
                     % (m.group(2), m.group(4)))
    return pat.subn(lambda mm: mm.group(1) + str(new_hi), txt)


def ensure_capacity(wb, b, need):
    """块容量不够时，把「实时速度」公式里的引用上限往后扩。

    必须同时做两件事，少一件都白改：
      ① 公式区间末尾行号 $140 → $320，否则写在第 141 行以后的行根本不被 SUMIF 到
      ② 块的 r_hi 跟着放宽，否则 write_book 仍判「超上限」拒绝写
    → 扩出来的行数（0 = 没动）
    """
    cap = b["r_hi"] - b["last"]
    if need <= cap or not b.get("sku_raw"):
        return 0
    new_hi = b["last"] + need + 20
    ws = wb[b["speed_sheet"]]
    n = 0
    for r in range(7, ws.max_row + 1):
        c = ws.cell(r, b["speed_col"])
        v = c.value
        t = getattr(v, "text", v)
        if not isinstance(t, str) or ("SUMIF" not in t and "SUMPRODUCT" not in t):
            continue
        t2, cnt = _bump_ref_hi(t, b["sku_raw"], new_hi)
        t2, cnt2 = _bump_ref_hi(t2, b["mon_raw"], new_hi)
        if cnt or cnt2:
            c.value = t2
            n += 1
    b["r_hi"] = new_hi
    print(f"     [扩区间] {ws.title} 速度列 {gl(b['speed_col'])} 改 {n} 条公式，"
          f"引用上限 {b['r_lo']}+{cap} → R{new_hi}")
    return n


# ⚠️ 必须用 `[^"]*`（允许空串）而不是 `[^"]+`：
#   站点公式形如 =IF(B10<>"","日本","")，引号是 **成对连续** 出现的。
#   用 + 号时正则从 `<>""` 的第二个引号起算，会把中间的逗号当成内容 → 站点读成 ","
_RE_Q = re.compile(r'"([^"]*)"')
_RE_CJK = re.compile(r"[\u4e00-\u9fff]")


def _site_of(ws, col, r1, r2):
    """从站点列公式里读站点字面量：=IF(B10<>"","日本","") → 日本"""
    if col < 1:
        return ""
    cnt = Counter()
    for r in range(r1, min(r2, r1 + 8) + 1):
        t = _arr_text(ws.cell(r, col).value)
        if isinstance(t, str) and "=" in t:
            for m in _RE_Q.findall(t):
                m = m.strip()
                if m and _RE_CJK.search(m):
                    cnt[m] += 1
    return cnt.most_common(1)[0][0] if cnt else ""


def _as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def read_rows(ws, b):
    out = []
    for r in range(b["first"], b["last"] + 1):
        sku = ws.cell(r, b["sku_col"]).value
        if not isinstance(sku, str) or not sku.strip():
            continue
        out.append((r, sku.strip(),
                    _as_date(ws.cell(r, b["start_col"]).value),
                    _as_date(ws.cell(r, b["end_col"]).value)))
    return out


def _same_span(s0, e0, start, end):
    """两段断货是否"同一段"（重叠或紧邻，中间没有完整的在货日）。

    ⚠️ 这是 write_book 落位规则②的判据。旧实现用「开始日落在同一月」判断，
    会把同月里两段**独立**断货（中间隔了有货日）误当成一段修正，后段覆盖前段，
    导致 G372 墨西哥这类 SKU：台账两段 `11-02~11-09` + `11-13~11-17`，
    簿里只剩后者 —— 缺货天数少算、分母偏大、日均反复偏小（11-19 修）。

    正确判据：两段区间只要**不重叠也不紧邻**（gap ≥ 2 天 ⇒ 中间至少隔了 1 个
    有货日，build_intervals 必然把它们切成两段），就绝不能合并，必须另起一行。
    e0/end 为 None（仍断）按无穷远处理。
    """
    if s0 is None or start is None:
        return False
    far = dt.date(2099, 12, 31)
    e0h = e0 if e0 is not None else far
    endh = end if end is not None else far
    return (start - e0h).days <= 1 and (s0 - endh).days <= 1


def scan(detail=False):
    """只读盘点：每本簿每张表的块几何 + 现有行 + 容量"""
    print(f"{'簿':<34}{'表':<22}{'站点':<10}{'SKU列':>6}{'起':>4}{'止':>4}"
          f"{'已用':>6}{'上限':>6}{'余量':>6}{'速度列':>7}")
    print("-" * 118)
    tot = []
    for fn, acct in book_list():
        p = os.path.join(WK_DIR, fn)
        try:
            wb = load_workbook(p, read_only=False)
        except Exception as e:                                  # noqa: BLE001
            print(f"{fn}: 打不开 {e!r}")
            continue
        blocks = blocks_from_formula(wb)
        for b in blocks:
            used = b["last"] - b["first"] + 1
            cap = b["r_hi"] - b["r_lo"] + 1
            print(f"{fn:<34}{b['sheet']:<22}{b['site'] or '?':<10}"
                  f"{gl(b['sku_col']):>6}{b['first']:>4}{b['last']:>4}"
                  f"{used:>6}{cap:>6}{cap - used:>6}{gl(b['speed_col']):>7}")
            tot.append((fn, acct, b, used, cap))
        wb.close()
    print("-" * 118)
    print(f"共 {len(tot)} 个表块；余量最紧的 5 个：")
    for fn, acct, b, used, cap in sorted(tot, key=lambda x: x[4] - x[3])[:5]:
        print(f"   {fn} / {b['sheet']} / {b['site']}  余 {cap - used} 行")
    return tot


# ------------------------------------------------------------------ 数据源
def load_snapshots():
    """→ ({day: {(site,acct,sku): avail}}, [days])  读 可售快照/{day}.csv"""
    per_day = {}
    for per in sorted(os.listdir(SNAP_BASE)) if os.path.isdir(SNAP_BASE) else []:
        d = os.path.join(SNAP_BASE, per, "可售快照")
        if not os.path.isdir(d):
            continue
        for fn in sorted(os.listdir(d)):
            if not fn.endswith(".csv") or fn.startswith("~$"):
                continue
            day = fn[:-4]
            if not re.fullmatch(r"\d{8}", day):
                continue
            m = {}
            try:
                with open(os.path.join(d, fn), encoding="utf-8-sig") as fh:
                    for row in csv.DictReader(fh):
                        m[(row["site"], row["acct"], row["sku"])] = \
                            int(float(row.get("avail") or 0))
            except Exception as e:                              # noqa: BLE001
                print(f"  [!] 快照 {day} 读不了 {e!r}")
                continue
            per_day[day] = m
    return per_day, sorted(per_day)


# 缺货表列位**会漂移**，只能按表头名找（写死下标 = 静默读错列，2026-12-02 实测踩坑）：
#   · 20261021 布局 : row[5]=可售库存 row[8]=近30天  → 写死 row[8] 把「近30天销量」当可售，
#                     于是近30天零销量的 SKU 全被误判成断货（"10 月起点截断 365 段"的真相）
#   · 20261202 布局 : row[8]=销量评级(文本) row[9]=可售库存 row[17]=近30天
#                     → 写死 row[8] 全部解析失败变 None，等于丢掉整段历史状态
HIST_COLS = {"site": 1, "acct": 2, "sku": 3, "avail": 8, "q30": 12}
HIST_ALIAS = {
    "site": ("站点",),
    "acct": ("账号",),
    "sku": ("SKU",),
    "avail": ("可售库存", "可售"),
    "q30": ("近30天", "近30天销量"),
    "ytd": ("今年累计",),
}


def _hist_cols(ws):
    """按第 2 行表头定位列 → {site,acct,sku,avail,q30: idx}；认不出的键保留旧默认值并告警。"""
    out = dict(HIST_COLS)
    try:
        hdr = [str(v).strip() if v is not None else ""
               for v in next(ws.iter_rows(min_row=2, max_row=2, values_only=True))]
    except StopIteration:
        return out
    miss = []
    for key, names in HIST_ALIAS.items():
        hit = next((i for i, h in enumerate(hdr) if h in names), None)
        if hit is None:
            miss.append(key)
        else:
            out[key] = hit
    if {"avail", "q30"} & set(miss):
        print(f"  [!] 缺货表表头认不出 {miss}，回退旧列位 "
              f"(avail={out['avail']}, q30={out['q30']})：{hdr[:20]}")
    return out


def load_hist_reports():
    """→ ({day: {(site,acct,sku): avail|None}}, {day: {k: 近30天}}, {day: {(site,acct): 行数}}, [days], {day: {k: 今年累计}})

    ⚠️ 三条必须区分开的语义（血泪）：
      ① avail = 0     → 明确断货
      ② avail > 0     → 明确有货
      ③ avail = None  → **当天可售列是空的，属于「不知道」**。
         实例：20261028 美客多整列 214 行全是空（当天 Resumen 报告缺失），
         若把空当 0，会凭空造出 214 段假断货（实测过）。
      另外，「表里没有这个 SKU」只在**当天该站点覆盖正常**时才等于「不缺货」，
      所以同时回传每站点每天的行数，供调用方做覆盖度闸门。
    """
    per_day, counts, q30_day, ytd_day = {}, {}, {}, {}
    if not os.path.isdir(SHORT_DIR):
        return per_day, q30_day, counts, [], ytd_day
    for day in sorted(os.listdir(SHORT_DIR)):
        if not re.fullmatch(r"\d{8}", day):
            continue
        d = os.path.join(SHORT_DIR, day)
        p = next((os.path.join(d, f) for f in sorted(os.listdir(d))
                  if f.endswith(".xlsx") and not f.startswith("~$")), None)
        if not p:
            continue
        try:
            wb = load_workbook(p, read_only=True, data_only=True)
        except Exception as e:                                  # noqa: BLE001
            print(f"  [!] 历史缺货表 {day} 读不了 {e!r}")
            continue
        sn = "全部缺货" if "全部缺货" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sn]
        col = _hist_cols(ws)
        need = max(col.values()) + 1
        m, cnt, qm, ym = {}, Counter(), {}, {}
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or len(row) < need or row[col["sku"]] is None:
                continue
            site, acct, sku = row[col["site"]], row[col["acct"]], row[col["sku"]]
            if not site or not sku:
                continue
            site, acct = str(site).strip(), str(acct).strip()
            raw = row[col["avail"]]
            if raw in (None, ""):
                avail = None                        # 未知，不能当 0
            else:
                try:
                    avail = int(float(raw))
                except (TypeError, ValueError):
                    avail = None
            k = (site, acct, str(sku).strip())
            m[k] = avail
            cnt[(site, acct)] += 1
            try:
                qm[k] = int(float(row[col["q30"]]))  # 近30天销量
            except (TypeError, ValueError):
                pass
            if "ytd" in col:
                try:
                    ym[k] = int(float(row[col["ytd"]]))   # 今年累计销量
                except (TypeError, ValueError):
                    pass
        wb.close()
        per_day[day] = m
        q30_day[day] = qm
        ytd_day[day] = ym
        counts[day] = cnt
    return per_day, q30_day, counts, sorted(per_day), ytd_day


def site_reliable(counts, days, frac=0.5):
    """{(day, site, acct): 当天覆盖是否可信}

    判据 = 该站点当天行数 ≥ 自身中位数的 frac 倍。
    缺报告的日子（如 20261103/04/06 全站只有平时的 1/5）标 False，
    这些天的「表里没有」不能解释成「不缺货」，只能沿用前一天状态。
    """
    import statistics
    med = {}
    sites = {(s, a) for d in days for (s, a) in counts.get(d, {})}
    for s, a in sites:
        vals = [counts[d][(s, a)] for d in days if counts.get(d, {}).get((s, a), 0) > 0]
        if vals:
            med[(s, a)] = statistics.median(vals)
    out = {}
    for d in days:
        for (s, a), n in counts.get(d, {}).items():
            m0 = med.get((s, a), 0)
            out[(d, s, a)] = (n >= frac * m0) if m0 else True
    return out


def build_intervals(anchor, min_sold=1, lo=None, drop_prelaunch=False):
    """→ ({(site,acct,sku): [(start, end|None, src)]}, stat)

    每天状态取值优先级：
      快照（该天有，覆盖全 SKU） > 历史缺货表（仅缺货 SKU）
    缺货表里没有 → 只有「该站点当天覆盖可信」时才判为有货，否则沿用上一状态。
    min_sold：只保留窗口内近30天销量 ≥ min_sold 的 SKU —— 从未卖出过的 SKU
    断不断货对「速度」没有任何影响（分子恒 0），写进表只是白占行。
    lo：区间保留下限（与 lo 有交集的段才留）。默认「上月 1 日」——写回工作簿只要
    上月和当月两天数；做月度统计时传更早的 1 日即可（oos_monthly.py 用）。
    drop_prelaunch：剔除「上架前」的那一段。
      判据 = 该 SKU **首段**（且已结束）同时满足：
        ① 结束日早于「第一次观察到可售>0」（或从未观察到） —— 即第一次补货到货才收口；
        ② 段内**最后一次仍缺货**的那张缺货表里「今年累计销量」= 0 —— 此前一年没卖过，
           说明这期间只是货没到、还没开卖，不是断货；
        ③ 段起点当天「近30天销量」= 0。
      两条销量条件缺一不可（只用近30天会误杀：10 月实测 51 个候选里 26 个今年累计>0，
      是「断货前卖过、30 天窗口刚好滑出」的真断货）。查不到「今年累计」列时按**不剔除**处理。
      返回的 stat["prelaunch"] 记录被剔除的段，供报表单列。
    """
    snap, sdays = load_snapshots()
    hist, hq30, hcounts, hdays, hytd = load_hist_reports()
    days = sorted(set(sdays) | set(hdays))
    stat = dict(snap_days=sdays, hist_days=hdays, days=days)
    if not days:
        return {}, stat

    A = anchor if isinstance(anchor, dt.date) else _parse_day(anchor)
    if lo is None:
        lo = (A.replace(day=1) - dt.timedelta(days=1)).replace(day=1)  # 上月 1 日
    elif not isinstance(lo, dt.date):
        lo = _parse_day(lo)
    rel = site_reliable(hcounts, hdays)
    stat["unreliable"] = sorted({d for (d, _s, _a), ok in rel.items() if not ok})

    seq = defaultdict(dict)          # key → {day: 0/1}
    sold = defaultdict(int)          # key → 窗口内最大「近30天销量」
    seen_pos = {}                    # key → 最早「观察到可售>0」的日子（str）
    q30_first = {}                   # key → 首次出现在缺货表那天的近30天销量
    ytd_hist = defaultdict(list)     # key → [(day, 今年累计)]，按 day 升序
    for day in days:
        if day in snap:
            for k, avail in snap[day].items():
                seq[k][day] = 0 if avail <= 0 else 1
                if avail > 0:
                    seen_pos.setdefault(k, day)
        else:
            m, cnt = hist.get(day, {}), hcounts.get(day, Counter())
            for k, avail in m.items():
                if avail is not None:
                    seq[k][day] = 0 if avail <= 0 else 1
                    if avail > 0:
                        seen_pos.setdefault(k, day)
            for k, q in hq30.get(day, {}).items():
                if q > sold[k]:
                    sold[k] = q
                q30_first.setdefault(k, q)
            for k, y in hytd.get(day, {}).items():
                ytd_hist[k].append((day, y))
            # 未收录 = 不缺货；但只在当天该站点覆盖可信时成立
            for k in list(seq):
                if day in seq[k]:
                    continue
                if rel.get((day, k[0], k[1]), False):
                    seq[k][day] = 1

    out, dropped = {}, 0
    pre = []
    for k, s in seq.items():
        if sold.get(k, 0) < min_sold:
            dropped += 1
            continue
        ks = sorted(s)
        if not ks:
            continue
        cur, open_at, ivals = None, None, []
        for d in _cal_days(_parse_day(ks[0]), A):
            iso = d.strftime("%Y%m%d")
            if iso in s:
                cur = s[iso]
            if cur == 0 and open_at is None:
                open_at = d
            elif cur == 1 and open_at is not None:
                ivals.append((open_at, d - dt.timedelta(days=1)))
                open_at = None
        if open_at is not None:
            ivals.append((open_at, None))
        if drop_prelaunch and ivals:
            a0, b0 = ivals[0]
            pos = seen_pos.get(k)
            # 只处理「已经结束」的首段：结束在第一次观察到有货之前 = 第一次补货到货时才收口
            first_end_ok = b0 is not None and (pos is None or b0.strftime("%Y%m%d") < pos)
            ytd0 = _ytd_before(ytd_hist.get(k), b0) if first_end_ok else None
            if first_end_ok and ytd0 == 0 and q30_first.get(k) == 0:
                pre.append((k[0], k[1], k[2], a0, b0))
                ivals = ivals[1:]
        keep = [x for x in ivals if (x[1] or A) >= lo]
        if keep:
            out[k] = [(a, b, "快照" if (b or A).strftime("%Y%m%d") in snap else "缺货表")
                      for a, b in keep]
    stat["dropped_no_sales"] = dropped
    stat["prelaunch"] = pre
    return out, stat


def _parse_day(s):
    s = str(s)
    return dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))


def _ytd_before(hist, end):
    """该 SKU 在 end（含）之前**最后一次**仍缺货时记录的「今年累计销量」。

    必须取 end **之前**的值：段结束后的第一份报表已经包含「补货到货后卖掉的量」，
    用它判断会把新品误判成「以前卖过」。10-21/23/27 的 15 列旧布局没有这一列 → None，
    调用方按「不知道」处理（不剔除）。
    """
    if not hist:
        return None
    lim = end.strftime("%Y%m%d")
    got = None
    for day, y in hist:                      # hist 已按 day 升序
        if day > lim:
            break
        got = y
    return got


def _cal_days(d1, d2):
    d, out = d1, []
    while d <= d2:
        out.append(d)
        d += dt.timedelta(days=1)
    return out


# ------------------------------------------------------------------ 读现有台账
def read_book_intervals(path):
    """读一本簿现有的缺货起止表（不做推断，只读 C/D 两列）。

    → ({site: [(sku, start, end|None), ...]}, {site: block})

    给 shortage_report.oos_days() 复用 —— 它原来自己解析表头，还写着
    `if "新品" in nm: continue`，把日本/印度/澳×2 这 4 本的缺货表整张跳过了
    （它们的表恰好叫「新品销售情况数据透视图」），所以那几本的当月缺货天数恒为 0。
    """
    out, blk = defaultdict(list), {}
    try:
        wb = load_workbook(path, read_only=False)
    except Exception:                                          # noqa: BLE001
        return out, blk
    for b in blocks_from_formula(wb):
        ws = wb[b["sheet"]]
        site = SITE_ALIAS.get(b["site"], b["site"])
        blk[site] = b
        for _r, sku, s0, e0 in read_rows(ws, b):
            out[site].append((sku, s0, e0))
    wb.close()
    return out, blk


# ------------------------------------------------------------------ 写回
def _bump(txt, src_row, dst_row):
    def rep(m):
        col, num = m.group(1), m.group(2)
        return f"{col}{dst_row}" if num == str(src_row) else m.group(0)
    # 只替换「非绝对行」的行号：C14→C15，但 $H$5 不动
    return re.sub(r"(?<![A-Za-z0-9_$])([A-Z]{1,2})(\d+)(?![0-9])", rep, txt)


def _copy_cell(ws, col, src_row, dst_row):
    c = ws.cell(src_row, col)
    v = c.value
    if v is None:
        return
    if hasattr(v, "ref"):
        from openpyxl.worksheet.formula import ArrayFormula
        ws.cell(dst_row, col).value = ArrayFormula(
            _bump(v.ref, src_row, dst_row), _bump(v.text, src_row, dst_row))
    elif isinstance(v, str) and v.startswith("="):
        ws.cell(dst_row, col).value = _bump(v, src_row, dst_row)
    elif isinstance(v, str):
        ws.cell(dst_row, col).value = v
    if c.number_format:
        ws.cell(dst_row, col).number_format = c.number_format


def write_book(fn, plan, anchor, apply=False):
    """plan: {(sheet, site): [(sku, start, end), ...]}

    落位规则（幂等，可天天重跑）：
      ① 块内已有 (同 SKU, 同开始日) 的行 → 原地改结束日
      ② 块内已有 同 SKU 且与本段**重叠或紧邻**的行（_same_span，中间无有货日）
         → 视作同一段被修正，改开始+结束
         ⚠️ 11-19 修：旧版按「同月开始日」判断，会把同月两段独立断货误合并、
         后段覆盖前段（台账两段、簿里只剩一段 → 缺货天数少算、日均偏小反复）。
         现在两段中间隔了 ≥1 个有货日就走规则④另起一行，多段得以保真。
      ③ 块内还有「结束日早于上月 1 日」的过期行 → 回收该行改写（这些行对
         上月/当月天数都贡献 0，回收不损失任何当月信息，还能省掉追加）
      ④ 都没有 → 追加到块尾第一空行，站点公式/上月/当月公式按上一行整行复制（行号 +1）
    → (写入格数, 追加行数, 回收行数)
    """
    path = os.path.join(WK_DIR, fn)
    # ⚠️ 临时件必须以 .xlsx 结尾：openpyxl 按扩展名校验，.oos_tmp 会直接拒绝打开
    tmp = path + ".oos_tmp.xlsx"
    bak = path + ".oos_bak"
    A = anchor if isinstance(anchor, dt.date) else _parse_day(anchor)
    stale_before = (A.replace(day=1) - dt.timedelta(days=1)).replace(day=1)
    try:
        import runner as R
        R.strip_pivot_records(path, tmp)
    except Exception:                                          # noqa: BLE001
        pass
    # strip_pivot_records 在「本簿没有透视缓存」时直接返回 0、不落 dst（日本/罗马尼亚就是），
    # 所以必须兜底复制一份，否则后面 load_workbook 找不到文件。
    if not os.path.exists(tmp):
        shutil.copyfile(path, tmp)
    wb = load_workbook(tmp)
    n_cell = n_app = n_recy = 0
    tot_app = tot_recy = 0                       # 跨表块累计（每块重算 n_app/n_recy）
    for (sheet, site), jobs in plan.items():
        if sheet not in wb.sheetnames:
            print(f"  [!] {fn} 没有 sheet {sheet}")
            continue
        ws = wb[sheet]
        b = next((x for x in blocks_from_formula(wb)
                  if x["sheet"] == sheet and x["site"] == site), None)
        if b is None:
            print(f"  [!] {fn} / {sheet} 找不到站点 {site} 的缺货表块")
            continue
        rows = read_rows(ws, b)
        pool = [r for r, _k, _s, e0 in rows if e0 and e0 < stale_before]

        # ---- 第一阶段：预演落位，先算出「真要追加几行」，再决定扩不扩公式区间 ----
        # ⚠️ 不能拿 len(jobs) 当追加数：第二次跑时它们全都命中已有行（改结束日），
        #    那样每天都会白扩一次区间，一个月后速度公式引用到几百行空行。
        cur = b["last"] + 1
        slots = []                                   # (行号, SKU, 开始, 结束, 落位方式)
        for sku, start, end in jobs:
            tgt = next((r for r, k, s0, _e in rows if k == sku and s0 == start), None)
            how = "改结束日" if tgt else ""
            if tgt is None:
                # 11-19 修：只在两段「重叠/紧邻」（同一段被微调）时才改起止。
                # 不能再用「同月开始日」——那会把同月两段独立断货合并、后段吃掉前段。
                tgt = next((r for r, k, s0, e0 in rows
                            if k == sku and _same_span(s0, e0, start, end)), None)
                how = "改起止" if tgt else ""
            if tgt is None and pool:
                tgt, how = pool.pop(0), "回收"
            if tgt is None:
                tgt, how = cur, "追加"
                cur += 1
            slots.append((tgt, sku, start, end, how))

        # 【护栏 11-19】老 bug 的特征 = 两段独立断货落到同一行（后段覆盖前段）。
        # 新落位规则下每段应有独立 tgt；任何重复行都说明多段又被合并，立刻告警，
        # 防止将来有人把规则②改回「同月开始日 → 改起止」时无声无息地复发。
        seen_tgt = {}
        for _tgt, sku_s, start_s, _end_s, how_s in slots:
            if _tgt in seen_tgt:
                print(f"  [护栏!] {fn}/{sheet}/{site}: 行 R{_tgt} 被 "
                      f"{seen_tgt[_tgt]} 与 {sku_s}({start_s},{how_s}) 共用 —— "
                      f"多段可能被合并覆盖，请查 write_book 落位规则②")
            seen_tgt[_tgt] = f"{sku_s}({start_s},{how_s})"

        n_app = sum(1 for s in slots if s[4] == "追加")
        n_recy = sum(1 for s in slots if s[4] == "回收")
        tot_app += n_app
        tot_recy += n_recy
        ensure_capacity(wb, b, n_app)                # 只有真要新增时才动公式区间

        # ---- 第二阶段：写入 ----
        src = max(b["last"], b["first"])
        over = 0
        for tgt, sku, start, end, how in slots:
            if how == "追加":
                if tgt > b["r_hi"]:
                    over += 1
                    continue
                _copy_cell(ws, b["site_col"], src, tgt)
                _copy_cell(ws, b["up_col"], src, tgt)
                _copy_cell(ws, b["cur_col"], src, tgt)
            ws.cell(tgt, b["sku_col"]).value = sku
            ws.cell(tgt, b["start_col"]).value = dt.datetime.combine(start, dt.time())
            ws.cell(tgt, b["end_col"]).value = dt.datetime.combine(end, dt.time())
            for c in (b["start_col"], b["end_col"]):
                ws.cell(tgt, c).number_format = "yyyy-mm-dd"
            n_cell += 2
        if over:
            print(f"  [!] {fn} / {sheet} / {site} 超出引用上限 R{b['r_hi']}"
                  f"（{over} 段未写入）—— 需扩区间")
    if not apply:
        wb.close()
        os.remove(tmp)
        return n_cell, tot_app, tot_recy
    wb.save(tmp)
    wb.close()
    shutil.copyfile(path, bak)
    try:
        import runner as R
        R.restore_parts(path, tmp)
    except Exception as e:                                     # noqa: BLE001
        print(f"  [!] restore_parts 失败：{e!r}")
    os.replace(tmp, path)
    return n_cell, tot_app, tot_recy


# ------------------------------------------------------------------ 主流程
def build_plan(anchor, only=None):
    """把区间落到「哪本簿哪张表哪一行」。

    → (plan_by_book, review_rows, stat)
    """
    ivals, stat = build_intervals(anchor)
    blocks = {}
    for fn, acct in book_list():
        if only and only not in fn:
            continue
        p = os.path.join(WK_DIR, fn)
        try:
            wb = load_workbook(p, read_only=False)
        except Exception:                                      # noqa: BLE001
            continue
        for b in blocks_from_formula(wb):
            key = (SITE_ALIAS.get(b["site"], b["site"]), acct)
            blocks.setdefault(key, (fn, b))
        wb.close()

    A = anchor if isinstance(anchor, dt.date) else _parse_day(anchor)
    plan, review, orphan = defaultdict(lambda: defaultdict(list)), [], Counter()
    for (site, acct, sku), ivs in ivals.items():
        key = (SITE_ALIAS.get(site, site), acct)
        if key not in blocks:
            orphan[f"{site}/{acct}"] += 1
            continue
        fn, b = blocks[key]
        for start, end, src in ivs:
            ongoing = end is None
            # 进行中 → 结束日写「锚点−1」（见文件头口径说明）；起点就是今天则跳过
            e = end if end is not None else A - dt.timedelta(days=1)
            if ongoing and start > e:
                continue
            plan[fn][(b["sheet"], b["site"])].append((sku, start, e))
            review.append(dict(book=fn, sheet=b["sheet"], site=site, acct=acct, sku=sku,
                               start=start, end=e, ongoing=ongoing,
                               days=(e - start).days + 1, src=src))
    stat["orphan"] = orphan
    return plan, review, stat


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--scan", action="store_true", help="只读盘点表块几何")
    ap.add_argument("--backfill", action="store_true", help="回推区间（默认 dry-run）")
    ap.add_argument("--extend", action="store_true", help="日跑模式（同 backfill）")
    ap.add_argument("--apply", action="store_true", help="真的写回工作簿")
    ap.add_argument("--day", default=None, help="锚点日 YYYYMMDD（默认最新快照）")
    ap.add_argument("--only", default=None,
                    help="只处理文件名含该子串的簿（如 日本 / Interflowd），用于小范围试跑")
    a = ap.parse_args(argv)

    if a.scan:
        scan()
        return 0

    day = a.day
    if not day:
        snap_dir, d = C.latest_snapshot()
        day = d or next(iter(sorted(os.listdir(SHORT_DIR))[-1:]), None)
    anchor = _parse_day(day)
    print(f"锚点日 {anchor}")

    plan, review, stat = build_plan(anchor, only=a.only)
    if a.only:
        print(f"[--only {a.only}] 只处理 {len(plan)} 本簿")
    print(f"数据源：快照 {len(stat['snap_days'])} 天 {stat['snap_days']}；"
          f"历史缺货表 {len(stat['hist_days'])} 天 {stat['hist_days']}")
    if stat.get("unreliable"):
        print(f"   覆盖不足的日/站点组合 {len(stat['unreliable'])} 个（当天「未收录」不判为有货）："
              f"{sorted({d for d in stat['unreliable']})}")
    print(f"   已剔除「近30天零销量」的 SKU {stat.get('dropped_no_sales', 0)} 个"
          f"（它们断不断货对速度没有影响，写进表只白占行）")
    if not review:
        print("没有可回推的断货区间（先跑一次带快照的批）")
        return 0

    by_site = Counter((r["site"], r["acct"]) for r in review)
    print(f"回推出 {len(review)} 段断货，涉及 {len(by_site)} 个站点/账号、"
          f"{len({(r['site'], r['acct'], r['sku']) for r in review})} 个 SKU")
    for (s, ac), n in by_site.most_common():
        print(f"   {s}/{ac}: {n} 段")
    if stat["orphan"]:
        print("   [!] 这些站点没有对应表块（跳过）：" +
              "、".join(f"{k}={v}" for k, v in stat["orphan"].items()))

    # 复核表
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, f"台账回推_{day}.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "回推区间"
    heads = ["簿", "表", "站点", "账号", "SKU", "断货开始", "断货结束",
             "是否仍在断", "天数", "来源"]
    ws.append(heads)
    for c in range(1, len(heads) + 1):
        ws.cell(1, c).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, c).fill = PatternFill("solid", fgColor="4472C4")
    for r in sorted(review, key=lambda x: (x["book"], x["site"], x["start"], x["sku"])):
        ws.append([r["book"], r["sheet"], r["site"], r["acct"], r["sku"],
                   r["start"].strftime("%Y-%m-%d"), r["end"].strftime("%Y-%m-%d"),
                   "是" if r["ongoing"] else "", r["days"], r["src"]])
    for c, w in zip("ABCDEFGHIJ", (30, 20, 10, 10, 12, 12, 12, 10, 7, 8)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("按站点汇总")
    ws2.append(["站点", "账号", "断货段数", "SKU数", "仍断段数", "累计断货天数"])
    for c in range(1, 7):
        ws2.cell(1, c).font = Font(bold=True)
    agg = defaultdict(lambda: [0, set(), 0, 0])
    for r in review:
        k = (r["site"], r["acct"])
        agg[k][0] += 1
        agg[k][1].add(r["sku"])
        agg[k][2] += 1 if r["ongoing"] else 0
        agg[k][3] += r["days"]
    for k, v in sorted(agg.items()):
        ws2.append([k[0], k[1], v[0], len(v[1]), v[2], v[3]])
    for c, w in zip("ABCDEF", (12, 12, 10, 8, 10, 14)):
        ws2.column_dimensions[c].width = w
    wb.save(out)
    print(f"复核表: {out}")

    # 容量体检：每个表块要落多少行、能回收多少、会不会超出公式引用上限
    # （只在 dry-run 做 —— 它会再开一遍所有簿，实跑时没必要多花这 4 分钟）
    if not a.apply:
        print("\n容量体检（回收 = 结束日早于上月1日的过期行，对当月/上月天数贡献为 0）：")
        for fn, per_sheet in plan.items():
            p = os.path.join(WK_DIR, fn)
            try:
                wb = load_workbook(p, read_only=False)
            except Exception:                                  # noqa: BLE001
                continue
            lo = (anchor.replace(day=1) - dt.timedelta(days=1)).replace(day=1)
            for (sheet, site), jobs in per_sheet.items():
                b = next((x for x in blocks_from_formula(wb)
                          if x["sheet"] == sheet and x["site"] == site), None)
                if b is None:
                    continue
                rows = read_rows(wb[sheet], b)
                stale = sum(1 for _r, _k, _s, e0 in rows if e0 and e0 < lo)
                same = 0
                for sku, start, end in jobs:
                    # 与 write_book 落位规则①②保持一致：同开始日(改结束日) 或
                    # 重叠/紧邻(改起止) 都算「命中现成行」，不需要新增。
                    if any(k == sku and (s0 == start or _same_span(s0, e0, start, end))
                           for _r, k, s0, e0 in rows):
                        same += 1
                need = len(jobs) - same
                cap = stale + max(0, b["r_hi"] - b["last"])
                flag = "" if need <= cap else f"  ⚠ 超出 {need - cap} 行"
                print(f"   {fn[:22]:<24}{sheet[:14]:<16}{site:<8}"
                      f"要写{len(jobs):>4} 改现成{same:>4} 需新增{need:>4}"
                      f" 可回收{stale:>4} 余量{max(0, b['r_hi'] - b['last']):>4}{flag}")
            wb.close()

    if not a.apply:
        print("\n[dry-run] 未写任何簿。确认无误后加 --apply。")
        return 0

    tot_cell = tot_app = tot_re = 0
    for fn, per_sheet in plan.items():
        c, ap_, re_ = write_book(fn, per_sheet, anchor, apply=True)
        tot_cell += c
        tot_app += ap_
        tot_re += re_
        print(f"   {fn}: 写 {c} 格，追加 {ap_} 行，回收 {re_} 行")
    print(f"完成：共写 {tot_cell} 格，追加 {tot_app} 行，回收 {tot_re} 行。"
          f"备份在 *.oos_bak（确认无误可手工删除）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
