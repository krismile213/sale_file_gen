#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
采购建议算法【测试程序】—— 安全库存法(Reorder Point) vs 当前算法

⚠️ 测试性质声明（务必先读）：
  1. 本脚本【只读】正式缺货表的「采购建议」sheet 作为输入基准，不写回任何正式文件；
  2. 不 import、不调用、不修改 pipeline/tools/shortage_report.py 的任何代码；
  3. 输出只写到独立测试目录：断货分析/_算法测试/<日期>/；
  4. 正式跑批(pipeline/run.py -> 缺货表)完全不受影响，仍按原「日均×站点固定备货天数」算法；
  5. 运行本脚本不会改变任何生产数据，仅为算法核对提供可追溯的测试结果。

业界依据（CETA / Cleverence / Amazon FBA playbook / Inventory Hero 一致做法）：
  再订货点 ROP = d×L + SS
  安全库存 SS = z × σd × √L          （σd=需求日波动，z=服务水平系数）
  目标库存   = d×(L + 审查周期R) + SS
  建议量     = max(0, ceil(目标库存 − 可售 − 在途G))
  ABC-XYZ 分级：不同销量评级取不同 z（服务水平）。

运行：
  python pipeline/tools/test_replenish_algo.py            # 默认 DAY=20261120
  python pipeline/tools/test_replenish_algo.py --day 20261120
"""

import os
import sys
import math
import statistics
from collections import defaultdict
from datetime import datetime, timedelta

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ==================== 参数区（集中可调，改完重跑即可） ====================
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))

DAY = "20261120"
if "--day" in sys.argv:
    DAY = sys.argv[sys.argv.index("--day") + 1]

SRC = os.path.join(
    ROOT, "断货分析", "亚马逊", "每日缺货", DAY, "亚马逊美客多EMAG缺货情况表.xlsx"
)
OUT_DIR = os.path.join(ROOT, "断货分析", "_算法测试", DAY)
OUT = os.path.join(OUT_DIR, "采购建议算法测试_%s_方案L真σ.xlsx" % DAY)

REVIEW_CYCLE = 7  # 审查周期 R（天），周审，对应采购动作的「排入下周三」

# ── 提前期 L（2026-11-21 用户更新口径）──
# 前端统一 22 天：采购运货8 + 加工7 + 发货7。
#   ⚠️ 口径变更：原「新品22/旧品7」中，用户明确 A~E 旧品也可能无库存需重新加工，
#      故不再区分新旧，全部按 22 天前端。is_new() 仅保留作信息标记，不参与计算。
# 收货上架 receiving：到仓→可售状态，用户给 1~7 天区间；主口径取中值 4，
#   方案 I(收货1天)/J(收货7天) 作区间上下界供核对。
# L = 前端22 + 运输 + 收货上架(1/4/7)
# ── 运输天数：2026-11-20 用户提供真实到货实绩（456票膜 + 47票壳，按票数加权）──
#    ⚠️ 实绩仅统计已到货票，未到货慢票被排除 → 略偏乐观；
#       「目标天」= 承诺上限，作为保守口径 TRANSPORT_TARGET 保留对照。
FRONT_DAYS = 22                          # 前端统一：采购运货8 + 加工7 + 发货7
RECV_MIN, RECV_MID, RECV_MAX = 1, 4, 7   # 收货上架 receiving 区间；主口径取中值4
RECV_BY_SCHEME = {
    "A": RECV_MID, "B": RECV_MID, "C": RECV_MID, "D": RECV_MID,
    "E": RECV_MID, "F": RECV_MID, "G": RECV_MID, "H": RECV_MID,
    "I": RECV_MIN,  # 收货最快下界
    "J": RECV_MAX,  # 收货最慢上界
}

# 运输实绩（按票数加权，膜+壳合并）；来源：用户到货统计 2026-11-20
TRANSPORT = {
    "欧洲": 14.3, "英国": 13.4, "罗马尼亚": 20.2,
    "美国": 14.0, "加拿大": 22.9, "墨西哥": 19.9,
    "澳大利亚": 8.3, "印度": 14.0, "日本": 8.0,
    "阿联酋": 12.9, "沙特阿拉伯": 21.9,
}
# 目标天（承诺上限，保守对照口径）
TRANSPORT_TARGET = {
    "欧洲": 15, "英国": 15, "罗马尼亚": 15,
    "美国": 35, "加拿大": 35, "墨西哥": 35,
    "澳大利亚": 15, "印度": 15, "日本": 15,
    "阿联酋": 15, "沙特阿拉伯": 15,
}
DEFAULT_TRANSPORT = 15  # 未知站点兜底按空运


def is_new(score):
    """X 类=新品，仅用于信息列标记；前端已统一22天，不再影响提前期计算。"""
    return str(score or "").startswith("X")


def tier_of(score):
    """销量评级分层：X 前缀仅表「当月驱动」，去掉后按字母归档（XA→A、XE→E）。"""
    s = str(score or "").replace("X", "")
    if s in ("A", "B"):
        return "AB"
    if s == "C":
        return "C"
    return "DE"   # D/E/空/未知


# 方案 K（分层推荐）：资深采购取舍——高销量宁可多备、长尾资金效率优先
#   AB 级 → G（目标天运输·保守 + 计算日均）：断货损失最大，用承诺上限运输兜底
#   C  级 → A（实绩运输 + 计算日均）        ：主力长尾，风险与资金平衡
#   DE 级 → C（实绩运输 + 近30天日均）      ：断货损失小、最稳、资金效率优先
K_MAP = {"AB": "G", "C": "A", "DE": "C"}
K_TIER_DESC = {
    "AB": "高销量：目标天运输(保守)+计算日均",
    "C": "主力长尾：实绩运输+计算日均",
    "DE": "低销量：实绩运输+近30天日均(最稳)",
}


def lead_of(site, recv_days, conservative=False):
    """提前期 L = 前端22 + 运输 + 收货上架。conservative=True 用目标天。"""
    tbl = TRANSPORT_TARGET if conservative else TRANSPORT
    return tbl.get(site, DEFAULT_TRANSPORT) + FRONT_DAYS + recv_days


# 服务水平系数 z（按销量评级分级，ABC-XYZ 做法）
Z_BY_SCORE = {
    "A": 1.65, "XA": 1.65,    # 95%
    "B": 1.44, "XB": 1.44,    # 93%
    "C": 1.28, "XC": 1.28,    # 90%
    "D": 1.04, "XD": 1.04,    # 85%
    "E": 1.00, "XE": 1.00, "X": 1.00,  # 84%（E/XE 会被压制不补）
}
Z_DEFAULT = 1.28

# 压制规则（与正式算法 shortage_report.py:631-638 完全一致）
STOP_STATUS = ("停售", "不销售")
STOP_SCORES = ("E", "XE")
PHONE_CASE = "手机壳"  # 手机壳豁免 E/XE 压制


# ==================== 真σ数据源（只读各簿「每日销售数据」明细） ====================
# 方案L 专用：从逐笔订单聚合 SKU×日期 销量，算【非零日样本标准差】作为真σ。
# ⚠️ 只读明细 sheet，不写任何正式文件；与方案 A~K 完全隔离（它们仍用代理σ）。
SALES_BASE = os.path.join(ROOT, "1.每日销售数据表")
SIGMA_WINDOW = 30                      # 窗口 [锚点-30, 锚点)，与近30天日均对齐
ANCHOR = datetime.strptime(DAY, "%Y%m%d")

# 站点 -> (簿文件名, sheet名, channel过滤标记)
#   北美簿一份明细含美/加/墨三站，按 sales-channel 分流；欧盟簿含英/欧两站。
SIGMA_BOOK_MAP = {
    "欧洲": ("欧盟英国库存销售表.xlsx", "每日销售数据", "eu"),
    "英国": ("欧盟英国库存销售表.xlsx", "每日销售数据", "uk"),
    "美国": ("北美加拿大库存销售表.xlsx", "每日销售数据", "us"),
    "加拿大": ("北美加拿大库存销售表.xlsx", "每日销售数据", "ca"),
    "墨西哥": ("北美加拿大库存销售表.xlsx", "每日销售数据", "mx"),
    "日本": ("日本库存销售表.xlsx", "每日销售数据", None),
    "沙特阿拉伯": ("沙特库存销售表.xlsx", "每日销售数据沙特", None),
    "澳大利亚": ("澳大利亚库存销售表.xlsx", "每日销售数据", None),
    "印度": ("印度库存销售表.xlsx", "每日销售数据", None),
    "阿联酋": ("阿联酋库存销售表.xlsx", "每日销售数据阿联酋", None),
    "罗马尼亚": ("罗马尼亚库存销售表.xlsx", "订单数据", "emag"),
}
SIGMA_CHANNEL = {
    "eu": lambda c: c.startswith("Amazon.") and c != "Amazon.co.uk",
    "uk": lambda c: c == "Amazon.co.uk",
    "us": lambda c: c == "Amazon.com",
    "ca": lambda c: c == "Amazon.ca",
    "mx": lambda c: c == "Amazon.com.mx",
}


def _norm_sku_key(s):
    s = str(s or "").strip()
    u = s.upper()
    if u.startswith("AMZN.GR."):
        s = s[8:]
    elif u.startswith("AMZN.GR"):
        s = s[7:]
    return s


def _sigma_site_pass(tag, ch):
    f = SIGMA_CHANNEL.get(tag)
    return f(ch) if f else True


def _sigma_parse_day(v):
    if isinstance(v, datetime):
        return v.date()
    s = str(v or "")[:10]
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except Exception:
        return None


def build_true_sigma(rows):
    """为 A/B 级行计算真σ（非零日样本标准差），未匹配用同评级中位数兜底。

    返回 (index, stat)；index[行下标] = (sigma, n_nonzero_days, source)。
    C/DE 级不计算（方案L只对 AB 换真σ），其 sigma 仍由 calc() 走代理。
    """
    win_start = (ANCHOR - timedelta(days=SIGMA_WINDOW)).date()
    win_end = ANCHOR.date()

    # 目标：每个站点的 A/B 级 SKU 集合
    want = defaultdict(set)             # site -> set(sku)
    ab_idx = []                         # (行下标, site, sku, 评级去X)
    for i, m in enumerate(rows):
        sc = str(m["score"] or "").replace("X", "")
        if sc not in ("A", "B"):
            continue
        site = m["site"]
        if site not in SIGMA_BOOK_MAP:
            continue
        sku = _norm_sku_key(m["sku"])
        want[site].add(sku)
        ab_idx.append((i, site, sku, sc))

    # 按簿聚合；一个簿可能服务多站点（欧盟簿=英+欧、北美簿=美+加+墨）
    # series[(site, sku)][date] = 销量
    series = defaultdict(lambda: defaultdict(float))
    books = defaultdict(list)            # (file, sheet) -> [(site, tag, sku集合)]
    for site, sku_set in want.items():
        fn, sh, tag = SIGMA_BOOK_MAP[site]
        books[(fn, sh)].append((site, tag, sku_set))

    for (fn, sh), site_specs in books.items():
        path = os.path.join(SALES_BASE, fn)
        if not os.path.isfile(path):
            continue
        wb = load_workbook(path, read_only=True, data_only=True)
        if sh not in wb.sheetnames:
            wb.close(); continue
        ws = wb[sh]
        it = ws.iter_rows(values_only=True)
        hdr1 = next(it, None)
        # 表头定位：多数簿第2行为真表头；罗马尼亚 EMAG 第1行即表头
        hdr = next(it, None) if (fn, sh) != ("罗马尼亚库存销售表.xlsx", "订单数据") else hdr1
        if not hdr:
            wb.close(); continue
        hmap = {str(v).strip().lower(): j for j, v in enumerate(hdr) if v is not None}
        is_emag = (fn == "罗马尼亚库存销售表.xlsx")
        if is_emag:
            c_date = hmap.get("订单日期"); c_sku = hmap.get("产品代码")
            c_qty = hmap.get("数量"); c_st = hmap.get("订单状态"); c_ch = None
        else:
            c_date = hmap.get("purchase-date"); c_sku = hmap.get("sku")
            c_qty = hmap.get("quantity"); c_st = hmap.get("order-status")
            c_ch = hmap.get("sales-channel")
        if None in (c_date, c_sku, c_qty):
            wb.close(); continue
        # 站点 -> 该站点目标 SKU 集合（便于按 channel 分流后快速判定）
        sku_by_site = {s: ks for s, tag, ks in site_specs}
        tag_by_site = {s: tag for s, tag, ks in site_specs}
        for r in it:
            d = _sigma_parse_day(r[c_date]) if c_date < len(r) else None
            if d is None or not (win_start <= d < win_end):
                continue
            st = str(r[c_st] or "") if (c_st is not None and c_st < len(r)) else ""
            if st == "Cancelled":
                continue
            sku = _norm_sku_key(r[c_sku]) if c_sku < len(r) else ""
            if not sku:
                continue
            ch = str(r[c_ch] or "") if (c_ch is not None and c_ch < len(r)) else ""
            # 判定该行归属哪个站点
            hit_sites = []
            for s in sku_by_site:
                if sku not in sku_by_site[s]:
                    continue
                tag = tag_by_site[s]
                if tag and not _sigma_site_pass(tag, ch):
                    continue
                hit_sites.append(s)
            if not hit_sites:
                continue
            try:
                qty = float(r[c_qty]) if r[c_qty] is not None else 0.0
            except Exception:
                qty = 0.0
            for s in hit_sites:
                series[(s, sku)][d] += qty
        wb.close()

    # 算真σ：非零日样本标准差（至少 2 个非零日）
    index = {}
    by_grade_vals = defaultdict(list)
    for i, site, sku, grade in ab_idx:
        days = series.get((site, sku), {})
        nz = [q for q in days.values() if q > 0]
        sigma = statistics.stdev(nz) if len(nz) >= 2 else None
        if sigma is not None:
            by_grade_vals[grade].append(sigma)
        index[i] = (sigma, len(nz))

    # 兜底：同评级（去X）已匹配 SKU 的真σ中位数
    med = {g: statistics.median(v) for g, v in by_grade_vals.items() if v}
    for i, site, sku, grade in ab_idx:
        sigma, nz = index[i]
        if sigma is None:
            index[i] = (med.get(grade, 0.0), nz, "兜底(%s级中位)" % grade)
        else:
            index[i] = (sigma, nz, "真序列")

    n_match = sum(1 for i, *_ in ab_idx if index[i][2] == "真序列")
    stat = {
        "ab_total": len(ab_idx), "match": n_match, "fallback": len(ab_idx) - n_match,
        "median_by_grade": med,
        "window": "%s ~ %s（锚点%s前%d天，不含锚点）" % (
            win_start, win_end - timedelta(days=1), DAY, SIGMA_WINDOW),
    }
    return index, stat


# ── 方案 M：purchase 采购系统口径（评级经验天数档 + 工厂500起批）──
# 来源：purchase/trunk/data/20261125/源/采购计划表20261125.xlsx「常规采购与备货」
#   需求参考标准值 DK（单位=天）：A=116.9 / B=38.5 / C=9.66 / D=7.77；E/X 空=不采购
#   工厂加工单 ER = ceil(EO采购需求 ÷ 500) × 500，最低 500 件起批（用户口径：工厂加工最低批量）
#   前端22天(运8+加工7+发货7)已隐含在这些经验天数档里，故 M 不另加 L+R/SS
#   ⚠️ 纯经验法，与 A~L 的 ROP+安全库存法思路完全不同，供对比，不落地正式跑批
PURCHASE_DAYS = {
    "A": 116.9, "XA": 116.9,
    "B": 38.5,  "XB": 38.5,
    "C": 9.66,  "XC": 9.66,
    "D": 7.77,  "XD": 7.77,
    # E / XE / X / 空 → 不采购（0 天）
}
FACTORY_MOQ = 500
# purchase 人工决策门槛（20261125实证）：EO[0,10)下单0%、[10,30)19%、[30,50)9%、
#   [50,100)86.7%、[100,200)100%、[200,500)100% ⇒ 下单门槛≈50件。
#   EO<50 的人工大多砍掉（小额不值得开工厂单）；默认开启，--m-no-gate 可关（全起批对照）。
M_ORDER_GATE = 50
if "--m-no-gate" in sys.argv:
    M_ORDER_GATE = 0


# ==================== 方案定义 ====================
# 每个方案 = 一种日均口径 + 提前期口径 + z 口径；σ 统一用 |近7日均 − 近30日均| 代理
SCHEMES = [
    ("A", "计算日均(旧口径)", "完整L(实绩运输+前端22+收货4)", "按评级分级", "业界标准主推"),
    ("B", "加权日均(近7×0.6+近30×0.4)", "完整L(实绩·收货4)", "按评级分级", "近期加权、更跟手"),
    ("C", "近30天日均", "完整L(实绩·收货4)", "按评级分级", "最平稳、抗单日爆量"),
    ("D", "计算日均(旧口径)", "运输+收货(不含前端22)", "按评级分级", "L最短、最紧"),
    ("E", "计算日均(旧口径)", "完整L(实绩·收货4)", "统一 z=1.28(90%)", "不分级、简单"),
    ("F", "max(近7日均,近30日均)", "完整L(实绩·收货4)", "按评级分级", "取高值、最保守"),
    ("G", "计算日均(旧口径)", "完整L(目标天·收货4)", "按评级分级", "同A但运输用承诺上限"),
    ("H", "近30天日均", "完整L(目标天·收货4)", "按评级分级", "同C但运输用承诺上限"),
    ("I", "计算日均(旧口径)", "完整L(实绩·收货1天)", "按评级分级", "收货最快下界"),
    ("J", "计算日均(旧口径)", "完整L(实绩·收货7天)", "按评级分级", "收货最慢上界"),
    ("K", "分层(AB用G/C用A/DE用C)", "分层L(AB保守·C实绩·DE实绩)", "按评级分级",
     "★资深采购推荐：按评级分层，逐行标底层方案"),
    ("L", "同方案K(分层)", "同方案K(分层)", "同方案K(分层)",
     "★K的σ真值版：仅AB级σ换成逐日真标准差(非零日)，C/DE仍用代理σ"),
    ("M", "计算日均×评级经验天数档", "经验档已含前端22天(不再加L+R)", "无(经验档已含缓冲)",
     "★purchase口径：A116.9/B38.5/C9.66/D7.77天，按SKU汇总后工厂500起批"),
]


# ==================== 读取输入（只读） ====================
def read_rows():
    if not os.path.isfile(SRC):
        raise SystemExit("找不到输入文件：%s" % SRC)
    wb = load_workbook(SRC, read_only=True, data_only=True)
    ws = wb["采购建议"]
    hdr = [c.value for c in next(ws.iter_rows(min_row=2, max_row=2))]
    idx = {v: i for i, v in enumerate(hdr) if v}

    def g(r, name, default=None):
        i = idx.get(name)
        if i is None or i >= len(r) or r[i] is None:
            return default
        return r[i]

    si = idx.get("SKU")
    rows = []
    for r in ws.iter_rows(min_row=3, values_only=True):
        if not r or si is None or si >= len(r) or r[si] is None:
            continue
        rows.append({
            "_i": len(rows),
            "site": g(r, "站点"), "acct": g(r, "账号"),
            "sku": str(g(r, "SKU")).strip(), "name": g(r, "品名") or "",
            # 型号（2026-12-02）：从缺货表「采购建议」新增的「型号」列读入，
            # 商品资料型号，与日销表 B 列同源；旧产物无此列时留空。
            "model": (str(g(r, "型号")).strip() if g(r, "型号") else ""),
            "ptype": g(r, "类型") or "", "status": g(r, "商品状态") or "",
            "score": g(r, "销量评级") or "",
            "avail": float(g(r, "可售库存", 0) or 0),
            "inbound": float(g(r, "在途", 0) or 0),   # 旧算法用的是 G（在途），不是调拨 H
            "q7": float(g(r, "近7天", 0) or 0),
            "q30": float(g(r, "近30天", 0) or 0),
            "d_calc": float(g(r, "计算日均", 0) or 0),
            "plan": float(g(r, "计划备货天数", 0) or 0),
            "cur_buy": float(g(r, "建议数量", 0) or 0),
        })
    wb.close()
    return rows


# ==================== 新算法计算 ====================
def suppressed(m):
    """返回压制原因；None 表示不压制。与正式算法一致。"""
    if m["status"] in STOP_STATUS:
        return "停售(%s)" % m["status"]
    if m["score"] in STOP_SCORES and m["ptype"] != PHONE_CASE:
        return "评级%s不采购" % m["score"]
    return None


def calc(m, scheme, sigma_index=None):
    # 方案 M = purchase 采购系统口径（纯经验天数档，不走 ROP/SS）
    #   目标库存 = 计算日均 × 评级经验天数档（档已含22天前端缓冲）
    #   建议 = max(0, ceil(目标 − 可售 − 在途G))；工厂500起批在 SKU 汇总层做（见 build_output）
    if scheme == "M":
        days = PURCHASE_DAYS.get(m["score"], 0.0)
        d = m["d_calc"]
        target = d * days if days > 0 else 0.0
        buy = max(0, int(math.ceil(target - m["avail"] - m["inbound"]))) if days > 0 else 0
        sup = suppressed(m)
        if sup:
            buy = 0
        d7 = m["q7"] / 7.0
        d30 = m["q30"] / 30.0
        return {
            "d": d, "d7": d7, "d30": d30, "dw": d7 * 0.6 + d30 * 0.4,
            "sigma": 0.0, "L": 0.0, "z": 0.0, "ss": 0.0,
            "days": days, "target": target, "buy": buy, "sup": sup,
            "base": None, "tier": None,
        }

    # 方案 K = 分层组合：按评级分层映射到底层方案 A/C/G，计算完全复用，保证口径一致
    # 方案 L = K 的 σ真值版：结构完全同 K，仅 AB 级把代理σ换成逐日真σ（非零日样本标准差）
    if scheme in ("K", "L"):
        tier = tier_of(m["score"])
        base = K_MAP[tier]
        res = calc(m, base, sigma_index=sigma_index)
        res["base"] = base
        res["tier"] = tier
        if scheme == "L" and tier == "AB" and sigma_index is not None:
            i = m["_i"]
            if i in sigma_index:
                sigma, n_days, src = sigma_index[i]
                ss = res["z"] * sigma * math.sqrt(res["L"])
                target = res["d"] * (res["L"] + REVIEW_CYCLE) + ss
                buy = max(0, int(math.ceil(target - m["avail"] - m["inbound"])))
                if res["sup"]:
                    buy = 0
                res.update({
                    "sigma": sigma, "ss": ss, "target": target, "buy": buy,
                    "sigma_src": src, "sigma_days": n_days,
                })
            else:
                res.update({"sigma_src": "未收录", "sigma_days": 0})
        else:
            # L 的 C/DE 级不换σ（仍用代理），标记为代理口径
            res.update({"sigma_src": "代理σ(C/DE不换)", "sigma_days": 0})
        return res

    d7 = m["q7"] / 7.0
    d30 = m["q30"] / 30.0
    dw = d7 * 0.6 + d30 * 0.4
    sigma = abs(d7 - d30)  # 波动代理（无逐日数据时用近7/近30日均差异）

    conservative = scheme in ("G", "H")  # G/H 运输段用目标天(承诺上限)
    recv = RECV_BY_SCHEME[scheme]        # 收货上架天数（A~H=4，I=1，J=7）
    L = lead_of(m["site"], recv, conservative=conservative)
    z = Z_BY_SCORE.get(m["score"], Z_DEFAULT)

    if scheme in ("A", "G", "I", "J"):
        d = m["d_calc"]
    elif scheme == "B":
        d = dw
    elif scheme in ("C", "H"):
        d = d30
    elif scheme == "D":
        d = m["d_calc"]
        L = L - FRONT_DAYS  # 不含前端备货段（最紧口径）
    elif scheme == "E":
        d = m["d_calc"]
        z = 1.28
    elif scheme == "F":
        d = max(d7, d30)
    else:
        raise ValueError("未知方案 %s" % scheme)

    ss = z * sigma * math.sqrt(L) if L > 0 else 0.0
    target = d * (L + REVIEW_CYCLE) + ss
    buy = max(0, int(math.ceil(target - m["avail"] - m["inbound"])))

    sup = suppressed(m)
    if sup:
        buy = 0

    return {
        "d": d, "d7": d7, "d30": d30, "dw": dw, "sigma": sigma,
        "L": L, "z": z, "ss": ss, "target": target, "buy": buy, "sup": sup,
        "base": None, "tier": None,   # 仅方案K填充；其余方案为 None
    }


# ==================== 输出 ====================
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="305496")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")


def style_header(ws, row=1):
    for c in ws[row]:
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER


def m_factory_batch(rows, m_results):
    """方案M：按 SKU 汇总各站点逐行建议=EO，再 ceil(EO/500)×500 得工厂加工单 ER。
    返回 (eo_total, er_total, sku_count)。
    """
    eo_by_sku = defaultdict(float)
    for m, res in zip(rows, m_results):
        if res["buy"] > 0:
            eo_by_sku[m["sku"]] += res["buy"]
    ordered = {s: eo for s, eo in eo_by_sku.items() if eo >= M_ORDER_GATE}
    er_total = sum(int(math.ceil(eo / float(FACTORY_MOQ))) * FACTORY_MOQ
                   for eo in ordered.values())
    return sum(eo_by_sku.values()), er_total, len(ordered)


def build_output(rows, results, sigma_stat):
    wb = Workbook()
    wb.remove(wb.active)

    # ---- Sheet1 说明 ----
    ws = wb.create_sheet("说明")
    ws.append(["采购建议算法测试报告（测试用，不影响正式跑批）"])
    ws["A1"].font = Font(bold=True, size=13, color="C00000")
    ws.append([])
    info = [
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("数据日期", DAY),
        ("输入文件", os.path.relpath(SRC, ROOT)),
        ("输入基准", "正式缺货表「采购建议」sheet（旧算法产出，作为对照基线）"),
        ("测试性质", "只读输入、只写本测试文件；不改 shortage_report.py、不改正式缺货表、不改 run.py"),
        ("", ""),
        ("【当前算法】", "建议 = ceil(计算日均 × 站点固定备货天数) − 可售 − 在途G"),
        ("", "备货天数按站点固定：欧洲/英120、美国95、加拿大75、墨西哥90、日本65、澳60…"),
        ("", ""),
        ("【新算法·安全库存法】", "目标库存 = d×(L+R) + SS；SS = z×σd×√L；建议 = max(0, ceil(目标 − 可售 − 在途G))"),
        ("", "ROP = d×L + SS（业界标准：CETA/Cleverence/Amazon FBA playbook）"),
        ("审查周期 R", "%d 天（周审，对应「排入下周三」）" % REVIEW_CYCLE),
        ("提前期 L", "L = 前端%d天(采购运货8+加工7+发货7) + 运输实绩 + 收货上架(receiving)" % FRONT_DAYS),
        ("前端口径(重要更新)", "2026-11-21 用户更新：A~E 旧品也可能无库存需重新加工，故【全部 SKU 统一按22天前端】，不再区分新品/旧品（原新品22/旧品7口径作废）"),
        ("收货上架 receiving", "货物到仓后有 receiving 状态，一般 %d~%d 天；主口径取中值 %d 天；方案 I=1天(下界)、J=7天(上界) 供核对区间影响" % (RECV_MIN, RECV_MAX, RECV_MID)),
        ("L 运输依据", "用户 2026-11-20 到货统计：456票膜+47票壳、按票数加权平均运输天；欧洲14.3/英国13.4/美国14.0/加22.9/墨19.9/日本8.0/澳8.3/印度14.0/阿联酋12.9/沙特21.9/罗马尼亚20.2"),
        ("L 运输(保守)", "方案G/H 用「目标天」(承诺上限)：空运15、海运35；实绩未到货的慢票被排除→实绩略偏乐观，G/H 供对照"),
        ("L 口径提醒", "前端22天/运输实绩/收货1~7天均为用户提供；本测试不含任何未确认假设"),
        ("波动 σd 代理", "|近7天日均 − 近30天日均|（无逐日数据时的一阶波动代理）"),
        ("服务水平 z", "A/XA=1.65, B/XB=1.44, C/XC=1.28, D/XD=1.04, E/XE/X=1.00"),
        ("压制规则", "停售/不销售不补；评级 E/XE 不补（手机壳豁免）——与正式算法一致"),
        ("", ""),
        ("【方案说明】", ""),
    ]
    for k, v in info:
        ws.append([k, v])
    for code, daily, lead, zdesc, note in SCHEMES:
        ws.append(["  方案%s" % code, "%s | %s | %s | %s" % (daily, lead, zdesc, note)])
    ws.append([])
    ws.append(["【方案K 分层规则（★推荐）】", "按销量评级分档，断货损失与资金效率不对称，不一刀切"])
    for tier in ("AB", "C", "DE"):
        ws.append(["  %s 级 → 方案%s" % (tier, K_MAP[tier]), K_TIER_DESC[tier]])
    ws.append(["  X 前缀处理", "XA/XB→AB、XC→C、XD/XE/X→DE（X 只表当月驱动，去掉后按字母归档）"])
    ws.append(["  逐行追溯", "逐SKU明细「方案K」列给出该行建议量，「K底层方案」列标出实际用了 A/C/G 哪一个"])
    ws.append([])
    ws.append(["【方案L 真σ版（★本次新增）】", "结构完全同方案K，仅 AB 级把代理σ换成逐日真标准差"])
    ws.append(["  真σ算法", "从各簿「每日销售数据」逐笔订单按 SKU×日期 聚合，取锚点前%d天【非零日】样本标准差" % SIGMA_WINDOW])
    ws.append(["  为何分层换", "探测：真σ÷代理σ 中位2.05×；低销量档低估最狠(日均<2约6×)，高销量档≈1×；AB级断货损失大，换真σ补足安全库存最值得"])
    ws.append(["  只换AB级", "C/DE级保留代理σ：C级居中先试跑观察，DE级长尾资金效率优先且代理σ已够用；故 L 与 K 的差额≈AB级补货增量"])
    ws.append(["  未匹配兜底", "A/B级 %d 行：真序列匹配 %d，未匹配 %d 行用【同评级真σ中位数】兜底" % (
        sigma_stat["ab_total"], sigma_stat["match"], sigma_stat["fallback"])])
    ws.append(["  兜底中位数", "；".join("%s级σ=%.3f" % (g, v) for g, v in sorted(sigma_stat["median_by_grade"].items()))])
    ws.append(["  σ窗口", sigma_stat["window"]])
    ws.append(["  ⚠️口径说明", "非零日样本标准差（不含断货/零销量日，业界通用）；上一轮探测报的5.29×是含零日口径，本轮按用户确认改用非零日(2.05×)，样本也由413扩至592行"])
    ws.append([])
    ws.append(["【方案M purchase口径（★本次新增，仅供对比）】", "来自 purchase 项目真实采购计划表的决策逻辑"])
    ws.append(["  目标库存", "计算日均 × 评级经验天数档；档位来自「需求参考标准值DK」：A=116.9/B=38.5/C=9.66/D=7.77 天"])
    ws.append(["  前端22天", "经验档已隐含前端22天(运8+加工7+发货7)缓冲，故 M 不另加 L+R、不加 SS——与 A~L 的 ROP 法思路完全不同"])
    ws.append(["  工厂500起批", "先按 SKU 汇总各站点逐行建议量=EO，再 ceil(EO÷500)×500 得工厂加工单 ER（用户口径：工厂加工最低500件）"])
    ws.append(["  下单门槛EO≥%d" % M_ORDER_GATE, "purchase 20261125 实证：EO[0,50)下单率0~19%、[50,100)86.7%、[100,+)100% ⇒ 小额EO人工砍掉，不值得开工厂单（--m-no-gate 可关，看全起批对照）"])
    ws.append(["  抑制规则", "E/XE/X/空 评级不采购（天数档=0）；停售/不销售不补——与正式算法一致"])
    ws.append(["  未含维度", "purchase 原表还有机会产品/额外天数/黑五/平台调拨/金蝶调拨/新品调拨6类附加，本测试仅复刻主逻辑，未含这些附加"])
    ws.append(["  起批明细", "见「方案M工厂起批」sheet：逐SKU的EO→ER及起批增量；逐SKU明细页「方案M★」列为起批前的行级建议"])
    ws.append([])
    ws.append(["⚠️ 请核对：①方案L的AB级真σ增量是否可接受 ②同评级中位数兜底是否合理 ③方案M的评级天数档/500起批是否符合purchase最新口径 ④落地前是否先试跑一个周期"])
    ws.append(["   确认后再决定是否落地到 shortage_report.py；本次未改任何业务代码或数据。"])
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 110
    for r in ws.iter_rows():
        for c in r:
            c.alignment = Alignment(vertical="center", wrap_text=True)

    # ---- Sheet2 方案汇总 ----
    ws = wb.create_sheet("方案汇总")
    ws.append(["方案", "说明", "日均口径", "提前期L", "z口径",
               "建议总件数", "建议SKU数", "较当前变化", "较当前%"])
    cur_qty = sum(m["cur_buy"] for m in rows)
    cur_sku = sum(1 for m in rows if m["cur_buy"] > 0)
    ws.append(["当前算法", "基准（正式跑批口径）", "计算日均", "站点固定备货天数", "无",
               int(cur_qty), cur_sku, "—", "—"])
    for code, daily, lead, zdesc, note in SCHEMES:
        qty = sum(r["buy"] for r in results[code])
        sku = sum(1 for r in results[code] if r["buy"] > 0)
        delta = qty - cur_qty
        pct = (delta / cur_qty * 100) if cur_qty else 0
        ws.append(["方案%s" % code, note, daily, lead, zdesc,
                   int(qty), sku, int(delta), "%.1f%%" % pct])
    # 方案M 工厂起批后总量（汇总口径，与逐行未起批区分）
    ws.append([])
    m_qty_raw = sum(r["buy"] for r in results["M"])
    m_eo, m_er, m_sku = m_factory_batch(rows, results["M"])
    ws.append(["【方案M 工厂起批口径】", "说明", "", "", "",
               "件数", "SKU数", "较当前%", ""])
    ws.append(["  逐行建议合计(起批前)", "按站点×SKU逐行 sum", "", "", "",
               int(m_qty_raw), "", "", ""])
    ws.append(["  EO 采购需求合计", "按 SKU 汇总各站逐行建议（>0 的 SKU）", "", "", "",
               int(m_eo), m_sku, "", ""])
    ws.append(["  ER 工厂加工单合计", "EO≥%d 才下单；ceil(每SKU EO÷500)×500 后求和（真正下单量）" % M_ORDER_GATE, "", "", "",
               int(m_er), m_sku,
               "%.1f%%" % ((m_er - cur_qty) / cur_qty * 100) if cur_qty else "", ""])

    # 方案K 分层拆分（逐层件数，供过目分层是否分配合理）
    ws.append([])
    ws.append(["【方案K 分层明细】", "底层方案", "日均口径", "提前期口径", "z口径",
               "建议件数", "建议SKU数", "占方案K", "较当前%"])
    ktotal = sum(r["buy"] for r in results["K"]) or 1
    for tier in ("AB", "C", "DE"):
        idxs = [i for i, m in enumerate(rows) if tier_of(m["score"]) == tier]
        base = K_MAP[tier]
        kqty = sum(results["K"][i]["buy"] for i in idxs)
        ksku = sum(1 for i in idxs if results["K"][i]["buy"] > 0)
        ws.append(["%s 级" % tier, "方案%s" % base,
                   "见方案%s" % base, "见方案%s" % base, "按评级分级",
                   int(kqty), ksku, "%.1f%%" % (kqty / ktotal * 100), ""])
    style_header(ws)
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHI", [10, 22, 30, 24, 20, 12, 12, 12, 10]):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)

    # ---- Sheet3 逐SKU明细（含各方案 + A方案中间列，供过目每一步） ----
    ws = wb.create_sheet("逐SKU明细")
    head = ["站点", "账号", "SKU", "品名", "型号", "类型", "评级", "新品?(仅标记)", "状态",
            "可售", "在途G", "近7天", "近30天", "计算日均",
            "计划备货天数", "当前建议",
            "方案A", "方案B", "方案C", "方案D", "方案E", "方案F", "方案G", "方案H", "方案I", "方案J",
            "方案K★", "K分层", "K底层方案",
            "方案L★", "L-Δ较K", "L_σ值", "L_σ来源", "L_非零日数",
            "方案M天数档", "方案M★(起批前)",
            "A_d7", "A_d30", "A_加权日均", "A_σ代理", "A_L", "A_z", "A_SS", "A_目标库存", "压制原因"]
    ws.append(head)
    for i, m in enumerate(rows):
        a = results["A"][i]
        k = results["K"][i]
        ws.append([
            m["site"], m["acct"], m["sku"], m["name"], m["model"], m["ptype"], m["score"],
            "新品" if is_new(m["score"]) else "旧品", m["status"],
            m["avail"], m["inbound"], m["q7"], m["q30"], m["d_calc"],
            m["plan"], int(m["cur_buy"]),
            *[results[c][i]["buy"] for c in "ABCDEFGHIJK"],
            k["tier"], "方案%s" % k["base"],
            results["L"][i]["buy"], results["L"][i]["buy"] - k["buy"],
            round(results["L"][i]["sigma"], 3),
            results["L"][i].get("sigma_src", ""), results["L"][i].get("sigma_days", 0),
            results["M"][i]["days"], results["M"][i]["buy"],
            round(a["d7"], 3), round(a["d30"], 3), round(a["dw"], 3),
            round(a["sigma"], 3), a["L"], a["z"], round(a["ss"], 1),
            round(a["target"], 1), a["sup"] or "",
        ])
    style_header(ws)
    ws.freeze_panes = "D2"
    widths = [12, 12, 12, 22, 22, 12, 8, 12, 10, 8, 8, 8, 9, 10, 12, 10,
              8, 8, 8, 8, 8, 8, 8, 8, 8, 8, 9, 8, 11,
              9, 8, 9, 14, 10,
              11, 14,
              8, 8, 10, 8, 6, 6, 8, 11, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    # 压制原因列定位：按表头名动态找，避免插列后 index 漂移
    sup_idx = head.index("压制原因")
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.border = BORDER
        if r[sup_idx].value:
            for c in r:
                c.fill = WARN_FILL

    # ---- Sheet4 L取值依据 ----
    ws = wb.create_sheet("L取值依据")
    ws.append(["站点", "运输方式", "运输实绩天", "目标天(保守)", "前端天(统一)",
               "收货1天L", "收货4天L(主口径)", "收货7天L",
               "收货4天L(目标保守)", "依据"])
    mode = {"欧洲": "空运", "英国": "空运", "罗马尼亚": "空运(EMAG)",
            "美国": "空运+海运", "加拿大": "海运", "墨西哥": "海运",
            "澳大利亚": "空运", "印度": "空运", "日本": "空运",
            "阿联酋": "空运", "沙特阿拉伯": "空运"}
    for site, t in TRANSPORT.items():
        tt = TRANSPORT_TARGET.get(site, DEFAULT_TRANSPORT)
        ws.append([site, mode.get(site, "空运(兜底)"), t, tt, FRONT_DAYS,
                   round(t + FRONT_DAYS + RECV_MIN, 1),
                   round(t + FRONT_DAYS + RECV_MID, 1),
                   round(t + FRONT_DAYS + RECV_MAX, 1),
                   round(tt + FRONT_DAYS + RECV_MID, 1),
                   "前端22=采购8+加工7+发货7(全部SKU统一)；收货1~7天(receiving)；运输用户到货统计2026-11-20票数加权"])
    style_header(ws)
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJ", [14, 12, 11, 12, 12, 11, 16, 11, 16, 50]):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.border = BORDER

    # ---- Sheet5 方案M工厂起批（SKU级 EO→ER） ----
    ws = wb.create_sheet("方案M工厂起批")
    ws.append(["SKU", "品名", "型号", "评级", "天数档", "涉及站点数",
               "EO采购需求(逐站求和)", "ER工厂加工单(500起批)", "起批加量", "各站明细"])
    # 按 SKU 聚合
    sku_agg = {}
    for m, res in zip(rows, results["M"]):
        if res["buy"] <= 0 and not m["sku"]:
            continue
        a = sku_agg.setdefault(m["sku"], {
            "name": m["name"], "model": m.get("model"), "score": m["score"], "days": res["days"],
            "eo": 0.0, "sites": [], "sup": res["sup"],
        })
        a["eo"] += res["buy"]
        if res["buy"] > 0:
            a["sites"].append("%s:%d" % (m["site"], res["buy"]))
    er_sum = 0.0
    eo_sum = 0.0
    gate_dropped = 0
    for sku, a in sorted(sku_agg.items(), key=lambda kv: -kv[1]["eo"]):
        if a["eo"] <= 0:
            continue
        if a["eo"] < M_ORDER_GATE:
            gate_dropped += 1
            continue
        er = int(math.ceil(a["eo"] / float(FACTORY_MOQ))) * FACTORY_MOQ
        er_sum += er
        eo_sum += a["eo"]
        ws.append([sku, a["name"], a.get("model"), a["score"], a["days"], len(a["sites"]),
                   int(a["eo"]), er, er - int(a["eo"]), ", ".join(a["sites"])])
    ws.append(["合计", "", "", "", "", "", int(eo_sum), int(er_sum),
               int(er_sum - eo_sum),
               "下单门槛EO≥%d（砍掉%d个小额SKU）；工厂500起批ceil(EO/500)×500" % (
                   M_ORDER_GATE, gate_dropped)])
    style_header(ws)
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJ", [12, 22, 22, 8, 8, 10, 18, 20, 10, 40]):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.border = BORDER
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)

    return wb


# ==================== 主流程 ====================
def main():
    print("=" * 72)
    print("采购建议算法【测试程序】 - 只读输入 / 独立输出 / 不改正式跑批")
    print("=" * 72)
    rows = read_rows()
    print("输入：%s" % os.path.relpath(SRC, ROOT))
    print("读取采购建议行：%d 行；当前算法建议总量：%.0f 件" % (
        len(rows), sum(m["cur_buy"] for m in rows)))
    n_new = sum(1 for m in rows if is_new(m["score"]))
    print("前端统一%d天(全部SKU，不再分新旧；X类标记%d行仅供信息)；运输实绩 + 收货%d~%d天(主口径%d)" % (
        FRONT_DAYS, n_new, RECV_MIN, RECV_MAX, RECV_MID))
    print("-" * 72)

    # 方案L 真σ索引（只读各簿明细；构建一次）
    print("-" * 72)
    print("构建方案L真σ索引（只读各簿「每日销售数据」明细）...")
    sigma_index, sigma_stat = build_true_sigma(rows)
    print("  A/B级 %d 行：真序列匹配 %d，同评级中位数兜底 %d；窗口 %s" % (
        sigma_stat["ab_total"], sigma_stat["match"], sigma_stat["fallback"], sigma_stat["window"]))
    for g, v in sorted(sigma_stat["median_by_grade"].items()):
        print("    兜底中位数 %s级 σ=%.3f" % (g, v))

    results = {}
    for code, *_ in SCHEMES:
        results[code] = [calc(m, code, sigma_index=sigma_index) for m in rows]
        qty = sum(r["buy"] for r in results[code])
        print("  方案%s 建议总量：%7.0f 件" % (code, qty))
    print("-" * 72)
    for tier in ("AB", "C", "DE"):
        idxs = [i for i, m in enumerate(rows) if tier_of(m["score"]) == tier]
        kqty = sum(results["K"][i]["buy"] for i in idxs)
        print("  方案K %s级→方案%s: %4d 行 / %6d 件" % (
            tier, K_MAP[tier], len(idxs), kqty))
    print("-" * 72)
    m_eo, m_er, m_sku = m_factory_batch(rows, results["M"])
    m_raw = sum(r["buy"] for r in results["M"])
    print("  方案M purchase口径：逐行合计 %.0f → EO按SKU汇总 %.0f → 门槛EO≥%d过滤后 ER工厂500起批 %.0f 件 / %d 个SKU" % (
        m_raw, m_eo, M_ORDER_GATE, m_er, m_sku))

    os.makedirs(OUT_DIR, exist_ok=True)
    wb = build_output(rows, results, sigma_stat)
    wb.save(OUT)
    print("-" * 72)
    print("测试结果已写出：%s" % os.path.relpath(OUT, ROOT))
    print("（本脚本未修改任何正式业务代码或缺货表数据）")
    print("=" * 72)


if __name__ == "__main__":
    main()
