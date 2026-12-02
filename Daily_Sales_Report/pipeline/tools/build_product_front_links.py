#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
给商品资料补「美客多墨西哥 / eMAG 罗马尼亚」前台直达链接 + 平台关键编码。

绑定链（已用 20261125 快照实证）：
  美客多：自家SKU ──Full库存报告(任意sheet, D列SKU / E列在售信息数字)──→
          E列数字 = 商品管理报告 ITEM_ID(MLM开头) 去掉 MLM ──→
          取该产品编号(U开头) + 标题 ──→ https://www.mercadolibre.com.mx/{slug}/up/MLM{产品编号}
  注意：链接尾部用「产品编号 U***」而非 ITEM_ID，与用户验证过的样例完全一致。
  eMAG：  自家SKU ──EMAG库存报告「库存」sheet c7(产品代码)──→ c6(PNK) ──→
          https://www.emag.ro/{SKU}/pd/{PNK}/   （slug 用自家SKU即可，非空即 301 跳转）

用法：
  python build_product_front_links.py                        # 默认 dry-run：只打印覆盖率+样例，不写文件
  python build_product_front_links.py --apply                # 写独立新文件 商品资料_含前台链接.xlsx
  python build_product_front_links.py --apply --inplace      # 直接写原表 商品资料.xlsx（自动备份，幂等重跑）
  python build_product_front_links.py --snapshot 20261124    # 指定快照日
  python build_product_front_links.py --out <路径>           # 指定输出文件

安全约束：
  - 源报告只读；默认只读商品资料、只写独立新文件，绝不覆盖原表。
  - --inplace 显式确认才写原表，写前自动备份到同目录 *.bak_YYYYMMDD_HHMMSS。
  - 重复运行幂等：同名列复用其列位覆盖写，不重复追加；未绑定到的 SKU 保留已有值不清除。
  - 人工字段（状态/成本/供应商等）保持原值，等用户提供人工商品资料后再合并。

⚠️ 早前误判已更正：20261125 的 EMAG 库存报告是真数据（普通模式读 258 行有 PNK）；
   read_only 模式下 dimension 显示 1x1 是失真假象。工具普通模式读取，pick_emag_report
   仍保留"空模板回退"逻辑，只是为了防止未来真遇到空模板时静默漏配。
"""
import os
import re
import sys
import glob
import shutil
import argparse
import datetime
import unicodedata

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PIPELINE = os.path.dirname(HERE)
SALE_GEN = os.path.dirname(os.path.dirname(PIPELINE))          # .../sale_file_gen
sys.path.insert(0, os.path.join(PIPELINE, "core"))

PRODUCT_FILE = os.path.join(SALE_GEN, "商品信息", "商品资料.xlsx")
SNAP_ROOT = os.path.join(SALE_GEN, "trunk", "data", "数据归属周期")

# 追加列顺序：美客多编码在前、链接在后；eMAG PNK 在前、链接在后
NEW_COLS = ["美客多商品编号", "美客多产品编号", "美客多链接", "eMAG_PNK", "eMAG链接"]
COL_WIDTH = {"美客多商品编号": 18, "美客多产品编号": 18, "美客多链接": 72,
             "eMAG_PNK": 16, "eMAG链接": 52}


def log(*a):
    print(*a)


def _s(v):
    return "" if v is None else str(v).strip()


def slugify(title: str) -> str:
    """TITLE → URL slug：去重音、小写、非字母数字转连字符、压连续连字符。
    样例 'Ibywind 2 Micas Cristal Templado Para Xiaomi Poco X7 Pro 5g'
       → 'ibywind-2-micas-cristal-templado-para-xiaomi-poco-x7-pro-5g'（与用户给的样例一致）
    """
    s = unicodedata.normalize("NFKD", str(title))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", "-", s)
    return s.strip("-")


# ---------------------------------------------------------------- 商品资料
def load_product_rows(path: str):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["商品资料"] if "商品资料" in wb.sheetnames else wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    hdr = None
    for row in it:
        if row and any(_s(c) == "SKU" for c in row):
            hdr = [_s(c) for c in row]
            break
    if hdr is None or "SKU" not in hdr:
        wb.close()
        raise RuntimeError("商品资料未找到表头行（含 SKU 列）")
    sku_i = hdr.index("SKU")                       # A 列主键（注意 O 列还有个同名 SKU，取第一个）
    rows = []
    for row in it:
        sku = _s(row[sku_i]) if sku_i < len(row) else ""
        if sku:
            rows.append(sku)
    wb.close()
    log(f"[商品资料] {os.path.basename(path)} | 列 {len(hdr)} | SKU {len(rows)} 个")
    return hdr, rows


# ---------------------------------------------------------------- 美客多
def load_ml_items(path: str) -> dict:
    """商品管理报告 → {ITEM_ID去MLM: (产品编号, 标题, 完整ITEM_ID)}

    2026-12-02 改版兼容：ML 后台导出不再给单个「商品」sheet，改成**按类目拆 sheet**
    （"Protectores de pantalla para…" / "Carcasas y fundas para…"），且 r1 英文表头里
    商品 ID 列叫 `ID`（旧版叫 `ITEM_ID`）。旧写法只认「商品」，回落到第一个 sheet
    （"帮助"）→ 找不到表头 → 整步 RuntimeError 退出，前台链接当天不更新。
    ⇒ 现在：有「商品」sheet 只读它；否则逐类目 sheet 找表头（ITEM_ID 或 ID + PRODUCT_NUMBER），
      多个 sheet 的结果合并（同一 ITEM_ID 先到先得）。
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = ["商品"] if "商品" in wb.sheetnames else [
        sn for sn in wb.sheetnames if str(sn).strip() not in ("帮助", "hidden")]
    out = {}
    hit = 0
    for sn in sheets:
        ws = wb[sn]
        # 动态找表头（英文列名行），兼容 r1 英文 / r3 中文双表头、ITEM_ID / ID 两种写法
        hdr_row = hdr = None
        ii = pi = None
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=12, values_only=True), 1):
            names = [_s(c) for c in row]
            if "PRODUCT_NUMBER" not in names:
                continue
            cand = [names.index(k) for k in ("ITEM_ID", "ID") if k in names]
            if not cand:
                continue
            hdr_row, hdr, ii, pi = r, names, cand[0], names.index("PRODUCT_NUMBER")
            break
        if hdr_row is None:
            continue
        hit += 1
        ti = hdr.index("TITLE") if "TITLE" in hdr else None
        for row in ws.iter_rows(min_row=hdr_row + 1, values_only=True):
            item = _s(row[ii]) if ii < len(row) else ""
            if not item.startswith("MLM"):
                continue
            pn = _s(row[pi]) if pi < len(row) else ""
            title = _s(row[ti]) if (ti is not None and ti < len(row)) else ""
            out.setdefault(item[3:], (pn, title, item))
    names_all = list(wb.sheetnames)
    wb.close()
    if not hit:
        raise RuntimeError("商品管理报告未找到 ITEM_ID / ID + PRODUCT_NUMBER 表头（sheets=%s）"
                           % (names_all,))
    log(f"[美客多·商品管理] {os.path.basename(path)} | {hit} 个表 · MLM商品 {len(out)} 个")
    return out


def load_ml_full(path: str) -> dict:
    """Full库存报告所有 sheet → {自家SKU: ITEM_ID去MLM}（E列在售信息数字）"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    detail = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        hdr_row = None
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=14, values_only=True), 1):
            names = [_s(c) for c in row]
            if "SKU" in names and ("ML编码" in names or "变体分组编号" in names):
                hdr_row = r
                hdr = names
                break
        if hdr_row is None:
            continue
        si = hdr.index("SKU")
        # 在售信息列：中文表头「包含此商品的在售信息」，动态找含"在售信息"的列
        ei = next((i for i, h in enumerate(hdr) if "在售信息" in h), None)
        if ei is None:
            continue
        n = 0
        for row in ws.iter_rows(min_row=hdr_row + 1, values_only=True):
            sku = _s(row[si]) if si < len(row) else ""
            info = _s(row[ei]) if ei < len(row) else ""
            if sku and info.isdigit():
                out[sku] = info
                n += 1
        if n:
            detail[sn] = n
    wb.close()
    log(f"[美客多·Full库存] {os.path.basename(path)} | SKU {len(out)} 个 | 分sheet {detail}")
    return out


# ---------------------------------------------------------------- eMAG
def load_emag_pnk(path: str) -> dict:
    """EMAG库存报告「库存」sheet → {自家SKU: PNK}（普通模式读，dimension 失真）"""
    from runner import read_emag_stock
    rows = read_emag_stock(path)
    out = {}
    for r in rows:
        if r["code"] and r["pnk"]:
            out[r["code"]] = r["pnk"]
    log(f"[eMAG·库存] {os.path.basename(path)} | 有效 {len(rows)} 行 | SKU→PNK {len(out)} 个")
    return out


def pick_emag_report(snap_dir: str, period: str, emag_day: str) -> str:
    """优先用指定日；若该报告是空模板（无 PNK）则回退到本期最近一份有数据的。"""
    cand = [emag_day] + sorted(
        (os.path.basename(d.rstrip("\\/")) for d in glob.glob(
            os.path.join(SNAP_ROOT, period, "快照日期", "*"))
         if os.path.isdir(d)), reverse=True)
    seen = set()
    for day in cand:
        if day in seen:
            continue
        seen.add(day)
        p = os.path.join(snap_dir, f"EMAG罗马尼亚库存报告{day}.xlsx")
        if not os.path.exists(p):
            alt = glob.glob(os.path.join(
                SNAP_ROOT, period, "快照日期", "*", f"EMAG罗马尼亚库存报告{day}.xlsx"))
            if not alt:
                continue
            p = alt[-1]
        try:
            rows = __import__("importlib").import_module("runner").read_emag_stock(p)
        except Exception as e:
            log(f"  [跳过] {day}: 读取失败 {e}")
            continue
        if any(r["code"] and r["pnk"] for r in rows):
            log(f"  [选中] EMAG 报告 {os.path.basename(p)}（{sum(1 for r in rows if r['code'] and r['pnk'])} 条 PNK）")
            return p
        log(f"  [跳过] {day}: 空模板（无 PNK 数据）")
    raise RuntimeError(f"本期 {period} 找不到含 PNK 数据的 EMAG 库存报告")


# ---------------------------------------------------------------- 写文件
def write_cols(target: str, ml_bind: dict, emag_bind: dict, inplace: bool):
    """ml_bind: {sku: (商品编号ITEM_ID, 产品编号, 链接)}; emag_bind: {sku: (PNK, 链接)}"""
    if inplace:
        bak = target + ".bak_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copyfile(target, bak)
        log(f"  [备份] 原表 → {os.path.basename(bak)}")

    wb = openpyxl.load_workbook(target)            # 普通模式，保留 O 列公式与其表其它 sheet
    ws = wb["商品资料"] if "商品资料" in wb.sheetnames else wb[wb.sheetnames[0]]

    hdr_row = None
    for r in range(1, 6):
        if any(_s(c.value) == "SKU" for c in ws[r]):
            hdr_row = r
            break
    if hdr_row is None:
        raise RuntimeError("输出表未找到表头行")
    sku_col = next(c.column for c in ws[hdr_row] if _s(c.value) == "SKU")

    # 幂等：同名列复用列位；否则在末尾顺序追加
    colmap = {}
    for c in ws[hdr_row]:
        name = _s(c.value)
        if name in NEW_COLS and name not in colmap:
            colmap[name] = c.column
    next_col = ws.max_column + 1
    for name in NEW_COLS:
        if name not in colmap:
            colmap[name] = next_col
            next_col += 1

    for name in NEW_COLS:
        cell = ws.cell(row=hdr_row, column=colmap[name], value=name)
        ws.column_dimensions[openpyxl.utils.get_column_letter(colmap[name])].width = COL_WIDTH[name]

    written = {k: 0 for k in NEW_COLS}
    for r in range(hdr_row + 1, ws.max_row + 1):
        sku = _s(ws.cell(row=r, column=sku_col).value)
        if not sku:
            continue
        if sku in ml_bind:
            item_id, pn, link = ml_bind[sku]
            for name, val in (("美客多商品编号", item_id), ("美客多产品编号", pn), ("美客多链接", link)):
                if val:
                    ws.cell(row=r, column=colmap[name], value=val)
                    written[name] += 1
        if sku in emag_bind:
            pnk, link = emag_bind[sku]
            for name, val in (("eMAG_PNK", pnk), ("eMAG链接", link)):
                if val:
                    ws.cell(row=r, column=colmap[name], value=val)
                    written[name] += 1

    wb.save(target)
    wb.close()
    log(f"  [写出] {target}")
    log(f"  追加/复用列位: " + ", ".join(f"{n}={openpyxl.utils.get_column_letter(colmap[n])}" for n in NEW_COLS))
    log(f"  写入格数: " + " | ".join(f"{n} {written[n]}" for n in NEW_COLS))
    log("  未绑定到的 SKU 保留已有值；人工字段保持原值。")


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser(description="给商品资料补美客多/eMAG 前台链接+关键编码（源只读）")
    ap.add_argument("--period", default="202611", help="数据归属周期，默认 202611")
    ap.add_argument("--snapshot", default="20261125", help="快照日，默认 20261125")
    ap.add_argument("--emag-day", default="", help="EMAG 报告日（默认自动回退到最近有数据的）")
    ap.add_argument("--product", default=PRODUCT_FILE, help="商品资料路径")
    ap.add_argument("--out", default=os.path.join(SALE_GEN, "商品信息", "商品资料_含前台链接.xlsx"),
                    help="独立新文件路径（--apply 且不 --inplace 时写这里）")
    ap.add_argument("--inplace", action="store_true", help="直接写原表（自动备份），与 --apply 同用")
    ap.add_argument("--apply", action="store_true", help="真正写文件；默认只 dry-run 打印覆盖率")
    args = ap.parse_args()

    snap_dir = os.path.join(SNAP_ROOT, args.period, "快照日期", args.snapshot)
    ml_full_path = os.path.join(snap_dir, "美客多墨西哥Full库存报告20261125.xlsx".replace("20261125", args.snapshot))
    ml_items_path = os.path.join(snap_dir, "美客多墨西哥商品管理报告20261125.xlsx".replace("20261125", args.snapshot))
    for p in (args.product, ml_full_path, ml_items_path):
        if not os.path.exists(p):
            raise FileNotFoundError(p)

    log("=" * 78)
    log(f"构建商品资料前台链接 | 周期 {args.period} 快照 {args.snapshot}")
    log("=" * 78)

    hdr, skus = load_product_rows(args.product)
    items = load_ml_items(ml_items_path)
    full = load_ml_full(ml_full_path)
    emag_day = args.emag_day or args.snapshot
    emag_path = pick_emag_report(snap_dir, args.period, emag_day)
    pnk = load_emag_pnk(emag_path)

    # 绑定：SKU → (商品编号, 产品编号, 链接)
    ml_bind = {}
    ml_stat = {"full_hit": 0, "item_hit": 0, "no_pn": 0}
    for sku in skus:
        item_no_mlm = full.get(sku)
        if not item_no_mlm:
            continue
        ml_stat["full_hit"] += 1
        rec = items.get(item_no_mlm)
        if not rec:
            continue
        ml_stat["item_hit"] += 1
        pn, title, item_id = rec
        if not pn:
            ml_stat["no_pn"] += 1
            continue
        ml_bind[sku] = (item_id, pn, f"https://www.mercadolibre.com.mx/{slugify(title)}/up/MLM{pn}")

    # 绑定：SKU → (PNK, 链接)
    emag_bind = {}
    for sku in skus:
        p = pnk.get(sku)
        if p:
            emag_bind[sku] = (p, f"https://www.emag.ro/{sku}/pd/{p}/")

    log()
    log("[覆盖率]")
    log(f"  商品资料 SKU             : {len(skus)}")
    log(f"  美客多 Full 命中         : {ml_stat['full_hit']}")
    log(f"  美客多 → ITEM_ID 命中    : {ml_stat['item_hit']}（无产品编号 {ml_stat['no_pn']}）")
    log(f"  美客多 可拼链接          : {len(ml_bind)}")
    log(f"  eMAG 可拼链接            : {len(emag_bind)}")
    both = set(ml_bind) & set(emag_bind)
    log(f"  两者都有                 : {len(both)}")
    log(f"  两者都无                 : {len(skus) - len(set(ml_bind) | set(emag_bind))}")

    log()
    log("[样例]")
    for sku in list(ml_bind)[:3]:
        item_id, pn, link = ml_bind[sku]
        log(f"  美客多 {sku}: 商品编号={item_id} 产品编号={pn} 链接={link}")
    for sku in list(emag_bind)[:3]:
        log(f"  eMAG   {sku}: PNK={emag_bind[sku][0]} 链接={emag_bind[sku][1]}")

    sample = next((k for k, v in ml_bind.items() if "poco-x7-pro-5g" in v[2]), None)
    log(f"  用户样例(poco-x7-pro-5g) 命中 SKU: {sample or '未命中'}")

    if not args.apply:
        log()
        log("[DRY-RUN] 未写文件。加 --apply" + (" --inplace 写原表" if args.inplace else f" 写 {args.out}"))
        return

    if args.inplace:
        write_cols(args.product, ml_bind, emag_bind, inplace=True)
    else:
        if os.path.abspath(args.out) == os.path.abspath(args.product):
            raise RuntimeError("独立新文件不可与原表同路径；要改原表请显式加 --inplace")
        if os.path.exists(args.out):
            shutil.copyfile(args.out, args.out + ".bak_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
        shutil.copyfile(args.product, args.out)
        write_cols(args.out, ml_bind, emag_bind, inplace=False)


if __name__ == "__main__":
    main()
