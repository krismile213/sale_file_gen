# -*- coding: utf-8 -*-
"""日销表管线 —— 统一入口。

日常只记这一条命令：
    python pipeline/run.py

默认流程：**先跑前体检**（报告是否导完整 / 内容是否与上一快照相同 / 有无重复文件），
体检通过再执行 core/runner.py；有缺失报告会中止并提示（--force 可强行继续）。

常用参数（除 --check* / --force / --archive* 外，其余原样转发给 core/runner.py）：
    --dry-run             只打印计划，不写文件
    --only 日本,澳大利亚    只跑文件名含关键字的簿
    --snap <目录>          指定快照目录（默认自动取最新 YYYYMMDD）
    --period <YYYYMM>     指定数据归属周期（默认自动取最新）
    --jobs N              并行度（默认 3）

归档相关（2026-10-15 新增：跑批成功即按「年/月/日」自动留档）：
    --no-archive          跑完不归档
    --archive-only        不跑批，只把当前 12 本簿归档一份（补归档用）
    --force-archive       归档时机器版无条件覆盖，不留存被手工改过的归档件
                          （默认：手工改过的归档件先另存「-手工版-HHMMSS」再覆盖）

缺货台账 / 缺货表 / 断货明细（随日销表周期输出）：
    --no-oos              不维护缺货台账（断货起止表）
    --no-shortage         不生成缺货情况表
    --no-stockout         不生成断货明细（详细版）
    --keep-unsold         缺货表不拆「未起量」，仍全量计入三级（回到 2026-10-29 前的口径）
    --stock-dos           缺货表可售天数只看现货（日销表 AF）；默认含在途G（AG，2026-11-26 起）
    --legacy-dos          缺货表一级判定回退到「可售÷近30天日均」（2026-10-29 前口径）
    跑批成功后默认依次自动生成：
      `断货分析/亚马逊/缺货台账/台账回推_<YYYYMMDD>.xlsx`（2026-11-13 新增，C 方案）
        先回推断货区间写回 12 本簿的「缺货起止表」（开始/结束两列），**再**出缺货表。
        为什么先做：实时速度 = 当月累计 ÷ (已过天数 − 当月缺货天数)，分母到锚点−1，
        台账也延到锚点−1 —— 顺序反了就会每天少扣一天（详见 pipeline/tools/oos_ledger.py）。
      `断货分析/亚马逊/缺货台账/断货月度台账_<YYYYMMDD>.xlsx`（2026-12-02 新增）
        按月统计断货次数 / 断货天数 / 持续天数区间（1-3/4-7/8-14/15-30/31+ 五档）。
        纯只读聚合、不写工作簿；紧跟在台账之后（共用同一套区间）。见 tools/oos_monthly.py。
      `断货分析/亚马逊/每日缺货/<YYYYMMDD>/亚马逊美客多EMAG缺货情况表.xlsx`（2026-10-22 新增）
        三级标记：一级 可售天数(含在途G)+7<计划备货天数 / 二级 库存0有在途 / 三级 库存0无在途
        （2026-11-26 起可售天数含在途G，与日销表「在售在途可售天数」AG 同口径；
          旧口径（只看现货）会把在途货全报一级，实测一级虚高 305 行/21%。）
        （2026-10-29 起：三级里「今年从未有过销量」的 SKU 单列到「未起量」sheet，
          不计入缺货数。为什么：可售为 0 本来就没货可卖，近30天销量 0 是结果不是原因，
          只按近30天销量判会把「断货导致的 0」误判成「弃售」。实测 20261028 的
          326 个无销量 SKU 里 listing 一个都没下架，且美客多墨西哥 78 个里 64 个今年卖过。）
      `断货分析/亚马逊/断货明细/<YYYYMMDD>/断货明细_<YYYYMMDD>.xlsx` + `断货报告_<YYYYMMDD>.md`
        （2026-10-28 接入；原因分析 / 采购方案 / 库龄呆滞，此前需手动跑）
    两个都不影响跑批结果与归档：失败只提示，退出码仍以 runner 为准。

销量趋势月报（2026-10-28 新增，**默认关闭**）：
    --trend               额外生成 `销量趋势/销量趋势月报-<YYYYMMDD>.xlsx` + `.md`
    默认不跑：它要扫 13 本簿 27 张表的月度块（8000+ SKU），比缺货表/断货明细慢不少。
    同样「失败只提示、不影响跑批与归档」。

取消单回写（2026-11-04 新增，**默认开启**）：
    append_sales 只灌新单、不回写状态——订单取消后明细仍是 Pending/qty=1，日销虚高
    且永不回退（10月实测虚高 517 件）。现在跑批在灌单后用**当天报告终态**把
    Cancelled 回写进明细（状态+quantity 两列，不增删行、不动公式），跑批日志看
    「[回写]」行；日销列 SUMIFS 活公式自动回落。月列冻结仍只在换月封存时做。
    回写失败不影响跑批（月末封存前 status_sync 还有全量兜底）。
    --no-status-fix       关闭回写（复现旧行为对比时用）

商品资料整合表随日销刷新（2026-11-25 新增，**默认开启**）：
    跑批成功后原地刷新 `sale_file_gen/商品信息/商品资料_程序整合版.xlsx`：
      ① 库存4列（美客多均库存/可售、eMAG、日销北美可售）+ 新品建档
      ② 评级/类型/ASIN（按上一完整月月销表）
      ③ 前台链接5列（美客多商品号/产品号/链接、eMAG PNK/链接）
    **人工字段（成本/供应商/EAN/中文品名/状态等）完全不动、以整合版为准**——
    用户人工资料仍在整理中，避免主目录旧人工版覆盖整合版补录。
    每步先备份整合表（.bak_YYYYMMDD_HHMMSS）；失败只提示、不影响跑批与归档。
    --no-product-master   关闭这一步

核心指标程序化静态化（2026-12-02 新增，**默认开启，随 --no-oos 一起关**）：
    runner 原来用 Excel 活公式算「实时速度 / 上月日均 / 当月销量 / 月度封存」，但
      · openpyxl 存盘清空公式缓存 → 读到的显示值不可信；
      · 实时速度「近7天」引用行号串行（日本整列错位一行）；
      · 月汇总只写第一组「N月」列，用户看第二组 → 显示 0。
    现改为：跑批写完公式后，再用 core_metrics 从日销明细原始列 + 11月归档簿重算，
    把「实时速度 / 上月日均 / 当月销量 / 两组月度封存列」写成**静态值**覆盖。
    口径：月初(已过<8天) 实时速度 = 近7天销量÷(已过+7−近7天窗口整段断货天数)；
          月中 = 当月销量÷(已过−断货天数)，分母≤2回退上月日均；上月日均 = 归档上月销量÷日历天数。
    每本簿写前留 `.bak_core` 备份；校验脚本：
      python pipeline/tools/core_metrics.py --verify --day YYYYMMDD
    报告出在 `断货分析/核心数据校验/核心数据校验_<日>.xlsx`（程序值 vs 表内值，差异标红）。
    与断货台账同开关：--no-oos 会同时关掉这一步。

体检相关：
    --check-only          只做跑前体检，不跑
    --no-check            跳过体检直接跑
    --force               体检红灯也照跑（缺报告 / 渠道错位 / SKU 归属不符的簿会被整份跳过）

只刷货件（2026-11-13 新增，给「导完货件想先看一眼」用）：
    --ship-only           不读任何报告，只把 `货件/` 下的票匹配进 14 本簿的货件列
                          （顺带补行 / 状态回刷 / 月汇总 / 结构维护），不动库存和销量列。
                          自动跳过体检、缺货表、断货明细、归档 —— 检查完再跑全批即可。
                          加 --dry-run 可先看「每本簿名下有几票几件」不落盘：
                              python pipeline/run.py --ship-only --dry-run
                              python pipeline/run.py --ship-only --only 英国,欧洲

体检是「十项」，其中两项是硬闸（2026-10-22 前置）：
    ⑨ 订单报告渠道整份错位（下错站点）
    ⑩ 销售报告 SKU 与本簿库存对不上（导成了别的账号的同渠道报告）
红灯 ⇒ 默认**一步都不写**直接退出（码 2）；以前是跑到写销售列才发现，那时库存列已落盘。

实现说明：runner 以**子进程**方式直接执行 core/runner.py——保证多进程 spawn 语义
与原来「python daily_update/runner.py」完全一致，不做任何导入层面的改动。
"""
import os
import io
import subprocess
import sys
import contextlib

_HERE = os.path.dirname(os.path.abspath(__file__))   # …\Daily_Sales_Report\pipeline
_DSR = os.path.dirname(_HERE)                        # …\Daily_Sales_Report
_CORE = os.path.join(_HERE, "core")

_FLAGS = ("--no-check", "--check-only", "--force", "--no-archive",
          "--archive-only", "--force-archive", "--no-shortage", "--no-stockout",
          "--trend", "--keep-unsold", "--no-history", "--legacy-dos", "--stock-dos",
          "--no-status-fix", "--ship-only", "--no-oos", "--no-product-master")


def _resolve_day(runner_args):
    """归档用的日期：--snap 指定了取其目录名（YYYYMMDD），否则取最新快照日。"""
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            return os.path.basename(runner_args[i + 1].rstrip("\\/"))
    if _CORE not in sys.path:
        sys.path.insert(0, _CORE)
    import config
    return config._LATEST_DAY


def _archive(runner_args, force_overwrite=False):
    """跑批成功后按「年/月/日」归档 12 本簿（archiver 内部容错，失败不炸主流程）。

    归档件若被手工改过，archiver 会先另存「-手工版-HHMMSS」再写机器版；
    确要机器版无条件覆盖（放弃手工版）时 force_overwrite=True（--force-archive）。
    """
    if _CORE not in sys.path:
        sys.path.insert(0, _CORE)
    import archiver
    day = _resolve_day(runner_args)
    print(f"\n[归档] 数据日期 {day}", flush=True)
    try:
        archiver.archive_day(day=day, force_overwrite=force_overwrite)
    except Exception as e:
        print(f"[归档] !! 整体失败 {e!r}（不影响已完成的跑批结果）", flush=True)


def _run_precheck(runner_args):
    """跑前体检；返回 (可跑?, 中止原因)。

    两道闸（⑨ 渠道整份错位 / ⑩ SKU 归属不符）已前置到体检：**跑之前就红，一步都不写**。
    以前是跑到 append_sales 才发现，此时库存列、记录列已经写进去了，处于半截状态。
    """
    if _CORE not in sys.path:
        sys.path.insert(0, _CORE)
    import precheck

    snap = None
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            snap = os.path.abspath(runner_args[i + 1])
    if snap:
        day = os.path.basename(snap.rstrip("\\/"))
        res = precheck.check(day, snap_dir=snap)
    else:
        res = precheck.check()

    print(precheck.render(res), flush=True)
    print(flush=True)
    if res["missing"]:
        return False, f"缺 {len(res['missing'])} 份必需报告"
    if res.get("dup_hard"):
        return False, (f"{len(res['dup_hard'])} 组库存报告内容完全相同"
                       f"（同一账号同一站点本只会有一份 → 必然是导错，会清空整片库存）")
    if res.get("sku_ov_err"):
        return False, f"{res['sku_ov_err']} 份销售报告的 SKU 与本簿库存对不上（导错账号）"
    if res.get("mislabel_err"):
        return False, f"{res['mislabel_err']} 份订单报告整份渠道错位（下错站点）"
    if res.get("stock_kind"):
        return False, (f"{len(res['stock_kind'])} 份库存报告下错了报表类型"
                       f"（如把库龄报告当成管理库存报告 → 该页会静默不更新）")
    return True, ""


def _oos_ledger(runner_args):
    """缺货台账（断货起止）自动维护 —— C 方案（2026-11-13 接入日跑）。

    做什么：从「可售快照历史 + 历史缺货表」回推每个 (站点, 账号, SKU) 的断货区间，
    写回各簿「透视」页里那张**手工维护**的缺货起止表的「开始/结束」两列；
    「上月/当月天数」是活公式，写进去就自动重算。
    这是「实时速度 = 当月累计 ÷ (已过天数 − 当月缺货天数)」这个减数的唯一来源。

    **为什么必须排在缺货表之前**（顺序不能调换）：
      分母口径是 DAY(锚点−1)，台账里「至今仍断」的结束日也写「锚点−1」。
      先在锚点日 D 把台账延到 D−1，紧接着缺货表用 DAY(D−1) 做分母、减数也只到 D−1，
      两边窗口严格对齐。反过来（先出缺货表、再补台账）会**永远慢一天**——
      每天的「当月缺货天数」里都缺着昨天那一天，而分母已经算进了昨天。

    幂等：同一段重跑只改结束日，不重复追加（见 oos_ledger.write_book 的落位规则）。
    全流程 30~60 秒（只开销在 12 本簿的读+写一轮），失败只提示、不影响跑批与归档。
    """
    tools = os.path.join(_HERE, "tools")
    for p in (_CORE, tools):
        if p not in sys.path:
            sys.path.insert(0, p)
    try:
        import oos_ledger
    except Exception as e:
        print(f"[缺货台账] !! 导入失败 {e!r}（跳过，实时速度退回不扣缺货天数）", flush=True)
        return
    args = ["--extend", "--apply"]
    day = _resolve_day(runner_args)
    if day:
        args += ["--day", day]
    print("\n[缺货台账] 回推断货区间 → 写回各簿「缺货起止表」", flush=True)
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            oos_ledger.main(args)
    except Exception as e:
        print(f"[缺货台账] !! 执行失败 {e!r}（不影响已完成的跑批）", flush=True)
        return
    # 只回放决策行：数据源天数 / 回推规模 / 覆盖不足日 / 剔除数 / 写回统计
    for s in (buf.getvalue() or "").splitlines():
        t = s.strip()
        if not t:
            continue
        if (t.startswith(("数据源", "回推出", "完成：", "复核表")) or
                "覆盖不足" in t or "已剔除" in t or t.startswith("没有可回推")):
            print("  " + t, flush=True)
    print("[缺货台账] 完成", flush=True)


def _oos_monthly(runner_args):
    """断货月度台账 —— 按月统计「断货次数 / 断货天数 / 持续天数区间」（2026-12-02 接入）。

    纯只读聚合：复用 oos_ledger.build_intervals() 的区间结果重新按月汇总，
    **不写任何工作簿**，只产出 `断货分析/亚马逊/缺货台账/断货月度台账_<日>.xlsx`。

    必须排在 _oos_ledger 之后：月度统计沿用「仍断的结束日 = 锚点−1」这一口径，
    和写回工作簿的断货起止表保持同一套区间。

    两套口径（表里有「说明」sheet）：事件口径按开始月（次数/持续天数/分档）、
    日历口径按天（月内断货天数，跨月段拆开）。失败只提示，不影响跑批。
    """
    tools = os.path.join(_HERE, "tools")
    for p in (_CORE, tools):
        if p not in sys.path:
            sys.path.insert(0, p)
    try:
        import oos_monthly
    except Exception as e:
        print(f"[月度台账] !! 导入失败 {e!r}（跳过）", flush=True)
        return
    day = _resolve_day(runner_args)
    args = ["--day", day] if day else []
    print("\n[月度台账] 按月汇总断货次数 / 断货天数 / 持续天数区间", flush=True)
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            oos_monthly.main(args)
    except Exception as e:
        print(f"[月度台账] !! 执行失败 {e!r}（不影响跑批）", flush=True)
        return
    for s in (buf.getvalue() or "").splitlines():
        t = s.strip()
        if not t:
            continue
        if "段断货" in t or t.startswith(("[月度台账] 数据源", "[月度台账] 月份",
                                          "[月度台账] 完成", "[月度台账] 窗口内")):
            print("  " + t, flush=True)
    print("[月度台账] 完成", flush=True)


def _core_metrics(runner_args):
    """核心指标程序化静态化 —— 实时速度/上月日均/当月销量/月度封存（2026-12-02 接入）。

    为什么不靠 Excel 公式：
      · openpyxl 存盘清空公式缓存 → data_only 读到 None/旧值，显示不可信；
      · 实时速度「近7天」引用行号串行（日本整列错位一行：G476 行显示 G544 的值）；
      · 月汇总只写第一组「N月」列，用户看第二组 → 显示 0（G491 上月均1.3/11月0）。
    做法：从日销明细原始列 + 11月归档簿重算核心量，写**静态值**覆盖。
    必须在 apply_month_summary(runner) 之后跑 —— 否则 runner 写的公式会把静态值顶掉。
    必须排在 _oos_ledger 之后 —— 断货减数用它的区间结果。
    失败只提示、不改退出码、不阻断归档。
    """
    tools = os.path.join(_HERE, "tools")
    for p in (_CORE, tools):
        if p not in sys.path:
            sys.path.insert(0, p)
    try:
        import core_metrics
    except Exception as e:
        print(f"[核心指标] !! 导入失败 {e!r}（跳过）", flush=True)
        return
    day = _resolve_day(runner_args)
    args = ["--apply", "--day", day] if day else ["--apply"]
    print("\n[核心指标] 程序化重算实时速度/上月日均/月度封存 → 写静态值", flush=True)
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            core_metrics.main(args)
    except Exception as e:
        print(f"[核心指标] !! 执行失败 {e!r}（不影响跑批）", flush=True)
        return
    for s in (buf.getvalue() or "").splitlines():
        t = s.strip()
        if t.startswith(("[core_metrics]", "  [写入]")):
            print("  " + t, flush=True)
    print("[核心指标] 完成", flush=True)


def _shortage(runner_args):
    """缺货情况表：随日销表周期输出（2026-10-22 需求）。

    产出 `断货分析/亚马逊/每日缺货/<YYYYMMDD>/亚马逊美客多EMAG缺货情况表.xlsx`，三级标记：
      一级 库存≠0 且 可售天数+7 < 计划备货天数
      二级 库存0、在途>0
      三级 库存0、在途0
    依赖快照目录的库存/订单报告（与 runner 同源），失败不影响跑批结果。
    """
    _tools = os.path.join(_HERE, "tools")
    for p in (_CORE, _tools):
        if p not in sys.path:
            sys.path.insert(0, p)
    try:
        import shortage_report
    except Exception as e:
        print(f"[缺货表] !! 导入失败 {e!r}（跳过，不影响跑批）", flush=True)
        return
    args = []
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            args += ["--snap", runner_args[i + 1]]
    # 2026-10-29：未起量 SKU 默认拆到独立 sheet（三级、无在途、今年从未有过销量）。
    # 想回到旧口径（全量计入三级）时加 --keep-unsold。
    if "--keep-unsold" in runner_args:
        args.append("--keep-unsold")
    # --no-history：不读月度块（省约 16 秒），不出「上月/近3月/今年累计」三列，也不拆未起量
    if "--no-history" in runner_args:
        args.append("--no-history")
    # --legacy-dos：一级判定回退到「可售÷近30天日均」（2026-10-29 前口径）
    if "--legacy-dos" in runner_args:
        args.append("--legacy-dos")
    # --stock-dos：可售天数只看现货（日销表 AF 口径）。默认含在途G（AG 口径，2026-11-26 起）
    if "--stock-dos" in runner_args:
        args.append("--stock-dos")
    print("\n[缺货表] 生成亚马逊/美客多/eMAG 缺货情况表", flush=True)
    try:
        shortage_report.main(args)
    except Exception as e:
        print(f"[缺货表] !! 生成失败 {e!r}（不影响已完成的跑批）", flush=True)


def _stockout(runner_args):
    """断货明细（详细版）：随日销表周期输出（2026-10-28 用户拍板接入）。

    产出 `断货分析/亚马逊/断货明细/<YYYYMMDD>/`：
      · 断货明细_<YYYYMMDD>.xlsx —— 汇总/严重/一般/预备/库龄呆滞/采购建议/无库存记录
      · 断货报告_<YYYYMMDD>.md   —— 文字版，可直接发群
    比「每日缺货情况表」多的东西：断货原因、采购建议件数、库龄呆滞判断、无库存记录清单。

    **为什么用子进程而不是 import**：stockout_report 是脚本式入口（main 里 parse_args +
    末尾直接打印），以子进程跑与手动敲 `python pipeline/tools/stockout_report.py` 是完全
    同一条代码路径 —— 不会出现「自动跑的」和「手动跑的」两套口径。与 _shortage 的区别
    只是这里没有可以复用的 main(args) 形态（它读 sys.argv），故走 subprocess。

    失败/超时只提示，**不影响跑批结果与归档**，也不改退出码。
    """
    script = os.path.join(_HERE, "tools", "stockout_report.py")
    if not os.path.exists(script):
        print(f"[断货明细] !! 找不到 {script}（跳过，不影响跑批）", flush=True)
        return
    cmd = [sys.executable, script]
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            cmd += ["--snap", runner_args[i + 1]]
    print("\n[断货明细] 生成断货明细 + 断货报告（原因分析 / 采购方案）", flush=True)
    try:
        r = subprocess.run(cmd, cwd=_DSR, capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=1800)
    except Exception as e:
        print(f"[断货明细] !! 执行失败 {e!r}（不影响已完成的跑批）", flush=True)
        return
    out = (r.stdout or "").strip()
    if r.returncode != 0:
        tail = "\n".join((out.splitlines() + (r.stderr or "").strip().splitlines())[-6:])
        print(f"[断货明细] !! 退出码 {r.returncode}（不影响已完成的跑批）\n{tail}", flush=True)
        return
    # 只回放关键行：在册/断货分级、待补货件数、输出路径（路径行可能不带缩进）
    lines = [x.strip() for x in out.splitlines()]
    i_out = next((k for k, x in enumerate(lines) if "已输出" in x), None)
    for k, s in enumerate(lines):
        if s.startswith(("在册", "待补货")):
            print("  " + s, flush=True)
        elif i_out is not None and k > i_out and s.endswith((".xlsx", ".md")):
            print("  " + s, flush=True)
    print("[断货明细] 完成", flush=True)


def _trend(runner_args):
    """销量趋势月报：默认关闭，加 `--trend` 才跑（2026-10-28 用户拍板）。

    产出 `销量趋势/销量趋势月报-<YYYYMMDD>.xlsx` + `.md`（5 sheet：异动/连跌预警/新品/汇总/趋势明细）。
    为什么默认关：要扫 13 本簿 27 张表的月度块（8000+ SKU），比其他产出慢不少，
    用户选择「需要时再出」，不让它拖慢每天的常规跑批。

    同样走 **subprocess**（`sales_trend_report.main()` 读 `sys.argv`）；
    同样「失败只提示、不改退出码、不阻断归档」。
    """
    script = os.path.join(_HERE, "tools", "sales_trend_report.py")
    if not os.path.exists(script):
        print(f"[趋势月报] !! 找不到 {script}（跳过，不影响跑批）", flush=True)
        return
    cmd = [sys.executable, script]
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            # 只取目录名（20261028）：趋势脚本按 2026MMDD 解析，并自己拼快照路径
            cmd += ["--snap", os.path.basename(runner_args[i + 1].rstrip("\\/"))]
    print("\n[趋势月报] 生成销量趋势月报（--trend 指定）", flush=True)
    try:
        r = subprocess.run(cmd, cwd=_DSR, capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=1800)
    except Exception as e:
        print(f"[趋势月报] !! 执行失败 {e!r}（不影响已完成的跑批）", flush=True)
        return
    out = (r.stdout or "").strip()
    if r.returncode != 0:
        tail = "\n".join((out.splitlines() + (r.stderr or "").strip().splitlines())[-6:])
        print(f"[趋势月报] !! 退出码 {r.returncode}（不影响已完成的跑批）\n{tail}", flush=True)
        return
    # 回放：脚本自己的摘要行 + 「已输出:」下面那几行文件路径
    lines = [x.strip() for x in out.splitlines()]
    i_out = next((k for k, x in enumerate(lines) if "已输出" in x), None)
    for k, s in enumerate(lines):
        if s.startswith(("快照", "扫描", "异动")):
            print("  " + s, flush=True)
        elif i_out is not None and k > i_out and s.endswith((".xlsx", ".md")):
            print("  " + s, flush=True)
    print("[趋势月报] 完成", flush=True)


def _product_master(runner_args):
    """商品资料整合表随日销刷新（2026-11-25 接入，默认开启）。

    跑批成功后原地刷新 `sale_file_gen/商品信息/商品资料_程序整合版.xlsx`：
      ① 库存4列 + 新品建档（build_program_product_master.py --refresh-inplace）
      ② 评级/类型/ASIN（refresh_product_master.py --apply）
      ③ 前台链接5列（build_product_front_links.py --apply --inplace）

    **人工字段绝不碰**：人工资料仍在整理，以整合版现状为准。①②③ 只写自动列，
    且每步内部对整合表自身先备份。基准月=上一完整月（快照日往前推一个月）；
    库存/链接快照=当天。任一步失败只提示，不影响跑批结果与归档。
    """
    tools = os.path.join(_HERE, "tools")
    sale = os.path.dirname(_DSR)                      # …\sale_file_gen
    out = os.path.join(sale, "商品信息", "商品资料_程序整合版.xlsx")
    if not os.path.exists(out):
        print(f"[商品资料] !! 整合表不存在，跳过：{out}", flush=True)
        return

    day = _resolve_day(runner_args) or ""             # YYYYMMDD
    stock_period, snap = day[:6], day
    # 评级基准月 = 上一完整月（快照 20261125 → 202610）
    period = ""
    if len(day) == 8:
        y, m = int(day[:4]), int(day[4:6]) - 1
        if m == 0:
            y, m = y - 1, 12
        period = f"{y:04d}{m:02d}"

    steps = [
        ("库存+新品", os.path.join(tools, "build_program_product_master.py"),
         ["--refresh-inplace", "--apply", "--stock-period", stock_period,
          "--snapshot", snap] + (["--period", period] if period else [])),
        ("评级/ASIN", os.path.join(tools, "refresh_product_master.py"),
         ["--product", out, "--apply"] + (["--period", period] if period else [])),
        ("前台链接", os.path.join(tools, "build_product_front_links.py"),
         ["--product", out, "--apply", "--inplace", "--period", stock_period,
          "--snapshot", snap]),
    ]
    print("\n[商品资料] 随日销刷新整合表（人工字段不动）", flush=True)
    for name, script, extra in steps:
        if not os.path.exists(script):
            print(f"[商品资料] !! 找不到 {os.path.basename(script)}（跳过）", flush=True)
            continue
        cmd = [sys.executable, script] + extra
        try:
            r = subprocess.run(cmd, cwd=_DSR, capture_output=True, text=True,
                               encoding="utf-8", errors="replace", timeout=1800)
            out_lines = [x.strip() for x in (r.stdout or "").splitlines() if x.strip()]
            if r.returncode != 0:
                tail = "\n".join((out_lines + (r.stderr or "").strip().splitlines())[-6:])
                print(f"[商品资料] !! {name}退出码 {r.returncode}（不影响跑批）\n{tail}", flush=True)
                continue
            # 只回放关键行：备份/建档/写入/备份路径
            for s in out_lines:
                if (s.startswith(("[备份]", "[写出]", "[写入]", "[建档]", "[源表]", "[基底]"))
                        or s.startswith("写入格数") or "备份 " in s):
                    print("  " + s, flush=True)
        except Exception as e:
            print(f"[商品资料] !! {name}执行失败 {e!r}（不影响跑批）", flush=True)
    print("[商品资料] 完成", flush=True)


def _ensure_emag(runner_args):
    """EMAG 分段报告自动合并（2026-10-27 新增）。

    背景：eMAG 后台可以按日期段分批导出，用户拿到的是
    `EMAG全站点{m}订单报告1.xlsx` / `...2.xlsx`，而 config 只认
    `EMAG全站点{m}订单报告.xlsx` → 体检直接报「缺必需报告」红灯。
    10-27 首次遇到（1.xlsx 中文表头 10-08~10-26 / 2.xlsx 英文表头 09-30~10-08）。

    这里在体检之前先看一眼：**主文件不存在且有 ≥2 份分段**才合并，
    其余情况（主文件在 / 没有分段 / 只有 1 份）一律不动，旧行为完全不变。
    失败只提示不阻断 —— 让体检照常报缺，不掩盖真实问题。
    """
    if _CORE not in sys.path:
        sys.path.insert(0, _CORE)
    try:
        import config
    except Exception:
        return
    snap = config.SNAP
    if "--snap" in runner_args:
        i = runner_args.index("--snap")
        if i + 1 < len(runner_args):
            snap = os.path.abspath(runner_args[i + 1])
    day = os.path.basename(snap.rstrip("\\/"))
    period = day[:6]
    tools = os.path.join(_HERE, "tools")
    if tools not in sys.path:
        sys.path.insert(0, tools)
    try:
        import merge_emag_orders as ME
        res = ME.merge_day(snap, period, apply=True)
    except Exception as e:
        print(f"[EMAG] 自动合并失败（不影响跑批，体检会照常报缺）：{e!r}", flush=True)
        return
    if res.get("ok"):
        print("[EMAG] 分段报告已合并 → %s（%d 单，原件保留）"
              % (os.path.basename(res["target"]), res["rows"]), flush=True)


def main():
    argv = sys.argv[1:]
    no_check = "--no-check" in argv
    check_only = "--check-only" in argv
    force = "--force" in argv
    no_archive = "--no-archive" in argv
    archive_only = "--archive-only" in argv
    dry_run = "--dry-run" in argv          # dry-run 无副作用：不落盘、也不该覆盖归档
    force_archive = "--force-archive" in argv
    no_shortage = "--no-shortage" in argv
    no_stockout = "--no-stockout" in argv
    no_oos = "--no-oos" in argv                  # 不维护缺货台账（断货起止）
    trend = "--trend" in argv                # 趋势月报默认关，显式 --trend 才跑
    no_status_fix = "--no-status-fix" in argv    # 取消单回写默认开，显式才关
    ship_only = "--ship-only" in argv            # 只刷货件列（2026-11-13）
    no_product_master = "--no-product-master" in argv  # 商品资料随日销刷新默认开
    runner_args = [a for a in argv if a not in _FLAGS]
    # 只刷货件：不读报告 ⇒ 体检（查报告完整性）对它没意义，默认跳过；
    # 也必然不该写缺货表/断货明细/归档（那三样都基于当日报告，和货件无关）。
    if ship_only and not no_check and not check_only:
        no_check = True
        print("[货件] --ship-only：跳过跑前体检（该模式不读报告）", flush=True)

    if archive_only:                      # 只归档：不体检、不跑批
        _archive(runner_args, force_overwrite=force_archive)
        return 0

    # 型号首库存登记（2026-10-23）：刷新「断货分析/型号首库存登记.xlsx」里的 {SKU: 首现日期}。
    # 必须跑在 runner 之前 —— runner 补行时按「首现日期 >= 当月 1 号」判新品，读的就是这份表。
    # 失败只提示不阻断（补行会退化为「无登记表 → 跳过新品补行」，不会误补全量）。
    if not dry_run:
        _reg = os.path.join(_HERE, "tools", "first_stock_register.py")
        if os.path.exists(_reg):
            try:
                r = subprocess.run([sys.executable, _reg, "--apply"], cwd=_DSR,
                                   capture_output=True, text=True, timeout=300)
                tail = [x for x in (r.stdout or "").strip().splitlines() if x.strip()]
                print(f"[登记] 型号首库存登记 {tail[-1] if tail else '已完成'}", flush=True)
            except Exception as e:
                print(f"[登记] 刷新失败（不影响跑批）：{e!r}", flush=True)

    # EMAG 分段报告合并（2026-10-27）：必须在体检之前，否则会误报「缺必需报告」。
    # dry-run 也执行：它只是把用户给的分段原件合成一份**输入物料**（原件保留、不动任何
    # 工作簿），若 dry-run 跳过就会给出与实跑不一致的红灯，失去预演意义。
    if not ship_only:                     # 只刷货件时报告与本模式无关，不合并
        _ensure_emag(runner_args)

    if not no_check:
        ok, why = _run_precheck(runner_args)
        if check_only:
            return 0 if ok else 1
        if not ok and not force:
            print(f"[中止] {why}，未开跑（工作簿一个字都没动）。", flush=True)
            print("       按体检提示重导报告后重跑；确要继续请加 --force"
                  "（出问题的簿会被整份跳过，其余簿正常）。", flush=True)
            return 2

    runner = os.path.join(_CORE, "runner.py")
    if not os.path.exists(runner):
        raise SystemExit(f"找不到入口 {runner}")
    cmd = [sys.executable, runner] + runner_args
    if no_status_fix:
        cmd.append("--no-status-fix")
    if ship_only:
        cmd.append("--ship-only")
    rc = subprocess.call(cmd, cwd=_DSR)
    if rc == 0:
        if ship_only:
            # 货件只刷：缺货表/断货明细/归档都基于当日报告，与本次改动无关，一律不跑
            print("\n[货件] --ship-only 完成：只刷了货件列，缺货表/断货明细/归档已跳过"
                  "\n       检查无误后跑 `python pipeline/run.py` 出完整日销批", flush=True)
        else:
            # 缺货台账必须排在缺货表**之前**：分母是 DAY(锚点−1)，台账也延到锚点−1，
            # 这样缺货表读到的「当月缺货天数」和分母窗口严丝合缝（详见 _oos_ledger 注释）。
            if not no_oos and not dry_run:
                _oos_ledger(runner_args)                           # 缺货台账（2026-11-13）
                _core_metrics(runner_args)                         # 核心指标静态化（2026-12-02，须在runner写公式之后）
                _oos_monthly(runner_args)                          # 断货月度台账（2026-12-02）
            if not no_shortage and not dry_run:
                _shortage(runner_args)                             # 缺货情况表（随日销周期）
            if not no_stockout and not dry_run:
                _stockout(runner_args)                             # 断货明细（详细版，2026-10-28）
            if trend and not dry_run:
                _trend(runner_args)                                # 趋势月报（默认关，--trend）
            if not no_product_master and not dry_run:
                _product_master(runner_args)                       # 商品资料随日销刷新（默认开）
            if not no_archive and not dry_run:
                _archive(runner_args, force_overwrite=force_archive)   # 跑批成功才留档
    elif rc != 0:
        print(f"[归档] runner 退出码 {rc}，本次不归档", flush=True)
    elif dry_run:
        print("[归档] --dry-run，跳过归档", flush=True)
    return rc


if __name__ == "__main__":
    sys.exit(main())
