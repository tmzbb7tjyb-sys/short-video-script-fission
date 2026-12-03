#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_g1.py — G1 防返工闸门：写三版口播【之前】先校验框架落位映射 shot_map.json。

为什么需要它：
  首版最大返工是「口播写完、表生成后才发现镜01被新品种草开场顶掉、跨镜重复节拍丢失」。
  check_script.py 是成表后回归守卫；本脚本是写 vo3.py 前的前置闸门，不过闸不写口播。

输入：
  --skeleton framework_skeleton.json   extract_framework.py 产物（新版 dict 或旧版 list 均可）
  --shot-map shot_map.json             落位映射，长度必须 == 镜数

shot_map 推荐 schema（每镜一个 dict，长度=N）：
  {
    "shot": 1,                          # 镜号（1-based）
    "module": "使用场景",                # 必须逐格 == skeleton.module
    "framework_voice": "这次突然就直接打了五折",   # 框架原口播母本（可直接抄 skeleton.voice）
    "pattern": "这次+品牌+突然直接+机制利益句",     # 本镜要保留的句式骨架/连接词/重复节拍
    "repeat_group": null,               # 所属重复组号（与 skeleton.repeat_groups 一致，无则 null）
    "opening_function": "机制/抢购爆料：保留突发福利+折算单价，具体折扣占位待品牌确认",  # 仅镜01必填
    "fill": "阿华田可可燕麦、一杯一块多（折算）",     # 本品落位卖点
    "fill_source": "ASR v1/v2 + 包装正面",          # 卖点/语感来源
    "replacement_risk": "本品无真实促销，福利/一块多为贴框架节奏占位，不得编五折/库存，待品牌活动确认"
  }
旧版 list 格式 [本品落位卖点, 等价替换/风险] 仍可读取（WARN 提示升级），但无法机检开场/重复字段。

校验项：
  1. 镜数长度一致（硬错误）；
  2. dict 带 module 时逐格 == skeleton.module（硬错误）；
  3. 镜01 开场功能：框架为机制/价格型时，opening_function 必须保留机制/利益张力，
     不得退成种草/自我介绍/吃播（硬错误）；劝诫/亮相型给 WARN 提示声明；
  4. skeleton.repeat_groups 在 shot_map 中同组同号标注（缺失 WARN，标错硬错误）；
  5. 每镜 replacement_risk 非空（硬错误；旧 list 第二元素为空 WARN）；
  6. 防编数字：出现具体折扣/满减/库存/原价且无“待补/占位/以品牌为准/折算/不编”缓冲 → WARN。

退出码：0 通过（允许 WARN）；1 有硬错误；2 用法/文件错误。
"""
import argparse, json, re, sys

sys.path.insert(0, __file__.rsplit("/", 1)[0])
from pattern_guard import load_skeleton  # noqa: E402

# 机制型框架镜01必须保留的利益/机制词（任一命中即视为保留张力）
MECHANISM_KEEP = ["福利", "抢购", "价格", "划算", "便宜", "一块多", "折扣", "机制", "利益",
                  "促销", "这个价", "占位", "折算", "到手", "囤", "秒杀", "优惠", "直降"]
# 退化方向：机制型开场被写成这些且无保留词 → 判失败
DEGENERATE = ["种草", "自我介绍", "吃播", "秋冬早餐开场", "场景沉浸", "我建议所有女生", "今天给大家介绍"]
# 数字编造缓冲词（出现即视为“占位/待核”，不告警）
BUFFER_WORDS = ["待补", "占位", "以品牌为准", "折算", "约", "左右", "待核", "需确认", "不编",
                "不得", "禁止", "无真实", "不写死", "待品牌", "未确认", "不虚构", "不照搬"]
# 疑似编造的硬促销数字
FAB_PATTERNS = [
    r"[0-9一二三四五六七八九十]+\s*折", r"满\s*[0-9一二三四五六七八九十]+\s*减",
    r"库存仅剩\s*\d+", r"原价\s*\d+", r"全网最低", r"限时\s*\d+\s*小时",
    r"直降\s*\d+", r"立减\s*\d+",
]


def normalize_entry(e, i):
    """把 dict 或旧 list/tuple 统一成 dict。"""
    if isinstance(e, dict):
        return e
    if isinstance(e, (list, tuple)):
        return {
            "shot": i + 1,
            "fill": e[0] if len(e) > 0 else "",
            "replacement_risk": e[1] if len(e) > 1 else "",
            "_legacy": True,
        }
    return {"shot": i + 1, "fill": str(e), "replacement_risk": "", "_legacy": True}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skeleton", required=True)
    ap.add_argument("--shot-map", required=True)
    args = ap.parse_args()

    shots, opening, repeat_groups = load_skeleton(args.skeleton)
    n = len(shots)
    try:
        raw = json.load(open(args.shot_map, encoding="utf-8"))
    except Exception as e:
        print(f"[G1][FAIL] 无法读取 shot_map：{e}"); sys.exit(2)
    if not isinstance(raw, list):
        print("[G1][FAIL] shot_map.json 顶层必须是 list（每镜一个 dict 或 [落位,风险]）"); sys.exit(2)

    errors, warns, oks = [], [], []
    if len(raw) != n:
        errors.append(f"shot_map {len(raw)} 行 != 框架镜数 {n}（必须一镜一行）")
        sys.exit(1)

    entries = [normalize_entry(e, i) for i, e in enumerate(raw)]
    legacy = [i for i, e in enumerate(entries) if e.get("_legacy")]
    if legacy:
        warns.append(f"第 {[i+1 for i in legacy]} 镜为旧版 list 格式，建议升级为 dict schema（含 module/pattern/repeat_group/opening_function）")

    # 1. 模块逐格
    mod_mismatch = []
    for i, e in enumerate(entries):
        if e.get("module"):
            want = (shots[i].get("module") or "").strip()
            if str(e["module"]).strip() != want:
                mod_mismatch.append(f"镜{i+1:02d}: 框架[{want}] 映射[{e['module']}]")
    if mod_mismatch:
        errors.append("shot_map 模块与框架不一致：\n    " + "\n    ".join(mod_mismatch))
    else:
        oks.append("shot_map 模块字段与框架逐格一致（或旧格式未带 module，成表 check 兜底）")

    # 2. 镜01 开场功能
    if opening:
        fam = opening.get("family")
        e0 = entries[0]
        of = str(e0.get("opening_function", "") or "")
        if fam == "mechanism":
            if e0.get("_legacy"):
                warns.append("镜01 框架为抢购/价格机制型，旧 list 无法机检 opening_function；人工确认 A版镜01保留突发利益/抢购张力，不得退成种草/吃播")
            elif not of.strip():
                errors.append("镜01 框架为抢购/价格机制型，shot_map 缺 opening_function；必须声明机制/利益占位（保留抢购壳，不编具体折扣）")
            else:
                has_keep = any(k in of for k in MECHANISM_KEEP)
                has_degen = any(d in of for d in DEGENERATE) and not has_keep
                if not has_keep or has_degen:
                    errors.append(f"镜01 opening_function 未保留机制/利益张力：「{of[:60]}」；机制型框架必须同功能开场，禁止退成种草/自我介绍/吃播")
                else:
                    oks.append(f"镜01 机制型开场功能已声明：{of[:48]}…")
        else:
            if not of.strip() and not e0.get("_legacy"):
                warns.append(f"镜01 框架开场为{opening.get('type')}，建议在 opening_function 声明同功能开场")
            elif of.strip():
                oks.append(f"镜01 开场功能已声明（{opening.get('type')}）")

    # 3. 重复组标注
    group_of = {}
    for gi, g in enumerate(repeat_groups, 1):
        for shot_no in g:
            group_of[shot_no] = gi
    for gi, g in enumerate(repeat_groups, 1):
        marked = []
        for shot_no in g:
            e = entries[shot_no - 1]
            rg = e.get("repeat_group")
            marked.append(rg)
        if all(m is None for m in marked):
            warns.append(f"框架重复组 {'='.join(f'{x:02d}' for x in g)} 未在 shot_map 标 repeat_group={gi}；A版须呼应同一句式节拍")
        elif any(m != gi for m in marked if m is not None):
            errors.append(f"重复组 {'='.join(f'{x:02d}' for x in g)} 的 repeat_group 标注不一致：{marked}（应为 {gi}）")
        else:
            oks.append(f"重复组 {'='.join(f'{x:02d}' for x in g)} 已标注 repeat_group={gi}")

    # 4. 替换风险非空
    empty_risk = [i + 1 for i, e in enumerate(entries) if not str(e.get("replacement_risk", "")).strip()]
    if empty_risk:
        errors.append(f"以下镜缺 replacement_risk（等价替换理由/被挑刺风险，无替换也写“无替换，直接填壳”）：{empty_risk}")
    else:
        oks.append("18 镜 replacement_risk 均非空" if n == 18 else f"{n} 镜 replacement_risk 均非空")

    # 5. 防编数字
    fab_hits = []
    for i, e in enumerate(entries):
        blob = " ".join(str(e.get(k, "")) for k in ("opening_function", "fill", "replacement_risk", "pattern"))
        if any(b in blob for b in BUFFER_WORDS):
            continue
        for pat in FAB_PATTERNS:
            if re.search(pat, blob):
                fab_hits.append(f"镜{i+1:02d} 疑似硬编促销数字「{re.search(pat, blob).group(0)}」且无待补/占位缓冲：{blob[:50]}…")
    if fab_hits:
        warns.extend(fab_hits)
    else:
        oks.append("未发现无缓冲的硬编折扣/库存/原价数字")

    # 输出
    print("=" * 64)
    for o in oks:
        print(f"  [PASS] {o}")
    for w in warns:
        print(f"  [WARN] {w}")
    for e in errors:
        print(f"  [FAIL] {e}")
    print("=" * 64)
    if errors:
        print(f"G1 结果：{len(errors)} 个硬错误 → 不允许写三版口播，先回退落位映射")
        sys.exit(1)
    print(f"G1 结果：硬错误 0，告警 {len(warns)} → 可进入第5步写 A 版口播（先壳后料）")
    sys.exit(0)


if __name__ == "__main__":
    main()
