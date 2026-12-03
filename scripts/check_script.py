#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_script.py — 仿写脚本交付前机器自检（回归守卫，替代肉眼 diff）。

检查项：
  1. 模块序列逐格 diff：03 表第 6 行 B..末列 必须与 framework_skeleton.json 的 module 完全一致（硬错误）。
  2. 三版口播：每格非空；红标三版同组；若传 --vo，则每个红标 key 必须是该版原文子串（硬错误）。
  3. 字数/时长：A 版去标点字数 ÷ 语速(默认6.6字/s) 与表内末镜时间/标题时长偏差 >10% 告警。
  4. 参考帧：03 表浮动图数 == 镜数（硬错误）。
  5. 弱证据/未证宣称扫描：口播行与公式条严格扫；01/04 说明表跳过否定/警示语境。
  6. 句式守卫（框架口播骨架，防“机检全绿但开场/节拍跑偏”）：
       a. 镜01 开场功能：框架为抢购/价格机制型时，A版镜01 必须保留机制/利益张力，否则 WARN；
       b. 跨镜重复组：extract 检出的框架重复组（如03=04、05=06、16=17），A版同组须呼应重复节拍，否则 WARN；
       c. --verbose 打印逐镜「框架voice => A版」对照，供人工五道闸。
     句式守卫为启发式软告警，--strict 时告警也按失败退出。

用法：
  python3 check_script.py --skeleton framework_skeleton.json --xlsx 成表.xlsx [--vo vo_data.py]
                          [--rate 6.6] [--strict] [--verbose]
退出码：0 全绿（允许 WARN）；1 有硬错误（或 --strict 下有 WARN）；2 用法/文件错误。
"""
import argparse, importlib.util, json, re, sys, zipfile
import openpyxl

sys.path.insert(0, __file__.rsplit("/", 1)[0])
from pattern_guard import load_skeleton, opening_match, repeat_echo  # noqa: E402

NAVY = "FF1F3A5F"
RED = "FFD0021B"
PUNCT = "，。！？、；：…—“”\"'（）()《》〈〉 \n\t"

# 高危未证宣称词（命中口播/公式条即需证据或删除）。「非遗古法」是工艺描述，走白名单不扫。
HIGH_RISK = [
    "道地产区", "补血", "补气", "养血", "调经", "经期", "滋补", "养生", "抗疲劳",
    "限量", "库存不多", "最低价", "全网最低", "获国家级认证", "本品获非遗认证",
    "治愈率", "疗效", "包治", "特效",
]
# 说明表（01/04）里出现这些语境时视为「规范说明」而非口播宣称，跳过
NEG_CONTEXT = ["不编", "不得", "不宣称", "不承诺", "不进口播", "需核验", "待补", "禁止",
               "红线", "否则", "不夸大", "不虚构", "未核验", "不照搬", "不碰", "规避",
               "占位", "以品牌为准", "不写死"]


def cell_plain(v):
    if v is None:
        return ""
    if hasattr(v, "__iter__") and not isinstance(v, str):
        return "".join(getattr(s, "text", str(s)) for s in v)
    return str(v)


def rich_runs(v):
    """返回 (纯文本, [红标文本...])。"""
    if v is None:
        return "", []
    if isinstance(v, str):
        return v, []
    plain, reds = "", []
    for seg in v:
        t = getattr(seg, "text", None) or str(seg)
        plain += t
        color = None
        try:
            color = seg.font.color.rgb if seg.font and seg.font.color else None
        except Exception:
            color = None
        if color and str(color).upper().endswith(RED):
            reds.append(t)
    return plain, reds


def find_sheet(wb, *keys):
    for name in wb.sheetnames:
        if all(k in name for k in keys):
            return wb[name]
    return wb.active


def find_row(ws, needle, col=1, max_r=None):
    max_r = max_r or ws.max_row
    for r in range(1, max_r + 1):
        if needle in cell_plain(ws.cell(r, col).value):
            return r
    return None


def load_vo(path):
    if not path:
        return None
    spec = importlib.util.spec_from_file_location("vo_data", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    for attr in ("VO3", "VO", "VO_DATA"):
        if hasattr(mod, attr):
            return getattr(mod, attr)
    raise SystemExit(f"[check] {path} 中未找到 VO3/VO/VO_DATA 列表")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skeleton", required=True)
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--vo", default=None)
    ap.add_argument("--rate", type=float, default=6.6)
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--verbose", action="store_true", help="打印逐镜框架voice=>A版对照")
    args = ap.parse_args()

    shots, opening, repeat_groups = load_skeleton(args.skeleton)
    n = len(shots)
    wb = openpyxl.load_workbook(args.xlsx, rich_text=True)
    ws = find_sheet(wb, "03")
    if ws is None:
        print("[FAIL] 找不到 03 横版分镜脚本 sheet"); sys.exit(2)

    errors, warns, oks = [], [], []

    # ---- 1. 模块 diff ----
    mod_row = None
    for r in range(1, ws.max_row + 1):
        head = cell_plain(ws.cell(r, 1).value).strip()
        if "卖点公式模块" in head or head == "模块":
            mod_row = r
            break
    mod_row = mod_row or 6
    diffs = []
    for i, f in enumerate(shots):
        got = cell_plain(ws.cell(mod_row, i + 2).value).strip()
        want = (f.get("module") or "").strip()
        if got != want:
            diffs.append(f"镜{i+1:02d}: 框架[{want}] 成表[{got}]")
    if diffs:
        errors.append("模块序列错位 %d 格：\n    " % len(diffs) + "\n    ".join(diffs))
    else:
        oks.append(f"模块行 {n} 格与框架逐格一致（diff=0）")

    # ---- 2. 三版口播 ----
    vo_rows = {}
    for ver, key in [("A", "口播文案 A"), ("B", "口播文案 B"), ("C", "口播文案 C")]:
        r = find_row(ws, key)
        if r:
            vo_rows[ver] = r
    if len(vo_rows) < 3:
        errors.append(f"未找齐三版口播行，仅找到 {vo_rows}")
    vo_data = load_vo(args.vo)

    red_sets = {v: [] for v in "ABC"}
    a_plain_all = []
    a_by_shot = {}
    for ver, r in vo_rows.items():
        for i in range(n):
            v = ws.cell(r, i + 2).value
            plain, reds = rich_runs(v)
            if not plain.strip():
                errors.append(f"{ver}版 镜{i+1:02d} 口播为空")
            red_sets[ver].append(set(x.strip() for x in reds if x.strip()))
            if ver == "A":
                a_plain_all.append(plain)
                a_by_shot[i] = plain
            if vo_data and i < len(vo_data):
                item = vo_data[i]
                text, keys = item[ver]
                for k in keys:
                    if k not in plain:
                        errors.append(f"{ver}版 镜{i+1:02d} 红标 key「{k}」不是成表原文子串")
    # 三版同组
    for i in range(n):
        sets = [red_sets[v][i] for v in "ABC" if v in vo_rows]
        if len(sets) == 3 and not (sets[0] == sets[1] == sets[2]):
            warns.append(f"镜{i+1:02d} 三版红标不同组：A{sorted(sets[0])} B{sorted(sets[1])} C{sorted(sets[2])}")
    total_red = sum(len(s) for v in "ABC" for s in red_sets[v])
    oks.append(f"三版口播非空检查完成，红标 run 合计 {total_red}")

    # vo_data 优先作为 A 版纯文本来源（最准，不受富文本拍平影响）
    if vo_data:
        a_by_shot = {i: vo_data[i]["A"][0] for i in range(min(n, len(vo_data)))}

    # ---- 3. 字数 / 时长 ----
    a_text = "".join(a_plain_all) if a_plain_all else "".join(a_by_shot.values())
    a_chars = len(re.sub(f"[{re.escape(PUNCT)}]", "", a_text))
    sug = a_chars / args.rate
    last_time = ""
    for c in range(n + 1, 2, -1):
        h = cell_plain(ws.cell(4, c).value)
        if h:
            last_time = h; break
    m = re.findall(r"(\d+(?:\.\d+)?)\s*s", last_time)
    table_end = float(m[-1]) if m else None
    if table_end:
        dev = abs(sug - table_end) / table_end
        if dev > 0.10:
            warns.append(f"A版去标点 {a_chars} 字 ≈ {sug:.1f}s（{args.rate}字/s），表内末点 {table_end:.1f}s，偏差 {dev*100:.0f}%；按规范整体拉长/缩短总时长并同步标题读法")
        else:
            oks.append(f"A版 {a_chars} 字 ≈ {sug:.1f}s，与表内 {table_end:.1f}s 匹配")
    else:
        warns.append(f"未从表头解析到末镜时长；A版 {a_chars} 字 ≈ {sug:.1f}s，请人工核对总时长")

    # ---- 4. 参考帧图数 ----
    n_img = len(getattr(ws, "_images", []))
    if n_img != n:
        errors.append(f"03表浮动参考帧 {n_img} 张 ≠ 镜数 {n}（缺图或多图）")
    else:
        oks.append(f"参考帧 {n_img} 张 == 镜数 {n}")

    # ---- 5. 弱证据扫描 ----
    def scan_sheet(sheet, strict_rows=None, label=""):
        hits = []
        for r in range(1, sheet.max_row + 1):
            for c in range(1, sheet.max_column + 1):
                txt = cell_plain(sheet.cell(r, c).value)
                if not txt:
                    continue
                is_vo = strict_rows and r in strict_rows
                is_formula = (find_row(sheet, "卖点公式") == r)
                if not (is_vo or is_formula):
                    if any(neg in txt for neg in NEG_CONTEXT):
                        continue
                for word in HIGH_RISK:
                    if word in txt:
                        hits.append(f"{label}{sheet.title}!R{r}C{c} 命中「{word}」：{txt[:40]}…")
        return hits

    vo_row_set = set(vo_rows.values())
    formula_r = find_row(ws, "卖点公式")
    strict_rows = vo_row_set | ({formula_r} if formula_r else set())
    for h in scan_sheet(ws, strict_rows=strict_rows, label=""):
        warns.append(h)

    # ---- 6. 句式守卫（框架口播骨架）----
    # 6a. 镜01 开场功能
    a0 = a_by_shot.get(0, "")
    if opening:
        ok, level, reason = opening_match(opening.get("voice", ""), a0)
        if level == "pass":
            oks.append(f"[句式] 镜01开场功能一致：{reason}")
        elif level == "warn":
            warns.append(f"[句式] {reason}")
        else:
            oks.append(f"[句式] 镜01开场需人工确认：{reason}")
    else:
        warns.append("[句式] skeleton 为旧版（无 opening），建议重跑 extract_framework.py 以启用开场守卫")

    # 6b. 跨镜重复组呼应
    if repeat_groups:
        if a_by_shot:
            for g in repeat_groups:
                if any(i - 1 not in a_by_shot for i in g):
                    continue
                ok, wr, wl, detail = repeat_echo([a_by_shot[i - 1] for i in g], g)
                if ok:
                    oks.append(f"[句式] 重复组 {'='.join(f'{x:02d}' for x in g)} A版已呼应（{detail}）")
                else:
                    warns.append(f"[句式] 框架重复组 {'='.join(f'{x:02d}' for x in g)} 在 A版未呼应重复节拍（{detail}）；"
                                "同组镜应共享句式骨架，不能改成每镜全新句式")
        else:
            warns.append("[句式] 未取到 A版口播文本，跳过重复组呼应校验（传 --vo 或确保成表口播行非空）")
    elif opening:
        oks.append("[句式] 框架未检出跨镜重复组（若确有重复句请在 shot_map 人工标注）")

    # 6c. 逐镜对照（--verbose）
    if args.verbose:
        print("-" * 64)
        print("  [对照] 逐镜 框架voice => A版口播（人工五道闸用）")
        for i, f in enumerate(shots):
            fv = (f.get("voice") or "").replace("\n", " ")[:30]
            av = (a_by_shot.get(i, "") or "").replace("\n", " ")[:30]
            print(f"   镜{i+1:02d} 框架「{fv}」 => A「{av}」")

    # ---- 输出 ----
    print("=" * 64)
    for o in oks:
        print(f"  [PASS] {o}")
    for w in warns:
        print(f"  [WARN] {w}")
    for e in errors:
        print(f"  [FAIL] {e}")
    print("=" * 64)
    if errors:
        print(f"结果：{len(errors)} 个硬错误，{len(warns)} 个告警 → 不允许交付")
        sys.exit(1)
    if warns and args.strict:
        print(f"结果：{len(warns)} 个告警（--strict）→ 不允许交付")
        sys.exit(1)
    print(f"结果：硬错误 0，告警 {len(warns)} → 可进入目视校验与飞书同步")
    sys.exit(0)


if __name__ == "__main__":
    main()
