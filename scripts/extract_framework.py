#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_framework.py — 从「七步法横版拆解表」提取逐镜骨架，生成 framework_skeleton.json。

为什么需要它：
  仿写的第一铁律是「先壳后料」：模块序列逐格照抄框架第6行、一镜不挪；口播也要先贴框架
  的开场功能、逐镜句式与跨镜重复节拍。本脚本把框架 xlsx 的 镜号/时间/模块/动作/口播/字幕
  一次性抽成 JSON，作为：
    - check_script.py 模块 diff 的机器基准；
    - check_g1.py 写口播前 G1 闸门的基准；
    - 02 表「框架原节拍 / 句式母本」的数据来源。

增强（框架句式守卫）：
  - 顶层 opening：镜01 开场功能类型初判（opening_type/family/hits/voice），供 G1 与 check 对照；
  - 顶层 repeat_groups：跨镜近重复组（如 03=04、05=06、16=17），供 A 版呼应校验；
  - 每镜 repeat_group：所属重复组编号（无则 null）。
  启发式判定只作提示，最终由人工 G1 确认。

用法：
  python3 extract_framework.py <框架拆解表.xlsx> [-o framework_skeleton.json] [--sheet 子表名]
      [--header-row 4] [--module-row 6] [--action-row 7] [--voice-row 8] [--subtitle-row 9]
  行号默认按标准 10 行表（行4镜号时间 / 行5公式条 / 行6模块 / 行7动作 / 行8口播 / 行9字幕）。
  若表结构不同，脚本会先按 A 列行头关键词自动探测；探测不到再回退默认值并打印提示。

输出 JSON：
  {
    "opening": {"shot":1,"type":"抢购促销爆料型","family":"mechanism","hits":[...],"voice":"..."},
    "repeat_groups": [[3,4],[5,6],[16,17]],
    "shots": [ {"shot":1,"time":"...","module":"...","action":"...","voice":"...","subtitle":"...","repeat_group":null}, ... ]
  }
  （为向后兼容，shots 也直接是顶层数组：本脚本同时把镜头数组写在顶层，见下。）
"""
import argparse, json, re, sys
import openpyxl

sys.path.insert(0, __file__.rsplit("/", 1)[0])
try:
    from pattern_guard import classify_opening, detect_repeat_groups
except ImportError:  # 极端情况下同目录导入失败，内置兜底（不应发生）
    def classify_opening(v):
        return "未知/人工确认", "unknown", []
    def detect_repeat_groups(voices):
        return []

# A 列行头关键词 -> 逻辑行
ROW_KEYWORDS = {
    "header":   ["镜号", "镜头", "维度"],
    "module":   ["卖点公式模块", "模块"],
    "action":   ["动作", "画面", "镜头动作", "分镜动作"],
    "voice":    ["口播", "文案", "配音", "旁白"],
    "subtitle": ["字幕", "花字"],
}
# 标准 10 行表的默认行号（1-based）
DEFAULT_ROWS = {"header": 4, "module": 6, "action": 7, "voice": 8, "subtitle": 9}


def cell_text(v):
    if v is None:
        return ""
    if hasattr(v, "__iter__") and not isinstance(v, str):  # 富文本
        return "".join(getattr(s, "text", str(s)) for s in v)
    return str(v).strip()


def detect_rows(ws):
    """只扫 A 列行头：先定表头行，其余逻辑行限定在表头之后且 B 列数据非空，避免被标题/读法说明行干扰。"""
    found = {}
    max_r = ws.max_row or 0

    def a(r):
        return cell_text(ws.cell(r, 1).value)

    def b(r):
        return cell_text(ws.cell(r, 2).value)

    # 1) 表头行：A 列含镜号/镜头/维度，且 B 列像镜号时间
    for r in range(1, max_r + 1):
        head = a(r)
        if any(k in head for k in ROW_KEYWORDS["header"]) and b(r).strip():
            found["header"] = r
            break
    hdr = found.get("header", 4)

    # 2) module/action/voice/subtitle：表头之后、A 列关键词命中、B 列非空
    for key in ("module", "action", "voice", "subtitle"):
        for r in range(hdr + 1, max_r + 1):
            head = a(r)
            if not head or not b(r).strip():
                continue
            if any(k in head for k in ROW_KEYWORDS[key]):
                # module 行排除「卖点公式条」（公式条是整行公式，不是逐镜模块）
                if key == "module" and ("公式条" in head or "公式：" in head):
                    continue
                found[key] = r
                break
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("-o", "--out", default="framework_skeleton.json")
    ap.add_argument("--sheet", default=None)
    for k in DEFAULT_ROWS:
        ap.add_argument(f"--{k.replace('_', '-')}-row", type=int, default=None)
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.xlsx, data_only=True, rich_text=True)
    ws = wb[args.sheet] if args.sheet else wb.active

    detected = detect_rows(ws)
    rows = dict(DEFAULT_ROWS)
    rows.update({k: v for k, v in detected.items()})
    # 命令行显式覆盖
    for k in DEFAULT_ROWS:
        cli = getattr(args, k.replace("-", "_") + "_row")
        if cli:
            rows[k] = cli
    print(f"[extract] 使用行号: {rows}（自动探测: {detected or '无，回退默认'}）", file=sys.stderr)

    # 数据列：从 B 列(2)起，到最后一个非空列；镜号行该列需能取到镜号或时间
    max_c = ws.max_column or 1
    shots = []
    for c in range(2, max_c + 1):
        header = cell_text(ws.cell(rows["header"], c).value)
        module = cell_text(ws.cell(rows["module"], c).value)
        voice = cell_text(ws.cell(rows["voice"], c).value)
        # 完全空列跳过（尾部空列 / 分隔列）
        if not any([header, module, voice]):
            continue
        # 镜号：优先从表头抽前导数字，否则用列序
        m = re.search(r"(\d{1,2})", header)
        shot_no = int(m.group(1)) if m else len(shots) + 1
        shots.append({
            "shot": shot_no,
            "time": header.replace("\n", " ").strip(),
            "module": module,
            "action": cell_text(ws.cell(rows["action"], c).value),
            "voice": voice,
            "subtitle": cell_text(ws.cell(rows["subtitle"], c).value),
        })

    if not shots:
        print("[extract][ERROR] 未抽到任何镜头列，请用 --header-row/--module-row/--voice-row 显式指定行号。", file=sys.stderr)
        sys.exit(2)

    # 按 shot 排序并规整为连续 1..N
    shots.sort(key=lambda x: x["shot"])
    for i, s in enumerate(shots, 1):
        s["shot"] = i

    # ---- 框架句式守卫：开场类型 + 跨镜重复组 ----
    voices = [s.get("voice", "") for s in shots]
    opening_type, opening_family, opening_hits = classify_opening(voices[0] if voices else "")
    repeat_groups = detect_repeat_groups(voices)
    group_of = {}
    for gi, g in enumerate(repeat_groups, 1):
        for shot_no in g:
            group_of[shot_no] = gi
    for s in shots:
        s["repeat_group"] = group_of.get(s["shot"])

    payload = {
        "opening": {
            "shot": 1,
            "type": opening_type,
            "family": opening_family,
            "hits": opening_hits,
            "voice": voices[0] if voices else "",
        },
        "repeat_groups": repeat_groups,
        "shots": shots,
    }
    # 向后兼容：旧 check_script 直接 json.load 后按 list 遍历；这里把 shots 也作为顶层数组，
    # 但 JSON 顶层不能既是 dict 又是 list。为兼容旧脚本，改为：顶层 dict，旧脚本需升级；
    # 同时在文件里保留 "shots" 键。check_script/check_g1 已同步升级读取。
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    mods = [s["module"] for s in shots]
    print(f"[extract] 共 {len(shots)} 镜 -> {args.out}")
    print("[extract] 模块序列:", " | ".join(mods))
    print(f"[extract] 镜01 开场类型初判: {opening_type}（{opening_family}）命中 {opening_hits[:5]}")
    if repeat_groups:
        print("[extract] 跨镜重复组:", "；".join("=".join(f"{x:02d}" for x in g) for g in repeat_groups))
    else:
        print("[extract] 未检出明显跨镜重复组（若框架确有重复句，可人工在 shot_map 标注）")
    if any(not m for m in mods):
        print("[extract][WARN] 存在空模块格，请检查 --module-row 是否正确。", file=sys.stderr)


if __name__ == "__main__":
    main()
