#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
feishu_payloads.py — 把三版口播数据转成飞书 cells-set 批量 payload，避免每次重写红标切分逻辑。

生成文件（默认当前目录）：
  feishu_vo.json      3×N 二维数组，每格 {"rich_text":[...]}，红标 #D0021B bold
  feishu_modules.json 1×N 模块行 {"value":...}
  feishu_a2.json      1×1 读法行（可选，--a2 文本文件或 --xlsx 读 A2）
  feishu_w2.json      M×8 02 表逐镜对照区块（可选，--shot-map shot_map.json）

用法：
  python3 feishu_payloads.py --vo vo_data.py --skeleton framework_skeleton.json --outdir .
  python3 feishu_payloads.py --vo vo_data.py --skeleton framework_skeleton.json \
      --a2 reading.txt --shot-map shot_map.json --outdir .

vo_data.py 契约（与 templates/vo_data.template.py 一致）：
  VO3 = [ {"A":(文案,[红标词...]), "B":(...), "C":(...)}, ... ]   # 三版红标同组、且为各版原文子串

shot_map.json 契约（长度=镜数 N，推荐 dict 列表；旧版 [落位,风险] list 仍兼容）：
  新：[{"shot":1,"module":"...","framework_voice":"...","pattern":"...","repeat_group":null,
        "opening_function":"...","fill":"本品落位卖点","fill_source":"...","replacement_risk":"..."}]
  旧：[ ["本品落位卖点", "等价替换/风险说明"], ... ]

02 表逐镜区块输出 8 列：
  镜号 / 框架模块 / 框架原口播节拍 / 句式骨架·重复组 / 本品A版口播 / 本品落位卖点 / 等价替换·风险 / 模块一致

生成后用 lark-cli 批量写回（token/sheet-id/末列按实际替换；N 镜末列=第 1+N 列，如 18 镜=S 列）：
  lark-cli sheets +cells-set --token <T> --sheet-id <03sid> --range B7:<末列>9 --cells @feishu_vo.json
  lark-cli sheets +cells-set --token <T> --sheet-id <03sid> --range B6:<末列>6 --cells @feishu_modules.json
  lark-cli sheets +cells-set --token <T> --sheet-id <03sid> --range A2:A2 --cells @feishu_a2.json
  lark-cli sheets +cells-set --token <T> --sheet-id <02sid> --range <逐镜区块范围> --cells @feishu_w2.json
多区域可合并为一次：+cells-set --writes '[{"sheet_id":...,"range":...,"cells":...}, ...]'
"""
import argparse, importlib.util, json, os, sys

sys.path.insert(0, __file__.rsplit("/", 1)[0])
from pattern_guard import load_skeleton  # noqa: E402

RED = "#D0021B"


def load_vo(path):
    spec = importlib.util.spec_from_file_location("vo_data", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    for attr in ("VO3", "VO", "VO_DATA"):
        if hasattr(mod, attr):
            return getattr(mod, attr)
    raise SystemExit(f"[payload] {path} 未找到 VO3/VO/VO_DATA")


def red_segments(text, keys):
    """按 keys 最长匹配切分，重叠区间合并；红段带 style，普通段不带 style（继承单元格字体）。"""
    spans = []
    for k in keys or []:
        st = 0
        while True:
            i = text.find(k, st)
            if i < 0:
                break
            spans.append((i, i + len(k)))
            st = i + len(k)
    spans.sort()
    merged = []
    for s, e in spans:
        if merged and s <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    out, pos = [], 0
    for s, e in merged:
        if s > pos:
            out.append({"type": "text", "text": text[pos:s]})
        out.append({"type": "text", "text": text[s:e],
                   "style": {"font_color": RED, "font_weight": "bold"}})
        pos = e
    if pos < len(text):
        out.append({"type": "text", "text": text[pos:]})
    return out


def smap_entry(e):
    """归一化 shot_map 条目为 (fill, risk, pattern, repeat_group)。兼容 dict 与旧 list。"""
    if isinstance(e, dict):
        return (
            e.get("fill", "") or "",
            e.get("replacement_risk", "") or "",
            e.get("pattern", "") or "",
            e.get("repeat_group"),
        )
    if isinstance(e, (list, tuple)):
        land = e[0] if len(e) > 0 else ""
        risk = e[1] if len(e) > 1 else ""
        return land, risk, "", None
    return str(e), "", "", None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--vo", required=True)
    ap.add_argument("--skeleton", default=None)
    ap.add_argument("--outdir", default=".")
    ap.add_argument("--a2", default=None, help="读法文本文件；或用 --xlsx 读 A2")
    ap.add_argument("--xlsx", default=None, help="可选：从成表读 A2 读法")
    ap.add_argument("--shot-map", default=None)
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    vo = load_vo(args.vo)
    n = len(vo)

    shots, opening, repeat_groups = (None, None, [])
    if args.skeleton:
        shots, opening, repeat_groups = load_skeleton(args.skeleton)
        if shots and len(shots) != n:
            print(f"[payload][WARN] skeleton {len(shots)} 镜 != vo {n} 镜", file=sys.stderr)

    # 1) VO 3×N
    vo_payload = []
    for ver in ("A", "B", "C"):
        row = []
        for item in vo:
            text, keys = item[ver]
            row.append({"rich_text": red_segments(text, keys)})
        vo_payload.append(row)
    json.dump(vo_payload, open(os.path.join(args.outdir, "feishu_vo.json"), "w", encoding="utf-8"), ensure_ascii=False)

    # 2) 模块行
    if shots:
        mods = [[{"value": s.get("module", "")} for s in shots]]
        json.dump(mods, open(os.path.join(args.outdir, "feishu_modules.json"), "w", encoding="utf-8"), ensure_ascii=False)

    # 3) A2 读法
    a2_text = None
    if args.a2 and os.path.exists(args.a2):
        a2_text = open(args.a2, encoding="utf-8").read().strip()
    elif args.xlsx and os.path.exists(args.xlsx):
        import openpyxl
        wb = openpyxl.load_workbook(args.xlsx, rich_text=True)
        ws = next((wb[n] for n in wb.sheetnames if "03" in n), wb.active)
        v = ws["A2"].value
        a2_text = "".join(getattr(s, "text", str(s)) for s in v) if hasattr(v, "__iter__") else str(v or "")
    if a2_text:
        json.dump([[{"value": a2_text}]], open(os.path.join(args.outdir, "feishu_a2.json"), "w", encoding="utf-8"), ensure_ascii=False)

    # 4) 02 逐镜区块 8 列
    if shots and args.shot_map:
        smap = json.load(open(args.shot_map, encoding="utf-8"))
        if len(smap) != n:
            print(f"[payload][WARN] shot_map {len(smap)} 行 != 镜数 {n}", file=sys.stderr)
        rows = []
        for i, s in enumerate(shots):
            e = smap[i] if i < len(smap) else {}
            land, risk, pattern, rg = smap_entry(e)
            a_vo = vo[i]["A"][0] if i < len(vo) else ""
            mod_ok = "✓" if s.get("module") else "✗"
            pattern_cell = pattern or ""
            if rg is not None:
                pattern_cell = f"[重复组{rg}] {pattern_cell}".strip()
            rows.append([
                {"value": f"{i+1:02d}"},
                {"value": s.get("module", "")},
                {"value": s.get("voice", "")},
                {"value": pattern_cell},
                {"value": a_vo},
                {"value": land},
                {"value": risk},
                {"value": mod_ok},
            ])
        json.dump(rows, open(os.path.join(args.outdir, "feishu_w2.json"), "w", encoding="utf-8"), ensure_ascii=False)

    # 汇总
    red_runs = sum(1 for row in vo_payload for cell in row for seg in cell["rich_text"] if seg.get("style"))
    print(f"[payload] 镜数 {n}，VO 红标段 {red_runs} 个；输出目录 {args.outdir}")
    if opening:
        print(f"[payload] 镜01开场类型：{opening.get('type')}（{opening.get('family')}）")
    if repeat_groups:
        print(f"[payload] 重复组：{'；'.join('='.join(f'{x:02d}' for x in g) for g in repeat_groups)}")
    print("[payload] 下一步：用 lark-cli sheets +cells-set 按文件批量写回（见脚本头注释）。")


if __name__ == "__main__":
    main()
