#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pattern_guard.py — 框架「口播骨架」守卫共享逻辑（extract_framework / check_script / check_g1 复用）。

为什么单独抽出来：
  旧版 check_script 只守表格骨架（模块 diff / 红标 / 时长 / 图数 / 弱证据），
  守不住「口播骨架」——镜01 开场功能、跨镜重复节拍、逐镜句式。首版曾在机检全绿时
  把抢购型开场写成新品种草开场。本模块提供启发式判定，输出供人工 G1 / 五道闸确认：
    - classify_opening()   镜01 开场功能类型（机制/劝诫/亮相/场景/未知）
    - opening_match()      框架镜01 与 A 版镜01 是否同功能开场
    - detect_repeat_groups()  从框架 voice 自动识别跨镜近重复组
    - repeat_echo()        A 版同组镜是否呼应重复节拍

定位：语义启发式，不替代人工；check_script 默认 WARN，--strict 时告警也失败。
"""
import difflib
import json
import re

# 归一化时去掉的字符（标点/空白/数字，数字不参与句式相似度）
PUNCT = "，。！？、；：…—“”\"'（）()《》〈〉 \n\t·~～!?,.:;0123456789"

# 开场功能类型规则。顺序即优先级：机制利益 > 价格 > 劝诫 > 亮相 > 场景。
# family 用于「同功能」归并：mechanism=抢购/价格机制型；persuade=季节场合痛点劝诫型；
# reveal=产品亮相/自我介绍型；scene=场景沉浸/吃播型；unknown=需人工确认。
OPENING_RULES = [
    ("抢购促销爆料型", "mechanism", [
        "打折", "五折", "折扣", "直降", "优惠", "福利", "便宜", "划算", "抢", "秒杀",
        "囤", "到手", "降价", "促销", "活动", "买一送", "券", "库存", "清仓", "上新价",
        "炸福利", "放福利", "直接放", "突然就", "这次",
    ]),
    ("价格冲击型", "mechanism", [
        "多少钱", "价格", "这个价", "几块", "一杯才", "一袋才", "单价", "价位",
        "才一块", "才一百", "大卡", "折算", "一块多",
    ]),
    ("季节场合痛点劝诫型", "persuade", [
        "别再", "别总", "不要", "别喝", "别吃", "秋冬", "冬天", "夏天", "天冷", "早上",
        "早餐", "熬夜", "痛经", "女生", "姐妹", "建议", "听我的", "千万别", "别老",
        "凉", "冰饮", "暖", "别再喝",
    ]),
    ("产品亮相自我介绍型", "reveal", [
        "我最近", "我推荐", "这款", "这个是", "新出", "给大家介绍", "开箱", "今天给大家",
        "品牌", "Ovaltine", "阿华田", "东阿阿胶", "遇元气",
    ]),
    ("场景沉浸吃播型", "scene", [
        "入口", "咬", "喝", "嗦", "冲", "泡", "咕嘟", "味道", "口感", "香", "好吃",
        "好喝", "软糯", "拉丝", "裹满", "搅拌",
    ]),
]

MECHANISM_FAMILY = "mechanism"
PERSUADE_FAMILY = "persuade"


def load_skeleton(path):
    """兼容两种 framework_skeleton.json：
    - 新版 dict：{"opening":..., "repeat_groups":..., "shots":[...]}；
    - 旧版 list：[shot,...]（无 opening/repeat_groups，返回 None/[] 由调用方降级）。
    返回 (shots, opening_dict_or_None, repeat_groups_list)。
    """
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict):
        shots = data.get("shots") or data.get("skeleton") or []
        return shots, data.get("opening"), (data.get("repeat_groups") or [])
    if isinstance(data, list):
        return data, None, []
    raise ValueError(f"无法识别的 skeleton 结构：{path}")


def norm_voice(text):
    """去标点/空白/数字，保留中英文与汉字，用于相似度比较。"""
    if text is None:
        return ""
    t = str(text)
    for ch in PUNCT:
        t = t.replace(ch, "")
    return t.strip()


def classify_opening(voice):
    """返回 (类型名, family, 命中关键词列表)。未命中返回 ('未知/人工确认','unknown',[])。"""
    t = str(voice or "")
    for typ, fam, kws in OPENING_RULES:
        hits = [k for k in kws if k in t]
        if hits:
            return typ, fam, hits
    return "未知/人工确认", "unknown", []


def opening_family(voice):
    return classify_opening(voice)[1]


def opening_match(frame_voice, a_voice):
    """框架镜01 与 A 版镜01 的开场功能一致性。
    返回 (ok, level, reason)；level ∈ pass/warn/info。
    - mechanism 框架：A 版必须仍是机制/利益型，否则 warn（最常见翻车点）。
    - persuade 框架：A 版应为劝诫/场景型；若变成机制型给 info 人工确认。
    - 其余：info 提示人工确认。
    """
    f_type, f_fam, f_hits = classify_opening(frame_voice)
    a_type, a_fam, a_hits = classify_opening(a_voice)
    if f_fam == MECHANISM_FAMILY:
        if a_fam == MECHANISM_FAMILY:
            return True, "pass", f"框架[{f_type}]→A版[{a_type}]，保留机制/突发利益开场"
        return False, "warn", (
            f"框架镜01为{f_type}（命中{f_hits[:4]}），A版却判为[{a_type}]（命中{a_hits[:4]}）；"
            "疑似退回新品种草/自我介绍/吃播开场，丢失抢购/突发利益张力，应回退镜01按①重写"
        )
    if f_fam == PERSUADE_FAMILY:
        if a_fam in (PERSUADE_FAMILY, "scene"):
            return True, "pass", f"框架[{f_type}]→A版[{a_type}]，同功能劝诫/场景开场"
        if a_fam == MECHANISM_FAMILY:
            return True, "info", f"框架为劝诫型，A版用了机制型[{a_type}]，请人工确认是否偏离框架开场功能"
        return False, "warn", f"框架镜01为{f_type}，A版判为[{a_type}]，开场功能可能不一致"
    if f_fam == "reveal":
        if a_fam == "reveal":
            return True, "pass", f"框架[{f_type}]→A版[{a_type}]，同为产品亮相型"
        return True, "info", f"框架为产品亮相型，A版[{a_type}]，请人工确认"
    return True, "info", f"框架开场类型[{f_type}]，A版[{a_type}]，请人工确认同功能"


def longest_common_substring(a, b):
    """最长公共子串长度（动态规划）。"""
    if not a or not b:
        return 0
    m, n = len(a), len(b)
    prev = [0] * (n + 1)
    best = 0
    for i in range(1, m + 1):
        cur = [0] * (n + 1)
        ai = a[i - 1]
        for j in range(1, n + 1):
            if ai == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                if cur[j] > best:
                    best = cur[j]
        prev = cur
    return best


def detect_repeat_groups(voices, ratio_th=0.55, lcs_th=4, lcs_ratio_th=0.5):
    """从框架 voice 列表（1-based 镜序）识别跨镜近重复组。
    判据（满足其一，且归一化长度≥4）：
      1) SequenceMatcher ratio >= ratio_th；
      2) 最长公共子串 >= lcs_th 且占较短串比例 >= lcs_ratio_th。
    并查集合并传递相似镜，返回 [[镜号,...], ...]（按首镜排序，仅含≥2镜的组）。
    """
    n = len(voices)
    norms = [norm_voice(v) for v in voices]
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for i in range(n):
        for j in range(i + 1, n):
            a, b = norms[i], norms[j]
            if len(a) < 4 or len(b) < 4:
                continue
            ratio = difflib.SequenceMatcher(None, a, b).ratio()
            lcs = longest_common_substring(a, b)
            short = min(len(a), len(b))
            if ratio >= ratio_th or (lcs >= lcs_th and lcs / short >= lcs_ratio_th):
                union(i, j)

    groups = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i + 1)
    return sorted((sorted(g) for g in groups.values() if len(g) >= 2), key=lambda g: g[0])


def repeat_echo(a_voices, group, min_ratio=0.30, min_lcs=3):
    """检查 A 版同组镜是否呼应重复节拍。
    a_voices 支持两种传法：
      1) 完整 N 镜列表（按镜号 1-based 索引，group 为镜号列表）；
      2) 已按 group 顺序切好的组内文案列表（len(a_voices)==len(group)）。
    返回 (ok, worst_ratio, worst_lcs, detail)。A 版允许同义改写，阈值放宽：
    组内两两最小相似度 >= min_ratio，或存在 >= min_lcs 字公共子串，即视为呼应。
    """
    if len(a_voices) == len(group):
        norms = [norm_voice(v) for v in a_voices]          # 组内切片
    else:
        norms = [norm_voice(a_voices[i - 1]) for i in group]  # 完整列表按镜号取
    worst_r, worst_lcs = 1.0, 0
    for x in range(len(norms)):
        for y in range(x + 1, len(norms)):
            r = difflib.SequenceMatcher(None, norms[x], norms[y]).ratio()
            lcs = longest_common_substring(norms[x], norms[y])
            worst_r = min(worst_r, r)
            worst_lcs = max(worst_lcs, lcs)
    ok = worst_r >= min_ratio or worst_lcs >= min_lcs
    detail = f"组{group} A版最小相似度{worst_r:.2f}/最长公共子串{worst_lcs}字"
    return ok, round(worst_r, 2), worst_lcs, detail
