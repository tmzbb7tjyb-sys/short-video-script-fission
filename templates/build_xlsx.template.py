# -*- coding: utf-8 -*-
# ============================================================================
# build_xlsx.template.py — 仿写脚本四表 xlsx 生成脚手架（已在真实任务验证，复制到任务目录改造）
# 用法：复制为任务目录 build.py，与 vo3.py（由 vo_data.template.py 改名）、framework_skeleton.json、
#       shot_map.json 同目录，按下方【必改清单】改完先跑 check_g1.py / check_script.py 再交付。
#
# 【必改清单】
#   1. D        任务目录绝对路径；OUT 文件名（时长随 TOTAL 自动拼，也可手改）
#   2. 标题行1 / 读法行2（READING_EXTRA）/ 行5卖点公式条：品牌、品名、框架名、公式同步改
#   3. MAP      每镜 F/S 槽位，长度必须 == N（默认全 S 占位，按 F=借框架构图/S=本品实拍改）
#   4. FW_MOD_COLOR 框架模块名 -> 十项莫兰迪色就近映射（新模块名先在此补色）
#   5. rows1    01 卖点分级（强/中/弱/待补，弱证据不上口播，待补不编数字）
#   6. segments 02 表上方 7 段汇总（镜号/模块/任务/新片内容；秒数与占比自动算）
#   7. rows4    04 封面与开拍清单（口径红线、机制占位、待补、拍摄条件、F格框架帧口径）
#   8. shot_map.json 结构化落位（dict 列表，见 check_g1.py 与 SKILL.md 第4步）；02 下区块自动生成
#
# 自动完成（一般不用手改）：
#   - 从 framework_skeleton.json 读 N / FW_DUR / FW_MODS / opening / repeat_groups；
#   - TOTAL 按 A 版去标点字数 ÷ 6.6 字/s 估算（TOTAL_OVERRIDE 可手动覆盖），各镜占比等比拉长；
#   - 02 表下方 N 镜逐镜对照（8 列：含句式骨架·重复组）由 skeleton + shot_map + VO3 自动生成。
# 依赖：openpyxl、Pillow；参考帧在 {D}/切片/参考帧/镜NN_F.jpg|镜NN_S.jpg
# 飞书同步：本地一次生成 -> +workbook-import 导入 -> 用 scripts/feishu_payloads.py 补富文本VO
#           与 A1/A2 左对齐补丁；返工且链接不变时改用 +cells-set --writes 就地批量更新（见 efficiency.md）
# ============================================================================
import os, re, json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Color
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils import get_column_letter
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from vo3 import VO3

# ---------- 1. 任务目录与输出 ----------
D = '/Users/tendays/Documents/豆包-内容策略/2026-12-03_<任务名>'
TOTAL_OVERRIDE = None          # 如需手动指定总时长（秒）填数字；None=按 A 版字数自动估算
OUT = f'{D}/横版分镜表_<品牌品名>_参考<框架名>结构_{{TOTAL}}s.xlsx'  # {TOTAL} 会在算完后替换

# ---------- 2. 读骨架（N / 时长 / 模块 / 开场 / 重复组，自动） ----------
_skel_raw = json.load(open(f'{D}/framework_skeleton.json', encoding='utf-8'))
if isinstance(_skel_raw, dict):
    FW_SKEL = _skel_raw.get('shots') or []
    OPENING = _skel_raw.get('opening')
    REPEAT_GROUPS = _skel_raw.get('repeat_groups') or []
else:  # 旧版 list skeleton
    FW_SKEL = _skel_raw
    OPENING, REPEAT_GROUPS = None, []
N = len(FW_SKEL)
FW_DUR = []
for f in FW_SKEL:
    m = re.findall(r'([\d.]+)\s*[–\-]\s*([\d.]+)', f.get('time', ''))
    a, b = map(float, m[-1]); FW_DUR.append(round(b - a, 3))
FW_SUM = sum(FW_DUR)
FW_MODS = [f.get('module', '') for f in FW_SKEL]

A_chars = sum(len(re.sub(r'[^\u4e00-\u9fa5A-Za-z0-9]', '', x['A'][0])) for x in VO3)
TOTAL = TOTAL_OVERRIDE or round(A_chars / 6.6, 1)
K = TOTAL / FW_SUM
bounds = [0.0]
for d in FW_DUR:
    bounds.append(round(bounds[-1] + d * K, 2))
bounds[-1] = TOTAL
TIMES = [f'{bounds[i]:.2f}–{bounds[i+1]:.2f}' for i in range(N)]
OUT = OUT.replace('{TOTAL}', str(int(round(TOTAL))))

# ---------- 3. 模块色（框架原模块名 -> 十项莫兰迪色就近映射，新模块先补色） ----------
FW_MOD_COLOR = {
    '使用场景': 'E4D7C2', '使用感受与服务': 'DEC2E4', '综合使用成本': 'E4C2D7',
    '成分配方原料': 'C9C2E4', '风味感官': 'DEC2E4', '产品代名词': 'C2E4E4',
    '品牌调性和故事': 'DEE4C2', '身份认同': 'C9E4C2', '市场地位和权威背书': 'C2E4D0',
    '原产地': 'C2D0E4', '包装': 'E4C2D7', '适用人群': 'E4C2C2',
}
MODS = FW_MODS

# ---------- 4. 参考帧 F/S 槽位（长度必须 == N；默认全 S，按任务改） ----------
# 槽位 slot 是“参考帧文件名里的镜号”（镜NN_F.jpg / 镜NN_S.jpg），不是列表下标；
# 混合 F/S 时推荐显式写，避免 range 推导里 i+1 跳号：
#   MAP = [('F', 1)] + [('S', i) for i in range(2, N + 1)]   # 镜01借框架F，镜02..N用本品S
# 全 S：MAP = [('S', i + 1) for i in range(N)]
# 全 F：MAP = [('F', i + 1) for i in range(N)]
MAP = [('S', i + 1) for i in range(N)]

NAVY = '1F3A5F'; BORDER = 'D8D2C6'
thin = Side(style='thin', color=BORDER); BD = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '03_横版分镜脚本'
NC = 1 + N

# 行1 标题（必改）
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
c = ws.cell(1, 1, '<品牌> <品名> · 仿写脚本 · 参考<框架名> N 镜结构（框架句式仿写版）')
c.font = Font(name='宋体', size=20, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=NAVY)
c.alignment = Alignment(horizontal='left', vertical='center', indent=1); ws.row_dimensions[1].height = 46

# 行2 读法（骨架部分自动拼，READING_EXTRA 补本任务口径）
_rep_desc = '、'.join('='.join(f'{x:02d}' for x in g) for g in REPEAT_GROUPS) or '无明显重复组'
READING_EXTRA = '｜C版偏口语、字数略多，单剪时按语速整体拉长，各镜占比不变'  # 必改/可删
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NC)
c = ws.cell(2, 1,
    f'横向读＝时间轴（{N}镜 / 约{TOTAL:.0f}s / 720×1280）｜框架为<框架名>，镜数、模块序列、各镜时长比例逐格照抄、一镜不挪；'
    f'口播先壳后料、逐镜贴框架句式与跨镜重复节拍（重复组：{_rep_desc}），镜01保留框架开场功能，按信息完整等比拉长到约{TOTAL:.0f}s｜'
    '第7–9行为三版口播（A主版/B语序/C情绪，红标三版同组）、第10行为参考帧：人物/场景/机位借框架（F），产品包装食物动作换本品（S）；'
    '参考帧仅作内部拍摄/分镜形式参考，F 格可保留框架原片文字以表达构图，框架文字不进成片，成片不得出现框架竞品画面'
    + READING_EXTRA)
c.font = Font(name='宋体', size=10.5, color=NAVY); c.fill = PatternFill('solid', fgColor='C9D6E4')
c.alignment = Alignment(horizontal='left', vertical='center', indent=1, wrap_text=True); ws.row_dimensions[2].height = 66

# 行3 空行
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=NC)
ws.row_dimensions[3].height = 9

# 行4 表头
c = ws.cell(4, 1, '维度 ＼ 镜头'); c.fill = PatternFill('solid', fgColor='F2F6F5')
c.font = Font(name='宋体', size=11.5, bold=True, color=NAVY)
for i, t in enumerate(TIMES):
    cell = ws.cell(4, i + 2, f'{i+1:02d}\n{t}s'); cell.fill = PatternFill('solid', fgColor='E9EEF5')
    cell.font = Font(name='宋体', size=10.5, bold=True, color=NAVY)
ws.row_dimensions[4].height = 48

# 行5 卖点公式条（必改：一行写全片卖点公式，模块＋证据括注）
ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=NC)
c = ws.cell(5, 1, '本片卖点公式（逐镜贴框架句式与节拍）：<使用场景/开场钩子>＋<产品代名词>＋<综合使用成本>＋'
                  '<使用感受与服务>＋<成分配方原料>＋<风味感官>；弱证据/待补项标“待补”，不编数字。')
c.font = Font(name='宋体', size=13, bold=True, color=NAVY); c.fill = PatternFill('solid', fgColor='FBF6E9')
c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True); ws.row_dimensions[5].height = 66

# 行6 模块
c = ws.cell(6, 1, '卖点公式模块'); c.fill = PatternFill('solid', fgColor='F2F6F5')
c.font = Font(name='宋体', size=11, bold=True, color=NAVY)
for i, m in enumerate(MODS):
    cell = ws.cell(6, i + 2, m); cell.fill = PatternFill('solid', fgColor=FW_MOD_COLOR.get(m, 'FFFFFF'))
    cell.font = Font(name='宋体', size=10.5, bold=True, color=NAVY)
ws.row_dimensions[6].height = 40

# 富文本红标
def rt(text, keys):
    segs = []; rest = text
    while rest:
        hit = None
        for k in keys:
            i = rest.find(k)
            if i != -1 and (hit is None or i < hit[0] or (i == hit[0] and len(k) > len(hit[1]))):
                hit = (i, k)
        if hit is None:
            segs.append(TextBlock(InlineFont(rFont='宋体', sz=10.5, color=Color(rgb='FF1F3A5F')), rest)); break
        i, k = hit
        if i > 0: segs.append(TextBlock(InlineFont(rFont='宋体', sz=10.5, color=Color(rgb='FF1F3A5F')), rest[:i]))
        segs.append(TextBlock(InlineFont(rFont='宋体', sz=10.5, b=True, color=Color(rgb='FFD0021B')), k))
        rest = rest[i + len(k):]
    return CellRichText(segs)

VO_ROWS = [('口播文案 A（主版）', 7, 'A'), ('口播文案 B（语序变体）', 8, 'B'), ('口播文案 C（情绪变体）', 9, 'C')]
for lab, r, _ in VO_ROWS:
    c = ws.cell(r, 1, lab); c.fill = PatternFill('solid', fgColor='F2F6F5')
    c.font = Font(name='宋体', size=10.5, bold=True, color=NAVY)
for i, item in enumerate(VO3):
    for lab, r, k in VO_ROWS:
        text, keys = item[k]
        ws.cell(r, i + 2).value = rt(text, keys)
for r in (7, 8, 9): ws.row_dimensions[r].height = 72

# 行10 参考帧
c = ws.cell(10, 1, '分镜参考帧\n框架构图F＋本品实拍S\n（内部形式参考·成片零竞品）'); c.fill = PatternFill('solid', fgColor='F2F6F5')
c.font = Font(name='宋体', size=10.5, bold=True, color=NAVY)
c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[10].height = 210

for r in range(4, 11):
    for cc in range(1, NC + 1):
        cell = ws.cell(r, cc); cell.border = BD
        if cc == 1 or r in (4, 6, 7, 8, 9):
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

# 浮动参考帧（MAP 长度须 == N）
assert len(MAP) == N, f'MAP 长度 {len(MAP)} != 镜数 {N}'
for i, (kind, slot) in enumerate(MAP):
    path = f'{D}/切片/参考帧/镜{slot:02d}_{kind}.jpg'
    img = XLImage(path); img.width, img.height = 150, 266
    img.anchor = OneCellAnchor(_from=AnchorMarker(col=i + 1, row=9, colOff=pixels_to_EMU(20), rowOff=pixels_to_EMU(7)),
        ext=XDRPositiveSize2D(pixels_to_EMU(150), pixels_to_EMU(266)))
    ws.add_image(img)

ws.column_dimensions['A'].width = 21
for i in range(2, NC + 1): ws.column_dimensions[get_column_letter(i)].width = 27
ws.freeze_panes = 'B5'

# ========== 01 卖点分级（必改：强/中/弱/待补，每条指到 ASR 或包装原文） ==========
w1 = wb.create_sheet('01_卖点分级')
rows1 = [
    ('序号', '卖点', '证据来源', '证据等级', '落位镜头', '处理方式'),
    ('1', '<卖点>', '<ASR/包装原文>', '强/中/弱/待补', '01', '直接落口播 / 需设计拍摄 / 待品牌方补 / 不进片'),
]
for r, row in enumerate(rows1, 1):
    for c_, v in enumerate(row, 1):
        cell = w1.cell(r, c_, v); cell.border = BD
        cell.font = Font(name='宋体', size=10.5, bold=(r == 1))
        cell.alignment = Alignment(horizontal='center' if c_ in (1, 4, 5) else 'left', vertical='center', wrap_text=True)
        if r == 1:
            cell.fill = PatternFill('solid', fgColor='E9EEF5'); cell.font = Font(name='宋体', size=11.5, bold=True, color=NAVY)
w1.column_dimensions['A'].width = 6
for col, wd in zip('BCDEF', [26, 44, 12, 16, 44]): w1.column_dimensions[col].width = wd
w1.freeze_panes = 'A2'

# ========== 02 结构对照 ==========
w2 = wb.create_sheet('02_结构对照')
def seg_time(a, b):
    return f'{bounds[a-1]:.2f}–{bounds[b]:.2f}'

# 上区块：7 段汇总（必改；镜号 a/b 为 1-based，秒数与占比自动算）
segments = [
    ('A', '01–02', 1, 2, '<模块组合>', '<该段任务>', '<新片对应内容>'),
    # ('B','03–06',3,6,...), ... 共 7 段
]
rows2 = [('段落', '镜号', f'秒数（新片约{TOTAL:.0f}s）', '占总时长比', '模块组合', '该段任务', '新片对应内容')]
for name, shots, a, b, mods, task, newc in segments:
    dur = sum(FW_DUR[a-1:b]) / FW_SUM * TOTAL
    pct = sum(FW_DUR[a-1:b]) / FW_SUM * 100
    rows2.append((name, shots, seg_time(a, b), f'{pct:.1f}%', mods, task, newc))
for r, row in enumerate(rows2, 1):
    for c_, v in enumerate(row, 1):
        cell = w2.cell(r, c_, v); cell.border = BD
        cell.font = Font(name='宋体', size=10.5, bold=(r == 1))
        cell.alignment = Alignment(horizontal='center' if c_ in (1, 2, 3, 4) else 'left', vertical='center', wrap_text=True)
        if r == 1:
            cell.fill = PatternFill('solid', fgColor='E9EEF5'); cell.font = Font(name='宋体', size=11.5, bold=True, color=NAVY)
for col, wd in zip('ABCDEFG', [6, 10, 16, 12, 30, 34, 42]): w2.column_dimensions[col].width = wd
w2.freeze_panes = 'A2'

# ---- 02 下区块：N 镜逐镜框架→本品对照（8 列，自动从 skeleton + shot_map + VO3 生成） ----
SHOT_MAP = json.load(open(f'{D}/shot_map.json', encoding='utf-8'))
def smap_entry(e):
    if isinstance(e, dict):
        return e.get('fill', ''), e.get('replacement_risk', ''), e.get('pattern', ''), e.get('repeat_group')
    if isinstance(e, (list, tuple)):
        return (e[0] if len(e) > 0 else ''), (e[1] if len(e) > 1 else ''), '', None
    return str(e), '', '', None

r0 = w2.max_row + 2
w2.cell(r0, 1, '逐镜框架 → 本品对照（模块逐格照抄框架；句式骨架/重复组体现“先壳后料”；颜色按十项语义就近映射）')
w2.cell(r0, 1).font = Font(name='宋体', size=11.5, bold=True, color=NAVY)
w2.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=8)
hdr = ['镜号', '框架模块（照抄）', '框架原口播节拍（母本）', '句式骨架·重复组', '本品 A 版口播',
       '本品落位卖点', '等价替换 / 风险说明', '模块一致']
hr = r0 + 1
for c_, h in enumerate(hdr, 1):
    cc = w2.cell(hr, c_, h); cc.fill = PatternFill('solid', fgColor='E9EEF5')
    cc.font = Font(name='宋体', size=10.5, bold=True, color=NAVY)
    cc.border = BD; cc.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
for i, f in enumerate(FW_SKEL):
    r = hr + 1 + i
    e = SHOT_MAP[i] if i < len(SHOT_MAP) else {}
    fill, risk, pattern, rg = smap_entry(e)
    pat = pattern or ''
    if rg is not None:
        pat = f'[重复组{rg}] {pat}'.strip()
    a_vo = VO3[i]['A'][0] if i < len(VO3) else ''
    mod_ok = '✓' if f.get('module') == MODS[i] else '✗'
    vals = [f'{i+1:02d}', f.get('module', ''), f.get('voice', ''), pat, a_vo, fill, risk, mod_ok]
    for c_, v in enumerate(vals, 1):
        cc = w2.cell(r, c_, v); cc.border = BD
        cc.font = Font(name='宋体', size=9.5, bold=(c_ == 8 and v == '✗'))
        cc.alignment = Alignment(horizontal='center' if c_ in (1, 2, 8) else 'left', vertical='center', wrap_text=True)
        if c_ == 2: cc.fill = PatternFill('solid', fgColor=FW_MOD_COLOR.get(f.get('module', ''), 'FFFFFF'))
# 同一 sheet 列宽一套：上区块 7 列、下区块 8 列取折中（A–H）
for col, wd in zip('ABCDEFGH', [6, 13, 28, 26, 32, 26, 38, 8]):
    w2.column_dimensions[col].width = wd
w2.row_dimensions[r0].height = 26
w2.row_dimensions[hr].height = 32
for i in range(N):
    w2.row_dimensions[hr + 1 + i].height = 64

# ========== 04 封面与开拍清单（必改） ==========
w4 = wb.create_sheet('04_封面与开拍清单')
rows4 = [
    ('序号', '事项', '触发条件', '改法 / 要求'),
    ('1', '封面 A', '<镜号+画面>', '<配字与对焦要求>'),
    ('2', '机制/价格口径', '镜01/02/03/05/12', '框架抢购/福利/这个价为贴节奏的脚本占位；无真实活动不编折扣/库存，成片前以品牌活动为准'),
    ('3', '功效红线', '全片', '不承诺减肥/代餐/养胃/儿童安全等无据功效；弱证据不进口播'),
    ('4', '框架帧口径（双层）', '第10行 F 格 / 参考帧zip', '参考帧为内部拍摄/分镜形式参考：F 格借景别/机位/光位/占位，可保留框架原片横幅/字幕/logo 等文字以表达形式（不强制裁切），但框架文字不进成片；成片不得出现框架品牌包装/logo/促销字幕，F 镜用本品实拍或按 F 构图补拍/示意替代。用户要求干净参考帧时才裁净或转 S'),
    ('5', '参考帧穿插', f'{N}格', 'F/S 穿插、一格不空；同一格不混用两张不同产品图；F 格只借构图形式不借产品；跨品类竞品食物/包装特写镜优先换本品 S'),
    ('6', '待补素材', '开拍前', '补拍包装正/背标（净含量、营养成分表、配料表）、产地证明、当期售价与活动页、活动装规格'),
]
for r, row in enumerate(rows4, 1):
    for c_, v in enumerate(row, 1):
        cell = w4.cell(r, c_, v); cell.border = BD
        cell.font = Font(name='宋体', size=10.5, bold=(r == 1))
        cell.alignment = Alignment(horizontal='center' if c_ in (1, 2) else 'left', vertical='center', wrap_text=True)
        if r == 1:
            cell.fill = PatternFill('solid', fgColor='E9EEF5'); cell.font = Font(name='宋体', size=11.5, bold=True, color=NAVY)
for col, wd in zip('ABCD', [6, 18, 30, 70]): w4.column_dimensions[col].width = wd
w4.freeze_panes = 'A2'

wb.save(OUT)
print('saved', OUT)
print('N=', N, 'A_chars=', A_chars, 'TOTAL=', TOTAL, 'FW_SUM=', round(FW_SUM, 2))
print('TIMES', TIMES)
print('REPEAT_GROUPS', REPEAT_GROUPS, 'OPENING', (OPENING or {}).get('type'))
