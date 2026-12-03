# 短视频脚本仿写裂变 1.0

> 用一条已拆解的爆款横版分镜表当「框架壳」，把新品卖点逐镜落位，裂变出 A/B/C 三版口播，配好 F/S 穿插参考帧，一次产出**本地 xlsx + 飞书在线表**的可拍脚本 Skill。

核心方法论是 **先壳后料**：框架的镜数、时长比例、模块序列、镜 01 开场功能、逐镜句型与跨镜重复节拍是「壳」，新品卖点只是往壳里填的「料」；机检 + 写前闸门防止「机检全绿但开场/节拍跑偏」。

## 适用场景

- 已有一条爆款短视频的**横版分镜拆解表**（含镜号 / 时间 / 模块 / 动作 / 口播 / 字幕），要仿写新品脚本；
- 给了框架表 + 新品原片 / 包装素材，要求套结构、落卖点、做 A/B/C 三版裂变；
- 只做其中一段（只裂变口播、只配参考帧、只补卖点分级）的返工同样适用。

## 目录结构

```
短视频脚本仿写裂变1.0/
├── SKILL.md                     # 主流程：第一铁律「先壳后料」、五道闸、九步流程、返工信号
├── references/
│   ├── frame-rules.md           # 参考帧 F/S 穿插规则 + 参考帧/成片双层合规
│   ├── copy-versions.md         # A/B/C 三版口播写法、开场分类、重复组、等价替换
│   ├── evidence-grading.md      # 四级证据 + 四类可拍证据 + 弱证据扫描
│   ├── table-spec.md            # 10 行表格结构、莫兰迪模块色、飞书坑、目视校验
│   └── efficiency.md            # 提速 SOP、墙钟预算、飞书同步决策树、五道闸
├── scripts/
│   ├── extract_framework.py      # 框架 xlsx → framework_skeleton.json（开场类型 + 重复组）
│   ├── check_g1.py              # 写口播前 G1 闸门：shot_map schema/开场/重复/风险/防编数字
│   ├── check_script.py          # 成表后回归：模块 diff/红标/时长/图数/弱证据/句式守卫
│   ├── pattern_guard.py         # 开场分类、重复组检测、开场匹配、重复呼应共享逻辑
│   └── feishu_payloads.py       # 三版口播/模块/读法/02 区块 → 飞书 cells-set JSON
└── templates/
    ├── build_xlsx.template.py   # 四表 + 浮动参考帧 + 富文本 openpyxl 脚手架
    ├── vo_data.template.py       # 三版口播数据契约 + 机制型/劝诫型范例
    └── task_layout.md           # 任务目录结构与压缩续跑恢复约定
```

## 快速开始

1. 把本目录复制到 Agent 的用户 Skill 目录（如 `.user_skills/短视频脚本仿写裂变1.0/`）。
2. 依赖：Python 3、`openpyxl`、`Pillow`；飞书同步可选 `lark-cli`。
3. 建任务目录 `日期_任务名/`，放入框架拆解表与新品素材，抽帧 / ASR 全部落到任务目录的 `切片/`。
4. 按 `SKILL.md` 九步执行：抄骨架 → 提证据 → 判适配 → 落位 + G1 → 写 A 版 → 裂变 B/C → 配参考帧 → 成表 + 飞书同步 → 交付自检。

### 常用命令

```bash
# 1. 抽框架骨架（含 opening / repeat_groups）
python3 scripts/extract_framework.py 框架拆解表.xlsx -o framework_skeleton.json

# 2. 写口播前过 G1 闸门（不过不写 vo3.py）
python3 scripts/check_g1.py --skeleton framework_skeleton.json --shot-map shot_map.json

# 3. 成表后回归（模块/红标/时长/图数/弱证据/句式守卫）
python3 scripts/check_script.py --skeleton framework_skeleton.json \
  --xlsx 成表.xlsx --vo vo3.py --verbose

# 4. 生成飞书批量写入 payload
python3 scripts/feishu_payloads.py --vo vo3.py --skeleton framework_skeleton.json \
  --shot-map shot_map.json --outdir .
```

## 核心机制

- **先壳后料四步**：抽壳（extract）→ 定壳（shot_map + G1）→ 填壳（A 版逐镜同句型填空）→ 润色（B/C 同义改写，不换开场功能与重复节拍）。
- **开场功能守卫**：框架镜 01 是抢购 / 价格机制型（mechanism）时，A 版必须保留突发利益 / 价格张力，禁止退成新品种草、自我介绍或吃播；无真实活动时用机制句式占位并标「待品牌活动确认」，不编折扣 / 原价 / 库存 / 倒计时。
- **跨镜重复组**：`extract_framework.py` 自动识别如 `03=04`、`05=06`、`16=17` 的重复 / 排比组，A 版同组共享句式骨架，B/C 保留重复节拍。
- **F/S 参考帧穿插**：人物 / 场景 / 机位借框架（F），竞品包装 / 食物本体 / 撕咬动作换本品实拍（S），一格不空、同格不混两张不同产品图。

## 参考帧双层合规（重要）

参考帧与成片是两条线：

- **内部参考帧**（第 10 行浮动图、参考帧 zip、总览）：给拍摄 / 分镜看形式，**形式优先**。F 格可直接使用框架原图，**允许保留框架原片的横幅、字幕、logo、麦克风等文字**，不强制裁切、不强制转 S；但必须在 03 读法、第 10 行标签、04 表注明「仅内部形式参考，框架文字不进成片」。
- **成片（最终视频 / 字幕 / 封面）**：**零竞品**，不得出现被参考框架的品牌包装、logo、促销字幕；F 镜用本品实拍或按 F 构图补拍 / 示意图替代。
- 仅当用户明确要求「参考图干净、不带框架文字」时，才回到裁净 → 裁不净转 S / 示意的旧做法。

## 飞书同步

- 首次交付：本地 xlsx 一次生成 → `+workbook-import` 导入 → 用 `feishu_payloads.py` 补回富文本口播 → A1/A2 左对齐补丁 → 回读 + 浮动图计数。
- 返工且链接不变：不重新导入，用 `+cells-set --writes` 批量就地更新；替换单张浮动图用 `+float-image-delete` + `+float-image-create`（按 `address` 定位，`position-row` 为 0-based）。

## 许可

本仓库为个人工作流 Skill 的公开分享，**未附加开源许可证**；如需 MIT / Apache-2.0 等许可或商用授权，请联系作者。
