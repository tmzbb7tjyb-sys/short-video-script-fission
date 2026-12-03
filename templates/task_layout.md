# 仿写任务目录与落盘约定（续跑恢复用）

> 目的：上下文被压缩、会话中断或换环境时，**先读盘再继续**，禁止凭记忆重写已生成的脚本/数据。
> 所有产物落到任务所属项目文件夹下的 `日期_任务名/` 子目录（用户长期偏好），不留桌面/素材源目录。

## 标准目录

```
<项目文件夹>/<YYYY-MM-DD>_<任务名>/
├── 横版分镜表_<品牌品名>_参考<框架>_<总时长>s.xlsx   # 最终本地交付（四表+浮动参考帧）
├── framework_skeleton.json      # 【机器基准】extract_framework.py 从框架 xlsx 抽出，勿手改
│                                #   新版含 opening(镜01开场类型) / repeat_groups(重复组) / shots[]
├── vo3.py                       # 三版口播数据（VO3），由 vo_data.template.py 复制填写
├── build.py                     # 由 build_xlsx.template.py 复制改造，生成 xlsx
├── shot_map.json                # 02 表 N 镜逐镜对照（dict 列表，见下）；写 vo 前先过 check_g1.py
├── feishu_vo.json               # feishu_payloads.py 生成（富文本，可删，需要时再生）
├── feishu_modules.json
├── feishu_a2.json
├── feishu_w2.json               # 02 表八列逐镜区块
├── 参考帧总览_<N>格.jpg          # N 格带号 F/S 总览（目检用）
└── 切片/
    ├── 参考帧/镜01_F.jpg ... 镜NN_S.jpg   # 按镜号命名，F=框架构图 S=本品实拍
    └── （raw/ 等临时抽帧，交付前清理）
```

### shot_map.json 推荐 schema（dict 列表，长度=N）

```json
[
  {
    "shot": 1,
    "module": "使用场景",
    "framework_voice": "这次突然就直接打了五折",
    "pattern": "这次+品牌+突然直接+机制利益句（抢购爆料）",
    "repeat_group": null,
    "opening_function": "机制/抢购爆料：保留突发福利+折算单价，具体折扣占位待品牌确认",
    "fill": "阿华田可可燕麦、一杯一块多（折算）",
    "fill_source": "ASR v1/v2 + 包装正面",
    "replacement_risk": "本品无真实促销，福利/一块多为贴框架节奏占位，不得编五折/库存，待品牌活动确认"
  }
]
```

旧版 `[本品落位卖点, 等价替换/风险]` list 仍可读（check_g1/feishu_payloads 兼容，WARN 提示升级）。

## 续跑恢复顺序

1. `ls` 任务目录，读 `framework_skeleton.json` 拿回 N 镜模块/节拍/`opening`/`repeat_groups`；读 `shot_map.json` 拿回落位与风险。
2. 读 `vo3.py` 拿回三版口播与红标；读 `build.py` 拿回表结构与已填文案。
3. 飞书侧用 `lark-cli sheets +workbook-info --token <T>` 与 `+float-image-list` 确认在线表状态（token/子表 id/图数）。
4. 只补未完成环节，不整体重跑；改文案后重跑 `python3 build.py` 覆盖 xlsx，再按 efficiency.md 同步飞书。
5. 每轮改完：写 vo 前 `check_g1.py`，成表后 `check_script.py`（含句式守卫），硬错误 0 才进入目视与交付。

## 飞书在线表标识（首次交付后记录在本文件或任务记忆）

- spreadsheet token / url：
- 03 横版分镜脚本 sheet_id：
- 01 卖点分级 sheet_id：
- 02 结构对照 sheet_id：
- 04 封面与开拍清单 sheet_id：
- 同步路径：首次导入 / 就地增量（链接不变）——二选一，见 references/efficiency.md。
