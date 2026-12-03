# 提速 SOP 与墙钟预算（仿写裂变 1.0）

> 目标：一次做对、批量并行、落盘续跑，把「现场写码 + 串行 API + 事后返工」压到最短。
> 本文件是流程性 Skill 的效率规范；机器校验脚本在 `../scripts/`，模板在 `../templates/`。

## 一、为什么会慢（本次真实瓶颈 → 对策）

| 慢因 | 表现 | 对策（本文件对应节） |
|---|---|---|
| 现场写代码 | 每次重写骨架提取、红标切分、payload 生成 | 直接用 `scripts/` 三个脚本 + `templates/` 复制改造 |
| 返工重做 | 开场被换成新品原片、模块被重排，初版 40 分钟后整表返工 | **G1 防返工闸门**（第三节），写口播前先过映射与 diff |
| 飞书串行往返 | 模块/VO/读法/02 分多次 Bash，样式一格一调用 | 批量：`+cells-set --writes` 一次多区域、`+styles-put` 一次多样式（第四节） |
| 上下文压缩丢失 | 压缩后凭记忆重写 vo/build，反复读文件 | 关键产物全部落盘，续跑先读盘（第五节） |
| 逐张读图 | 逐张开参考帧/框架帧 | 先拼 8 列带号总览一次看全；抽帧并发（第六节） |
| 本地在线重复劳动 | 本地改一遍、飞书再手工改一遍 | 本地一次生成 → 导入/批量同步，同源不重复（第四节） |
| 试错路径 | 重新导入 vs 就地更新犹豫 | 飞书同步决策树（第四节） |

## 二、阶段墙钟预算（建议上限，目标一次过 ≤30 分钟）

开始时记 `t0`，每个阶段结束在任务目录 `wallclock.md` 记实际耗时；交付时给用户一句话分布（用户长期偏好汇总墙钟）。

| 阶段 | 动作 | 建议上限 | 提速关键 |
|---|---|---|---|
| 0 定输入 | 建 `日期_任务名/` 目录、确认框架表+新品素材、记 t0 | 2 min | 目录一次建好，素材路径落盘 |
| 1 抄骨架 | `extract_framework.py` 抽 JSON + 拼框架总览 | 4 min | 脚本抽取，不手敲；总览一次看全 |
| 2 提证据 | 新品 ASR + 包装文字，四级标注 | 6 min | ASR 与抽帧**并发**；只认两处来源 |
| 3 判适配+4 落位 | 填结构化 shot_map.json，跑 check_g1.py（模块/开场/重复/风险） | 6 min | **G1 不过不写口播**，防最大返工 |
| 5-6 三版口播 | 先壳后料填 vo3.py，跑 check_script（含句式守卫） | 8 min | 红标三版同组、key 原文子串、开场/重复守卫 |
| 7 参考帧 | 并发抽帧/选 F/S、拼总览、插图 | 6 min | 并发；F/S 槽位在落位阶段就定 |
| 8 成表 | build.py 一次生成 xlsx + 飞书同步 | 8 min | 本地一次成型；飞书按决策树批量 |
| 9 自检交付 | check 全绿 + 目视 + 飞书回读 + 双交付 | 5 min | 目视不可省；改一轮重交 |

> 超预算先定位是哪一阶段，不要在交付前才发现；G1 闸门和 check_script 是把返工挡在前面的两个杠杆。

## 三、G1 防返工闸门（写口播前必须过）

初版最大的时间浪费是「口播写完、表生成后才发现镜01被新品种草开场顶掉、跨镜重复节拍丢失、模块没按框架」。**在第 4 步落位后、第 5 步写口播前**，先产出结构化 `shot_map.json`（dict 列表，长度=N），再跑 `check_g1.py`；不过闸不写 vo3.py。

### 3.1 shot_map.json 字段（每镜一个 dict）

| 字段 | 必填 | 说明 |
|---|---|---|
| `shot` | 是 | 镜号 1-based |
| `module` | 是 | 逐格照抄 skeleton.module（check_g1 比对） |
| `framework_voice` | 建议 | 框架原口播母本（抄 skeleton.voice） |
| `pattern` | 是 | 本镜要保留的句式骨架/连接词/重复节拍（先壳后料的"壳"） |
| `repeat_group` | 是 | 所属重复组号（与 skeleton.repeat_groups 一致，无则 null） |
| `opening_function` | 镜01必填 | 同功能开场声明：机制型必须保留利益张力（占位待补），劝诫型保留劝诫钩子；不得退成种草/自我介绍/吃播 |
| `fill` | 是 | 本品落位卖点（按"这一格要完成什么"，不是按卖点标签） |
| `fill_source` | 建议 | 卖点/语感来源（ASR/包装/画面） |
| `replacement_risk` | 是 | 等价替换理由与被挑刺风险；无替换写"无替换，直接填壳"；待补项不编数字 |

旧版 `[本品落位卖点, 等价替换/风险]` list 格式仍可被 `check_g1.py` 读取（WARN 提示升级），但无法机检开场/重复字段，新任务一律用 dict。

### 3.2 跑闸门

```bash
python3 scripts/check_g1.py --skeleton framework_skeleton.json --shot-map shot_map.json
```

机器校验（硬错误 exit 1）：镜数长度一致；dict.module 逐格==skeleton；**机制型框架镜01 的 opening_function 必须保留机制/利益词、不得退化**；重复组同组同号；每镜 replacement_risk 非空；无缓冲的硬编折扣/库存/原价数字告警。

人工补充（脚本替代不了）：
- 镜01 开场功能与框架同型（机制/价格/劝诫/亮相/场景），不是新品品牌自我介绍或吃播；
- 框架跨镜重复/排比组在 A 版规划了同句式呼应；
- 每处跨品类等价替换（赠品→便利、多口味→口感、稀缺→行动号召）都在 01/02/04 表标了理由与风险；
- 待补项（价格/赠品/库存/包数/证书/产地）留位不编数字；机制型"福利/一块多"按 copy-versions 5.2 占位并标待品牌确认。

> 成表后 `check_script.py` 会再复核模块 diff 与句式守卫（开场匹配 + 重复组呼应）。**G1 是写前闸门，check 是成表后回归，两道都要过。** 这是把 40 分钟返工压成一次过的关键。

## 四、飞书同步决策树（链接是否要变）

> 列范围随镜数 N 动态变化：03 表数据列是 B..第(1+N)列（18 镜即 B..S，20 镜即 B..U）；02 表逐镜区块起始行随上方 7 段汇总行数变化，以 `feishu_payloads.py` 生成的实际行数与 `+workbook-info` 为准，不要照抄旧案例的 U 列/A10:G31。

### 路径 A：首次交付（新表）——本地一次生成后导入
1. `python3 build.py` 本地 xlsx 一次成型（四表、N 浮动图、合并、行高列宽、莫兰迪色、02 双区块）。
2. `lark-cli sheets +workbook-import --file <xlsx> --name <名称>` 拿 token/url。
3. **导入会丢富文本口播**：用 `feishu_payloads.py --vo vo3.py --skeleton framework_skeleton.json --shot-map shot_map.json` 生成 `feishu_vo.json`，再 `+cells-set --range B7:<末列>9 --cells @feishu_vo.json` 补回（红标 #D0021B bold）。
4. **导入后 A1/A2 整行合并居中会首屏无字**：`+cells-set-style --range A1:A2 --horizontal-alignment left --vertical-alignment center`（合并区只写左上角 A1/A2）。
5. 回读校验：`+csv-get` 读 B6:<末列>6 模块、B7:B9 镜01、02 表尾部；`+float-image-list` 计数 == 镜数；`+workbook-info` 看子表 id。
6. 导出 xlsx 转图目视首屏（见 table-spec 第八节）。

### 路径 B：返工且链接不能变（就地增量，推荐用于用户正在看的表）
- **不要重新 import**（会换链接、浮动图锚定与合并状态需重建）。在现有 token 上批量写：
  1. 内容批量：`+cells-set --writes '[{"sheet_id":"<03>","range":"B6:<末列>6","cells":<modules>}, {"sheet_id":"<03>","range":"B7:<末列>9","cells":<vo>}, {"sheet_id":"<03>","range":"A2:A2","cells":<a2>}, {"sheet_id":"<02>","range":"<逐镜区块范围>","cells":<w2>}]'`（一次请求多区域；payload 由 feishu_payloads.py 生成，范围按实际行/列填）。
  2. 样式批量：`+styles-put` 一次提交合并、底色、行高列宽、对齐；或分区域 `+cells-set-style`（不同底色格可在 `--writes` 的 cell_styles 里带，减少调用）。
  3. 尺寸：`+cols-resize` 按 02 表 8 列宽度、`+rows-resize --type auto` 自适应逐镜行高。
  4. 合并：02 表逐镜区块标题行合并（合并区只写左上角）。
  5. 回读 + `+float-image-list` 计数 + 目视。
  6. **换单张浮动图（链接不变）**：list 顺序乱，用 `address`（如 B10/J10）定位；`+float-image-delete --float-image-id <id> --yes` 后 `cd` 到图片目录，再 `+float-image-create --image ./x.jpg --image-name x.jpg --position-row 9 --position-col B --size-width 150 --size-height 266 --offset-col 20 --offset-row 7`（position-row 为 0-based，offset/size 照搬旧图）。
- 仅改少量文案时只写对应格（如镜08 修正只写对应列的 7:9 行），不整表重写。

### 路径 C：只改文案/红标
- 用 `feishu_payloads.py` 重新生成对应区域 payload，`+cells-set` 单区域覆盖；不动图、不动样式。

### 飞书高频坑（详见 table-spec 第五节）
- `--image` 路径白名单：先 `cd` 到图片目录用相对文件名；
- 合并区只能写左上角（B2 合并行写 A2）；
- `+cells-set` 单区域用 `--cells`，多区域用 `--writes`，矩形二维数组尺寸严格一致；
- `+cells-get` 输出过大落盘 output_path，别误判失败；
- 富文本段格式 `{"rich_text":[{"type":"text","text":...},{"type":"text","text":"红","style":{"font_color":"#D0021B","font_weight":"bold"}}]}`。

## 五、落盘续跑（防上下文压缩丢失）

任务目录固定文件见 `templates/task_layout.md`。压缩/断线/换环境后：
1. 先 `ls` 任务目录，读 `framework_skeleton.json`（N 镜基准，含 opening/repeat_groups）、`vo3.py`（三版口播）、`build.py`（表结构）、`shot_map.json`（结构化落位对照）；
2. 飞书侧 `+workbook-info` + `+float-image-list` 确认在线状态；
3. 只补未完成环节，不整体重跑；改文案后重跑 build.py → check_script.py → 按第四节同步飞书。
4. 关键结论（token、sheet_id、已确认口径、待补项）写进 `task_layout.md` 或任务记忆，不依赖对话上下文。

## 六、并行与批量清单

- **取证并行**：新品 ASR 转写 与 视频抽帧/框架总览 同时发起，不串行等。
- **读图并行**：框架帧/新品帧先拼 8 列带号总览，一次 Read 看全；参考帧插图用并发（脚本/多进程），不逐张等回调。
- **飞书批量**：多区域用 `--writes` 一次写、多样式用 `+styles-put` 一次提交；同色格合并 range。
- **本地在线同源**：内容与配图清单先定，本地 openpyxl 一次写好，再导入/同步，避免本地改完在线手工补。
- **校验自动化**：写口播前 `check_g1.py` 守 G1（shot_map schema/镜01开场/重复组/替换风险/防编数字）；成表后 `check_script.py` 守模块 diff、红标同组/子串、字数时长、图数、弱证据与句式守卫（开场功能/重复组呼应）；人工只做五道闸语义判断与目视。

## 七、五道闸（语义自检，脚本替代不了）

1. **连读**：A 版 N 镜顺读一遍，像一条完整口播，无跳脱、无重复啰嗦到别扭。
2. **承接**：相邻镜宾语/话题承接（上一镜落点 = 下一镜起点）；C 版宾语须与 B 版一致，不另起炉灶。
3. **靶子不伤己**：劝诫/对比只打框架里的通用行为（如「别总喝冰饮」），不攻击本品、不踩无据竞品、不做无依据功效承诺。
4. **孤岛零容忍**：每一镜都承接上镜或引出下镜，不出现与前后无关的孤立卖点。
5. **框架句式对齐**：镜01 开场功能与框架同型（机制型保留利益张力、劝诫型保留劝诫钩子）；`repeat_groups` 同组镜在 A 版共享句式骨架；框架关键连接词与推进顺序没被新片语感带跑。机检看 `check_script.py` 句式守卫，人工用 `--verbose` 逐镜对照。

## 八、交付清单（改一轮重交）

- [ ] 本地 xlsx（四表 + N 浮动参考帧，文件名时长与 TOTAL 一致）；
- [ ] 飞书在线表链接（默认交付，不只给本地 xlsx）；
- [ ] 参考帧文件夹（按镜号命名）与 `参考帧总览_N格.jpg`（用户偏好同步本地文件夹）；
- [ ] 参考帧双层口径已在 03 读法/第10行标签/04 表注明（内部形式参考可带框架原文字，成片零竞品）；
- [ ] `check_g1.py` 写前过闸、`check_script.py` 硬错误 0（含句式守卫）；五道闸人工过；
- [ ] 目视首屏：标题/读法/表头/口播 A 有字且未被裁（table-spec 第八节）；
- [ ] 交付说明给阶段墙钟分布、等价替换与待补项；
- [ ] 清理临时抽帧/缓存，只留表内图与拼接总览。
