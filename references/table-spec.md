# 表格版式与工程要点

## 一、03 横版分镜脚本：10 行结构

| 行 | 内容 | 说明 |
|---|---|---|
| 1 | 标题 | `品牌 品名 · 仿写脚本 · 参考XXX N 镜结构`，深墨蓝底白字 |
| 2 | 读法 | 时间轴说明 + 结构不可挪 + 三版口播与参考帧位置 |
| 3 | 空行 | 9–12px 分隔 |
| 4 | 维度 ＼ 镜头 | A 列行头 + 每列 `镜号\n起–止s` |
| 5 | 卖点公式条 | 一行写全片卖点公式，模块＋证据括注 |
| 6 | 卖点公式模块 | 每镜一个模块名，底色按十项取色 |
| 7 | 口播文案 A（主版） | 富文本，重点词红标 |
| 8 | 口播文案 B（语序变体） | 同上 |
| 9 | 口播文案 C（情绪变体） | 同上 |
| 10 | 分镜参考帧 | 浮动图 150×266，一格一张，不空；F=借框架构图（内部参考可带框架原文字）、S=本品实拍，双层口径见 frame-rules |

列数 = 1 + 镜数。冻结 B5。

标题行与读法行的对齐（踩过，必看）：**只允许「左对齐 + 缩进一格」，或「合并到 L 列以内再居中」，禁止整行 A1:AE1 合并后居中。** 31 列合起来 6000+ px，居中锚点落在列 15 附近，默认视口与打印首页都只截到左边几列，表现为「整条色块、字全不见、像融进底色」。深墨蓝底白字本身没问题，不要往配色上找原因。

这两行若确实要横幅感，横向填色铺满 A:AE，文字仍左起——观感不掉，且任何视口都看得见。

## 二、十项模块色

适用人群 #E4C2C2｜使用场景 #E4D7C2｜品牌调性和故事 #DEE4C2｜身份认同 #C9E4C2｜市场地位和权威背书 #C2E4D0｜产品代名词 #C2E4E4｜原产地 #C2D0E4｜成分配方原料 #C9C2E4｜使用感受与服务 #DEC2E4｜包装 #E4C2D7

底色：深墨蓝 #1F3A5F｜副标题底 #C9D6E4｜表头 #E9EEF5｜公式条 #FBF6E9｜A 列 #F2F6F5｜边框 1px #D8D2C6｜全表宋体。

## 三、尺寸

- 行高（pt）：1=46／2=32／3=9／4=48／5=34／6=40／7–9=46／10=210。
- 7–9 行是默认值：某一版口播字数明显多于另外两版（如 C 版偏口语、多 80 字）时，可统一加高到 62pt 防溢出。**这类偏离必须在交付说明里写明**，不能改了不说。
- 飞书行高列宽单位是 px，px ≈ pt × 1.33。
- 列宽：A=21 字符，B 起每列 27 字符。
- 参考帧 150×266，行高 280px，列宽 245px。

## 四、本地 xlsx（openpyxl）

- 浮动图必须显式给 `ext`，否则生成 cx=0 cy=0 的不可见图：
  `OneCellAnchor(_from=AnchorMarker(col=i+1,row=ROW-1,colOff=...,rowOff=...), ext=XDRPositiveSize2D(pixels_to_EMU(150), pixels_to_EMU(266)))`
- 三版口播用富文本：
  `cell.value = CellRichText([TextBlock(InlineFont(rFont='宋体', sz=10.5, color=Color(rgb='FF1F3A5F')), t), TextBlock(InlineFont(rFont='宋体', sz=10.5, b=True, color=Color(rgb='FFD0021B')), key)])`
- 读回校验时 `load_workbook(..., rich_text=True)`，否则富文本会被拍平成纯文本。
- 校验内嵌图数量：`zipfile` 里数 `xl/media/` 条目。

## 五、飞书在线表（lark-cli sheets）

常用命令：

```
+workbook-import --file <xlsx> --name <名称>        # 导入，拿 token 与 url
+workbook-info / +sheet-info                        # 子表 id、行高、合并区
+csv-get --range A1:H8 -q '.data.csv'               # 取值最快
+cells-set --range B7:AF7 --cells @row7.json        # 单区域写，二维数组，支持 @file
+cells-set --writes '[{...},{...}]'                 # 多区域批量
+rows-resize --range '7:10' --heights '[82,82,82,280]'
+dim-insert --position 8 --count 2 --inherit-style before
+float-image-create --image <path> --position-col B --position-row 7 --offset-col 47 --offset-row 7 --size-width 150 --size-height 266
+float-image-list / +float-image-delete --float-image-id <id> --yes
```

坑（都踩过）：

1. `--image` 有路径白名单，只认当前工作目录、/tmp、~/files 等根，跨目录绝对路径直接 invalid_argument。先 `cd` 到图片目录再传相对文件名。
2. 单区域写入用 `--cells`，多区域才用 `--writes`；矩形 range 的二维数组尺寸必须严格一致。
3. **合并区域内只能写左上角单元格**，写别的格会整批失败（报"inside a merged region"）。B2 这种合并行要写到 A2。
4. 插入行后浮动图会自动跟随到新行，插完必须回读确认行号。
5. `+cells-get` 输出过大会落盘到 `output_path`，别以为没返回。
6. 富文本段格式：`{"rich_text":[{"type":"text","text":"..."},{"type":"text","text":"重点","style":{"font_color":"#D0021B","font_weight":"bold"}}]}`，普通段不带 style 即继承单元格字体。
7. **返工替换单张浮动图（链接不变）**：`+float-image-list` 返回顺序是乱的，**必须用 `address`（如 B10/J10）定位**，不要按列表下标猜镜号；`position-row` 为 0-based（第10行=9），`offset`/`size` 从旧图回读照搬。换图流程：`+float-image-delete --float-image-id <id> --yes` → `cd` 到图片目录 → `+float-image-create --image ./xx.jpg --image-name xx.jpg --position-row 9 --position-col B --size-width 150 --size-height 266 --offset-col 20 --offset-row 7`。`+float-image-update` 换本地图需先 `+cells-set-image` 上传取 file_token，较绕，优先 delete+create。

## 六、提速

- 读框架图先拼 8 列带镜号的总览，一次看全，不逐张开。
- 插图并发跑，不必串行等回调。
- 本地 xlsx 与飞书表同源：先定内容与配图清单，再一次性写本地、一次导入、一次校准，避免来回改。

## 七、另外三张子表

- 01 卖点分级：序号 / 卖点 / 证据来源 / 证据等级 / 落位镜头 / 处理方式。
- 02 结构对照：**上下两个区块，缺一不可**。
  - 上区块＝7 段汇总：段落 / 镜号 / 秒数 / 占总时长比 / 模块组合 / 该段任务 / 新片对应内容（行1表头 + 7 段数据，A–G 七列）。
  - 下区块＝**N 镜逐镜框架→本品对照**（上方空一行，标题合并 A:H，表头一行，再 N 行数据），**8 列**：
    镜号 / 框架模块（照抄，带十项底色）/ 框架原口播节拍（skeleton.voice 母本）/ **句式骨架·重复组（pattern + repeat_group，如"03=04 同句型：这个价格也就只有…"）** / 本品 A 版口播 / 本品落位卖点 / 等价替换·风险说明 / 模块一致（✓）。
    这是「结构照抄 + 先壳后料」的证据：模块一致列必须全 ✓；句式列要能看出 A 版逐镜贴框架句型与重复节拍；等价替换（赠品→便利、多口味→口感、稀缺→行动）逐格写理由与被挑刺风险。
  - **同一 sheet 列宽只能一套**：上区块 7 列、下区块 8 列，取折中宽度，最后统一设置一次（不要先设上区块、追加下区块后又覆盖，导致上方长文列被压窄）。本地参考（字符）：A6/B13/C28/D26/E32/F26/G38/H8；飞书 px：A50/B100/C220/D200/E250/F200/G280/H60。逐镜数据行本地行高约 64pt（8 列含句式列，长文换行），飞书 `+rows-resize --type auto`。
- 04 封面与开拍清单：封面候选镜、口径统一（含量、年龄、宣称）、待补项、拍摄条件。**必加「框架帧口径」一行（双层）**：参考帧（第10行/zip）仅作内部形式参考，F 格可保留框架原片横幅/字幕/logo 以表达构图，框架文字不进成片；成片不得出现框架品牌包装/logo/促销字幕，F 镜用本品实拍或按 F 构图补拍/示意。用户若要求干净参考帧，另记"裁净/转S"口径。

## 七·补、飞书同步两条路径（详见 efficiency.md 第四节）

- **首次交付**：本地 xlsx 一次生成 → `+workbook-import`（图/合并/行高/色/02 区块全保留）→ 补富文本 VO（导入丢 rich_text，用 `scripts/feishu_payloads.py` 生成 `feishu_vo.json` 后 `+cells-set B7:<末列>9`，末列=1+N）→ A1/A2 左对齐补丁 → 回读 + `+float-image-list` 计数。
- **返工且链接不变**：不重新 import，用 `+cells-set --writes` 一次写多区域（模块/VO/A2/02 八列区块），`+styles-put` 一次提交样式，`+cols-resize`/`+rows-resize` 调尺寸，`+cells-merge` 合并标题；只改少量文案就只写对应格。
- 飞书行高列宽单位 px ≈ pt×1.33；`+cols-resize --widths '{"A":60,"C:E":120}'` 批量，`+rows-resize --heights '{"10":34,"12:31":"auto"}'`。

## 八、交付前必做：目视校验（不是可选）

数据层校验通过 ≠ 排版没毛病。读回的值、样式、`xl/media/` 图数、`rich_text` 全对，也可能满屏没字——两者是两件事，**必须都做**。

1. 本地（有 LibreOffice）：`soffice --headless --convert-to pdf --outdir <tmp> <xlsx>`，再用 pymupdf 把首页渲成 PNG，`Read` 亲眼看首屏。
   - **macOS 无 soffice 时**：用 `qlmanage -t -s 1800 -o <tmpdir> <xlsx>` 生成首屏 PNG 再 `Read`。注意 Quick Look 对 openpyxl 浮动图、富文本可能渲染空白（属渲染限制，不代表文件坏）；此时以 openpyxl 读回（`rich_text=True`）、`zipfile` 数 `xl/media/`、飞书 `+float-image-list` 计数为准，但标题/读法/表头/口播文字必须在 PNG 里可见。
2. 飞书：`+workbook-export --spreadsheet <token> --format xlsx` 导出后同样转 PDF/qlmanage 看首屏（导出会带「豆包AI生成」水印，忽略即可）。
3. 验收判据：首屏必须完整看到第 1 行标题、第 2 行读法的开头、第 4 行表头、第 7 行口播 A 的左半句；任何一行只剩色块没有字，一律按返工处理。
4. 排错顺序：先查合并范围 + 对齐方式（跨列居中把字推出视口），再查行高是否装得下、是否自动换行，最后才怀疑字体颜色与底色。

另外：给用户的「已完成」结论只能建立在第 3 条通过之后，不能拿 `+cells-get` 的取值当证据。

## 九、交付前机器自检（check_script.py）

写口播前先跑 `scripts/check_g1.py --skeleton framework_skeleton.json --shot-map shot_map.json`（G1 闸门：shot_map schema、镜01开场功能、重复组标注、替换风险、防编数字）。

成表后跑 `scripts/check_script.py --skeleton framework_skeleton.json --xlsx <成表.xlsx> [--vo vo3.py] [--strict] [--verbose]` 自动校验：
1. 03 表第 6 行模块与 skeleton 逐格 diff（硬错误）；
2. 三版口播非空、红标三版同组、`--vo` 红标 key 为原文子串；
3. A 版去标点字数 ÷ 语速（默认 6.6 字/s）与表内末镜时长偏差 >10% 告警；
4. 03 表浮动图数 == 镜数；
5. 口播行/公式条严格扫高危未证宣称词（道地产区、补血、调经、限量、库存不多、最低价、获认证等），01/04 说明表跳过否定/占位语境；`--strict` 时告警也失败；
6. **句式守卫**：镜01 开场功能与框架同型（机制型必须保留利益张力，否则 WARN）；`skeleton.repeat_groups` 同组镜在 A 版呼应重复节拍（否则 WARN）；`--verbose` 打印逐镜「框架 voice => A 版」对照。旧版 list skeleton 无 opening/repeat_groups 时降级提示重跑 extract。

机器检全绿后，再做五道闸语义自检（见 efficiency.md 第七节，含框架句式对齐）与本节目视。