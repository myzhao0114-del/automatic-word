---
name: automatic-word
description: 在用户打开的 Word 或 WPS 里，按格式规范自动改格式：英文 SCI/期刊投稿稿（双倍行距、行号、Figure/Table 题注、悬挂缩进）、APA 7、党政公文 GB/T 9704、本科毕业论文、学校/单位/期刊自定规范。先识别每段是标题、各级小标题、作者单位、正文、图表题、公式、参考文献、落款等，并识别表格（排成三线表或网格表），再在修订模式下一步一步改，用户在 Word 里看着改、可逐条接受或拒绝、可整步撤销；还能体检图表编号与引用、参考文献引用、全角标点。用户说“改格式”“排版”“调格式”“SCI 排版”“英文论文排版”“按期刊格式”“投稿格式”“APA 格式”“按公文格式”“毕业论文格式”“三线表”“Word 排版”“WPS 排版”，或 format my manuscript / journal formatting 时使用。必须通过本技能的 word_* MCP 工具或 scripts/agent_call.py 在用户的 Word/WPS 里执行，不要自己用 python-docx 另写脚本改文件。
---

# Automatic Word：语义识别 + 修订模式分步排版

工具在用户正开着的 Word/WPS 里操作（Windows，COM 接口）。改动都是修订，每一步合成一个撤销单元，并附一条批注说明本步做了什么。**不会自动保存**，用户确认后自己保存。

## 运行方式

**有 `word_*` 这组 MCP 工具（服务名 automatic-word）就优先用它**，它和下面的命令一一对应：`word_open`、`word_extract`、`word_set_roles`、`word_set_tables`、`word_plan`、`word_apply`、`word_check`、`word_lint`……。Codex 等带沙箱的工具，命令行在沙箱里连不上用户的 Word，必须走 MCP。

没有 MCP 工具时，在本技能目录下执行：

```
python scripts\agent_call.py <命令> [参数]
```

当前 python 缺依赖时，脚本会自动改用本技能的 `.venv` 运行；`.venv` 也没有时，提示用户先运行 `install.ps1`。所有命令都输出 JSON；出错时有 `error` 字段。识别结果文件（下面的 `paras.json`）不用指定位置，`extract` 会自动放到本机 AppData，输出里的 `file` 就是路径，后面各步都用它。

## 工作流程

1. **确认对象**：`detect` 看开着哪些文档。用户给的是文件路径就 `open <路径>`；用户正开着别的文档时，它会在独立的 Word 进程里打开，两边互不影响。开着多个文档时，后面都用 `--doc <名字或路径>` 指明，拿不准就问用户改哪个。
2. **确认规范**：`presets` 列出内置预设：
   - `gbt9704_gongwen`：党政机关公文（GB/T 9704—2012）
   - `thesis_undergrad`：本科毕业论文（通用）
   - `sci_manuscript`：英文 SCI 投稿稿（通用：Times New Roman 12 磅、双倍行距、连续行号、三线表、悬挂缩进）
   - `apa7`：APA 第 7 版

   目标期刊有自己的 Guide for Authors 时，先读原文，再写一个小预设：第一行 `extends: sci_manuscript`，下面只写不同的几项。要用出版社官方 Word 模板（MDPI、IEEE 双栏等）的，让用户在模板里写，本工具不套模板。

   用户有自己学校或单位的规范（PDF/Word/图片/文字）时，先读规范原文，再 `spec-template` 看角色和写法，把规范逐条写成新预设 YAML，存到 `presets/`（与某个内置预设接近时用 `extends: <预设名>` 打底）。规范没写的项不要编。写完先给用户过目。
3. **提取 + 预识别**：`extract [--doc 文档名]`。输出里的 `review_rows` 每行是：段号、角色、把握、文字；后面还有表格清单，每行是：表号、角色（data 数据表 / skip 跳过）、行列数、是否有合并格、表头行数、表题位置、首格文字。
4. **语义识别（你的核心工作）**：逐行核对角色。重点看把握为 `mid`/`low` 的行，以及上下文是否连贯：
   - 编号体例是否前后一致：公文是 一、→（一）→ 1. →（1）；论文是 第1章 → 1.1 → 1.1.1
   - “1.加强领导。要……”这种与正文连排的段落用 `body_lead`；“1.《××法》”这种依据清单用 `list_item`
   - 英文论文：一级用 `heading1`（不用 `chapter`），1.1 用 `heading2`；作者行 `author`、单位 `affiliation`、通讯作者 `correspondence`；Data availability、Funding、CRediT、Declaration of competing interest 等标题用 `backmatter_heading`；“Figure 1 shows…”开头的是正文，不是图题；没有编号的二、三级标题靠上下文判断层级
   - 封面、声明页、目录页里的内容用 `cover` 或 `skip`；参考文献条目用 `reference_item`
   - 看全文可用 `summary --paras <paras.json> --all`

   用 `set-roles --paras <paras.json> --set "{\"12\":\"heading2\",\"30-35\":\"reference_item\"}"` 改正。识别有疑问的段，问用户。
   - 表格：封面信息栏、签字栏这类布局表应为 `skip`。表头不止一行时（首行有横向合并格、第二行是小标题），要指定 `header_rows`。表头行数决定三线表中间那条线的位置、跨页重复哪几行。用 `set-tables --paras <paras.json> --set "{\"1\":\"skip\",\"2\":{\"header_rows\":2}}"` 改。
   需要时用 `annotate --paras <paras.json>` 把识别结果作为批注标进文档，请用户在 Word 里核对；核对完用 `clear-annotations` 删掉这些批注。
5. **计划**：`plan --paras <paras.json> --preset <预设>`，把分步计划用几句话告诉用户。顺序默认是**从题目开始，按文档从上到下一节一节排**：题目作者 → 摘要 → 第一节（标题、正文、图、表按出现先后）→ …… → 参考文献 → 最后统一标点、页面、行号、页码。按这个顺序做，不要自己跳着挑步骤。用户想按类别排（先全文标题、再全文正文）时，`plan` 和 `apply` 都加 `--order kind`。
6. **分步执行**：`apply --paras <paras.json> --preset <预设> --steps 1`，然后 `--steps 2`……按 1、2、3 的顺序做（格式修订和批注气泡先收起，做完最后一步才一起显示，免得画面来回闪；用户中途喊停或想先看修订，就调用 `check`，它会显示出来），每步做完告诉用户排完了哪一节、改了什么，用户想一口气做完时用 `--steps all`。
   - 默认 `--mode style`：每个角色建一个样式（如“公文-一级标题”）并套用，速度快，导航窗格和目录可直接用；`--mode direct` 则逐项直接设格式。
   - 斜体、上下标、正文里的局部加粗不会被清掉（预设里正文没写 bold 时）。
7. **复核**：`check --paras <paras.json> --preset <预设>`。仍有问题的段，先看是不是识别错了：识别错就 `set-roles` 后对该步重跑 `apply`，否则如实告诉用户。`table_issues` 会列出表格的问题，如线型不对、表题位置不对、没有表题。表题放错一侧时，表格那一步会在修订模式下自动挪过去：目标处插入一份，原处记为删除。挪动后段号会变，`apply` 会自动更新识别文件，不用重新 extract。挪不了的表（比如表格上方没有段落）会列在 `captions_not_moved`，告诉用户。
   `figure_issues` 列出没动的图片（正文旁文字绕排的）和仍超宽的图片，告诉用户手动确认。
8. **体检**：`lint --paras <paras.json>`。只报告不改字：图表重号/跳号/正文没引用、引用了不存在的图表或文献、英文里的全角标点和残留中文、数字与单位间缺空格、Fig./Figure 混用等。把要紧的几条告诉用户；用户想在文档里看就加 `--comment` 标成批注。要改文字须先问用户。
9. **收尾**：提醒用户在“审阅”里接受或拒绝修订，然后保存。只有用户明确要求时才执行 `save`（`--as` 另存为）。

## 注意
- 图片：只含图片的段落识别为 `figure`，会居中、去缩进、超出版心等比缩小、与图题同页；图片大小不进修订。用户要统一图宽时，在预设的 `figure` 里写 `width_mm`；不想动图片写 `figure: false`。
- 多鼠标效果：用户说“开多鼠标效果”“多鼠标集群”或要录演示视频时，`apply` 加 `--cursors`（MCP 传 `cursors=true`），并且一次做完、不要一步一步调。平时不开，会慢一些。它只是画面效果，不要对用户说成多个 AI 同时在改。
- 署名：`apply` 返回的 `author` 是修订作者。还开着别的文档时会用用户自己的名字；用户想显示 Automatic Word，就请他先关掉其他 Word 文档。

- 文档在 `extract` 之后被人改过文字时，`apply` 会拒绝执行并提示重新 `extract`。只改格式、加批注都不影响。
- 页面设置（页边距、网格）、页码、表格边框和宽度不进修订，靠该步的撤销单元回退。批注里写了原值。
- SCI/APA 预设的“西文标点字体”一步，把按宋体显示的弯引号、破折号、±、希腊字母换成西文字体。字符不变，所以不进修订。
- 行号、页码也不进修订。页眉页脚里已有文字（刊名等）时，页码加在后面，不覆盖原文。
- 本机没装的字体（如方正小标宋简体、仿宋_GB2312）会出现在 `warnings` 里：文档仍写该字体名，在装了这个字体的电脑上会正常显示。预设里给了候选列表时，会自动取本机装了的那个。
- Word 365 登录了账号时，修订和批注的作者是账号名。
- 不支持的属性（多见于 WPS）会记在 `warnings` 里，并跳过、不中断。
