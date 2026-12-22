# Automatic Word：AI 语义识别 + 修订模式分步排版（Word / WPS）

在你**正开着的 Word 或 WPS** 里，先让 AI 认出每一段是什么（题目、各级标题、正文、图表题、参考文献、落款……）和每张表是什么（数据表还是封面信息栏），再按格式规范**一步一步**改。所有改动都是**修订**，可以逐条接受或拒绝；每一步是一个撤销单元（Ctrl+Z 整步回退）；每步还附一条批注，写明这一步改了什么。工具不会替你保存。

```
打开文档 → extract（读特征 + 规则预识别）→ AI 核对、改正角色 → plan → apply 第1步、第2步…（修订模式）→ check 复核格式 → lint 体检内容
```

## 安装

需要 Windows、已装好的 Word（WPS 尚未测试）和 Python 3。

```powershell
git clone https://github.com/myzhao0114-del/automatic-word.git
cd automatic-word
powershell -ExecutionPolicy Bypass -File .\install.ps1 auto
```

## 内置预设

| 预设 | 说明 |
|---|---|
| `gbt9704_gongwen` | 党政机关公文 GB/T 9704—2012：版心 37/35/28/26 mm，22 行；红头、标题小标宋二号；一级黑体、二级楷体、三级仿宋加粗；正文仿宋三号、固定 28 磅；页码“— 1 —”单页居右、双页居左；表格全框线 0.5 磅、表头黑体、表内仿宋小四（标准未规定表格，取常见做法） |
| `thesis_undergrad` | 本科毕业论文通用版：宋体小四、1.5 倍行距；章标题黑体三号居中、节黑体四号、条黑体小四；图表题五号；参考文献五号；**三线表**（顶线、底线 1.5 磅，表头下线 0.75 磅），表内宋体五号居中 |
| `sci_manuscript` | 英文 SCI 投稿稿通用版：Times New Roman 12 磅、双倍行距、连续行号；一级标题加粗、二级加粗斜体、三级斜体；“Figure 1.”“Table 1.”编号加粗、表题在上、三线表；参考文献悬挂缩进。不是某一家的官方模板，目标期刊有要求时以期刊为准 |
| `apa7` | APA 第 7 版：Letter 纸、四边 1 英寸、全文双倍行距、首行缩进 0.5 英寸、一级标题居中加粗、页码在页眉右上角 |

只和某个预设差几项时，写个小预设即可，例如某期刊要求 1.5 倍行距、不要行号：

```yaml
name: 某期刊
extends: sci_manuscript
page: {line_numbers: false}
roles:
  body: {line_spacing: 1.5}
```

学校或单位有自己的规范时，把规范原文给 AI，让它按 `spec-template` 写成新的 YAML 放进 `presets/`。预设可以 `inherit` 另一个角色再覆盖其中几项，字体可以写候选列表，如 `[仿宋_GB2312, 仿宋]`，会取本机装了的那个。

## 接入各家 AI

```
.\install.ps1                 装依赖，并列出本机有哪些 AI、接没接上
.\install.ps1 auto            接到本机检测到的全部
.\install.ps1 codex           只接 Codex（可选：codex claude workbuddy doubao antigravity gemini cursor trae kimi opencode claude-desktop）
.\install.ps1 codex -Remove   撤掉
```

技能用目录联接指向本目录，改一处处处生效；改别家的配置文件前先备份成 `.bak-automatic-word`。接好后重启那个软件或新开对话，直接说“把这篇按 SCI 投稿格式排一下”。

| 用法 | 适用 | 说明 |
|---|---|---|
| **技能 + MCP** | Codex、WorkBuddy | 技能告诉 AI 流程，MCP 负责操作 Word。Codex 的命令行在沙箱里连不上 Word，所以必须有 MCP；第一次调用时 Codex 会弹确认，点允许即可 |
| **技能** | Claude Code（含桌面版 Code 页）、豆包桌面版、Trae、Kimi、OpenCode | 豆包放在它的个人技能目录 `workspace\.user_skills`，里面只有说明和转发脚本；`SKILL.md` 改了之后重新运行 `.\install.ps1 doubao` |
| **MCP** | Antigravity、Gemini CLI、Cursor、Claude 桌面版聊天页，以及 Cherry Studio、VS Code 等（把 `install.ps1` 打印的配置粘进去） | 工具名以 `word_` 开头，共 15 个 |
| **命令行** | 任何能执行命令的 AI 助手 | `python scripts\agent_call.py -h` |
| **直连大模型 API** | 不用 AI 助手、直接调豆包 / DeepSeek / GPT / Gemini 等 | 设置 `AUTOWORD_API_BASE`、`AUTOWORD_API_KEY`、`AUTOWORD_MODEL`（OpenAI 兼容接口）后，运行 `agent_call.py llm-classify --paras paras.json` |
| **聊天软件** | 豆包网页版、ChatGPT 网页版等不能调用工具的 | `agent_call.py prompt --paras 文件` 生成提示词，粘给它；把回答存成文件，再用 `set-roles --set @文件` 导回 |

常见的 OpenAI 兼容地址：火山方舟（豆包）`https://ark.cn-beijing.volces.com/api/v3`；DeepSeek `https://api.deepseek.com/v1`；OpenAI `https://api.openai.com/v1`；Gemini `https://generativelanguage.googleapis.com/v1beta/openai`。

## 命令

```
detect                                   本机有 Word 还是 WPS、开着哪些文档
open <路径>                              打开文件
presets / spec-template                  预设列表 / 角色清单与预设写法
extract [--doc 名称]                     读特征并规则预识别（结果存到 AppData，输出里的 file 就是 paras 文件）
summary --paras paras.json [--all]       看识别结果
set-roles --paras paras.json --set "{\"12\":\"heading2\",\"30-35\":\"reference_item\"}"
set-tables --paras paras.json --set "{\"1\":\"skip\",\"2\":{\"header_rows\":2}}"   表格：跳过布局表 / 指定表头行数
annotate / clear-annotations             把识别结果以批注标进文档给人核对 / 删掉这些批注
plan  --paras paras.json --preset 预设 [--order document|kind]   document=从题目往下（默认），kind=按类别
apply --paras paras.json --preset 预设 [--steps 1 | 1,2 | all] [--mode style|direct] [--delay 秒] [--order document|kind] [--cursors]
check --paras paras.json --preset 预设
lint  --paras paras.json [--comment]     内容体检：图表编号与引用、文献引用、全角标点、单位空格等（只报告）
save [--as 新路径]                       只在你要求时保存
```

全局参数 `--app word|wps|auto` 用来指定软件。

## 实现要点

- **连接**：COM 晚绑定，Word 用 `Word.Application`，WPS 用 `KWPS.Application`（老版本是 `WPS.Application`），对象模型基本一致。WPS 不支持的属性会记进 `warnings` 并跳过。
- **进程隔离**：能找到所有 Word 进程里的文档。你正开着别的文档时，要排的文件在独立的 Word 进程里打开，Word 万一崩溃不会连累没保存的稿子（开发中遇到过一次 Word 自身堆损坏崩溃，原因未查明）。文件如果已经在你的 Word 里开着，就在原处改，排版前请先保存。
- **识别**：先用正则按编号体例预判（公文 一、/（一）/1./（1）；论文 第1章/1.1/1.1.1；图表题、参考文献区、附件、成文日期、版记等），给出把握度；再由 AI 结合上下文改正。清单段与标题的区分参考了 gbt9704-format 的规则。
- **顺序**：默认从题目开始，按文档从上到下一节一节排，每节里标题、正文、图、表按出现先后处理，Word 画面跟着往下滚；最后统一标点、页面、行号和页码。同一种格式只在第一次出现时写进批注，后面写“格式同前”。逻辑在 `autoword/order.py`。
- **改格式**：默认“样式模式”，为每个角色建一个样式（如“公文-一级标题”）并套用，再补设字体。这样修订干净（一段一条）、速度快，导航窗格和目录也能直接用。斜体、上下标、正文里的局部加粗都保留。
- **表格**：数据表 / 布局表的判断依据是：位置在题目之前，或者无边框又没有表题，就当布局表跳过。表题在表上方还是下方会单独识别；放错一侧时自动挪到规范要求的一侧（修订里显示为一处插入、一处删除，可整步撤销），挪完自动更新识别文件里的段号。三线表的中间线画在“表头下一行各格的上边线”上，所以带纵横合并格的表头也能画对。表头可设跨页重复，表格居中、撑满版心，单元格垂直居中。
- **连着排几个文件**：把路径一起发给 AI，说“依次打开排版，开始”。它一个一个做完，每个都选好格式、排版、复核、体检；窗口开在同一位置，全部留着不保存。
- **小表和标题**：15 行以内的表不拆到两页（`table.keep_together: false` 关掉），标题不单独留在页底。
- **图片**：独占一段的图片居中、去缩进、改单倍行距（固定行距会把图裁掉），和图题放在同一页，超出版心的等比缩小，不放大；独占一段的浮动图片先转成嵌入式。正文旁边文字绕排的图片不动，`check` 会列出来。预设里用 `figure` 改，可写 `width_mm` 统一图宽，写 `figure: false` 就不动图片。图片大小的改动 Word 不记修订，可整步撤销。
- **多鼠标效果**（`--cursors`；默认关，`settings --cursors on` 设成默认开）：标题、正文、图片、表格等各有一个带名字的彩色鼠标，停在各自下一处要改的地方，轮到谁谁就点下去、框住正在改的内容。只是画在 Word 上面的一层画面，不进文档，点得穿；排版仍是一处一处按顺序改，每处约多花 0.8 秒。移动方式参考了 [perfect-cursors](https://github.com/steveruizok/perfect-cursors)、[swarm-rebuild](https://github.com/JoelBastoneLopez/swarm-rebuild)、[build-crew](https://github.com/MartinGeltl21/build-crew) 的思路。录屏要录屏幕或区域，只录 Word 窗口录不到。
- **署名**：没开别的文档时，修订和批注的作者显示为 Automatic Word，排完恢复原来的用户名。Word 的用户名全机共用，所以还开着你自己的其他文档时不换（本工具刚打开、刚排过的不算），免得你同时在别处做的修订被记错名字。
- **速度**：Word 每次改格式都要重画修订气泡，很慢，所以排版期间先收起气泡，全部做完再显示；每一项改完才刷新一次画面；格式已经合规的项不重复写；建样式时先在字体、段落格式的副本上改好再整体赋回，只重排两次（3.3 秒→0.07 秒）。Word 正忙拒绝调用时会自动等待、重试。
- **安全**：`apply` 前用文字指纹核对段落，文档文字变了就拒绝执行；页面设置和页码不进修订，由撤销单元回退，批注里记有原值。

## 测试情况（2026-12-22，Word 16.0，本机）

- 真实英文论文副本（338 段、58 页、11 图、12 个公式、70 条文献）：识别约 8 秒，10 步排版 64 秒，219/219 段合规；图片、公式、上标、高亮保持原样。
- SCI 样例 33/33 段；公文样例 24/24 段；论文样例 24/24 段；表格全部合规，版面已目视核对。APA 样例已目视核对版面。
- Codex 实测：只说“按英文 SCI 投稿格式排版”，它自己找到技能、调用 9 个工具做完并复核，33/33 段合规。
- WorkBuddy、豆包、Antigravity 只写好了配置，没有在软件里实际跑过。
- 不需要 Word 的规则测试：`python tests/test_rules.py`；MCP 冒烟测试：`tests/test_mcp.py`。
- **WPS 未测**：本机没有装 WPS。
- **修订视图**：处理时切到“所有标记”视图，并先收起格式修订和批注气泡，做完最后一步再一起显示，中间画面不来回切换；做完后停在“所有标记”视图。“简单标记/无标记”视图下，Word 会把已删除未接受的段从段落里拿掉，段号和位置会错位。整段已删除的段识别为跳过。
- **已知限制**：公文版心 156 mm 内三号字实测每行排 27 字（国标写 28 字）；跨页“续表”不处理；公式不处理；图片只调位置和大小，不改内容；不套用出版社官方 Word 模板，也不做双栏；作者-年份引用、上标数字引用不核对；目录需排版后在 Word 里手动更新。

## 参考的开源项目（均 MIT）

- longaotiandedage/gongwen-format：GB/T 9704 参数与 19 条踩坑记录
- shuzhao1133/gbt9704-format：标题与序号规则、清单段判定
- mizzlelover/gongwen-gbt9704-skill：各平台技能目录
- yuhao-lab/thesis-format-toolkit：论文规则 YAML 写法
- HurleySk/word-mcp、ykarapazar/word-mcp-live：COM 连接运行中的 Word、撤销单元

以上仅供参考，本项目代码为重新编写。
