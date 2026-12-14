# sizheng-paper-polish

面向中文文科论文的润色 skill，重点服务高校思政类课程论文：思政、马原、毛概、习概、史纲、形势与政策，也适用于马克思主义理论、党史党建、文化研究方向。

> **不想装任何东西？** 直接复制 [`prompts/general.md`](prompts/general.md) 里的提示词，粘到豆包 / Kimi / DeepSeek / ChatGPT 就能用。

## 一句话安装

把下面这句直接发给你正在用的智能体（ZCode / Claude Code / Codex / Cursor）：

> 从 https://github.com/xiaoju-yang/sizheng-paper-polish 安装这个 skill 到你的 skills 目录（ZCode 用 ~/.zcode/skills，Claude Code 用 ~/.claude/skills），装完读一遍 SKILL.md，告诉我怎么调用。

它会自己 clone、放到正确位置、读完规则。之后你说「润色这篇思政论文」就行。

## 它解决什么问题

市面上的论文润色工具默认英文理工科，对红课论文真正的失分点几乎没有覆盖：政治表述不规范、原著材料缺失、政策复述当论证、套壳结构。

而思政课的实际评分权重是 **材料 > 选题 >= 框架 >> 表达**。文字再漂亮，没有原著支撑、通篇政策复述，仍然是低分稿。

所以这个 skill 不先改句子，先判断稿件属于哪种状态：

- **可润色** —— 有材料有骨架，只是表达粗糙或术语不准
- **需补料** —— 结构尚可，但通篇二手转述、无原始文献
- **需重搭** —— 套壳结构，润色救不了，直说

## 三层润色 + 一道专检

| 层 | 内容 | 例子 |
|---|---|---|
| 合规 | 领导人称谓、会议名称、理论概括数目、易混概念对、引号规则 | `习总书记` → `习近平总书记`；`根本制度` vs `根本政治制度`；`十四个坚持` vs `十三个坚持` |
| 学理 | 概念是否界定、材料是否贴住论点、是否原理与例子两张皮、结构是否递进 | 标出"此段为政策复述，缺少分析环节"，但不代写 |
| 表达 | 语病、空转评价、万能过渡、概念漂浮、AI 痕迹 | 删"具有重大意义"、拆"首先/其次/综上"、去三段式 |
| 去 AI 味 | 定稿后单独走一遍，先计数再改，只动表达不动判断 | "不是X而是Y"、破折号连用、句尾拔高、强调虚词，超阈值才动手 |

前一层压倒后一层。去 AI 味排在最后：它清的是**模板化节奏和空转修辞**，不是正式度——红课论文的默认语体是调研报告，不是随笔。

**去 AI 味的禁区**：政治话语段落、定义句、引文、结论中的规范表述，一律不做"自然化"改写。详细阈值与保留清单见 [`references/de-ai-pass.md`](references/de-ai-pass.md)。

## 三条底线

1. 政治表述不得为了通顺或生动而改动。一个字都不能换。
2. 保真。不新增事实、数据、引文、页码；不把"可能"改成"必然"。
3. 不代写。可以改表达、调结构、指出缺什么，不生成论据与文献。

## 文件结构

```
SKILL.md                          # 主流程、底线、强度三档、输出格式、交付前自查
prompts/
  general.md                      # 通用版提示词（粘贴即用，含极简版）
references/
  terminology.md                  # 政治表述与术语核对表
  discipline-notes.md             # 四门课的概念体系与常见学理问题
  citation-norms.md               # 经典著作、党的文献、来源质量分级
  style-patterns.md               # 14 类语病套话 + 中文 AI 痕迹特征
  docx-workflow.md                # .docx 读写流程与格式保留策略
scripts/
  polish_docx.py                  # 按段落读写 docx，保留格式
```

## 三种用法，按你的工具选

### 用法一：粘贴提示词（最简单，任何 AI 都能用）

不需要装任何东西。打开 [`prompts/general.md`](prompts/general.md)，把里面的提示词整段复制，粘到豆包 / Kimi / DeepSeek / 通义 / ChatGPT / Claude，再粘你的论文正文。

嫌长就用该文件文末的「极简版」，三十行。

### 用法二：作为 Agent skill 安装（ZCode / Claude Code / Codex）

```bash
git clone https://github.com/xiaoju-yang/sizheng-paper-polish.git
cp -r sizheng-paper-polish ~/.zcode/skills/     # ZCode
cp -r sizheng-paper-polish ~/.claude/skills/    # Claude Code
```

Windows 对应 `C:\Users\<用户名>\.zcode\skills\`。装好后直接说"润色这篇思政论文"，或显式 `/sizheng-paper-polish` 调用。

### 用法三：只改 Word 文件（不换写作工具）

如果你只想在现有 Word 稿上改，用 `scripts/polish_docx.py` 就够了，不需要模型会自动加载 skill：

```bash
python3 scripts/polish_docx.py extract 论文.docx
# 用任意编辑器改 论文.work.txt
python3 scripts/polish_docx.py apply 论文.docx 论文.work.txt
python3 scripts/polish_docx.py verify 论文_polished.docx 论文.work.txt
```

详见 [`references/docx-workflow.md`](references/docx-workflow.md)。

不必把 Word 转成纯文本。脚本按段落做字符级 diff，只重建被改动的 run：

- 保留：标题样式、加粗斜体、字体字号、页下注（含脚注编号标记）、图片、表格
- 不碰：段落样式、缩进、行距、对齐
- 跳过并报告：含未接受修订标记或内容控件的段落

依赖 `python-docx` 与 `lxml`：`pip install python-docx lxml`

## 边界

- 不判断作者身份，不承诺通过任何 AI 检测或查重。
- 不替用户完成作业的实质内容；改写幅度以"作者本人重读后仍认得出是自己写的"为界。
- 涉及党史、民族、宗教、港澳台、国际关系等议题，一律以权威原文为准。
- `references/terminology.md` 是高频核对项，不是权威文件；冲突时以人民出版社单行本、中国政府网、共产党员网、人民日报原文为准。

## License

MIT
