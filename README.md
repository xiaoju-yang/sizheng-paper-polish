# sizheng-paper-polish

面向中文文科论文的润色 skill，重点服务高校思政类课程论文：思政、马原、毛概、习概、史纲、形势与政策，也适用于马克思主义理论、党史党建、文化研究方向。

## 它解决什么问题

市面上的论文润色工具默认英文理工科，对红课论文真正的失分点几乎没有覆盖：政治表述不规范、原著材料缺失、政策复述当论证、套壳结构。

而思政课的实际评分权重是 **材料 > 选题 >= 框架 >> 表达**。文字再漂亮，没有原著支撑、通篇政策复述，仍然是低分稿。

所以这个 skill 不先改句子，先判断稿件属于哪种状态：

- **可润色** —— 有材料有骨架，只是表达粗糙或术语不准
- **需补料** —— 结构尚可，但通篇二手转述、无原始文献
- **需重搭** —— 套壳结构，润色救不了，直说

## 三层流程

| 层 | 内容 | 例子 |
|---|---|---|
| 合规 | 领导人称谓、会议名称、理论概括数目、易混概念对、引号规则 | `习总书记` → `习近平总书记`；`根本制度` vs `根本政治制度`；`十四个坚持` vs `十三个坚持` |
| 学理 | 概念是否界定、材料是否贴住论点、是否原理与例子两张皮、结构是否递进 | 标出"此段为政策复述，缺少分析环节"，但不代写 |
| 表达 | 语病、空转评价、万能过渡、概念漂浮、AI 痕迹 | 删"具有重大意义"、拆"首先/其次/综上"、去三段式 |

前一层压倒后一层。**去 AI 味的禁区**：政治话语段落、定义句、引文、结论中的规范表述，一律不做"自然化"改写。

## 三条底线

1. 政治表述不得为了通顺或生动而改动。一个字都不能换。
2. 保真。不新增事实、数据、引文、页码；不把"可能"改成"必然"。
3. 不代写。可以改表达、调结构、指出缺什么，不生成论据与文献。

## 文件结构

```
SKILL.md                          # 主流程、底线、强度三档、输出格式、交付前自查
references/
  terminology.md                  # 政治表述与术语核对表
  discipline-notes.md             # 四门课的概念体系与常见学理问题
  citation-norms.md               # 经典著作、党的文献、来源质量分级
  style-patterns.md               # 14 类语病套话 + 中文 AI 痕迹特征
  docx-workflow.md                # .docx 读写流程与格式保留策略
scripts/
  polish_docx.py                  # 按段落读写 docx，保留格式
```

## 安装

复制到 skills 目录即可（ZCode / Claude Code 风格的 skill）：

```bash
git clone https://github.com/<your-name>/sizheng-paper-polish.git
cp -r sizheng-paper-polish ~/.zcode/skills/
# Windows: C:\Users\<用户名>\.zcode\skills\sizheng-paper-polish
```

调用方式：直接说"润色这篇论文""看看这篇思政论文"，或显式 `/sizheng-paper-polish`。

## 直接读写 Word

不必转成纯文本。脚本按段落做字符级 diff，只重建被改动的 run：

```bash
PY="$(command -v zcode-python || command -v python3)"
S="~/.zcode/skills/sizheng-paper-polish/scripts/polish_docx.py"

"$PY" "$S" extract 论文.docx              # 导出 论文.work.txt
# 编辑 论文.work.txt
"$PY" "$S" apply 论文.docx 论文.work.txt   # 写出 论文_polished.docx
"$PY" "$S" verify 论文_polished.docx 论文.work.txt
```

保留的东西：标题样式、加粗斜体、字体字号、页下注（含脚注编号标记）、图片、表格。
不碰的东西：段落样式、缩进、行距、对齐。
跳过并报告：含未接受修订标记或内容控件的段落。

依赖 `python-docx` 与 `lxml`。

## 边界

- 不判断作者身份，不承诺通过任何 AI 检测或查重。
- 不替用户完成作业的实质内容；改写幅度以"作者本人重读后仍认得出是自己写的"为界。
- 涉及党史、民族、宗教、港澳台、国际关系等议题，一律以权威原文为准。
- `references/terminology.md` 是高频核对项，不是权威文件；冲突时以人民出版社单行本、中国政府网、共产党员网、人民日报原文为准。

## License

MIT
