<div align="center">
  <h1>liberal-arts-paper-writer</h1>

  <p>
    <strong>文科论文写作助手</strong><br>
    选题 → 文献综述 → 大纲 → 写作 → 润色 → Word 交付<br>
    <sub>真实文献 · 模板优先 · 分阶段交付</sub>
  </p>

  <p>
    <a href="./liberal-arts-paper-writer/references/citation_styles.md"><img src="https://img.shields.io/badge/GB%2FT%207714-2015-a6402f" alt="GB/T 7714-2015"></a>
    <a href="./liberal-arts-paper-writer/references/citation_styles.md"><img src="https://img.shields.io/badge/APA-7-a6402f" alt="APA 7"></a>
    <a href="./liberal-arts-paper-writer/references/citation_styles.md"><img src="https://img.shields.io/badge/MLA-9-a6402f" alt="MLA 9"></a>
    <a href="./liberal-arts-paper-writer/references/citation_styles.md"><img src="https://img.shields.io/badge/Chicago-Style-a6402f" alt="Chicago Style"></a>
    <a href="./requirements.txt"><img src="https://img.shields.io/badge/Python-3.8%2B-1f4e79" alt="Python 3.8+"></a>
    <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-2f6f4f" alt="License MIT"></a>
  </p>

  <p>
    <sub>适用于支持 <code>SKILL.md</code> 的 Agent（Claude Code、opencode 等）</sub>
  </p>

  <p>
    <a href="#示例">示例</a> ·
    <a href="#设计原则">设计原则</a> ·
    <a href="#能做什么">能力</a> ·
    <a href="#阶段路由">路由</a> ·
    <a href="#快速开始">快速开始</a> ·
    <a href="#常见问题">常见问题</a>
  </p>
</div>

面向文科与社科论文的 AI Skill，按请求进入对应阶段。

## 30 秒判断

| 适合 | 不适合 |
|---|---|
| 文科 / 社科论文、课程报告、调研报告、读书报告 | 理工科实验报告、代码文档、普通文案 |
| 真实文献核验、规范著录、模板排版 | 不核对来源、编造文献或数据 |
| 选题、综述、大纲、写作、润色按阶段推进 | 完全自动跑完、不需要中途确认 |

## 示例

> 我是教育学本科生，要写一篇关于「短视频对大学生注意力的影响」的课程论文，帮我拟 3 个选题并给出可用文献。

它会给出 3 个可操作的小题目，每个包含研究价值、难度评级和检索词；文献逐条标注「已核实 / 待核实」，查不到的字段留空或写「待补」，不补造作者、年份或 DOI。

润色任务则先改原文，再列必要说明。例如：

```diff
- 大家都知道，现在短视频特别火，大学生天天都在刷。
+ 短视频已成为大学生日常媒介使用的重要组成部分，其影响也引发了不同看法。
```

仓库附有 [示例 Word](./liberal-arts-paper-writer/示例论文_人工智能在教育中的应用研究.docx)，用于查看排版，正文论断与其余书目仍须逐条核验，不作为可直接引用的论文。新建文档默认 A4，12pt 正文首行缩进约 0.847cm（2 字符）；修改字号时自动重算，显式厘米值优先。作者与最后修改者设为 `user`，文档属性中的备注清空。

在仓库根目录执行以下命令可重新生成并覆盖该示例：

```bash
python liberal-arts-paper-writer/scripts/generate_paper_docx.py
```

载入学校模板时保留原纸张尺寸；`style=None` 时继承模板段落样式，作者、最后修改者与备注仍按上述规则设置。

## 设计原则

1. **按阶段交付，而不是一键黑盒。** 按请求交付当前阶段，不自动扩成全流程。
2. **文献是证据，不是装饰。** 每条记录区分「已核实 / 待核实」与「题录 / 摘要 / 全文」；查不到的字段写「待补」，不补造作者、年份或 DOI。
3. **模板优先，失败可降级。** 学校模板或你的最新指令优先；数据库受阻、字段缺失或无法生成 Word 时，交付检索式、Markdown 或明确的待补项，不静默编造。

> [!IMPORTANT]
> **不会做：**
>
> - 编造作者、题名、年份、DOI 或数据
> - 把题录当成已读全文
> - 擅自覆盖学校模板
> - 承诺查重或检测分数

## 能做什么

- **选题**：3–5 个可操作题目，含研究价值、难度、检索词与材料线索。
- **文献**：检索式、文献核验与证据分级、按主题组织的综述框架与述评。
- **大纲**：按论文类型或模板生成章节结构，标注字数与论证要点。
- **写作**：分章节草稿，论点、材料与引用一一对应。
- **润色**：按目标语体校准，去口语化、去模板腔，保留原意。
- **检查**：引用格式、参考文献完整性、常见格式错误。
- **Word**：生成 `.docx`，支持模板追加与样式覆盖。

## 阶段路由

```mermaid
flowchart LR
    R["你的请求"] --> A["选题"]
    R --> B["文献综述"]
    R --> C["大纲"]
    R --> D["写作"]
    R --> E["润色"]
    R --> F["Word"]
```

> [!NOTE]
> 技能按阶段路由；多个任务按必要依赖顺序完成，你需要哪一步，就触发哪一步。

## 快速开始

1. 把仓库中的 `liberal-arts-paper-writer/` 子目录（含 `SKILL.md`）放入你所使用工具的技能目录，或让 Agent 直接读取该目录。
2. 直接用自然语言提出需求：

```text
帮我为「短视频对大学生注意力的影响」拟 3 个课程论文选题
按 GB/T 7714 给这篇论文整理参考文献
把这段引言改得学术一点，保留原意
根据我给的模板生成 Word 文档
```

> [!TIP]
> 输入里已有的题目、字数、体例和材料会被直接复用，不需要重复交代。

## 常见问题

<details>
<summary><strong>会不会编造文献？</strong></summary>

不会。文献按「已核实 / 待核实」和「题录 / 摘要 / 全文」分级；查不到的字段写「待补」，不补造作者、年份或 DOI。

</details>

<details>
<summary><strong>支持哪些引用格式？</strong></summary>

默认 GB/T 7714-2015，也支持 APA 7、MLA 9、Chicago；学校模板或你的最新指令优先。

</details>

<details>
<summary><strong>能直接填学校模板的占位吗？</strong></summary>

自带生成器只支持空白文档生成和模板末尾追加，不替换占位、不更新目录域，也不处理复杂分节与页码；这些需要文档工具配合。

</details>

<details>
<summary><strong>没有 Python 能用吗？</strong></summary>

能。选题、写作、润色和引用规则不依赖 Python；只有生成 `.docx` 需要 Python 3.8+ 与 `python-docx`。

</details>

<details>
<summary><strong>能一次写完一整篇论文吗？</strong></summary>

可以。题目、篇幅和材料足够时会直接交付完整草稿；资料不足的部分会写成研究设计或标注待补，不用编造内容凑长度。

</details>

## 目录结构

<details>
<summary><strong>展开查看完整目录</strong></summary>

```text
liberal-arts-paper-writer/                  # 仓库根目录
├── README.md
├── LICENSE
├── requirements.txt                        # Word 生成依赖
├── darwin-runs/                            # 历次评测报告与成果卡片
└── liberal-arts-paper-writer/              # 技能本体（复制这一层）
    ├── SKILL.md                            # 流程、规则、检查点
    ├── test-prompts.json                   # 7 条评测用例
    ├── 示例论文_人工智能在教育中的应用研究.docx  # A4 版式示例
    ├── assets/
    │   ├── outline_template.md             # 大纲模板
    │   ├── review_template.md              # 文献综述模板
    │   └── real_references_examples.md     # 真实著录示例（仅体例参考）
    ├── references/
    │   ├── citation_styles.md              # APA/MLA/Chicago/GB/T 7714 规则
    │   ├── cnki_guide.md                   # 知网检索与文献核验
    │   └── paper_structure.md              # 各类论文结构说明
    └── scripts/
        └── generate_paper_docx.py          # Word 生成脚本
```

</details>

## 评测

[`test-prompts.json`](./liberal-arts-paper-writer/test-prompts.json) 包含 7 条测试 prompt，覆盖选题、综述、润色、模板解析、生成器能力核对和限定材料述评，可用于验证技能触发边界与输出质量。

## 依赖

| 能力 | 依赖 |
|---|---|
| 选题、写作、润色、引用规则 | 无额外依赖；纯文本任务可离线 |
| 外部文献核验 | 宿主提供只读检索或网页读取能力 |
| Word 生成 | Python 3.8+ 与 `python-docx` |

在仓库根目录执行：

```bash
pip install -r requirements.txt
```

如果只复制了技能目录，直接运行 `pip install python-docx` 即可。

## License

MIT License. 见 [LICENSE](./LICENSE)。

---

<p align="center"><sub>问题、建议或新的评测用例，欢迎提 Issue。</sub></p>
