# liberal-arts-paper-writer

面向文科论文写作的 AI Skill，覆盖从选题到成稿的全流程：选题建议、文献综述、大纲构建、正文草稿、润色改写、引用格式检查，以及 Word 文档生成。

技能以 `SKILL.md` 为核心，遵循通用 Skill 目录规范，可被支持该规范的 AI Agent 或工具加载。

## 功能

| 阶段 | 能力 |
|---|---|
| 选题 | 结合专业方向生成可选题目，评估研究价值、难度与可操作性 |
| 文献 | 检索式构建、文献真伪核验、GB/T 7714 / APA / MLA / Chicago 著录 |
| 大纲 | 按论文类型输出章节结构，标注字数分配与论证要点 |
| 写作 | 分章节草稿、论点展开、材料与论断对应 |
| 润色 | 去口语化、去模板腔、逻辑与措辞修改 |
| 检查 | 引用格式、参考文献完整性、常见格式错误 |
| 交付 | 基于 python-docx 生成 `.docx`，支持自定义模板与样式覆盖 |

## 目录结构

```
liberal-arts-paper-writer/
├── SKILL.md                        # 技能主文件：流程、规则、检查点
├── test-prompts.json               # 7 条评测用例
├── assets/
│   ├── outline_template.md         # 大纲模板
│   ├── review_template.md          # 文献综述模板
│   └── real_references_examples.md # 真实著录示例（仅体例参考）
├── references/
│   ├── citation_styles.md          # APA/MLA/Chicago/GB-T 7714 规则
│   ├── cnki_guide.md               # 知网检索与文献核验
│   └── paper_structure.md          # 各类论文结构说明
└── scripts/
    └── generate_paper_docx.py      # Word 生成脚本
```

## 使用方式

1. 将 `liberal-arts-paper-writer/` 整个目录放入你所使用工具的技能目录，或让 Agent 直接读取该目录。
2. 用自然语言提出需求即可，例如：
   - 「帮我为『短视频对大学生注意力的影响』拟 3 个课程论文选题」
   - 「按 GB/T 7714 给这篇论文整理参考文献」
   - 「把这段文字改得不那么口语化」
   - 「根据这个模板生成 Word 文档」

技能内部按阶段路由，不会自动跑完全流程；需要哪一步就触发哪一步。

## 依赖

- 核心功能（选题、写作、润色、引用规则）：无额外依赖
- Word 生成：Python 3.8+ 与 `python-docx`

```bash
pip install -r requirements.txt
```

## 评测用例

`test-prompts.json` 包含 7 条测试 prompt 与预期行为，可用于验证技能触发边界和输出质量。

## 设计原则

- 不编造文献、作者、DOI 或数据；无法核验的字段留空或标注待补
- 不把题录当成全文，不把搜索摘要当成已读证据
- 模板与用户要求优先，冲突时先确认
- 降级路径明确：无法联网时交付检索式，无法生成 Word 时交付 Markdown

## 许可证

MIT
