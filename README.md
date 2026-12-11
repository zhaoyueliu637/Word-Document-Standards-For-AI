# Word Document Standards for AI

给 AI Agent 使用的 Word 排版技能。生成、转换或统一排版 `.docx` 时，中文正文默认用宋体，中文标题默认用黑体，其它可覆盖的字符用 Times New Roman。文档文字默认纯黑（`#000000`），用字号、粗体、留白和层级区分内容。

## 安装与使用

1. 下载或克隆本仓库，找到 [word-document-standards 技能目录](.agents/skills/word-document-standards)。
2. 在 Codex 中打开本仓库，或把完整技能目录复制到目标项目的 `.agents/skills/` 下。需要跨项目使用时，复制到用户主目录的 `.agents/skills/` 下。其他支持 Agent Skills 的工具按各自的安装方式导入完整目录。[Codex 技能文档](https://learn.chatgpt.com/docs/build-skills) · [Agent Skills 规范](https://agentskills.io/specification)
3. 在任务里指定技能和交付要求。没有技能加载功能的 Agent 可以直接读取 [`SKILL.md`](.agents/skills/word-document-standards/SKILL.md)。编辑 Word 样式或用代码生成 Word 时，同时提供 [Word 实现参考](.agents/skills/word-document-standards/references/word-implementation.md)。

```text
使用 $word-document-standards，把这份材料整理成一份可编辑的 Word 报告。
保留原有数据和链接，按通用报告版式排版，并检查最终 .docx。
```

```text
使用 $word-document-standards，按我提供的学校模板生成 .docx。
字体、字号、页边距及标题编号以模板规定为准，其余格式按技能默认值处理。
```

## 默认版式

通用报告采用 A4 纵向、四边 2.54 cm、正文 12 磅、1.5 倍行距，中文为主的正文段落首行缩进 2 字符。字号、表格、题注、页码和交付检查的完整规则见 [技能入口](.agents/skills/word-document-standards/SKILL.md)。提供单位模板、投稿规范或单次排版要求即可覆盖对应默认值。局部修订已有文档时，沿用该文档的排版和结构。

新建文档的作者、主题、备注等可选属性默认留空。Agent 在交付前应检查生成工具自动带入的占位属性、生成器标识和水印。

## 许可证

本仓库中的技能文件、文档和示例代码采用 [MIT 许可证](LICENSE)。仅使用本技能为自己的 Word 文档排版时，无需在文档正文或属性中加入许可证或项目署名。
