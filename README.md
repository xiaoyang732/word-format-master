# 论文排版大师 (Word Format Master)

[![Version](https://img.shields.io/badge/Version-1.4.1-blue.svg)](SKILL.md)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)](requirements.txt)
[![Office](https://img.shields.io/badge/Office-Word%20%7C%20WPS%20%7C%20LibreOffice-D83B01.svg)](references/office-compatibility.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE.txt)

## 这是什么

**论文排版大师**是一个给 AI 助手（Claude Code、Cursor、Codex、Antigravity、OpenClaw 等）用的 Word（`.docx`）写作与自动排版技能。  
你只需用日常中文发一句话、附上学校模板或格式要求，AI 就会在本地自动完成排版与核验，再也不用自己在 Word 里折腾样式、自动编号、目录、三线表和分节页码。

---

## 核心功能

- **从零写论文 / 课程报告**：给学校模板、格式范文或文字要求（没有模板也能直接用内置论文 / 报告模板），根据你的主题或提纲直接生成排好版的 `.docx` 成稿。
- **修改已有初稿格式**：把写好的论文发给 AI，按规范整篇统一格式，或只改你指定的几项；**完整保留原文、公式和图片，并另存为新文件，绝不覆盖原稿**。
- **只检查不修改**：提交前对照模板做格式体检，直接输出中文问题清单，原文件一字不动。

---

## 三步快速上手

1. **接入技能**：将本项目放进你的 AI 助手技能目录，或直接把项目路径发给 AI，让它运行环境自检。
2. **用中文说明需求**（可直接复制下面任意一句）：

| 想做什么 | 直接对 AI 这样说 |
| :--- | :--- |
| **按学校模板从零写论文** | “按照 `D:/学校模板.docx` 和我的提纲，结合 `D:/实验记录.txt` 写一篇论文初稿并排好版。” |
| **用内置模板写课程报告** | “帮我写一份《数据库索引优化》课程报告，直接用内置模板，保存到 `D:/课程报告.docx`。” |
| **对照规范改已有论文** | “按照 `D:/学院格式规范.pdf` 调整 `D:/初稿.docx` 的格式，另存为 `D:/终稿.docx`。” |
| **只改其中几项格式** | “只把 `D:/初稿.docx` 的正文改成宋体小四、1.5 倍行距、首行缩进两字符，表格改成三线表。” |
| **交稿前只查不改** | “对照 `D:/学校模板.docx` 检查 `D:/初稿.docx` 有哪些格式问题，只列清单不要改文件。” |

3. **查收成品**：AI 会交付新 `.docx` 文档和一份中文核对表。打开文档（或以后修改文字）后，在 Word / WPS 中按 `Ctrl + A` 再按 `F9` 即可一键刷新目录和页码。

---

## 效果示例

> 指令：“对照 `D:/学院规范.pdf` 调整 `D:/初稿.docx` 的排版，另存为 `D:/终稿.docx`。”

- **成品文档（`D:/终稿.docx`）**：原文与图表零丢失，自动生成三级可跳转目录、原生章节与文献编号、三线表及正文独立计页页码。
- **配套中文核对表（节选）**：

| 模块 | 改前状态 | 改后结果 |
| :--- | :--- | :--- |
| 页面与页码 | 左右边距 3.18cm，全文连排页码 | A4，上下 2.54cm / 左右 2.50cm；正文第 1 章起第 1 页 |
| 摘要与关键词 | 等线 11pt、分号不统一 | 摘要黑体三号居中，正文宋体小四，关键词标签加粗 |
| 标题与目录 | 手打目录与章节序号、小标题错缩进 | 原生三级自动目录与多级编号，左对齐小标题首行无缩进 |
| 正文与三线表 | 单倍行距，普通网格表 | 宋体/TNR 小四 1.5 倍行距；表格转为三线表并防跨页断行 |

---

## 为什么好用

- **双源自动核对**：同时提供学校“文字要求”和“格式范文”时，自动两边比对，遇到矛盾会列出来请你拍板，不私自混搭。
- **原生自动编号与目录**：章节、图表题注、文献序号、目录和分节页码都用 Word 原生域生成，增删内容后一键顺延更新。
- **不改坏、不乱编**：改稿只调整版式，另存新文件；写稿时未知姓名/学号留空待填，文献严格双向核对引用，不捏造假文献。
- **离线也能运行**：无需 Microsoft Word 即可完成全部核心排版与结构检查；若本机装有 Word、WPS 或 LibreOffice，还会导出页面截图逐页核对版面。

---

## 常见问题

- **不懂代码、不会命令行能用吗？**  
  能用，所有命令都由 AI 在后台执行，你只需要用中文提需求并给出文件路径。
- **手头还没有学校模板怎么办？**  
  写学位论文可选用内置标准论文模板，写课程作业会自动用内置课程报告模板；以后拿到学校模板还能再套用重排。
- **老版 `.doc` / `.wps` 或 PDF 能直接用吗？**  
  需要修改的**待排版原稿**请先另存为 `.docx`；作为参考的**模板或要求文件**支持 `.docx`、`.dotx`、文字版 PDF 和文本（本机装有 Word/WPS 时也支持自动读取 `.doc` / `.wps` 模板）。
- **没有装 Microsoft Word 能用吗？**  
  可以。核心排版、自动编号和结构校验都不依赖 Word，只在需要“逐页截图复查”时才会调用本机的 Word、WPS 或 LibreOffice。

---

<details>
<summary>开发者与进阶文档（点击展开）</summary>

- 运行环境：Windows / macOS / Linux，Python 3.10+（依赖见 [requirements.txt](requirements.txt)），自检命令：`python scripts/format_cli.py doctor`
- 架构概览：自然语言 / 模板提取 (`profile`) → 规则合并消歧 (`template compile`) → 规划与写入 (`plan` / `apply`) → 属性回读与原生编号核验 (`verify` / `check_numbering`) → 渲染与视觉签收 (`render` / `summary.json`)
- 说明文档索引：
  - [SKILL.md](SKILL.md)：AI 执行路由与六条强制边界
  - [SECURITY.md](SECURITY.md)：原稿只读保护、隔离与哈希校验
  - [references/runtime-and-recovery.md](references/runtime-and-recovery.md)：环境自检、断点恢复与视觉验收
  - [references/thesis-generation.md](references/thesis-generation.md) · [references/report-generation.md](references/report-generation.md)：论文与课程报告生成细则
  - [references/template-engine.md](references/template-engine.md) · [references/direct-format-api.md](references/direct-format-api.md)：模板编译与局部修改接口
  - [references/office-compatibility.md](references/office-compatibility.md) · [references/architecture.md](references/architecture.md)：Office 兼容性与引擎架构

</details>

## 开源协议

本项目采用 [MIT License](LICENSE.txt) 开源。
