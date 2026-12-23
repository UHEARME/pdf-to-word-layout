<div align="center">

# PDF to Word Layout

**面向多栏学术与技术文档的高保真 PDF 转 Word（DOCX）转换与视觉验证工具**

*双栏版面识别与阅读顺序保持 · 数学公式与矢量图表自动保护 · 10 类主流期刊 LaTeX 模板适配 · Word / LibreOffice 自动视觉核验 · CLI 与 AI Agent Skill*

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](pyproject.toml)
[![CI](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml/badge.svg)](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml)
[![AI Agent Skill](https://img.shields.io/badge/AI_Agent_Skill-Claude%20%7C%20Codex%20%7C%20Antigravity-0F172A)](#ai-agent-skill-集成)

[English](README.md) · **简体中文**

</div>

---

## 项目简介

**PDF to Word Layout** 是一款完全在本地运行的 Python 命令行工具与 AI Agent Skill，专用于将**双栏学术论文、LaTeX 编译文稿及技术报告 PDF**高保真转换为可编辑的 Microsoft Word（`.docx`）文档。

针对多栏学术 PDF 在转换中常见的跨栏文本交错、Type-1 数学字形映射缺失、矢量图元拆分及两端对齐空格丢失等问题，工具将**版面预检、双模式转换（流式重排 / 双栏混合保真）、跨平台字体映射与 Word/LibreOffice 实际重渲验收**整合为一条可核验的本地工作流，全程不上传任何文档至第三方服务。

<p align="center">
  <img src="assets/before-after-comparison.png" alt="IEEE 双栏原 PDF 与转换后 Microsoft Word 渲染对比（像素保真度 98.13%）" width="100%"/>
  <em>端到端视觉验收结果：<strong>左图为 IEEE 双栏原 PDF</strong>，<strong>右图为转换后由 Microsoft Word 实渲导出的可编辑 DOCX</strong> —— 1:1 页数一致、像素保真度 98.13%、57 行正文可编辑，矢量图表与公式 <code>(1)</code> 保持完整。</em>
</p>

<p align="center">
  <img src="assets/qa-region-detection.png" alt="双栏中缝、可编辑正文与公式图表保护区自动识别可视化叠加图" width="76%"/>
  <em>可视化质检叠加图（<code>--debug-overlay</code>）：<strong>绿框</strong> = 重建为可编辑文本框的正文行，<strong>红框</strong> = 自动保护的矢量图表与数学公式区域，<strong>蓝虚线</strong> = 自动识别的双栏中缝位置。</em>
</p>

---

## 核心功能架构

| 阶段 | 命令 / 模块 | 通用用途与能力说明 |
| :--- | :--- | :--- |
| **1. 版面预检** | `pdf-to-word inspect`（`journal_profiles.py`） | 通过 X 轴投影密度检测单/双栏中缝，识别嵌入 LaTeX 与数学字体、纵横混合页尺寸、期刊模板类别及扫描件风险，并给出模式建议。 |
| **2. 双栏混合保真转换** | `pdf-to-word fixed`（`fixed_layout.py`） | 切分跨栏误合并文本行，按 `顶部跨栏 → 左栏 → 右栏 → 底部跨栏` 顺序重建可编辑正文；跨平台映射 35+ LaTeX 与中文字体并归一化连字；以 288–300 DPI 无损保留公式与矢量图表。 |
| **3. 流式重排转换** | `pdf-to-word convert`（`convert.py`） | 基于 `pdf2docx` 并内置内存级等样式 span 合并机制（`preserve_spacing`），解决 LaTeX 两端对齐空格丢失问题，适用于需要全文重排的单栏文档。 |
| **4. 集成视觉核验** | `pdf-to-word render` / `compare`（`render_word.py`） | 通过本机 Microsoft Word COM（Windows）或无头 LibreOffice（Linux/macOS）重新渲染生成的 DOCX，输出左右对比图、页数一致性与像素保真度评分。 |

---

## 支持的 10 类期刊与会议 LaTeX 模板

内置模板配置（`--profile auto | <id>`）覆盖科研出版最常见的双栏与技术文稿格式：

| 模板 ID | 期刊 / 会议 | LaTeX 文档类 | 版面与纸张 | 字体与版面适配 |
| :--- | :--- | :--- | :--- | :--- |
| `ieee` | IEEE Transactions / 会议 | `IEEEtran` | 双栏，US Letter | 映射 `NimbusRomNo9L` / `NewTX` → `Times New Roman`，保留跨栏摘要与 `Fig.` 图形 |
| `elsevier` | Elsevier 双栏期刊 | `cas-dc`、`elsarticle [5p]` | 双栏，A4 / 5p | 适配 `CMR` / `LMRoman` / `Charter` / `STIX` / `AdvOT`，保留框选摘要与页眉 |
| `springer` | Springer Nature | `sn-jnl`、`svjour3` | 双栏 / 单栏，A4/Letter | 映射 `TeXGyreTermes` / `MinionPro` / `MyriadPro`，保护底色摘要框 |
| `acm` | ACM 会议与期刊 | `acmart [sigconf]` | 双栏，US Letter | 映射 `LinLibertineT` / `LinBiolinumT`，自动保护首页左下角版权区 |
| `revtex` | APS / AIP 物理期刊 (`PRL`/`PRX`) | `revtex4-2 [reprint]` | 双栏，US Letter | 保护 `CMMI` / `CMSY` / `CMEX` / `MSAM` / `MSBM` 数学符号与 `widetext` 跨栏公式 |
| `cvpr` | CVPR / ICCV / ECCV | `cvpr.sty`、`iccv.sty` | 双栏，US Letter | 保持跨栏大图 `figure*` 与宽表 `table*` 周围的正确阅读顺序 |
| `icml` | ICML | `icml*.sty` | 双栏（0.25 英寸中缝） | 适配较宽中缝切分与算法框保护 |
| `acl` | ACL / EMNLP / NAACL | `acl.sty` | 双栏，A4（11pt） | 按 PDF 原始点尺寸分节保持 A4 版心 |
| `mdpi` | MDPI 期刊 | `mdpi.cls` | 左侧元数据边栏 + 右侧正文 | 映射 `URWPalladioL` / `Palatino`，隔离左侧元数据栏防止与正文交错 |
| `ctex` | 中文核心期刊（GB/T） | `ctexart` | 双栏，A4 | 映射 `FandolSong` / 宋体 / 黑体 / 楷体 / 仿宋，同步写入 `w:eastAsia` 与 CJK 字宽校准 |

完整模板参数矩阵见 [references/journal-templates.md](references/journal-templates.md)。

---

## 快速开始

### 安装

```bash
git clone https://github.com/UHEARME/pdf-to-word-layout.git
cd pdf-to-word-layout
pip install -e .
# Windows 平台可选安装 pywin32 以启用本机 Microsoft Word 视觉核验：
pip install pywin32
```

### 常用命令

```bash
# 1. 版面与字体预检
pdf-to-word inspect examples/ieee_two_column_demo.pdf

# 2. 智能路由转换（双栏/公式文档自动走混合保真模式，纯单栏走流式重排模式）
pdf-to-word auto paper.pdf outputs/paper.docx --debug-overlay outputs/qa_overlays

# 3. 显式调用双栏混合保真模式
pdf-to-word fixed paper.pdf outputs/paper.docx --profile ieee --pages 1-4 --dpi 300

# 4. 流式重排转换（适用于单栏文稿）
pdf-to-word convert report.pdf outputs/report.docx

# 5. 自动重渲并生成视觉核验对比图
pdf-to-word render outputs/paper.docx outputs/qa/rendered.pdf
pdf-to-word compare paper.pdf outputs/qa/rendered.pdf outputs/qa/compare_p1.png --page 1
```

### AI Agent Skill 集成

支持作为技能直接接入 **Google Antigravity**、**Claude Code**、**Codex** 与 **Cursor**：

```bash
# Antigravity
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.gemini/config/skills/pdf-to-word-layout

# Claude Code / Codex
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.claude/skills/pdf-to-word-layout
```

---

## 开源协议

本项目基于 **[MIT License](LICENSE)** 开源。
