<div align="center">

# PDF to Word Layout · 双栏学术 PDF 高保真转 Word 工具

**专为双栏学术 LaTeX 论文打造的高保真 PDF 转可编辑 Word（DOCX）引擎**

*双栏防串行 · 自动保护 LaTeX 公式与矢量图表 · 内置 10 大顶刊/顶会模板画像 · Word / LibreOffice 自动视觉验收 · CLI + AI Agent Skill*

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](pyproject.toml)
[![CI](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml/badge.svg)](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml)
[![AI Agent Skill](https://img.shields.io/badge/AI_Agent_Skill-Claude%20%7C%20Codex%20%7C%20Antigravity-0F172A)](#作为-ai-agent-skill-安装)

[English](README.md) · **简体中文**

</div>

---

> **为什么普通 PDF 转 Word 工具一碰论文就翻车？**
> 当把 **IEEE、Elsevier、Springer Nature、ACM、APS REVTeX、CVPR/ICML/ACL、MDPI 或中文 CTeX 双栏论文 PDF** 转成 Word 时，常规转换器几乎必然出现四大灾难：① 左右双栏文字横向串行错乱；② `CMMI`/`CMSY`/`MSAM`/`MSBM` 数学公式变成乱码方框；③ Matplotlib/TikZ 矢量图炸成上千个碎图形；④ LaTeX 两端对齐空格丢失、连字（`fi`/`fl`）断裂。
>
> **PDF to Word Layout** 采用**“双栏版面预检 + 混合高保真重建 + Word 实际重渲验收”**架构：所有正文行在严格双栏阅读顺序下重建为可编辑 Word 文本框，复杂公式与矢量图自动锁定在 **288–300 DPI** 高清底图层，全程 100% 本地离线，绝不向第三方云端上传未发表手稿。

<p align="center">
  <img src="assets/before-after-comparison.png" alt="IEEE 双栏论文原 PDF 与转换后 Word 实渲对比（像素保真度 98.13%）" width="100%"/>
  <em>真实端到端对比：<strong>左图为 IEEE 双栏原 PDF</strong>，<strong>右图为转换后由 Microsoft Word 实渲导出的可编辑 DOCX</strong> —— 1:1 页数一致、像素保真度 98.13%、57 行正文可编辑、矢量柱状图与公式 <code>(1)</code> 零失真。</em>
</p>

<p align="center">
  <img src="assets/qa-region-detection.png" alt="自动双栏中缝、可编辑正文与公式图表保护区可视化叠加图" width="76%"/>
  <em>可视化质检叠加图（<code>--debug-overlay</code>）：<strong>绿框</strong> = 可编辑 Word 正文行，<strong>红框</strong> = 自动保护的矢量图表与数学公式，<strong>蓝虚线</strong> = 自动识别的双栏中缝。</em>
</p>

---

## 内置 10 大主流期刊 / 会议 LaTeX 模板适配

通过 `inspect` 或 `--profile auto` 自动识别版面与嵌入字体，覆盖科研投稿最常见的双栏模板：

| 模板 ID | 期刊 / 会议 | LaTeX 文档类 | 版面与纸张 | 针对性优化 |
| :--- | :--- | :--- | :--- | :--- |
| `ieee` | IEEE Transactions / 会议 | `IEEEtran` | 双栏，US Letter | 映射 `NimbusRomNo9L`/`NewTX` → `Times New Roman`，保护 `Fig.` 矢量图与跨栏摘要 |
| `elsevier` | Elsevier 双栏期刊 | `cas-dc`、`elsarticle [5p]` | 双栏，A4 / 5p | 兼容 `CMR`/`Charter`/`STIX`/`AdvOT`，保护框选摘要与页眉线条 |
| `springer` | Springer Nature | `sn-jnl`、`svjour3` | 双栏 / 单栏，A4/Letter | 识别灰底摘要区与 Times/Termes 字体，防脚注与正文碰撞 |
| `acm` | ACM 会议与期刊 | `acmart [sigconf]` | 双栏，US Letter | 映射 `LinLibertineT` 字体，自动保护首页左下角 ACM 版权条 |
| `revtex` | APS / AIP 物理期刊 (`PRL`/`PRX`) | `revtex4-2 [reprint]` | 双栏，US Letter | 强力守护密集 `CMMI`/`CMSY`/`MSAM`/`MSBM` 数学符号与 `widetext` 跨栏公式 |
| `cvpr` | CVPR / ICCV / ECCV | `cvpr.sty`、`iccv.sty` | 双栏，US Letter | 正确处理顶部跨栏大图 `figure*` 与基准宽表 `table*` 的阅读顺序 |
| `icml` | ICML | `icml*.sty` | 双栏（0.25 英寸中缝） | 适配宽中缝切分，保护算法伪代码框 |
| `acl` | ACL / EMNLP / NAACL | `acl.sty` | 双栏，A4（11pt） | 精确保留 A4 尺寸，避免被误裁为 Letter |
| `mdpi` | MDPI 期刊 | `mdpi.cls` | 左侧元数据边栏 + 右侧正文 | 映射 `URWPalladioL`/Palatino，自动保护左侧 4.6cm 元数据边栏防串行 |
| `ctex` | 中文核心期刊（中国科学/计算机学报等） | `ctexart`、GB/T | 双栏，A4 | 识别 `FandolSong`/宋体/黑体/楷体/仿宋，同步写入 `w:eastAsia` 与 CJK 字宽校准 |

详细模板技术矩阵见 [references/journal-templates.md](references/journal-templates.md)。

---

## 快速上手

### 安装

```bash
git clone https://github.com/UHEARME/pdf-to-word-layout.git
cd pdf-to-word-layout
pip install -e .
# Windows 如需调用本机 Microsoft Word 实渲质检：
pip install pywin32
```

### 常用命令

```bash
# 1. 预检 PDF（识别期刊模板、双栏中缝、LaTeX/数学字体、扫描件风险与模式建议）
pdf-to-word inspect examples/ieee_two_column_demo.pdf

# 2. 智能自动转换（双栏/多公式论文自动走混合保真模式，纯单栏走流畅重排模式）
pdf-to-word auto paper.pdf outputs/paper.docx --debug-overlay outputs/qa_overlays

# 3. 显式调用双栏混合保真模式（支持指定期刊画像、页码范围与 DPI）
pdf-to-word fixed paper.pdf outputs/paper.docx --profile ieee --pages 1-4 --dpi 300

# 4. 流畅重排模式（基于 pdf2docx + 内存级 LaTeX 空格修复，适合单栏文稿）
pdf-to-word convert report.pdf outputs/report.docx

# 5. 自动视觉验收：通过本机 Word 或 LibreOffice 重渲并输出左右对比图与保真度评分
pdf-to-word render outputs/paper.docx outputs/qa/rendered.pdf
pdf-to-word compare paper.pdf outputs/qa/rendered.pdf outputs/qa/compare_p1.png --page 1
```

### 作为 AI Agent Skill 安装

直接克隆到技能目录即可让 **Antigravity / Claude Code / Codex / Cursor** 自动调用：

```bash
# Antigravity
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.gemini/config/skills/pdf-to-word-layout

# Claude Code / Codex
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.claude/skills/pdf-to-word-layout
```

---

## 开源协议

本项目采用 **[MIT License](LICENSE)** 开源。如果它帮你拯救了一篇被导师要求交 Word 版的 LaTeX 双栏论文，欢迎点一个 **Star ⭐** 支持！
