<div align="center">

# NameCardGenerator

**把 PowerPoint 变成你的批量设计引擎。**
Turn PowerPoint templates into personalized designs at scale.

[![Windows](https://img.shields.io/badge/Platform-Windows-0078D4?logo=windows)](#运行环境)
[![Python](https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white)](#快速开始)
[![Version](https://img.shields.io/badge/Version-2.0-2563EB)](#功能亮点)
[![Stars](https://img.shields.io/github/stars/baize7815/NameCardGenerator?logo=github)](https://github.com/baize7815/NameCardGenerator/stargazers)

**PPT 模板 + Excel 名单 → 批量名片、工牌、海报、证书与印刷文件**

[中文](#项目简介) · [English](#english) · [使用说明](说明.txt) · [Issues](https://github.com/baize7815/NameCardGenerator/issues)

</div>

## 项目简介

给 100 位员工做工牌、给 200 位嘉宾做个人海报，还在复制 PPT、逐个替换姓名和照片？

NameCardGenerator 是 Windows 桌面端 PPT 模板批量图文生成工具。使用熟悉的 PowerPoint 或 WPS 制作一张模板，在表格中整理数据，程序即可批量生成个性化设计。既可保留可编辑的 PPTX，也可输出适合屏幕传播与印刷的图像和 PDF。

## 实际生成效果

以下为内置模板通过 Microsoft PowerPoint 实际渲染的演示结果。

| 商务名片 | 图文海报 / 工牌 |
| :---: | :---: |
| <img src="docs/business-card.png" width="440" alt="商务名片"> | <img src="docs/photo-poster.png" width="280" alt="带照片与简介的海报"> |

## 功能亮点

| 功能 | 说明 |
| --- | --- |
| 自定义 PPT 模板 | 任意页面尺寸；名片、工牌、海报、证书、邀请函、桌签 |
| 智能字段匹配 | XLSX / CSV / TSV；自动识别 `{{字段名}}`，支持组合图形、表格、多行文本 |
| 保留设计样式 | 尽量保留字体、颜色、字号、段落格式和图层结构 |
| 动态图片 | 本地路径或 URL；居中裁切、完整显示、拉伸 |
| 动态二维码 | 链接、文本二维码及 vCard 电子名片码 |
| 字体预检 | 提示缺失字体、生僻字缺字风险 |
| 单张预览 | 批量生成前检查实际渲染结果 |
| 多格式输出 | PPTX、PNG、JPG、PDF；96 / 150 / 300 / 600 DPI；A4 裁切线拼版 |
| 双渲染引擎 | PowerPoint / WPS 自动检测；支持仅生成 PPTX 模式 |

## 快速开始

### 运行环境

- Windows；Python 3.12（当前开发环境）
- PNG、JPG、PDF 及真实渲染预览需要本机安装支持 COM 自动化的 PowerPoint 或 WPS 演示
- 仅生成 PPTX 不需要安装上述 Office 软件；读取表格不需要 Excel

```powershell
git clone https://github.com/baize7815/NameCardGenerator.git
cd NameCardGenerator
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe card_generator.py
```

软件内可一键生成并加载示例模板；仓库附带两套示例 PPTX、示例名单与头像。

## 三步生成

1. 在 PPT 第一页设计版式，用双花括号标记动态字段。
2. 准备名单：表格首行是字段名称，每行对应一份设计。
3. 选择模板和名单，检查字段映射，选择引擎、清晰度与格式，再批量生成。

```text
{{姓名}}
{{职位}}
{{公司}} · {{部门}}
{{图片:照片}}
{{二维码:主页链接}}
```

图片占位符可使用形状内文字，或图片的替代文字 / 选择窗格名称。印刷常用 300 DPI；最终效果取决于模板、原始图片、字体和印厂要求。

## 技术架构

```text
PPTX 模板 + XLSX / CSV / TSV
            │
      字段扫描与数据匹配
            │
      文本 / 图片 / 二维码合成
            │
         多页 PPTX
            ├── 保存可编辑 PPTX
            └── PowerPoint / WPS 渲染
                  └── PNG / JPG / PDF / A4 拼版
```

| 文件 | 职责 |
| --- | --- |
| `card_generator.py` | Tkinter 界面、配置、预览及任务调度 |
| `core_engine.py` | 表格解析、占位符替换、图像适配、二维码、PPTX 生成及 COM 渲染 |
| `font_checker.py` | 字体及字符覆盖率预检 |
| `sample_assets.py` | 生成示例模板、名单及头像 |
| `build.py` / `setup.iss` | PyInstaller 打包和 Inno Setup 安装程序配置 |

核心依赖：Python、Tkinter、python-pptx、openpyxl、Pillow、qrcode、pywin32。

## 构建 Windows 可执行文件

```powershell
python -m pip install -r requirements.txt pyinstaller
python build.py
```

构建脚本会重新生成 `build/`、`dist/` 和 `发布版本/`，请先备份其中需要保留的文件。

## 隐私与使用提示

模板和名单在本地读取处理；如使用网络图片 URL，程序会请求相应地址。请勿将真实员工名单、联系方式、照片或内部模板提交至公开仓库。

## English

NameCardGenerator is a Windows desktop batch design generator for PowerPoint templates. Create one slide, connect a spreadsheet, and generate personalized business cards, badges, posters, certificates and invitations.

- **Template-driven:** named placeholders such as `{{Name}}`, `{{image:Photo}}` and `{{qr:Website}}`.
- **Data-driven:** XLSX, CSV and TSV import without Excel.
- **Design-aware:** text replacement, multiline paragraphs, tables, grouped shapes, images and QR/vCard codes.
- **Production-friendly:** editable PPTX, PNG/JPG/PDF, DPI controls and A4 imposition with crop marks.
- **Preview and checks:** inspect records and detect missing fonts or glyphs before batch processing.

### Getting started

```powershell
git clone https://github.com/baize7815/NameCardGenerator.git
cd NameCardGenerator
python -m pip install -r requirements.txt
python card_generator.py
```

Windows and Python 3.12 are recommended. PowerPoint or WPS with COM support is required for rendered image/PDF output. PPTX-only generation does not require either Office suite. Bundled examples and a Chinese-language desktop UI are available.

## 支持项目 / Support

如果这个工具帮你省下重复修改 PPT 的时间，欢迎点一个 Star ⭐。

欢迎通过 [Issues](https://github.com/baize7815/NameCardGenerator/issues) 分享使用场景、提出建议或报告问题。反馈时请使用脱敏模板及最小复现数据。

If this tool saves you time, consider starring the repository or sharing feedback through Issues.
