# PaperFlow

> 一个本地优先、无需 API Key 即可运行的 Word 论文格式工作流。

PaperFlow 接收一份待排版论文和一份已经设置好 Word 命名样式的 `.docx` 模板，自动迁移页面设置与样式、识别论文结构、执行基础文本检查，并输出排版后的论文和处理报告。

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.115%2B-009688?logo=fastapi&logoColor=white)
![DOCX](https://img.shields.io/badge/Format-DOCX-2B579A?logo=microsoftword&logoColor=white)
![Local First](https://img.shields.io/badge/Mode-Local%20First-1D5B45)

## 项目亮点

- **模板驱动排版**：以用户上传的 Word 模板为格式标准，不写死某个学校或期刊规范。
- **确定性工作流**：排版由代码执行，结果稳定、可重复，不依赖大模型随机输出。
- **真正覆盖原格式**：清理会覆盖模板的直接字体、字号、颜色、行距、缩进和段首 Tab。
- **页面与样式迁移**：迁移纸张、方向、页边距、页眉页脚距离及常用 Word 样式。
- **页眉页脚支持**：可安全迁移纯文本和字段型页眉页脚，例如页码字段。
- **本地文本检查**：检查连续空格、长段落、长句、口语表达和中英文标点混用。
- **双结果下载**：生成排版后的论文以及包含处理摘要和问题清单的 Word 报告。
- **隐私优先**：默认不调用外部服务，上传文件和结果只保存在本机。
- **API 扩展入口**：预留 OpenAI 兼容 API 的 Base URL、模型、Key 与连接测试位置。
- **完整网页界面**：支持文件拖放、处理进度、结果统计、问题列表和一键下载。

## 工作流程

```mermaid
flowchart LR
    A[上传待排版论文] --> C[文件校验]
    B[上传 Word 格式模板] --> C
    C --> D[识别标题与正文]
    D --> E[迁移页面和命名样式]
    E --> F[清除冲突的直接格式]
    F --> G[本地文本检查]
    G --> H[排版后论文]
    G --> I[处理报告]
```

## 技术架构

PaperFlow 不是多 Agent 系统，而是一条受控的文档处理工作流。

```text
PaperFlow
├── frontend/
│   ├── index.html       # 上传、进度、结果和 API 配置界面
│   ├── styles.css       # 响应式视觉样式
│   └── app.js           # 上传、处理、下载及配置交互
├── backend/
│   ├── main.py          # FastAPI、文件存储、下载和 API 配置
│   ├── workflow.py      # DOCX 结构识别、格式迁移和规则检查
│   └── storage/         # 运行时上传文件与输出（Git 默认忽略）
├── examples/            # 可直接测试的 Word 格式模板
├── requirements.txt
└── start.ps1
```

后端使用 FastAPI 提供接口并托管静态前端，启动时只需要一个服务。Word 处理基于 `python-docx` 和必要的 OOXML 操作。

## 快速开始

### 环境要求

- Python 3.10 或更高版本
- Windows、macOS 或 Linux
- 建议使用 Microsoft Word 或 LibreOffice 查看结果

### 1. 克隆项目

```bash
git clone https://github.com/YOUR_NAME/PaperFlow.git
cd PaperFlow
```

### 2. 创建虚拟环境

Windows PowerShell：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

macOS / Linux：

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. 安装依赖

```bash
python -m pip install -r requirements.txt
```

### 4. 启动服务

```bash
python -m uvicorn backend.main:app --host 127.0.0.1 --port 8001
```

Windows 用户也可以运行：

```powershell
.\start.ps1
```

浏览器打开：<http://127.0.0.1:8001>

API 文档：<http://127.0.0.1:8001/docs>

## 使用方法

1. 准备一份待排版的 `.docx` 论文。
2. 准备一份已设置 Word 命名样式的 `.docx` 格式模板。
3. 在网页中分别上传论文和模板。
4. 点击“开始检查并排版”。
5. 下载“排版后论文”和“处理报告”。

`examples/` 中提供了一份中文论文测试模板，可以直接用于体验。

## Word 模板要求

模板应通过 Word 的“样式”功能定义格式，而不是只在示例文字上手工设置字体。

| Word 样式 | 用途 | 建议配置 |
|---|---|---|
| `Title` | 论文主标题 | 字体、字号、加粗、居中、段前段后 |
| `Subtitle` | 副标题和封面信息 | 字体、字号、颜色、居中 |
| `Heading 1` | 一级标题 | 字体、字号、间距、与下段同页 |
| `Heading 2` | 二级标题 | 字体、字号、间距 |
| `Heading 3` | 三级标题 | 字体、字号、间距 |
| `Normal` | 正文 | 中英文字体、字号、行距、首行缩进、对齐 |
| `Caption` | 图表题注 | 字体、字号、居中、与下段同页 |
| `Table Grid` | 表格 | 字体、字号、边框与单元格样式 |
| `List Paragraph` | 列表 | 列表缩进和段落间距 |

当前结构识别支持论文首个非空段落、原有 `Heading 1/2/3` 样式，以及 `第一章`、`1.1`、`1.1.1`、`一、`、`（一）` 等常见编号形式。

## 格式迁移范围

当前版本迁移：

- 页面尺寸与方向；
- 上、下、左、右页边距；
- 页眉、页脚距离；
- `Title`、`Subtitle`、`Heading 1/2/3`、`Normal`、`Caption`、`Table Grid`、`List Paragraph`；
- 不包含图片或外部链接的页眉页脚；
- 页码等 Word 字段。

为保证模板样式生效，处理时会移除论文段落中冲突的直接字体、字号、颜色、行距、缩进和段首 Tab。正文中的加粗与斜体语义会尽量保留。

## 本地检查规则

无需 API Key 即可检查连续空格、超过 500 字符的长段落、超过 120 字符的长句、常见口语化表达，以及中文语境中的英文标点。这些规则仅用于辅助发现明显问题，不能替代学校规范检查、专业编辑或学术审稿。

## API 接入位置

网页底部提供 OpenAI 兼容接口的 Base URL、模型名称、API Key、启用开关和连接测试。也可以使用环境变量：

```bash
export OPENAI_API_KEY="your-key"
```

Windows PowerShell：

```powershell
$env:OPENAI_API_KEY="your-key"
```

> 当前 1.0 版本仅保存配置并测试连接，不会把论文内容发送至 API。配置保存在当前服务进程内存中，重启服务后清除。

## REST API

| 方法 | 路径 | 说明 |
|---|---|---|
| `GET` | `/api/health` | 服务健康状态 |
| `POST` | `/api/upload` | 上传 `.docx` 文件，最大 20 MB |
| `POST` | `/api/process/{paper_id}?template_id=...` | 执行格式迁移和文本检查 |
| `GET` | `/api/download/{paper_id}/paper` | 下载排版后论文 |
| `GET` | `/api/download/{paper_id}/report` | 下载处理报告 |
| `GET` | `/api/settings` | 获取非敏感 API 配置状态 |
| `PUT` | `/api/settings` | 更新当前进程的 API 配置 |
| `POST` | `/api/settings/test` | 测试 API 连接 |

## 数据与隐私

- 文件默认写入 `backend/storage/uploads/` 和 `backend/storage/outputs/`。
- 这两个目录已加入 `.gitignore`，避免论文被意外提交到 GitHub。
- API Key 不写入代码或磁盘，只保存在当前 Python 进程内存中。
- 若部署到公网，应额外实现用户认证、隔离存储、自动清理、速率限制和 HTTPS。

## 已知限制

- 仅支持 `.docx`，暂不支持 `.doc`、PDF 或 LaTeX。
- 模板必须使用 Word 命名样式；纯文字版《格式要求》不会被自动理解。
- 特殊标题结构可能需要手工调整。
- 图片型或带超链接关系的复杂页眉页脚暂不迁移。
- 尚未自动生成目录、图表编号、交叉引用和参考文献规范化。
- API 配置是扩展入口，尚未参与论文内容处理。

## 路线图

- [ ] 可视化调整标题识别结果
- [ ] 用户自定义标题识别规则
- [ ] 目录、图表题注和交叉引用处理
- [ ] 自动清理历史上传与输出文件
- [ ] PDF 页面预览和格式差异对比
- [ ] 纯文字格式要求解析
- [ ] 可选的 AI 语言检查和润色
- [ ] 用户认证、多人隔离和 Docker 部署

## 开发与检查

```bash
python -m uvicorn backend.main:app --reload --port 8001
python -m compileall backend
```

建议提交前至少完成一次真实论文与模板的上传、处理和下载测试。

## 贡献

欢迎提交 Issue 或 Pull Request。若修改 DOCX 处理逻辑，请同时提供匿名化的复现文档结构、修改前后的格式差异，以及页面设置、样式、页眉页脚和表格的验证结果。

## 项目定位

PaperFlow 的核心目标不是让大模型自由修改 Word，而是把容易出错的论文排版过程变成可验证、可重复的确定性工作流。AI 能力作为可选增强层存在，不影响基础排版功能独立运行。
