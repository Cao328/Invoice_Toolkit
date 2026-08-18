---
name: invoice-toolkit
description: "PDF 发票批量整理工具。扫描目录或上传 PDF 发票文件，自动提取发票代码、发票号码、开票日期、税率、价税合计金额，按关键词智能分类费用类型，并生成带样式的 Excel 统计表。支持增值税电子普通发票、全电发票、通行费电子发票。同时提供 Flask Web 应用，用户可自行上传 PDF 并在线预览、下载 Excel。当用户提到整理发票、发票归档、发票统计、发票提取、发票Excel时触发。"
agent_created: true
---

# Invoice Toolkit - 发票整理工具

## 概述

本技能提供两种发票整理方式：

1. **CLI 批量处理**：扫描指定目录下所有 PDF 发票，自动提取信息并生成 Excel 统计表
2. **Web 应用**：启动本地 Flask 服务，用户通过浏览器上传 PDF、在线预览结果、下载 Excel

## 支持的发票类型

| 类型 | 说明 | 发票代码 | 发票号码 |
|------|------|----------|----------|
| 增值税电子普通发票 | 通行费等传统电子发票 | 有（12位） | 8位 |
| 全电发票（数电票） | 加油等数电票 | 无 | 20位 |
| 通行费电子发票 | ETC 通行费 | 有（12位） | 8位 |

## 提取字段

| 字段 | 提取方式 | 备注 |
|------|----------|------|
| 发票代码 | 正则 `发票代码[：:]\s*(\d+)` | 全电发票无此字段，标"无" |
| 发票号码 | 正则 `发票号码[：:]\s*(\d+)` | 不限位数，兼容 8 位和 20 位 |
| 开票日期 | 正则匹配多种日期格式 | 统一输出 `YYYY-MM-DD` |
| 税率 | 百分号匹配或"不征税" | 通行费可能为"不征税" |
| 价税合计 | 正则 `价税合计...¥xxx` | 含降级匹配 |
| 费用分类 | 关键词匹配优先级表 | 通行费优先于租赁费 |

## 费用分类规则

分类按优先级从高到低匹配，通行费排在租赁费之前（通行费 PDF 项目名含"经营租赁"前缀但实际属于交通费）。餐费金额超过 500 元自动归为招待费。

支持的分类：交通费、餐费/招待费、住宿费、办公费、文印费、邮费、培训费、设计费、咨询费、技术服务费、工程费、设备费、材料费、软件费、办公家具、图书、福利费、保险费、会费、租车费、维修费、租赁费、通讯费、物业费、其他。

## 使用方式一：CLI 批量处理

### 环境准备

```bash
# 使用 managed Python venv
# 将下方 PIP 替换为实际路径，如 C:/Users/.../.workbuddy/binaries/python/envs/default/Scripts/pip.exe
PIP install pdfplumber openpyxl
```

### 运行处理脚本

将 `scripts/invoice_core.py` 复制到工作目录，编写调用脚本：

```python
import sys
sys.path.insert(0, "SKILL_SCRIPTS_DIR")  # 替换为实际 scripts 目录路径
from invoice_core import process_pdfs, generate_excel
import glob, os

# 扫描目录下所有 PDF
pdfs = sorted(glob.glob(os.path.join("D:/Invoice", "*.pdf")))
rows = process_pdfs(pdfs)
output_path, total = generate_excel(rows, "D:/Invoice/发票统计表.xlsx")
print(f"统计表已生成: {output_path}, 合计: ¥{total:.2f}")
```

### 输出 Excel 格式

列顺序：序号、文件名、发票代码、发票号码、开票日期、税率、费用名称、价税合计(元)
末行含合计金额，表头蓝底白字，数据行带边框，金额列千分位格式。

## 使用方式二：Web 应用

### 环境准备

```bash
# 将下方 PIP 替换为实际路径
PIP install pdfplumber openpyxl flask
```

### 启动 Web 服务

将 `scripts/invoice_core.py`、`scripts/web_app.py`、`assets/index.html` 复制到同一目录（index.html 放入 `templates/` 子目录），然后运行：

```bash
# 将下方 PYTHON 替换为实际路径
PYTHON web_app.py
```

浏览器访问 `http://127.0.0.1:5000`，操作流程：
1. 拖拽或点击上传 PDF 发票文件（支持多文件）
2. 点击"开始整理"按钮
3. 查看提取结果表格预览
4. 点击"下载 Excel"获取统计表文件

## 文件清单

| 文件 | 说明 |
|------|------|
| `scripts/invoice_core.py` | 核心模块：PDF 提取 + 费用分类 + Excel 生成 |
| `scripts/web_app.py` | Flask Web 应用入口 |
| `assets/index.html` | Web 前端页面（上传 + 预览 + 下载） |

## 已知限制

- 依赖 pdfplumber 提取 PDF 文本层，扫描件（纯图片 PDF）需先 OCR
- 发票号码提取依赖"发票号码:"标签或 20 位数字特征
- 费用分类基于关键词匹配，复杂场景可能需人工复核
- Web 应用运行在本地 127.0.0.1，不支持远程访问
