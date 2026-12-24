# 银行对账单自动识别工具

**中文** · [English](README.en.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Latest release](https://img.shields.io/github/v/release/Lee2277-t/bank-statement-extractor)](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-0078D6)](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest)
[![Offline](https://img.shields.io/badge/offline-100%25-2ea44f)](#隐私与说明)

面向审计与财务对账场景的**本地离线** Windows 桌面工具：扫描单份或多级目录下的银行对账单 PDF，提取户名、账号（严格保留前导零）、开户行、币种、对账期间、末笔交易日期和期末余额，并生成标准「函证抬头」与「索引号」，一键导出可直接用于 [银行询证函批量生成工具](https://github.com/Lee2277-t/bank-confirmation-tool) 的发函清单 Excel。**所有数据只在本机处理，不上传网络。**

## 功能

- **批量扫描**：支持单个/多个 PDF、文件夹、多级子目录递归扫描；支持横版/旋转页面、正序/倒序流水、单份 PDF 多账户、单页多账户《银企余额对账单》汇总表。
- **余额交叉校验**：通过「余额链校验 + 表头列定位 + 期末余额标签 + 余额汇总表识别」交叉核验期末余额；本期无交易时沿用期初余额并标记为「需核对」。
- **结果可编辑**：识别完成后表格支持双击修改任意字段，支持批量改名（如企业更名后旧户名统一替换为新名称）；「需核对」「失败」行会标色并给出具体原因。
- **Excel 导出直接对接询证函工具**：导出 `.xlsx` 含「发函整理」和「扫描汇总」两个工作表；前 6 列与银行询证函工具的输入列对齐，账号列强制文本格式 `@`，余额列为 `#,##0.00`。
- **银行规则覆盖广**：内置 60+ 家银行规则（六大行、股份制、城商行、农商行、外资行），未收录的地方农商行/村镇银行可从页眉自动提取全称。
- **纯本地运行**：不联网、不上传；加密 PDF 会给出中文提示。

## 快速开始

### 使用现成 EXE（Windows 10/11）

1. 打开 [Releases](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest)，下载 Windows x64 发布包（文件名形如 `bank-statement-extractor-v1.0.0-windows-x64.zip`，校验和见同页的 `.sha256` 附件）。
2. 解压后双击 `银行对账单自动识别工具.exe`，无需安装 Python。
3. 把对账单文件夹或 PDF 拖进窗口，等待识别完成。
4. 重点核对状态为「需核对」（黄色）或「失败」（红色）的行；可双击单元格修改，或使用批量改名。
5. 点击导出，得到发函清单 Excel；再拖入《银行询证函批量生成工具》即可批量生成询证函。

> 首次运行如出现 Windows「已保护你的电脑」提示，这是本地独立打包、未购买商业代码签名证书所致，可点「更多信息 → 仍要运行」。请只从本仓库 Releases 下载。

### 推荐的 3 步流程

1. **拖入文件夹或 PDF**：可直接把客户对账单文件夹（支持多层子目录）或多个 PDF 拖进窗口，也可点按钮选择。
2. **核对并按需编辑**：浏览识别结果，针对标黄/标红记录按「核对提示」处理，必要时手工补录。
3. **导出发函清单 Excel**：直接用于核对，或导入银行询证函工具批量生成询证函。

## 支持的银行范围

### 已针对以下银行版式进行适配（11 家）

工商银行、交通银行、平安银行、浙商银行、江苏银行、南京银行、北京银行、上海银行、湖州银行、浙江民泰商业银行、浙江丽水莲都农村商业银行（浙江农商联合银行）。

### 通用规则兼容（60+ 主流银行 + 未收录地方行自动识别）

除上述银行外，核心引擎还内置了国内主要银行与常见外资银行的规则，并针对各大行对公网银版式做了适配：

- 国有六大行与政策性银行：工商银行、农业银行、建设银行、中国银行、交通银行、邮储银行等；
- 全国性股份制银行：招商银行、浦发银行、中信银行、光大银行、华夏银行、民生银行、广发银行、兴业银行、平安银行、浙商银行、恒丰银行、渤海银行等；
- 主流城商行 / 农商行：宁波银行、杭州银行、苏州银行、徽商银行、温州/台州/绍兴/嘉兴/金华银行、泰隆/稠州银行、广州/东莞/重庆/成都/长沙/青岛/齐鲁/天津/中原/厦门国际等；杭州联合、萧山农商、北京/上海/广州/深圳/重庆/常熟/江南等农商行；未收录的县级农商行/村镇银行可从页眉自动提取全称；
- 常见外资银行：汇丰、渣打、花旗、东亚、星展、恒生、瑞穗、三菱日联、三井住友、摩根大通、德意志银行（中国）；
- 特殊版式：单页多账户《银企余额对账单》汇总表、本期无交易自动沿用期初余额（标黄提醒核对）、`¥`/`CNY`/`RMB` 金额前缀、`人民币账号`/`结算账号`/`核心账号`/`联机余额`/`账面余额` 等多行字段变体，以及加密 PDF 友好提示。

实际识别效果取决于银行导出 PDF 的文字层与版式；发布前请用少量真实样本试跑并核对结果。

## 扫描件与 OCR

- **优先使用网银原版电子 PDF**：自带文字层的电子对账单识别速度最快，账号与余额准确度最高。
- **纯图片扫描件（无文字层）**：默认标记为「失败」并提示「PDF 无文字层（可能为扫描件）」。可在源码模式下安装本地 OCR 组件后使用「扫描件 OCR 兜底」重试：

  ```powershell
  python -m pip install -r requirements-ocr.txt
  ```

  Release 单文件版未内置 OCR 组件；如使用发布包，请直接双击表格单元格手工补录。
- 经 OCR 识别的记录会自动标记为「需核对」，导出前请重点核对账号数字与期末余额。

## 从源码运行

环境：Windows + Python 3.11 及以上（python.org 安装包自带 tkinter）。

```powershell
python -m pip install -r requirements.txt
python gui.py
```

也可以双击 `启动工具.bat`，它会寻找已安装依赖的 Python 并启动界面。

> 依赖：`pymupdf`、`openpyxl`。OCR 为可选功能，见上节。

## 自动化测试

```powershell
python -m unittest discover -s tests -v
```

公开测试使用单元测试与临时合成的 PDF，不依赖真实客户数据。GitHub Actions 在 `windows-latest` 上运行测试（见 `.github/workflows/tests.yml`）。与银行询证函工具的跨工具互通测试需要两个仓库按约定并排放在同一父目录下，单独克隆本仓库时会自动跳过。

## 与《银行询证函批量生成工具》配合

本工具导出的 Excel 前 6 列已经与 [银行询证函批量生成工具](https://github.com/Lee2277-t/bank-confirmation-tool) 对齐；导出后无需改表头，直接拖入询证函工具即可批量生成 Word / PDF 询证函。也可先手工核对导出的「发函整理」表，再发送给项目组复核。

## 隐私与说明

- 工具完全离线运行，不上传数据；测试与文档不包含真实客户信息，公开测试使用合成 PDF。
- 本工具只做对账单的信息提取与整理，不替代审计判断，也不保证所有银行版式都能自动识别；「需核对」「失败」记录必须人工复核，导出前请核对账号、户名、期间与余额。
- 发布包为本地独立打包，未进行商业代码签名，首次运行可能被 Windows SmartScreen 提示。

## 许可证

[MIT](LICENSE)

## English

A 100% offline Windows desktop tool that extracts account details and closing balances from bank statement PDFs and exports an Excel list aligned with the companion bank confirmation tool. Download the standalone executable from [Releases](https://github.com/Lee2277-t/bank-statement-extractor/releases/latest); source code and tests are in this repository. All data stays on your machine. MIT licensed.
