# 极速离线办公箱 (Local Office Toolbox)

![极速离线办公箱封面](docs/screenshots/cover-office-hero.png)

> **100% 本地离线 · 零服务器上传 · 一次性告别 WPS / Adobe 会员续费**
>
> 一站式隐私优先的 **PDF + Excel** 高频批量处理工具箱。所有文档均在本地浏览器或本机桌面内存中直接完成运算，**0 字节上传至云端**，断网环境照常飞速运行。

[English Documentation (README_EN.md)](README_EN.md) · [获取专业离线版（含 Windows 独立 .exe）](https://jungal.live/buy?sku=OFF)


🌐 **在线零上传免费体验 (Live Zero-Upload Demo)**: **[https://jungal.live/office/](https://jungal.live/office/)**

---

## 为什么做这个工具？

日常财务、行政、运营和销售办公中，最痛的两件事：
1. **想合并几个 PDF、加个中文水印、压缩下文件** —— 要么被 WPS/Adobe 弹窗索要年度会员费，要么被迫把公司合同与报销单上传到未知的在线转换网站；
2. **月底几十份分公司 Excel 要合并、按部门拆成独立表格发人、或者拿 ERP 账单和银行流水两表对账** —— 手工复制粘贴和写 VLOOKUP 动辄折腾半天还容易漏行出错。

**极速离线办公箱**把这 **8 个最高频的办公痛点** 做到 100% 本地离线、打开即用、自带中文一键示例数据！

---

## 核心功能一览

### 1. PDF 离线工具箱（Zero Server Upload）
- **PDF 多文件合并**：拖拽排序 + 为每个文件单独指定页码范围（如 `1-3, 5`）。
- **PDF 拆分 / 提取**：按自定义页码分段（如 `1-2; 3-5; 6`）、每 N 页拆分、或逐页提取为独立 PDF 并打包 ZIP。
- **批量斜向中文水印**：完整支持简体/繁体中文与符号，自由调节透明度、角度、字号、颜色与平铺密度，实时 A4 预览，**零缺字乱码**。
- **图片转 A4 PDF & PDF 转高清 PNG**：JPG/PNG/WebP 批量合成 A4 纵向/横向或自适应 PDF（支持页边距）；PDF 逐页导出 144–300 DPI 高清 PNG。
- **PDF 压缩优化 & 元数据隐私清理**：先可视化查看作者、WPS/Word 软件痕迹与创建日期，一键彻底抹除；同时支持无损精简与图像强力压缩。

### 2. Excel 离线工具箱（Zero Server Upload）
- **多表智能合并**：批量合并多个 `.xlsx` / `.xls` / `.csv`（自动兼容 UTF-8 与 GBK 中文编码）及多 Sheet，自动新增 `来源文件名` / `来源工作表` 列，智能表头归一化消除空格/全半角差异，输出带样式表头与来源统计页的 `.xlsx`。
- **按列一键拆分多表**：选择 `部门` / `区域` / `销售员` 列，一键拆分为多个带表头样式、中文列宽与底部数值合计行的独立 `.xlsx` 并打包 ZIP。
- **两表智能对账 / 查重对比**：选择主键列（`订单号` / `工号` / `姓名`），秒级比对表 A 与表 B，自动检测表内重复主键，输出 **4 个工作表、四色高亮标注** 的专业对账 `.xlsx`：
  - 浅绿：**完全一致**
  - 琥珀黄 + 红字加粗：**数值/内容有差异**（自动计算差额）
  - 浅蓝：**仅表 A 有**
  - 浅红：**仅表 B 有**

---

## 实测界面截图

| PDF 批量中文水印（实时 A4 预览） | Excel 两表智能对账（四色高亮报表） |
| --- | --- |
| ![PDF 水印](docs/screenshots/ui-pdf-watermark.png) | ![两表对账](docs/screenshots/ui-excel-reconcile.png) |

| PDF 多文件拖拽合并 | Excel 按列拆分多表（实时分组预览） |
| --- | --- |
| ![PDF 合并](docs/screenshots/ui-pdf-merge.png) | ![按列拆表](docs/screenshots/ui-excel-split.png) |

---

## 实测性能基准（本地真实运行数据）

测试环境：Windows 11 / Python 3.12 / Node.js 24（100% 离线本地单机运行，0 字节网络传输）

| 测试场景 | 输入规模 | 实测耗时 | 验证结果 |
| --- | --- | --- | --- |
| Excel 多表智能合并（桌面引擎） | **105 个中文 `.xlsx` 工作簿**（210 行） | **0.41 秒** | 样式完整、来源列准确、零乱码 |
| Excel 两表智能对账查重 | ERP 账单 vs 银行流水（含差额/单边/重复键） | **< 0.15 秒** | 4 工作表四色精准标注 + 差额精确 |
| PDF 强力压缩 + 隐私元数据清除 | 多页图文 PDF（139 KB） | **< 0.25 秒** | **缩小至 47 KB（-65.9%）**，元数据 100% 抹除 |
| PDF 批量斜向中文水印（矢量嵌入） | 多页中文财务报告 PDF | **< 0.12 秒** | 矢量微软雅黑清晰嵌入，文本可检索验证 |

---

## 开源社区版 vs 专业离线买断版

本仓库核心代码遵循 **MIT 协议开源**，欢迎开发者自由审计、学习与本地部署：

| 特性对比 | 开源 / 免费体验版 | 专业离线买断版 |
| --- | --- | --- |
| 100% 本地离线 · 零服务器上传 | ✅ 完整支持 | ✅ 完整支持 |
| 全部 8 大 PDF + Excel 核心工具 | ✅ 完整支持 | ✅ 完整支持 |
| 网页端单批处理文件数量 | 每批最多 3 个文件 | **无限制（无限批量）** |
| 多文件结果一键打包完整 ZIP | 3 文件以内 | **无限制全量 ZIP 导出** |
| **Windows 独立免安装桌面 `.exe`**（百表大文件原生多线程引擎） | 需自行配置 Python 环境 | **✅ 开箱即用单文件 `.exe`** |
| **单文件离线网页专业版**（双击即用、断网无忧） | 需自行构建 | **✅ 已预构建免配置** |
| 配套图文说明书 + 真实中文示例文件包 | 基础文档 | **✅ 完整交付包** |

> 想要免去环境配置、直接开箱使用 Windows 独立 `.exe` + 无限批量网页专业版并支持独立开发者持续维护？
> 👉 **[前往获取「极速离线办公箱」专业离线买断版](https://jungal.live/buy?sku=OFF)**

---

## 本地运行与自动化测试

```bash
# 1. 运行 Web 前端开发服务器
npm install
npm run dev

# 2. 构建纯本地静态网页版
npm run build:demo

# 3. 运行 Python 桌面引擎全链路自动化测试（9 项真实中文 PDF/Excel 断言 + 105 表压测）
pip install "pymupdf==1.25.5" openpyxl xlrd pillow
python tests/test_desktop_engines.py
```

---

## 开源协议

MIT License — 详见 [LICENSE](LICENSE)。

---

## ⛵ QingZhou Studio Offline Productivity Suite / 轻舟效率工坊开源矩阵

Explore all 4 privacy-first, zero-upload tools at **[https://jungal.live](https://jungal.live)** — or grab the **[All-Access Offline Lifetime Bundle ($29 — includes CineShot Pro + all 3 utilities)](https://jungal.live/buy?sku=ALL)** (includes all 3 Windows offline `.exe` editions + 1 universal Ed25519 Pro key).

| Tool | What It Solves Locally | Free Online Demo | Open-Source Repo |
| :--- | :--- | :---: | :---: |
| 🎬 **CineShot Studio / 录屏工坊** *(Flagship)* | 100% Local Windows & Browser Screen Studio Alternative — Spring Auto-Zoom, OBS MP4 Motion Scan & 48kHz AAC WebCodecs MP4/GIF | [Live Studio](https://jungal.live/studio/) | [GitHub](https://github.com/ylty1516/cineshot-studio) |
| 🎉 **StarAura 3D Raffle / 星耀年会 3D** | Offline 60fps 3D Big-Screen Party & Event Lucky Draw (Excel Import/Export, Zero Wi-Fi) | [Live Demo](https://jungal.live/lottery/) | [GitHub](https://github.com/ylty1516/xingyao-lottery-3d) |
| 🧾 **PiaoHuiTong / 票汇通** | 100% Local Chinese e-Invoice (PDF / OFD / XML) Batch Parser to Excel + Duplicate Check + A4 Print | [Live Demo](https://jungal.live/invoice/) | [GitHub](https://github.com/ylty1516/piaohuitong-invoice-excel) |
| 🧰 **LocalBox Studio / 极速离线办公箱** *(this repo)* | 100% Local Zero-Upload PDF (Merge/Split/Watermark/Compress) & Excel (Merge/Split/2-Table Diff) | [Live Demo](https://jungal.live/office/) | [GitHub](https://github.com/ylty1516/local-office-toolbox) |
