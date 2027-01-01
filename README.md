# img2editable

<p align="center">
  <b>把静态科研图、架构图、流程图一键重建为原生可编辑的 PowerPoint (<code>.pptx</code>) / Master SVG / Adobe Illustrator (<code>.ai</code>)</b><br/>
  100% 本地离线 · 免费无 API Key · 流畅贝塞尔矢量图形 · <b>真正可编辑的中英文文本框</b>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white" alt="Python 3.10+"/>
  <img src="https://img.shields.io/badge/License-MIT-22C55E" alt="MIT License"/>
  <img src="https://img.shields.io/badge/Vector_Engine-VTracer_Spline-F97316" alt="VTracer"/>
  <img src="https://img.shields.io/badge/OCR-RapidOCR_Offline-2563EB" alt="RapidOCR"/>
  <img src="https://img.shields.io/badge/Skill-Claude_%2F_Antigravity-8B5CF6" alt="AI Skill"/>
</p>

<p align="center">简体中文 | <a href="README.en.md">English</a></p>

---

## 实测效果展示（PowerPoint 16.0 实机渲染）

### 1. 中文技术架构图（`--preset flat`）
> **213 个流畅样条矢量形状 + 89 个原生可编辑中英文文本框（SSIM = 0.7645）**——卡片边框、图标、箭头、色带与每一行文字均可直接在 PowerPoint 中选中修改。

![Architecture Diagram Comparison](assets/arch_comparison.png)

### 2. Nature 科研多子图（`--preset scientific`）
> **SSIM = 0.8594 | 100 个原生可编辑英文文本框**——流程图、气泡图、图例、色标条与子图标签清晰可编辑。

![Nature Multi-Panel Figure Comparison](assets/nature_comparison.png)

### 3. 四阶段管线可视化拆解
> 自动离线 OCR 提取文字 → 自适应底色无痕去字（卡片零涂抹） → VTracer 样条矢量化 → 实时文本回填生成原生可编辑 PPTX。

![Four-Stage Pipeline Breakdown](assets/pipeline_stages.png)

---

## 工作原理与架构

架构设计致敬开源项目 [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7)（MIT），将云端付费路径识别与人工录字完整复现为**全本地离线免费管线**：

```mermaid
flowchart LR
    A["原图<br/>PNG / JPG / WebP"] --> B["RapidOCR 离线识别<br/>extract_text_manifest.py"]
    B --> C["text-manifest.json<br/>cell_su7 v1.0 规范"]
    A --> D["底色自适应无痕去字<br/>remove_text.py"]
    C --> D
    D --> E["VTracer Rust 样条矢量化<br/>vectorize_local.py"]
    E --> F["raw.svg<br/>纯矢量几何"]
    F --> G["实时文本回填<br/>merge_live_text.py"]
    C --> G
    G --> H["master.svg<br/>矢量 + 可编辑 text"]
    H --> I["原生 OOXML 生成<br/>svg_to_pptx.py"]
    I --> J["result.pptx<br/>复合路径 + 实时文本框"]
    J --> K["PowerPoint 演示<br/>insert / reveal / drag"]
    H --> L["Illustrator 导出<br/>.ai / .png"]
```

### 核心特性
- **文字真正可编辑（绝不描成锯齿色块）**：离线 `RapidOCR` 自动识别中英文、坐标框、颜色、字号、粗体与旋转角，输出标准 `text-manifest.json`（v1.0）；支持手工微调任意文字后秒级重跑。
- **卡片底色无痕去字**：均匀底色区域按边框中位数精确填补（零 Telea 模糊光晕），复杂纹理区域自动切换 Telea 修复；也支持 `--cleaned-image` 直接接入图像编辑模型的去字图。
- **VTracer 样条矢量 + 复合路径镂空**：相比传统 k-means 轮廓描摹，扁平架构图矢量形状数减少 **10 倍以上**，边缘更平滑；保留复合路径镂空与从后往前严格绘制顺序。
- **自适应防溢出排版**：PPTX 生成时按原图 `source_bbox` 宽高双约束计算字号，并显式写入东亚字体（`<a:ea typeface="Microsoft YaHei"/>`），确保中文不换行、不溢出卡片边框。
- **Windows PowerPoint 实机演示 & 对比打分**：内置 PowerPoint COM 后台渲染对比（无需安装 LibreOffice / `pdftoppm`）以及 `insert` / `reveal`（逐层显现）/ `drag`（快速描摹）演示模式。

---

## 快速安装

### 方式一：安装 Skill 包（Claude / Antigravity）
直接使用仓库内打包好的 Skill 安装包：
- [`dist/img2editable.skill`](dist/img2editable.skill)

### 方式二：Windows 一键安装脚本
```powershell
git clone https://github.com/lxy86/img2editable.git
cd img2editable
powershell -ExecutionPolicy Bypass -File install.ps1
```

### 方式三：手动安装 Python 依赖
```bash
pip install -r requirements.txt
pytest -q tests
```

---

## 使用方法

### 1. 一键转换 + PowerPoint 渲染对比打分
```powershell
# 扁平架构图 / 流程图 / 信息图（推荐 flat）
python skills/img2editable/scripts/run.py \
  --input-image architecture.png -o out --preset flat --compare

# Nature / Science 复杂科研多子图（推荐 scientific）
python skills/img2editable/scripts/run.py \
  --input-image figure.webp -o out --preset scientific --compare
```

输出目录 `out/` 包含：
| 文件 | 说明 |
|---|---|
| `result.pptx` | **原生可编辑 PowerPoint 文件**（自由曲线矢量 + 实时文本框） |
| `master.svg` | 带实时 `<text>` 层的 Master SVG（可直接用 Illustrator / Inkscape 打开） |
| `text-manifest.json` | 文字清单（`cell_su7` v1.0 规范，可手工修改后重跑） |
| `text-manifest_overlay.png` | OCR 检测框核对叠加图 |
| `cleaned.png` | 去字后的干净底图 |
| `check/side_by_side.png` | 原图 \| PowerPoint 渲染 \| 误差热力图三联对比图 |

### 2. 直接在 PowerPoint 中实时演示 / 导出 Illustrator
```powershell
# 插入当前打开的 PowerPoint（新增一页，不改动已有幻灯片）
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ppt --mode insert

# 逐层显现（reveal）或快速描摹（drag）
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ppt --mode drag

# 导出 Adobe Illustrator (.ai + .png)
python skills/img2editable/scripts/run.py --input-image diagram.png -o out --application ai
```

### 3. 批量转换整个目录

```bash
python skills/img2editable/scripts/batch.py --input-dir diagrams/ -o out/ --preset flat
```

每张图一个输出子目录，单张失败不中断整批，结果汇总在 `out/batch-summary.json`；退出码 0=全部成功、1=部分成功、2=全部失败。`--recursive` 扫描子目录，`--` 后参数透传 run.py。

### 4. 微调文字或接入图像编辑模型去字图
如果个别小字 OCR 有偏差，只需修改 `out/text-manifest.json` 中对应条目并重跑：
```powershell
python skills/img2editable/scripts/run.py \
  --input-image diagram.png \
  --text-manifest out/text-manifest.json \
  -o out --preset flat --compare
```
如果你已用图像编辑模型生成了更干净的去字图，可直接传入 `--cleaned-image`：
```powershell
python skills/img2editable/scripts/run.py \
  --input-image diagram.png \
  --cleaned-image model_cleaned.png \
  --text-manifest out/text-manifest.json \
  -o out --preset scientific
```

---

## 与原版 cell_su7 对照

| 维度 | [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7) | **img2editable**（本仓库） |
|---|---|---|
| 路径矢量化 | 小描付费 API（约 1 元/张，需上传） | **本地 VTracer 样条引擎**（免费、离线、零上传） |
| 文字清单 | 人工/模型编写 `text-manifest.json` v1.0 | **离线 RapidOCR 自动生成 v1.0 清单**（兼容手工微调） |
| 背景去字 | 外部图像编辑模型 | **本地底色自适应无痕去字 + Telea**（也支持 `--cleaned-image`） |
| PPT 输出 | 原生 OOXML 复合路径 + 实时文本框 | 原生 OOXML 复合路径 + 实时文本框 + 宽高自适应字号 |
| 演示与导出 | PowerPoint 演示 + Illustrator JSX | PowerPoint `insert`/`reveal`/`drag` + Illustrator JSX |

---

## 许可与致谢

- 许可协议：[MIT License](LICENSE)
- 致谢：整体多阶段架构与 `text-manifest.json` v1.0 规范受 [yrui-cmd/cell_su7](https://github.com/yrui-cmd/cell_su7)（MIT）启发，全部本地管线独立实现。
