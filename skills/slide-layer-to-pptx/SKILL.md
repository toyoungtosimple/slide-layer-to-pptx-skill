---
name: slide-layer-to-pptx
description: 将 AI 生成的不可编辑 PPT 图片或纯图片 PDF（如 NotebookLM、生图模型导出的整页幻灯片）转为可编辑的 .pptx 文件。优先调用豆包工作客户端内置 Seedream 5.5 免费额度（无字底图+原生文本框 / 图层拆分），也支持本地 PSD、透明 PNG 图层文件夹 0 费用组装，以及火山方舟 ARK_API_KEY 全自动批量转换。当用户说「把图片转成可编辑 PPT」「NotebookLM PDF 转 PPTX」「拆分 PPT 图层」「把死图变成能改字的幻灯片」时使用。
compatibility: "Doubao Work / WorkBuddy / Codex / Claude Code (Python 3.10+)"
metadata:
  version: "0.2.0"
---

# slide-layer-to-pptx：不可编辑 PPT 转可编辑 PPTX

把“整页死图”或纯图片 `PDF` 还原为**文字可双击修改、图形可独立拖拽、可选无痕去水印**的标准 `.pptx` 文件。

## 核心原则

1. **优先零额外费用**：在「豆包工作（`Doubao Work`）」客户端中，默认优先调用客户端**内置的 `Seedream 5.5`**（消耗客户端自带额度/积分），不要求用户额外开通付费接口。
2. **先选对档位再动手**：
   - **省钱/快速改字模式（默认）**：适合 90% 的日常页（正文多、只需改字和去水印）。只生成 `1` 张无字底图 + 全页原生文本框。
   - **精细拆层模式**：适合封面页、核心架构图、需要单独拖拽插画/图标或加动画的页面。拆出独立透明图层，并尽可能把文字转为原生文本框。
3. **诚实说明边界**：复杂数据图表（柱状/折线/饼图）、手写艺术花字、极密集小字无法保证 100% 原生矢量还原；生成后必须汇报真实可编辑范围与脚本检测出的裁切告警。
4. **费用与密钥安全**：仅在用户明确要求走自有火山方舟接口时才调用 `ark-run`，调用前**必须**先用 `--dry-run` 告知预估输出图张数与费用区间并获确认；严禁把 `ARK_API_KEY` 写入任何文件或打印到回复中。

---

## 第一步：检查输入与预处理

- **如果输入是 `.pdf`**：先转为单页图片（默认限制最大宽 `1920px`，兼顾清晰度与体积/像素档位）：
  ```bash
  python3 scripts/slide_to_pptx.py pdf-to-images "<input.pdf>" --out "<work_dir>/pages" --max-width 1920
  ```
- **如果输入是单张/多张图片（`.png` / `.jpg` / `.webp`）**：直接进入第二步。
- **如果输入已是 `.psd`、透明 `PNG` 图层文件夹或拆层 `JSON` 目录**：直接跳到 **模式 C**。
- **缺少 `Python` 依赖时**：核心仅需 `Pillow` 与 `python-pptx`；推荐一并安装纯 `CPU` 离线文字识别 `rapidocr-onnxruntime`（无需显卡，自动带入 `numpy` 与 `opencv-python-headless`，可同时解锁 `1～3` 秒自动提文字与 `0.2` 秒自动抠照片/图标）：
  ```bash
  python3 -c "import PIL, pptx" 2>/dev/null || python3 -m pip install -q Pillow python-pptx
  python3 -c "import rapidocr_onnxruntime" 2>/dev/null || python3 -m pip install -q rapidocr-onnxruntime
  ```
  如需解析 `.psd` 补装 `psd-tools`；如需拆分 `.pdf` 补装 `pypdfium2`（完整清单见 `references/modes-and-troubleshooting.md`）。

---

## 第二步：自动路由执行模式

按以下优先级选择最省钱、最顺手的路径：

### 模式 A（豆包工作首选 · 极速图文全可编辑）：内置去字底图 + `RapidOCR` 提字 + 自动抠图元

适合客户端具备内置 `Seedream 5.5`（或图像编辑）能力的绝大多数页面（**尤其适合 15 行以上的白底/浅色卡片商业汇报页**），可将耗时从 `10+` 分钟压到 `1` 分钟左右，且**同时实现文字可双击改 + 照片/彩色图标可独立拖拽**：

1. **生成干净无字底图**：调用内置 `Seedream 5.5` 对原图执行单图编辑，参考提示词：
   > 精确清除图片中的所有中英文文字、数字标注以及右下角平台水印（如 NotebookLM），用周围原本的背景颜色和纹理自然无痕填补文字区域；完整保留所有插画、照片、图标、卡片边框、分割线、颜色、构图与分辨率，不要移动原有元素位置，不要新增或重绘任何无关元素。
   将结果保存为 `clean_bg.png`（若局部仍有残留白字，先重跑或微调底图）。
2. **提取全页文字与坐标（优先 `RapidOCR`，不要手工切几十张图画网格）**：
   - **首选（纯 `CPU` `1～3` 秒出 `normalized_1000` 坐标）**：
     ```bash
     python3 scripts/slide_to_pptx.py ocr "<orig_slide.png>" --out "<work_dir>/texts.json"
     ```
     产出 `texts.json` 后，宿主模型只需快速对照原图做 **轻量文本校对**（补英文词间空格、补个别漏检的单字序号 `1～5`、拆分连在一起的横向短标签；若原图本身存在 `AI` 生图错字如“零储”，保留原文并在最终回复中提醒用户）。
   - **兜底（无法安装 `rapidocr-onnxruntime` 且文字较少时）**：由宿主视觉模型直接读图输出 `texts.json`（格式见 `references/modes-and-troubleshooting.md`）。
3. **一键自动抠照片/图标并组装 `.pptx`**：
   - 对于白底/浅色底 `PPT`，直接加 `--extract-elements`（`0.2` 秒纯 `CPU` 自动抠出独立照片与彩色图标、外围泛洪去白底保护内部白色车身/手机屏、自动保留深色标题胶囊与卡片边框、平滑回填底图）：
     ```bash
     # 使用已校对的 texts.json + 自动抠图元
     python3 scripts/slide_to_pptx.py from-clean-bg \
       --bg "<work_dir>/clean_bg.png" \
       --texts "<work_dir>/texts.json" \
       --extract-elements --contact-sheet \
       --out "<output.pptx>"

     # 或跳过手工校对，一条命令极速直出（自动以 clean_bg.png 采真实背景色防反色）
     python3 scripts/slide_to_pptx.py from-clean-bg \
       --bg "<work_dir>/clean_bg.png" \
       --source-image "<orig_slide.png>" \
       --auto-ocr --save-ocr "<work_dir>/texts.json" \
       --extract-elements --contact-sheet \
       --out "<output.pptx>"
     ```
   - 如为深色/复杂摄影背景，脚本会自动跳过连通域抠图并给出提示，此时按需切到 **模式 B** 拆层。
   - 多页合并请传入 `--manifest pages.json`（格式见 `references/modes-and-troubleshooting.md`）。

### 模式 B（豆包工作 · 精细元素拖拽）：内置 `Seedream 5.5` 图层拆分 + 组装

适合需要把背景、插画、图标、装饰逐层拖开或做动画的封面/核心页：

1. 调用内置 `Seedream 5.5` 对原图执行**图层拆分**，提示词强调：
   > 将背景、插画主体、图标与文字彻底拆分为独立透明图层，不要把图标和文字合并在一起，保留完整文字边缘避免裁切。
2. 将拆出的 **`.psd` 文件** 或 **全部透明 `PNG` 图层文件夹**（底图命名为 `00_bg.png`，其余按从底到顶编号 `01_...png`）保存到本地目录。
3. 调用 **模式 C** 的 `from-layers` 命令拼装 `.pptx`。
   - 如果导出的文字仍是位图切片，**建议**删除对应文字位图层，改传 `--texts texts.json` 替换为原生可双击编辑的文本框。

### 模式 C（0 费用通用组装）：本地 `PSD` / 透明 `PNG` 文件夹 / `Seedream` 元数据目录 → `.pptx`

脚本自动识别输入类型，完成**透明边紧凑裁剪（鼠标点选不互相遮挡）**、**层级排序**、**东亚字体防回退宋体写入**与**边缘裁切自检**：

```bash
# 1) Seedream 接口结果目录（含 response_meta.json + layers/）
python3 scripts/slide_to_pptx.py from-layers "<layer_dir>" \
  --out "<output.pptx>" \
  --drop-watermark \
  --with-bitmap-backup

# 2) PSD 分层文件（需 psd-tools）
python3 scripts/slide_to_pptx.py from-layers "<file.psd>" --out "<output.pptx>"

# 3) 透明 PNG 图层文件夹（同画布尺寸，按文件名从底到顶叠放）
python3 scripts/slide_to_pptx.py from-layers "<png_folder>" --out "<output.pptx>"
```

### 模式 D（备选 · 火山方舟全自动接口）：仅在自有 `ARK_API_KEY` 场景使用

当运行环境没有内置 `Seedream 5.5`（例如独立终端、`WorkBuddy`、`Codex`）且用户希望全自动批处理时：

1. 先检查环境变量 `ARK_API_KEY` 是否已配置（若未配置，指导用户在终端设置，**不要要求把密钥写入代码文件**）。
2. **先执行 `--dry-run` 预估费用并等待用户确认**：
   ```bash
   # 省钱改字档（每页仅输出 1 张无字底图，参考约 0.15～0.28 元/页）
   python3 scripts/slide_to_pptx.py ark-run "<input.png>" \
     --out-dir "<work_dir>" --pptx "<output.pptx>" \
     --mode clean-text --dry-run

   # 精细拆层档（按实际输出图层张数扣费，参考约 0.135 元/图层）
   python3 scripts/slide_to_pptx.py ark-run "<input.png>" \
     --out-dir "<work_dir>" --pptx "<output.pptx>" \
     --mode layered --max-images 16 --dry-run
   ```
3. 获得用户确认后，去掉 `--dry-run` 执行。`clean-text` 档产出干净底图后，补齐 `texts.json`（或 `--auto-ocr`）即可自动生成 `.pptx`。

---

## 第三步：质量自检与交付汇报

执行完成后，若环境支持（如 `macOS` 的 `qlmanage -t` 或 `LibreOffice`），先渲染首页预览图目视核对，再向用户简洁汇报：

1. **输出文件路径**与总页数、画布尺寸；
2. **可编辑元素统计**：原生文本框个数、独立透明图层个数、是否已移除水印；
3. **脚本自动告警**：如检测到图层像素紧贴裁剪框边缘（可能被模型裁掉 1～2 个字），明确标出图层名提醒复核；
4. **未完全原生化的部分**（如图文混合层、复杂图表、曲线文字）及下一步微调建议；
5. 若使用了 `ark-run`，附上接口返回的 `usage`（`input_images`、`generated_images`）提示用户在控制台核对实时账单。

详细参数、多页 `manifest.json` 规范、中文字体映射与报错排查见 [references/modes-and-troubleshooting.md](references/modes-and-troubleshooting.md)。
