# 模式对照、导入指南与问题排查

## 一、四类工作模式对比

| 模式 | 适用环境 | 单页参考成本 | 文字可双击改 | 图形可独立拖 | 说明 |
|---|---|---|---|---|---|
| **模式 A**：内置去字底图 + 读图重建文本框 | 豆包工作客户端（默认首选） | `0` 元额外接口费（用客户端额度） | 全页可改 | 底图整体（可叠加 `--extra-layers` 抠图） | 最适合日常多页汇报、文字密集页 |
| **模式 B**：内置 `Seedream 5.5` 图层拆分 | 豆包工作客户端 | `0` 元额外接口费（用客户端额度） | 视是否叠 `texts.json` / `PSD` 文字层 | 全元素独立可拖 | 最适合封面、架构图、需加动画的页 |
| **模式 C**：本地素材组装 | 任意客户端 / 本地终端 | `0` 元 | `JSON`/`PSD` 文本或 `--texts` 可改 | 全元素独立可拖 | 支持 `.psd`、透明 `PNG` 目录、`Seedream` 元数据目录 |
| **模式 D**：火山方舟 `ark-run` | `WorkBuddy` / `Codex` / 终端 | `clean-text` 约 `0.15～0.28` 元/页；`layered` 实测约 `0.135` 元/输出图层（`11` 层实扣 `1.48` 元） | `layered` 纯文字层自带富文本；`clean-text` 需配 `texts.json` 或 `--auto-ocr` | `layered` 全元素独立可拖 | 需配置环境变量 `ARK_API_KEY` |

> 费用提醒：火山方舟 `doubao-seedream-5-5-261028` 价格可能随官方政策调整；实测将输入图限制在 `1920px` 宽以内（≤ `2.61MP`）可避免落入高像素价格档。

---

## 二、客户端导入步骤

### 1. 豆包工作（`Doubao Work`）桌面客户端
1. 打开「豆包工作」客户端，进入左侧 **「技能 · 连接器 · 伙伴」 → 「我的技能」**。
2. 点击 **「新建 / 上传技能」**：
   - 方式一：直接拖入解压后的 `slide-layer-to-pptx/` 文件夹；
   - 方式二：上传打包好的 `slide-layer-to-pptx.zip`（压缩包根目录直接包含 `SKILL.md`）。
3. 回到对话窗口，拖入一张不可编辑 `PPT` 图片或 `PDF`，直接发送：“把这张 `PPT` 转成可编辑的 `.pptx`”。

### 2. `WorkBuddy` / `Codex` / `Claude Code`
- 将 `slide-layer-to-pptx/` 文件夹导入对应客户端的自定义技能目录（如 `~/.agents/skills/slide-layer-to-pptx/` 或在 `WorkBuddy` 技能管理页导入 `.zip`）。
- 如需使用全自动火山方舟接口，先在终端设置环境变量（切勿硬编码进脚本）：
  - `macOS` / `Linux`：`export ARK_API_KEY="你的密钥"`
  - `Windows PowerShell`：`$env:ARK_API_KEY="你的密钥"`

---

## 三、依赖安装按需清单

```bash
# 核心必装（所有组装模式）
pip install Pillow python-pptx

# 可选：导入 .psd 分层文件
pip install psd-tools

# 可选：多页 PDF 转 PNG 图片
pip install pypdfium2

# 可选：调用火山方舟接口（模式 D）
pip install requests

# 推荐：离线纯 CPU 文字识别 + 自动抠图元（无需显卡，含 numpy / opencv-python-headless / onnxruntime）
pip install rapidocr-onnxruntime
```

> 兼容性说明：已核实 `onnxruntime==1.32.0` 提供 `Python 3.14` 预编译包，支持普通 `Windows` 轻薄本、`Mac` 与豆包工作自带沙箱，无需 `NVIDIA` 显卡、`CUDA` 或 `PyTorch`。

## 三点五、独立子命令速查

```bash
# 1) 仅跑纯 CPU 文字识别导出 texts.json（1～3 秒，输出 normalized_1000 归一化坐标）
python3 scripts/slide_to_pptx.py ocr slide.png --out texts.json

# 2) 仅从浅底无字底图中自动抠出照片与彩色图标（0.2 秒）
python3 scripts/slide_to_pptx.py extract-elements clean_bg.png \
  --texts texts.json --out extracted/ --contact-sheet
```

### `extract-elements` 适用边界与常用参数
- **擅长**：白底/浅灰底卡片类商务汇报（自动保留卡片边框、极细分割线、深色标题胶囊与序号圈，外围 `floodFill` 去白底保护照片/图标内部白色）。
- **不擅长**：深色/复杂摄影背景、或彼此互相遮挡需要“脑补被遮挡背景”的重叠插画（此类页面请改用 `Seedream 5.5` 图层拆分）。
- `--bg-tol 24`：背景色差阈值（浅灰噪点多时可调大到 `28～32`）；`--merge-gap`：邻近小部件合并半径；`--min-size`：最小图元边长像素。

---

## 四、多页批量合并 `manifest.json` 格式

`from-clean-bg --manifest manifest.json --out deck.pptx` 支持一次把多页拼进同一个 `.pptx`：

```json
{
  "default_font": "PingFang SC",
  "slides": [
    {
      "bg": "pages/page_01_clean.png",
      "texts": "pages/page_01_texts.json",
      "extra_layers": "pages/page_01_extras"
    },
    {
      "bg": "pages/page_02_clean.png",
      "texts": "pages/page_02_texts.json"
    }
  ]
}
```

### `texts.json` 字段说明

| 字段 | 必填 | 说明 |
|---|---|---|
| `coord_mode` | 否 | `normalized_1000`（默认，`0～1000` 归一化坐标）或 `pixel`（底图像素坐标） |
| `default_font` | 否 | 默认中文字体（`macOS` 推荐 `PingFang SC`，`Windows` 推荐 `Microsoft YaHei`） |
| `lines[].text` | 是 | 单行文字内容 |
| `lines[].bbox` | 是 | `[x1, y1, x2, y2]` 外框坐标 |
| `lines[].color` | 否 | 十六进制颜色，如 `#1F2329`（支持 6 位） |
| `lines[].bold` | 否 | 是否加粗（布尔值） |
| `lines[].italic` | 否 | 是否斜体（布尔值） |
| `lines[].underline` | 否 | 是否下划线（布尔值） |
| `lines[].font_size_px` | 否 | 像素字号；不填时自动按 `bbox` 高度估算 |
| `lines[].font` | 否 | 单独指定该行字体 |
| `lines[].align` | 否 | `left`（默认）/ `center` / `right` |
| `lines[].rotation` | 否 | 旋转角度（度，默认 `0`） |

---

## 五、常见问题与排查

1. **打开 `.pptx` 后中文变成宋体**：
   - 脚本已同时写入 `<a:latin>`、`<a:ea>`、`<a:cs>` 字体节点。如果在 `Windows` 上打开且未安装 `PingFang SC`，请在命令行加 `--font "Microsoft YaHei"` 重新生成。
2. **拆层后某块文字边缘少了 1～2 个字（脚本提示「疑似裁边」）**：
   - 属于分层模型返回的 `bounding_box` 偏窄导致（实测 `max_images` 偏小时更易出现）。
   - 解决：增大 `--max-images`（如 `16～20`）并在提示词中强调“图标与文字分开拆层，保留完整文字边缘”；或直接切到 **模式 A** 用无字底图 + 原生文本框。
3. **底部小字仍为图片、不能双击改字**：
   - 火山方舟 `Seedream 5.5` 仅对**纯文字图层**自动返回 `text_recognition`；若名额不足把“图标+文字”打包进同一图层，则不会返回富文本。
   - 解决：提高 `--max-images`，或改用 **模式 A** 提取全页文字。
4. **火山方舟返回 `ModelNotOpen`（404）**：
   - 在控制台「开通管理 → 视觉大模型」确认已开通 `doubao-seedream-5-5-261028`，并核对地域（默认 `cn-beijing`，若在上海开通请加 `--region cn-shanghai`）。刚点击开通通常有 **1～3 分钟**同步延迟。
5. **复杂数据图表（柱状图/折线图）不理想**：
   - 分层模型会将图表拆成图片切片或误切坐标轴，无法直接变成可编辑 `Excel` 数据源。建议在 `PPT` 中将图表区域保留为整块透明图层，或使用原数据重绘原生图表。
