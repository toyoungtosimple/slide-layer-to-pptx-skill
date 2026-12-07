# slide-layer-to-pptx-skill

当前版本：**`v0.2.0`**（变更记录见 [CHANGELOG.md](CHANGELOG.md)）

将 `AI` 生成的不可编辑整页 `PPT` 图片或纯图片 `PDF` 还原为**文字可双击修改、浅底图片/图标可独立拖拽、可选无痕去水印**的标准 `.pptx` 文件。支持开放 `Agent Skills` 规范，兼容豆包工作（`Doubao Work`）、`WorkBuddy`、`Codex`、`Claude Code` 等环境。

---

## 核心模式

| 模式 | 适用环境 | 说明 |
|---|---|---|
| **模式 A（首选）**：内置去字底图 + 本地 `RapidOCR` + 自动抠图元 | 豆包工作客户端 / 具备图像去字能力的客户端 | 先用客户端内置 `Seedream 5.5` 清空文字与角落水印，再由本地纯 `CPU` 脚本提取文字并从浅底抠出照片与彩色图标，组装为 `.pptx`（无需外部付费接口） |
| **模式 B**：内置 `Seedream 5.5` 图层拆分 + 组装 | 豆包工作客户端 | 适合封面、复杂插画或重叠元素页，逐层导出后拼装为 `.pptx` |
| **模式 C**：本地素材 `0` 费用组装 | 任意客户端 / 本地终端 | 支持 `Seedream` 元数据目录、`.psd` 文件、透明 `PNG` 图层文件夹 |
| **模式 D（备选）**：火山方舟 `ark-run` 全自动接口 | 独立终端 / `WorkBuddy` / `Codex` | 仅在用户主动配置环境变量 `ARK_API_KEY` 时使用，支持 `--dry-run` 费用预估 |

详细参数、多页 `manifest.json` 规范与排查指南见 [skills/slide-layer-to-pptx/references/modes-and-troubleshooting.md](skills/slide-layer-to-pptx/references/modes-and-troubleshooting.md)。

---

## 安装方式

### 1. 通过 `Skills CLI` 安装（推荐：`Codex` / `Claude Code` / `WorkBuddy` 等）

```bash
npx -y skills add toyoungtosimple/slide-layer-to-pptx-skill -g --all
```

### 2. 豆包工作（`Doubao Work`）桌面客户端手动导入

1. 下载本仓库中的 `skills/slide-layer-to-pptx/` 文件夹（或在 `GitHub Releases` 下载最新打包 `.zip`，压缩包根目录直含 `SKILL.md`）。
2. 在豆包工作左侧进入 **「技能 · 连接器 · 伙伴」 → 「我的技能」 → 「新建 / 上传技能」**，拖入文件夹或上传 `.zip`。
3. 新建对话后拖入一张 `PPT` 图片即可使用。

### 3. 通过 `git clone` 安装

```bash
git clone https://github.com/toyoungtosimple/slide-layer-to-pptx-skill.git
```

将仓库内的 `skills/slide-layer-to-pptx` 复制或软链到你的客户端技能目录（例如 `~/.agents/skills/slide-layer-to-pptx`）。

---

## 升级方式

开放式 `Skill` 不会自动静默更新，请按你当初的安装方式手动升级：

- **`npx skills add` 安装的用户**：重新执行同一条命令精准覆盖更新（不建议盲目运行 `npx skills update`，避免误更新你安装的其他技能）：
  ```bash
  npx -y skills add toyoungtosimple/slide-layer-to-pptx-skill -g --all
  ```
- **豆包工作 / `.zip` 手动导入的用户**：下载新版文件夹或 `.zip`，删除旧版后重新导入覆盖。
- **`git clone` 安装的用户**：在本地克隆目录执行 `git pull`（若为复制安装，请重新覆盖目标目录）。

> 升级完成后请**新建一次对话**，否则旧会话仍会沿用此前加载的提示词。

查看本地脚本版本：

```bash
python3 skills/slide-layer-to-pptx/scripts/slide_to_pptx.py --version
```

---

## 最短使用示例

### 对话触发（在已导入本技能的客户端中）
直接拖入一张不可编辑 `PPT` 图片，发送：

> 把这张 `PPT` 转成可编辑的 `.pptx`

### 命令行直跑（已有无字底图 `clean_bg.png` 与原图 `slide.png`）

```bash
python3 skills/slide-layer-to-pptx/scripts/slide_to_pptx.py from-clean-bg \
  --bg clean_bg.png \
  --source-image slide.png \
  --auto-ocr --save-ocr texts.json \
  --extract-elements --contact-sheet \
  --out output.pptx
```

---

## 环境依赖

需要 `Python 3.10+`，全部本地步骤均运行在纯 `CPU` 上，**无需独立显卡、`CUDA` 或 `PyTorch`**：

```bash
# 核心必装
pip install Pillow python-pptx

# 推荐：离线纯 CPU 文字识别与浅底自动抠图元
pip install rapidocr-onnxruntime

# 按需选装
pip install psd-tools   # 导入 .psd 分层文件
pip install pypdfium2   # 多页 PDF 转 PNG
pip install requests    # 调用火山方舟接口（模式 D）
```

---

## 适用边界与隐私说明

- **浅底抠图边界**：`extract-elements` 针对白底/浅灰底卡片式汇报页优化；深色、渐变、摄影背景或彼此遮挡的重叠插画请使用图层拆分模式。
- **常见微调项**：复杂数据图表无法直接还原为原生 `Excel` 图表；极小圆圈序号、个别边框残边与窄框单字换行需在演示软件中手动微调。
- **验证状态说明**：`ocr`、`extract-elements`、`from-clean-bg`、`from-layers`（`Seedream` 目录）与 `ark-run --mode layered` 已实测通过；`.psd` 解析、`PDF` 转图与 `ark-run --mode clean-text` 实际扣费调用尚未完成端到端实测。
- **密钥与费用安全**：本仓库不包含任何个人数据或密钥。使用 `ark-run` 时仅从环境变量 `ARK_API_KEY` 读取密钥，请勿硬编码进代码或提交到公开仓库；正式调用前务必先执行 `--dry-run` 预估费用。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
