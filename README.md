# PPT Reader — 计算机课件 Map-Reduce 翻译 + 智能分段精讲

一键将英文计算机/软件工程课程 PPT 逐页精准翻译成中文，并自动按主题切分为 3~5 页一组，生成"讲人话"的复习笔记。

## 工作流架构

```
┌─────────┐     ┌──────────────┐     ┌──────────────┐
│  Map    │ ──▶ │   Segment    │ ──▶ │   Reduce     │
│ 逐页翻译 │     │ 智能主题分段  │     │ 逐段精讲总结  │
└─────────┘     └──────────────┘     └──────────────┘
  N 页 PPT         ~N/4 段            ~N/4 份精讲
  一页不漏        自动检测边界        聚焦、具体、不抽象
```

- **Map**：逐页提取→逐页调用 DeepSeek API 翻译→每完成一页立刻写到 `temp_output.json`（不怕中断）
- **Segment**：双路信号（布局类型 + 内容相似度）自动检测 PPT 中的主题边界，按 3~5 页切段
- **Reduce**：每段独立调用 API 生成一份精讲——问 AI"这几页到底在讲什么"，而非把几十页压缩成一段抽象废话

## 快速开始

### macOS / Linux

```bash
# 1. 安装依赖
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# 2. 配置 API Key
cp .env.example .env
# 编辑 .env，填入 DEEPSEEK_API_KEY=sk-xxxxx

# 3. 运行（单个 PPT）
./run.sh OS-Chapter3-Processes.pptx
```

### Windows (PowerShell / CMD)

```powershell
# 1. 安装依赖
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

# 2. 配置 API Key
copy .env.example .env
# 编辑 .env，填入 DEEPSEEK_API_KEY=sk-xxxxx

# 3. 运行（直接用 python，不需要 run.sh）
python ppt_translator.py OS-Chapter3-Processes.pptx
```

> **Windows 用户注意**：`run.sh` 是给 macOS/Linux 用的 bash 脚本。Windows 下直接 `python ppt_translator.py` 即可，功能完全一样。

## 使用方式

```bash
# 单个 PPT（macOS/Linux）
./run.sh Database-Chapter7-Normalization.pptx

# 单个 PPT（Windows / 通用）
python ppt_translator.py Database-Chapter7-Normalization.pptx

# 批量处理（每个 PPT 独立输出文件夹）
python ppt_translator.py OS-Chapter3.pptx Compilers-Chapter5.pptx

# 通配符批量
python ppt_translator.py *.pptx

# 不带参数 → 使用 .env 中的 INPUT_PPTX
python ppt_translator.py
```

## 输出文件

每个 PPT 在 `output/<课件名>/` 下生成三个文件：

| 文件 | 用途 | 什么时候看 |
|------|------|-----------|
| `full_translation.md` | 逐页原文+译文双语对照 | 详细阅读、审校 |
| `final_summary.md` | 按主题分段的精讲笔记 | **期末复习（主要看这个）** |
| `temp_output.json` | 中间持久化数据 | 不用管，脚本自动维护 |

```
output/
├── Database-Chapter7-Normalization/
│   ├── full_translation.md       ← 逐页双语翻译
│   ├── final_summary.md           ← 按主题分段的精讲笔记
│   ├── temp_output.json           ← 断点续传用
│   └── ppt_translator.log
├── OS-Chapter3-Processes/         ← 另一门课
└── Compilers-Chapter5-Parsing/    ← 又一门课
```

## 断点续传

翻译过程中如果网络断了/API 挂了/电脑没电了：

```bash
# 直接重新运行同一命令，已翻译的页面全部自动跳过
python ppt_translator.py OS-Chapter3-Processes.pptx
```

> 原理：每翻译完一页立即写入 `output/<课件名>/temp_output.json`，重新运行时检测已完成页码并跳过。

## 配置说明（.env）

```bash
# API 配置
DEEPSEEK_API_KEY=sk-xxxxx          # 必填
DEEPSEEK_BASE_URL=https://api.deepseek.com

# 模型选择
DEEPSEEK_MODEL=deepseek-chat       # Map 翻译用（V3，速度快）
REDUCE_MODEL=deepseek-chat         # Reduce 精讲用（V3 够用，R1 慢 3-5 倍）

# 性能
CONCURRENT_CHUNKS=4                # 精讲并发数（1=串行，4=快 4 倍）
OUTPUT_ROOT=output                 # 输出根目录
```

## 注意事项

### ✅ 课件命名
**给 PPT 取个有意义的名字**。输出文件夹名来自文件名——`input.pptx` 会变成 `output/input/`，多门课全混在一起。正确做法：

```
❌ input.pptx, 课件.pptx, 1.pptx
✅ OS-Chapter3-Processes.pptx
✅ Database-Chapter7-Normalization.pptx
✅ Compilers-Chapter5-Parsing.pptx
```

### ✅ API 费用
- Token 消耗取决于 PPT 页数和每页文字密度。以 DeepSeek 当前定价，一份 30~50 页的典型课件翻译+精讲大约几毛钱
- 空页（纯图片/无文字）不消耗 API 调用

### ✅ 图片 OCR
- 自动识别幻灯片中的图片，用本地 OCR（pytesseract）提取图中文字
- 过滤装饰性小图（< 150px 或 < 15KB），只处理有意义的图表/截图
- 提取结果标记为 `[图片文字]: ...`，融入翻译流水线
- **macOS**：需安装 `brew install tesseract`
- **Windows**：需从 [UB-Mannheim/tesseract](https://github.com/UB-Mannheim/tesseract/wiki) 下载安装，安装时勾选中文语言包
- 不需要可关闭：在 `.env` 中设置 `IMAGE_MODE=off`

### ✅ 空页处理
- 纯图片/无文字页面中的图片仍会被 OCR，但文本区域为空时标记为 `[此页无文本内容]`
- 文字极少的分隔页会被用于辅助主题分段

### ✅ 重新生成精讲
如果对精讲结果不满意，只想重跑 Reduce 阶段（不动翻译）：

```bash
# macOS/Linux
rm output/XXX/final_summary.md
python ppt_translator.py XXX.pptx

# Windows
del output\XXX\final_summary.md
python ppt_translator.py XXX.pptx
```

> Map 阶段会自动跳过已翻译页面，仅重跑分段+精讲。

### ⚠️ 已知限制

**OCR 图片识别**
- **能处理**：表格截图、代码截图、带英文标注的架构图、纯文字截图
- **不能处理**：数学符号图（关系代数、逻辑符号）、手写公式、流程图（框+箭头无文字标注）、照片
- 原因：tesseract 是英文 OCR 引擎，不认识数学符号和图形结构
- 如果需要真正"看懂"图表，可自行扩展 GPT-4V / Claude Vision API（但需额外 Key）

**其他**
- 极少数 PPT 的文本框嵌套过深可能漏提取（日志中"空页"数异常多时留意）
- DeepSeek API 偶尔繁忙会触发重试，单页最多重试 3 次

## 依赖

```
python-pptx>=0.6.21
requests>=2.31.0
tenacity>=8.2.0
python-dotenv>=1.0.0
```

## License

MIT

---

> 🤖 本项目全部代码由 [Claude Code](https://claude.ai/code) 辅助生成（Vibe Coding）。
