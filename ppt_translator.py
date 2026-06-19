#!/usr/bin/env python3
"""
PPT Map-Reduce 翻译与知识总结工具
=====================================
架构说明：
  Map 阶段    —— 逐页提取文本 → 逐页调用 Deepseek API 翻译 → 实时持久化
  Segment 阶段 —— 多信号融合（布局类型 + 内容相似度）自动检测主题边界，按 2~5 页切段
  Reduce 阶段  —— 逐段调用 deepseek-reasoner 生成"讲人话"的精讲笔记（非全局抽象）

核心设计理念：
  - 绝不合并页面，确保"一页不漏"
  - 每翻译完一页立刻落盘，防止网络中断导致数据丢失
  - 严格 System Prompt 约束模型行为，禁止概括/压缩/跳过
  - 智能检测 PPT 主题边界，每 4-5 页生成一段聚焦精讲（告别抽象全局总结）
  - 每个 PPT 的输出存放在独立文件夹，支持递增命名，多次翻译不覆盖

用法：
  python ppt_translator.py input.pptx              # 指定文件
  python ppt_translator.py                          # 使用 .env 中 INPUT_PPTX 的值
  python ppt_translator.py input/*.pptx             # 批量处理（每个文件独立文件夹）
"""

import io
import json
import os
import re
import sys
import time
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Optional

import requests
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

# OCR 依赖（可选，未安装时优雅降级）
try:
    import pytesseract
    HAS_TESSERACT = True
except ImportError:
    pytesseract = None  # type: ignore
    HAS_TESSERACT = False
from tenacity import (
    retry,
    stop_after_attempt,
    wait_exponential,
    retry_if_exception_type,
    before_sleep_log,
)
from dotenv import load_dotenv

# ============================================================
# 配置区：优先级为 .env > 脚本内默认值
# ============================================================
load_dotenv()

# Deepseek 配置（Map 阶段翻译用）
DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY", "")
DEEPSEEK_BASE_URL = os.getenv("DEEPSEEK_BASE_URL", "https://api.deepseek.com")
DEEPSEEK_MODEL = os.getenv("DEEPSEEK_MODEL", "deepseek-chat")

# Reduce 阶段总结用（deepseek-chat 速度快，分段精讲不需要深度推理）
REDUCE_MODEL = os.getenv("REDUCE_MODEL", "deepseek-chat")

# 分段精讲并发数（设为 1 即串行，3~5 可大幅提速）
CONCURRENT_CHUNKS = int(os.getenv("CONCURRENT_CHUNKS", "4"))

# 输出根目录（所有翻译结果统一放在这个目录下）
OUTPUT_ROOT = os.getenv("OUTPUT_ROOT", "output")

# 图片识别模式：ocr（本地 OCR 提取文字）/ off（跳过所有图片）
IMAGE_MODE = os.getenv("IMAGE_MODE", "ocr")

# 图片过滤阈值（跳过小图/装饰图）
IMAGE_MIN_WIDTH = int(os.getenv("IMAGE_MIN_WIDTH", "150"))    # 像素
IMAGE_MIN_HEIGHT = int(os.getenv("IMAGE_MIN_HEIGHT", "150"))
IMAGE_MIN_SIZE_KB = int(os.getenv("IMAGE_MIN_SIZE_KB", "15"))  # KB

# 重试配置
MAX_RETRIES = 3

# ============================================================
# 日志配置（控制台输出；文件日志在创建输出目录后再挂载）
# ============================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
logger = logging.getLogger(__name__)


def _attach_file_logger(output_dir: str):
    """将文件日志挂载到指定目录下"""
    log_path = Path(output_dir) / "ppt_translator.log"
    fh = logging.FileHandler(str(log_path), encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logging.getLogger().addHandler(fh)


# ============================================================
# 输出目录管理 —— 自动递增命名
# ============================================================

def sanitize_name(name: str) -> str:
    """
    将 PPT 文件名转换为合法的文件夹名。
    - 去除 .pptx 后缀
    - 空格/特殊字符替换为连字符
    - 多个连字符合并为一个
    """
    name = re.sub(r"\.pptx$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"[^\w\-\.]", "-", name)
    name = re.sub(r"-{2,}", "-", name)
    name = name.strip("-.")
    return name or "unnamed"


def setup_output_dir(pptx_path: str, root: str = OUTPUT_ROOT) -> str:
    """
    为本次翻译任务获取输出目录（优先复用已有目录以支持断点续传）。

    规则：
      output/<ppt-name>/            ← 首次创建
      output/<ppt-name>/            ← 再次运行→复用（断点续传，不覆盖）

    如需全新开始，手动删除对应的输出目录即可。

    Args:
        pptx_path: 输入的 PPTX 文件路径
        root: 输出根目录

    Returns:
        str: 输出目录的绝对路径
    """
    base_name = sanitize_name(Path(pptx_path).name)
    root_path = Path(root)
    root_path.mkdir(parents=True, exist_ok=True)

    # 尝试 output/<name>/
    candidate = root_path / base_name
    if not candidate.exists():
        candidate.mkdir(parents=True, exist_ok=True)
        logger.info(f"创建输出目录: {candidate}/")
        return str(candidate)

    # 目录已存在 → 直接复用（支持断点续传和增量更新）
    # 只有当用户明确要求"全新开始"时才递增编号
    logger.info(f"复用已有输出目录: {candidate}/ (断点续传模式)")
    return str(candidate)


# ============================================================
# 辅助工具函数
# ============================================================

def safe_api_call(func, *args, **kwargs):
    """
    手动重试包装器（兜底方案）。
    当 tenacity 装饰器因不可预见的异常失效时，仍能保证最多 3 次重试。
    """
    last_exception = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return func(*args, **kwargs)
        except requests.exceptions.Timeout as e:
            last_exception = e
            logger.warning(f"请求超时 (第 {attempt}/{MAX_RETRIES} 次): {e}")
            if attempt < MAX_RETRIES:
                time.sleep(2 ** attempt)
        except requests.exceptions.ConnectionError as e:
            last_exception = e
            logger.warning(f"连接错误 (第 {attempt}/{MAX_RETRIES} 次): {e}")
            if attempt < MAX_RETRIES:
                time.sleep(2 ** attempt)
        except requests.exceptions.HTTPError as e:
            last_exception = e
            status = getattr(e.response, "status_code", None)
            if status and 500 <= status < 600:
                logger.warning(f"服务端错误 {status} (第 {attempt}/{MAX_RETRIES} 次): {e}")
                if attempt < MAX_RETRIES:
                    time.sleep(2 ** attempt)
            else:
                raise
        except Exception as e:
            last_exception = e
            logger.warning(f"未知错误 (第 {attempt}/{MAX_RETRIES} 次): {e}")
            if attempt < MAX_RETRIES:
                time.sleep(2 ** attempt)
    raise last_exception  # type: ignore


# ============================================================
# 第 1 部分：PPT 文本提取
# ============================================================

def is_meaningful_image(img_bytes: bytes, width_px: int, height_px: int) -> bool:
    """
    过滤装饰性小图/图标。
    条件：尺寸 > 阈值 且 文件大小 > 阈值。
    """
    if width_px < IMAGE_MIN_WIDTH or height_px < IMAGE_MIN_HEIGHT:
        return False
    if len(img_bytes) < IMAGE_MIN_SIZE_KB * 1024:
        return False
    return True


def ocr_image(img_bytes: bytes) -> str:
    """
    对图片二进制数据执行 OCR，提取其中的文字。

    使用 tesseract（英文为主，同时识别常见拉丁字符）。
    返回提取到的文字；如果 OCR 未安装或失败，返回空字符串。
    """
    if not HAS_TESSERACT:
        logger.warning("  [OCR] pytesseract 未安装，跳过图片文字提取")
        return ""

    try:
        image = Image.open(io.BytesIO(img_bytes))
        # 转 RGB（处理 RGBA / 调色板模式）
        if image.mode not in ("RGB", "L"):
            image = image.convert("RGB")

        text = pytesseract.image_to_string(image, lang="eng").strip()

        # 过滤掉纯噪音结果（全是非字母数字字符）
        alnum = re.sub(r"[^a-zA-Z0-9]", "", text)
        if len(alnum) < 3:
            return ""

        return text
    except Exception as e:
        logger.warning(f"  [OCR] 图片处理失败: {e}")
        return ""


def extract_images_from_slide(slide) -> list[str]:
    """
    从幻灯片中提取所有"有意义"图片，并返回 OCR 结果列表。

    Returns:
        list[str]: 每张图片提取到的文字（空结果已过滤）
    """
    if IMAGE_MODE == "off":
        return []

    results = []
    for shape in slide.shapes:
        if shape.shape_type != 13:  # MSO_SHAPE_TYPE.PICTURE
            continue
        try:
            img_bytes = shape.image.blob
            # 估算像素尺寸（EMU → px, 1 inch = 914400 EMU, assume 96 dpi）
            width_px = int(shape.width / 914400 * 96)
            height_px = int(shape.height / 914400 * 96)

            if not is_meaningful_image(img_bytes, width_px, height_px):
                continue

            text = ocr_image(img_bytes)
            if text:
                results.append(text)
        except Exception as e:
            logger.warning(f"  [图片] 提取图片失败: {e}")
            continue

    return results


def extract_text_from_slide(slide) -> str:
    """
    从 pptx Slide 对象中提取所有文本。
    遍历 slide.shapes，收集所有含文本的 shape 中的文字。
    多个文本框之间用换行分隔，保留原始排版层次感。
    """
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                para_text = paragraph.text.strip()
                if para_text:
                    texts.append(para_text)

        if shape.has_table:
            table = shape.table
            for row in table.rows:
                row_texts = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if row_texts:
                    texts.append(" | ".join(row_texts))

        if shape.shape_type == 6:  # MSO_SHAPE_TYPE.GROUP
            _extract_from_group(shape, texts)

    # ---- 图片 OCR ----
    image_texts = extract_images_from_slide(slide)
    for img_text in image_texts:
        texts.append(f"[图片文字]: {img_text}")

    return "\n".join(texts)


def _extract_from_group(group_shape, texts: list):
    """递归提取组合图形内的文本"""
    for shape in group_shape.shapes:
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                para_text = paragraph.text.strip()
                if para_text:
                    texts.append(para_text)
        if shape.has_table:
            table = shape.table
            for row in table.rows:
                row_texts = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if row_texts:
                    texts.append(" | ".join(row_texts))
        if shape.shape_type == 6:
            _extract_from_group(shape, texts)


def load_pptx(file_path: str) -> Presentation:
    """加载 PPTX 文件，带错误处理。"""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {file_path}")
    if not path.suffix.lower() == ".pptx":
        raise ValueError(f"文件不是 .pptx 格式: {file_path}")
    try:
        prs = Presentation(str(path))
        logger.info(f"成功加载 PPTX 文件: {file_path}，共 {len(prs.slides)} 页")
        return prs
    except Exception as e:
        raise ValueError(f"无法解析 PPTX 文件 ({file_path}): {e}")


# ============================================================
# 第 2 部分：Map 阶段 —— 单页翻译
# ============================================================

def call_deepseek_api(
    messages: list[dict],
    model: str = DEEPSEEK_MODEL,
    temperature: float = 0.1,
    max_tokens: int = 4096,
) -> str:
    """
    调用 Deepseek Chat Completion API（兼容 OpenAI /v1/chat/completions 格式）。
    """
    url = f"{DEEPSEEK_BASE_URL}/v1/chat/completions"
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {DEEPSEEK_API_KEY}",
    }
    payload = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": max_tokens,
    }

    resp = requests.post(url, headers=headers, json=payload, timeout=120)
    resp.raise_for_status()
    data = resp.json()

    if "choices" not in data or len(data["choices"]) == 0:
        raise ValueError(f"API 返回异常，缺少 choices: {json.dumps(data, ensure_ascii=False)}")

    content = data["choices"][0].get("message", {}).get("content", "")
    if not content:
        raise ValueError(f"API 返回空内容: {json.dumps(data, ensure_ascii=False)}")

    return content.strip()


def build_translation_system_prompt() -> str:
    """构建 Map 阶段翻译用的 System Prompt。"""
    return """你是一名顶尖的计算机科学课程翻译专家，精通中英双语，尤其擅长计算机、软件工程领域的专业文献翻译。

你的任务是将英文 PPT 页面内容逐页翻译成高质量的中文。请严格遵守以下规则：

1. **严格按原文结构翻译**
   - 原文有多少个段落/要点，译文就要有对应数量的段落/要点。
   - 每个项目符号（bullet point）、每个编号列表项都必须单独翻译，不得合并。
   - 不允许将多段内容概括为一两句话。

2. **专业术语保留规则**
   - 计算机专业术语必须保留英文原文（如 Mutex、Deadlock、Lifecycle、Scheduler、Cache、Race Condition 等）。
   - 首次出现的关键术语请在译文后用括号标注中文译名，例如：Mutex（互斥锁）、Deadlock（死锁）。
   - 后续重复出现的术语可以只保留英文。

3. **代码与公式保护规则**
   - 代码块、伪代码、命令示例必须原封不动保留，不做任何翻译。
   - 数学公式、表达式、变量名保持原样。
   - 如果某段内容主要是代码，只需翻译代码周围的注释和说明文字。

4. **格式要求**
   - 请保持原文的层级结构（标题、子标题、正文的区分）。
   - 如果原文中存在 Markdown 格式标记（如 **粗体**、`代码`），请保留。

5. **禁止行为**
   - 禁止输出"（此处内容省略）"或"（详见原文）"等跳过标记。
   - 禁止对内容进行主观评价或补充解释。
   - 禁止改变原文的技术含义。

请严格按照以上规则，逐段翻译以下 PPT 页面内容。"""


def translate_single_page(
    original_text: str,
    page_num: int,
    model: str = DEEPSEEK_MODEL,
) -> str:
    """翻译单页 PPT 文本（Map 阶段核心函数）。"""
    system_prompt = build_translation_system_prompt()

    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": f"请翻译以下第 {page_num} 页的 PPT 内容：\n\n{original_text}"},
    ]

    logger.info(f"  [Map] 开始翻译第 {page_num} 页 (原文 {len(original_text)} 字符)...")

    @retry(
        stop=stop_after_attempt(MAX_RETRIES),
        wait=wait_exponential(multiplier=1, min=2, max=30),
        retry=retry_if_exception_type(
            (requests.exceptions.Timeout, requests.exceptions.ConnectionError)
        ),
        before_sleep=before_sleep_log(logger, logging.WARNING),
    )
    def _translate_with_retry():
        return call_deepseek_api(messages, model=model)

    try:
        translated = _translate_with_retry()
    except requests.exceptions.HTTPError as e:
        status = getattr(e.response, "status_code", None)
        if status and status < 500:
            logger.error(f"  [Map] 第 {page_num} 页 API 客户端错误 {status}: {e}")
            raise
        logger.warning(f"  [Map] 第 {page_num} 页 tenacity 重试耗尽，启用手工兜底重试...")
        translated = safe_api_call(call_deepseek_api, messages, model=model)
    except Exception as e:
        logger.warning(f"  [Map] 第 {page_num} 页 tenacity 重试耗尽 ({e})，启用手工兜底重试...")
        translated = safe_api_call(call_deepseek_api, messages, model=model)

    logger.info(f"  [Map] 第 {page_num} 页翻译完成 (译文 {len(translated)} 字符)")
    return translated


# ============================================================
# 第 3 部分：中间状态持久化
# ============================================================

def save_intermediate_result(
    page_num: int,
    original: str,
    translated: str,
    output_file: str,
):
    """
    实时追加一页翻译结果到本地 JSON 文件（原子写入）。
    """
    if Path(output_file).exists():
        try:
            with open(output_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (json.JSONDecodeError, IOError) as e:
            logger.warning(f"读取临时文件失败 ({e})，将创建新文件")
            data = {"slides": [], "last_updated": ""}
    else:
        data = {"slides": [], "last_updated": ""}

    existing_idx = None
    for i, slide in enumerate(data["slides"]):
        if slide["page"] == page_num:
            existing_idx = i
            break

    entry = {"page": page_num, "original": original, "translated": translated}

    if existing_idx is not None:
        data["slides"][existing_idx] = entry
        logger.info(f"  [持久化] 更新第 {page_num} 页记录")
    else:
        data["slides"].append(entry)
        logger.info(f"  [持久化] 追加第 {page_num} 页记录")

    data["last_updated"] = datetime.now().isoformat()

    tmp_file = output_file + ".tmp"
    with open(tmp_file, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_file, output_file)


def load_intermediate_results(output_file: str) -> list[dict]:
    """从临时文件加载已翻译的结果。"""
    if not Path(output_file).exists():
        raise FileNotFoundError(f"中间结果文件不存在: {output_file}")

    with open(output_file, "r", encoding="utf-8") as f:
        data = json.load(f)

    slides = data.get("slides", [])
    slides.sort(key=lambda x: x["page"])
    logger.info(f"从 {output_file} 加载了 {len(slides)} 条翻译记录")
    return slides


def check_interrupted_resume(output_file: str) -> set:
    """检查已完成翻译的页码集合（用于断点续传）。"""
    if not Path(output_file).exists():
        return set()
    try:
        with open(output_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        done = {slide["page"] for slide in data.get("slides", [])}
        if done:
            logger.info(f"检测到已完成 {len(done)} 页翻译，将跳过这些页面: {sorted(done)}")
        return done
    except Exception:
        return set()


# ============================================================
# 第 4 部分：Reduce 阶段 —— 全局知识聚合总结
# ============================================================

# ============================================================
# 第 4 部分：智能主题分段
# ============================================================

# 精确匹配：真正的标题/分隔页布局（不是 "Title and Content" 这种标准内容页）
SECTION_LAYOUT_NAMES = {
    "title slide", "1_title slide", "section header",
    "title only",    # 只有标题没有正文 → 可能是分隔页
    "blank",         # 空白页 → 可能是章节间的过渡
    "agenda", "outline", "overview", "chapter", "part", "topic",
}

# 明确排除：这些是标准内容页布局，不是分隔页
CONTENT_LAYOUT_KEYWORDS = [
    "title and content", "two content", "comparison", "content with caption",
    "picture with caption", "content", "body",
]


def detect_slide_layout_type(slide) -> str:
    """
    检测幻灯片的布局类型（精确匹配）。

    返回:
      'title_slide'   — 真正的封面/大标题页（如 "Title Slide"）
      'section_divider' — 章节分隔页（如 "Title Only"、"Blank"、"Section Header"）
      'agenda'        — 目录/大纲页
      'content'       — 标准内容页（如 "Title and Content"）
      'empty'         — 无文本内容
    """
    try:
        layout_name = slide.slide_layout.name.lower().strip()
    except Exception:
        layout_name = ""

    # 精确匹配：整个布局名在分隔页集合中
    if layout_name in SECTION_LAYOUT_NAMES:
        if "title slide" in layout_name:
            return "title_slide"
        if layout_name in ("agenda", "outline", "overview"):
            return "agenda"
        return "section_divider"

    # 检查是否是已知的内容页布局
    for keyword in CONTENT_LAYOUT_KEYWORDS:
        if keyword in layout_name:
            return "content"

    # 未知布局 → 靠内容信号判断
    text = extract_text_from_slide(slide)
    if not text.strip():
        return "empty"

    # 文本极短（<150 字符，≤2 行）→ 可能是分隔页
    lines = [l for l in text.split("\n") if l.strip()]
    if len(lines) <= 2 and len(text) < 150:
        has_allcaps = any(l.isupper() or l.istitle() for l in lines if len(l) > 5)
        if has_allcaps:
            return "section_divider"

    return "content"


def compute_slide_similarity(text_a: str, text_b: str) -> float:
    """
    计算两页幻灯片之间的内容相似度（基于关键词 Jaccard 系数）。

    用于检测：相邻两页是否在讲同一主题。
    """
    def tokenize(t: str) -> set:
        # 提取英文单词和中文词（简单分词）
        words = set()
        # 英文单词（转小写，过滤短词）
        for w in re.findall(r"[a-zA-Z]{3,}", t.lower()):
            words.add(w)
        # 中文双字/三字片段（简单 n-gram，过滤数字和标点）
        clean = re.sub(r"[^一-鿿]", "", t)
        for i in range(len(clean) - 1):
            words.add(clean[i:i + 2])
        return words

    tokens_a = tokenize(text_a)
    tokens_b = tokenize(text_b)

    if not tokens_a or not tokens_b:
        return 0.0

    intersection = tokens_a & tokens_b
    union = tokens_a | tokens_b
    return len(intersection) / len(union)


def extract_slide_title(text: str, fallback: str = "未命名") -> str:
    """
    从幻灯片文本中抽取标题。
    跳过翻译指令/标记行（如"以下是第 X 页..."、"--- 第 X 页 ---"）。
    """
    for line in text.strip().split("\n"):
        clean = line.strip()
        # 跳过明显的元信息行
        if not clean or len(clean) <= 2:
            continue
        if re.match(r"^以下是第\s*\d+\s*页", clean):
            continue
        if re.match(r"^---\s*第\s*\d+\s*页\s*---", clean):
            continue
        if clean.startswith("### ") or clean.startswith("## "):
            clean = clean.lstrip("#").strip()
        if clean:
            return clean[:60]
    return fallback


def segment_slides_into_chunks(
    slides_data: list[dict],
    prs,
    all_pages_text: dict,
    max_chunk_size: int = 6,
    min_chunk_size: int = 3,
    similarity_percentile: float = 0.35,  # 相似度在底部 35% 才切
) -> list[dict]:
    """
    将全部幻灯片按主题自动分割成多个 Chunk。

    分割策略（多信号融合，保守分割）：
      1. 布局信号：Title Slide / Section Divider / Agenda → 强分割点
      2. 内容信号：相邻页相似度处于全部分布的底部 N% → 软分割点
      3. 长度约束：超过 max_chunk_size 强制切分

    Args:
        similarity_percentile: 相似度阈值百分位（0-1），越小越保守，分段越少。
                               0.35 表示仅底部 35% 的低相似度处才切割。
    """
    if not slides_data:
        return []

    total = len(slides_data)
    logger.info("[分段] 开始智能主题分段...")
    logger.info(f"[分段] 共 {total} 页有效幻灯片，目标每组 {min_chunk_size}~{max_chunk_size} 页")

    # 构建页码到索引的映射
    page_to_idx = {s["page"]: i for i, s in enumerate(slides_data)}
    page_to_slide = {s["page"]: s for s in slides_data}

    # 计算相邻页之间的相似度
    similarities = {}
    for i in range(len(slides_data) - 1):
        page_a = slides_data[i]["page"]
        page_b = slides_data[i + 1]["page"]
        sim = compute_slide_similarity(
            slides_data[i].get("translated", ""),
            slides_data[i + 1].get("translated", ""),
        )
        similarities[(page_a, page_b)] = sim

    # 检测布局类型
    layout_types = {}
    for page_num in all_pages_text:
        try:
            slide = prs.slides[page_num - 1]
            layout_types[page_num] = detect_slide_layout_type(slide)
        except Exception:
            layout_types[page_num] = "content"

    # ---- 确定分割点 ----
    break_before = set()  # 页码集合：从该页开始新 chunk

    # 第 1 页总是新 chunk 的开始
    break_before.add(slides_data[0]["page"])

    # 信号1：布局信号
    for page_num, layout_type in layout_types.items():
        if page_num not in page_to_slide:
            continue
        # 只有真正的分隔页/封面/大纲才作为强分割点
        # "content" 类型不触发分割，交给内容相似度判断
        if layout_type in ("title_slide", "section_divider", "agenda"):
            break_before.add(page_num)
            logger.info(
                f"  [分段] 第 {page_num} 页 → 分割点（布局: {layout_type}）"
            )

    # 信号2：内容相似度（百分位阈值，自适应不同 PPT 的密度）
    sorted_pages = sorted(page_to_slide.keys())
    sorted_sims = sorted(similarities.values()) if similarities else []
    n_sims = len(sorted_sims)

    if n_sims > 0:
        # 取底部 percentile 处的相似度作为阈值
        cutoff_idx = max(0, int(n_sims * similarity_percentile))
        sim_threshold = sorted_sims[cutoff_idx] if cutoff_idx < n_sims else sorted_sims[-1]
        avg_sim = sum(sorted_sims) / n_sims
        logger.info(
            f"[分段] 相邻页相似度 — 均值: {avg_sim:.3f}, "
            f"百分位阈值(P{int(similarity_percentile*100)}): {sim_threshold:.3f}"
        )
    else:
        sim_threshold = 0.0
        avg_sim = 0.0

    for i in range(len(sorted_pages) - 1):
        page_a = sorted_pages[i]
        page_b = sorted_pages[i + 1]
        sim = similarities.get((page_a, page_b), 0.0)
        # 仅当相似度处于底部百分位时才切割
        if sim <= sim_threshold:
            if page_b not in break_before:
                break_before.add(page_b)
                logger.info(
                    f"  [分段] 第 {page_b} 页 → 分割点（相似度: {sim:.3f} ≤ 阈值 {sim_threshold:.3f})"
                )

    # 按页码排序所有分割点
    break_points = sorted(break_before)

    # ---- 按分割点切分 + 长度约束 ----
    chunks = []
    chunk_idx = 0
    current_slides = []

    for page in sorted_pages:
        # 如果是分割点且当前 chunk 非空，收口
        if page in break_before and current_slides:
            # 如果当前 chunk 太小（< min_chunk_size），不切割，合并到下一个
            if len(current_slides) < min_chunk_size:
                logger.info(
                    f"  [分段] 跳过分割点第 {page} 页（前一组只有 {len(current_slides)} 页，予以合并）"
                )
            else:
                chunk_idx += 1
                chunks.append(_build_chunk(chunk_idx, current_slides))
                current_slides = []

        current_slides.append(page_to_slide[page])

        # 长度约束：超过 max_chunk_size 强制切分
        if len(current_slides) >= max_chunk_size:
            chunk_idx += 1
            chunks.append(_build_chunk(chunk_idx, current_slides))
            current_slides = []
            # 下一页作为新的分割起点
            next_page_idx = sorted_pages.index(page) + 1
            if next_page_idx < len(sorted_pages):
                break_before.add(sorted_pages[next_page_idx])

    # 收尾：最后一组
    if current_slides:
        # 如果最后一组太小且前面有段，合并到前一段
        if len(current_slides) < min_chunk_size and len(chunks) >= 1:
            prev = chunks[-1]
            prev["slides"].extend(current_slides)
            pages = [s["page"] for s in prev["slides"]]
            prev["page_range"] = (min(pages), max(pages))
            logger.info(
                f"  [分段] 末尾孤页(第{current_slides[0]['page']}页)合并到 Chunk {prev['idx']}"
            )
        else:
            chunk_idx += 1
            chunks.append(_build_chunk(chunk_idx, current_slides))

    logger.info(f"[分段] 分段完成！共 {len(chunks)} 个主题段落：")
    for c in chunks:
        logger.info(
            f"  Chunk {c['idx']}: {c['page_range'][0]}~{c['page_range'][1]} 页 "
            f"({c['page_range'][1] - c['page_range'][0] + 1} 页) — {c['title'][:40]}"
        )

    return chunks


def _build_chunk(idx: int, slides: list[dict]) -> dict:
    """构建单个 chunk 的数据结构"""
    pages = [s["page"] for s in slides]
    # 标题取自第一页的首行
    first_translated = slides[0].get("translated", "")
    title = extract_slide_title(first_translated, f"第{pages[0]}-{pages[-1]}页")
    return {
        "idx": idx,
        "title": title,
        "slides": slides,
        "page_range": (min(pages), max(pages)),
    }


# ============================================================
# 第 4.5 部分：逐段精讲（Chunk Summary）
# ============================================================

def build_chunk_summary_prompt(chunk_info: dict) -> str:
    """
    构建逐段精讲的 System Prompt。
    核心：不是全局抽象，而是告诉学生"这几页到底在讲什么"。
    """
    start_page = chunk_info["page_range"][0]
    end_page = chunk_info["page_range"][1]
    title = chunk_info["title"]

    return f"""你是一名资深的计算机科学课程助教，正在帮学生复习 PPT 课件。

## 你的任务
学生给了你 PPT 的第 {start_page}~{end_page} 页（共 {end_page - start_page + 1} 页）。这组幻灯片的核心主题是「{title}」。
请用清晰、具体的中文直接告诉学生：**这部分内容到底在讲什么**。

## 输出格式要求
请用 Markdown 输出，结构如下：

### 🎯 这组 PPT 的核心主题
用 2-3 句话直接说清楚：这几页在讲什么问题，在课程知识体系中的位置。

### 🔑 关键知识点（逐条精讲）
按 PPT 页码顺序，每条写清楚：
- **概念名（英文术语保留）**：具体解释，不要抄定义，用"说白了就是..."的方式讲人话
- 如果有公式/代码，逐行解析含义

### 🧮 例题/代码精析（如有）
- 题目在问什么？解题思路是什么？
- 代码每段在干什么？为什么这样写？

### ⚠️ 易错点 & 考点提示
- 哪些概念容易混淆？怎么区分？
- 考试可能怎么考？（选择/简答/计算/编程）

## ⛔ 严禁
- 不要写"本部分介绍了..."这种废话
- 不要概括成抽象的大道理，要具体到每个技术点
- 不要跳过任何一页的内容"""


def generate_chunk_summary(
    chunk: dict,
    total_chunks: int,
    model: str = REDUCE_MODEL,
) -> str:
    """
    为单个主题段落生成精讲总结。

    Args:
        chunk: 包含 slides、title、page_range 的字典
        total_chunks: 总段数（用于日志）
        model: 使用的模型

    Returns:
        str: 该段的 Markdown 精讲内容
    """
    chunk_idx = chunk["idx"]
    start, end = chunk["page_range"]

    # 拼接该段的所有译文
    parts = []
    for slide in chunk["slides"]:
        parts.append(f"--- 第 {slide['page']} 页 ---\n{slide['translated']}")
    chunk_text = "\n\n".join(parts)

    logger.info(
        f"  [精讲] Chunk {chunk_idx}/{total_chunks} (第{start}-{end}页, "
        f"{len(chunk_text)} 字符) — {chunk['title'][:40]}"
    )

    system_prompt = build_chunk_summary_prompt(chunk)
    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": f"请为以下 {len(chunk['slides'])} 页 PPT 内容生成精讲：\n\n{chunk_text}"},
    ]

    @retry(
        stop=stop_after_attempt(MAX_RETRIES),
        wait=wait_exponential(multiplier=1, min=2, max=30),
        retry=retry_if_exception_type(
            (requests.exceptions.Timeout, requests.exceptions.ConnectionError)
        ),
        before_sleep=before_sleep_log(logger, logging.WARNING),
    )
    def _summarize_with_retry():
        return call_deepseek_api(messages, model=model, temperature=0.2, max_tokens=4096)

    try:
        result = _summarize_with_retry()
    except requests.exceptions.HTTPError as e:
        status = getattr(e.response, "status_code", None)
        if status and status < 500:
            logger.error(f"  [精讲] Chunk {chunk_idx} API 客户端错误 {status}: {e}")
            raise
        logger.warning(f"  [精讲] Chunk {chunk_idx} tenacity 重试耗尽，手工兜底...")
        result = safe_api_call(call_deepseek_api, messages, model=model, temperature=0.2, max_tokens=4096)
    except Exception as e:
        logger.warning(f"  [精讲] Chunk {chunk_idx} tenacity 重试耗尽 ({e})，手工兜底...")
        result = safe_api_call(call_deepseek_api, messages, model=model, temperature=0.2, max_tokens=4096)

    logger.info(f"  [精讲] Chunk {chunk_idx} 完成 ({len(result)} 字符)")
    return result


def _format_chunk_result(chunk: dict, result: str) -> str:
    """格式化单个 chunk 的精讲结果（加上段落标题）。"""
    return (
        f"\n\n---\n\n"
        f"## 📖 第{chunk['page_range'][0]}-{chunk['page_range'][1]}页 "
        f"| {chunk['title']}\n\n"
        f"{result}"
    )


def generate_all_chunk_summaries(
    chunks: list[dict],
    output_dir: str,
    pptx_path: str,
    model: str = REDUCE_MODEL,
) -> tuple[str, str]:
    """
    为所有主题段落生成精讲，并拼接为完整笔记。

    Returns:
        (combined_summary, chunk_details_log): 汇总 Markdown 和各段详情日志
    """
    total = len(chunks)
    max_workers = min(CONCURRENT_CHUNKS, total)
    logger.info(f"[分段精讲] 共 {total} 个主题段落，并发数: {max_workers}...")

    # 并发执行，按 idx 收集结果（保证输出顺序）
    results_map = {}
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_chunk = {
            executor.submit(generate_chunk_summary, chunk, total, model): chunk
            for chunk in chunks
        }
        for future in as_completed(future_to_chunk):
            chunk = future_to_chunk[future]
            try:
                result = future.result()
                results_map[chunk["idx"]] = _format_chunk_result(chunk, result)
            except Exception as e:
                logger.error(f"[分段精讲] Chunk {chunk['idx']} 失败: {e}")
                results_map[chunk["idx"]] = _format_chunk_result(
                    chunk, f"> ⚠️ 此段精讲生成失败: {e}\n\n"
                )

    # 按 idx 顺序取出
    chunk_results = [results_map[c["idx"]] for c in chunks]

    # 拼接完整笔记
    combined = "\n".join([
        f"# 📝 PPT 分段精讲笔记",
        f"",
        f"> 源文件: {pptx_path}",
        f"> 生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"> 总页数: {sum(len(c['slides']) for c in chunks)} 页 | {total} 个主题段落",
        f"",
        f"---",
        f"",
        f"## 📑 目录",
        f"",
    ])

    # 生成目录
    toc_lines = []
    for c in chunks:
        toc_lines.append(
            f"- [{c['title']}](#{c['title'].replace(' ', '-').replace('|', '')}) "
            f"— 第{c['page_range'][0]}-{c['page_range'][1]}页"
        )
    combined += "\n".join(toc_lines)
    combined += "\n\n---\n"

    # 拼接各段
    combined += "".join(chunk_results)

    # 末尾索引
    combined += "\n\n---\n\n"
    combined += "## 📋 术语索引\n\n"
    combined += "*(可在完整翻译稿中 Ctrl+F 查找具体术语)*\n\n"

    logger.info(f"[分段精讲] 全部 {total} 段完成，总 {len(combined)} 字符")

    return combined, "\n\n".join(chunk_results)


def generate_full_translation_markdown(
    slides: list[dict],
    output_file: str,
    pptx_path: str,
) -> str:
    """
    将所有页面的原文与译文拼接为完整的双语对照 Markdown 文件。
    结构：每页先原文、后译文，方便直接阅读和审校。
    """
    lines = [
        f"# PPT 完整翻译稿",
        f"",
        f"> 生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"> 总页数: {len(slides)}",
        f"> 源文件: {pptx_path}",
        f"",
        "---",
        "",
    ]

    for slide in slides:
        page = slide["page"]
        original = slide.get("original", "")
        translated = slide.get("translated", "")

        lines.append(f"## 第 {page} 页")
        lines.append("")

        if original.strip():
            lines.append("### 📄 原文")
            lines.append("")
            lines.append(original)
            lines.append("")
        else:
            lines.append("### 📄 原文")
            lines.append("")
            lines.append("*(此页无文本内容)*")
            lines.append("")

        if translated.startswith("[翻译失败]"):
            lines.append("### ⚠️ 译文（翻译失败）")
            lines.append("")
            lines.append(f"> {translated}")
            lines.append("")
        elif translated == "[此页无文本内容]":
            lines.append("### 🌐 译文")
            lines.append("")
            lines.append("*(此页无文本内容)*")
            lines.append("")
        else:
            lines.append("### 🌐 译文")
            lines.append("")
            lines.append(translated)
            lines.append("")

        lines.append("---")
        lines.append("")

    markdown_content = "\n".join(lines)

    with open(output_file, "w", encoding="utf-8") as f:
        f.write(markdown_content)

    logger.info(f"完整翻译稿已保存到: {output_file} ({len(slides)} 页)")
    return markdown_content


# 注意：旧的 generate_final_summary 已被分段精讲取代。
# 下面保留一个兼容函数，内部委托给 generate_all_chunk_summaries。


def generate_final_summary_from_chunks(
    slides_data: list[dict],
    output_dir: str,
    pptx_path: str,
    prs,
    all_pages_text: dict,
    model: str = REDUCE_MODEL,
) -> str:
    """
    新的 Reduce 流程：智能分段 → 逐段精讲 → 拼接笔记。

    替代了旧的 generate_final_summary() 全局抽象总结。
    """
    # Step A: 智能分段
    chunks = segment_slides_into_chunks(
        slides_data=slides_data,
        prs=prs,
        all_pages_text=all_pages_text,
        max_chunk_size=5,       # 每组最多 5 页，保证聚焦
        min_chunk_size=3,       # 至少 3 页才独立成段
        similarity_percentile=0.35,  # 仅底部 35% 低相似度处切割
    )

    if not chunks:
        logger.error("[分段] 未能分出任何主题段落！")
        return "*分段失败，无法生成精讲笔记*"

    # Step B: 逐段精讲
    combined_summary, _ = generate_all_chunk_summaries(
        chunks=chunks,
        output_dir=output_dir,
        pptx_path=pptx_path,
        model=model,
    )

    return combined_summary


# ============================================================
# 第 5 部分：单文件处理流程
# ============================================================

def process_single_pptx(pptx_path: str) -> bool:
    """
    处理单个 PPTX 文件的完整 Map-Reduce 流程。

    1. 创建输出目录（自动递增命名）
    2. Map 阶段：逐页翻译 + 实时持久化（支持断点续传）
    3. 生成完整双语翻译稿
    4. 智能分段：检测 PPT 主题边界（多信号融合）
    5. 逐段精讲：每 2~5 页生成一份"讲人话"的精讲笔记

    Returns:
        bool: 是否全部成功
    """
    pptx_path = str(Path(pptx_path).resolve())

    # ---- 创建输出目录 ----
    output_dir = setup_output_dir(pptx_path, root=OUTPUT_ROOT)
    _attach_file_logger(output_dir)

    # 输出文件路径（全部放在该 PPT 专属文件夹内）
    temp_json = str(Path(output_dir) / "temp_output.json")
    translation_md = str(Path(output_dir) / "full_translation.md")
    summary_md = str(Path(output_dir) / "final_summary.md")

    logger.info("=" * 60)
    logger.info(f"PPT Map-Reduce 翻译工具启动")
    logger.info(f"输入文件: {pptx_path}")
    logger.info(f"输出目录: {output_dir}/")
    logger.info(f"翻译模型: {DEEPSEEK_MODEL}")
    logger.info(f"总结模型: {REDUCE_MODEL}")
    logger.info("=" * 60)

    # ---- Step 1: 加载 PPT ----
    try:
        prs = load_pptx(pptx_path)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        return False

    total_slides = len(prs.slides)
    logger.info(f"PPT 共 {total_slides} 页")

    # ---- Step 2: 提取所有页面的文本 ----
    all_pages_text = {}
    empty_pages = []

    for page_num, slide in enumerate(prs.slides, start=1):
        text = extract_text_from_slide(slide)
        all_pages_text[page_num] = text
        if not text.strip():
            empty_pages.append(page_num)
            logger.info(f"  [提取] 第 {page_num} 页 → 空页（无文本内容）")
        else:
            logger.info(f"  [提取] 第 {page_num} 页 → {len(text)} 字符")

    if empty_pages:
        logger.info(f"检测到 {len(empty_pages)} 个空页: {empty_pages}")

    # ---- Step 3: 检查断点续传 ----
    completed_pages = check_interrupted_resume(temp_json)

    # ---- Step 4: Map 阶段 —— 逐页严格循环翻译 ----
    logger.info("=" * 60)
    logger.info("Map 阶段：逐页翻译开始")
    logger.info("=" * 60)

    for page_num in range(1, total_slides + 1):
        if page_num in completed_pages:
            logger.info(f"[Map] 第 {page_num} 页 → 跳过（已完成）")
            continue

        original_text = all_pages_text[page_num]

        if not original_text.strip():
            save_intermediate_result(
                page_num=page_num, original="", translated="[此页无文本内容]",
                output_file=temp_json,
            )
            completed_pages.add(page_num)
            logger.info(f"[Map] 第 {page_num} 页 → 空页，已记录")
            continue

        try:
            translated = translate_single_page(original_text, page_num, model=DEEPSEEK_MODEL)
        except Exception as e:
            logger.error(f"[Map] 第 {page_num} 页翻译失败: {e}")
            save_intermediate_result(
                page_num=page_num, original=original_text,
                translated=f"[翻译失败] 错误: {str(e)}",
                output_file=temp_json,
            )
            completed_pages.add(page_num)
            continue

        save_intermediate_result(
            page_num=page_num, original=original_text, translated=translated,
            output_file=temp_json,
        )
        completed_pages.add(page_num)
        time.sleep(0.5)

    logger.info(f"Map 阶段完成！共处理 {total_slides} 页")

    # ---- Step 5: 加载全部翻译结果 ----
    slides_data = load_intermediate_results(temp_json)

    failed_pages = [s for s in slides_data if s["translated"].startswith("[翻译失败]")]
    if failed_pages:
        logger.warning(f"有 {len(failed_pages)} 页翻译失败: {[s['page'] for s in failed_pages]}")
        logger.warning("可以修复问题后重新运行脚本（断点续传将跳过已成功的页面）")

    # ---- Step 6: 生成完整双语翻译稿 ----
    logger.info("=" * 60)
    logger.info("生成完整翻译稿（双语对照）")
    logger.info("=" * 60)
    try:
        generate_full_translation_markdown(slides_data, output_file=translation_md, pptx_path=pptx_path)
    except Exception as e:
        logger.error(f"生成完整翻译稿失败: {e}")

    # ---- Step 7: 智能分段 + 逐段精讲 ----
    logger.info("=" * 60)
    logger.info("Reduce 阶段：智能分段 → 逐段精讲")
    logger.info("=" * 60)

    valid_slides = [
        s for s in slides_data
        if s["translated"] and not s["translated"].startswith("[翻译失败]") and s["translated"] != "[此页无文本内容]"
    ]

    if not valid_slides:
        logger.error("没有可用的译文来生成精讲！请检查翻译结果。")
        return False

    logger.info(f"使用 {len(valid_slides)} 页有效译文，开始智能分段...")

    try:
        summary = generate_final_summary_from_chunks(
            slides_data=valid_slides,
            output_dir=output_dir,
            pptx_path=pptx_path,
            prs=prs,
            all_pages_text=all_pages_text,
            model=REDUCE_MODEL,
        )
    except Exception as e:
        logger.error(f"[Reduce] 分段精讲生成失败: {e}")
        return False

    # ---- Step 8: 保存精讲笔记 ----
    with open(summary_md, "w", encoding="utf-8") as f:
        f.write(summary)

    logger.info(f"分段精讲笔记已保存到: {summary_md}")
    logger.info("=" * 60)
    logger.info("全部任务完成！")
    logger.info(f"  📁 输出目录:       {output_dir}/")
    logger.info(f"  📄 完整双语翻译稿: {translation_md}")
    logger.info(f"  📦 中间 JSON:      {temp_json}")
    logger.info(f"  📝 分段精讲笔记:   {summary_md}")
    logger.info("=" * 60)

    return True


# ============================================================
# 入口
# ============================================================

def main():
    """
    入口函数。
    支持：
      python ppt_translator.py                        # 使用 .env 中 INPUT_PPTX
      python ppt_translator.py file.pptx              # 单文件
      python ppt_translator.py a.pptx b.pptx          # 多文件批量处理
      python ppt_translator.py input/*.pptx           # shell glob 展开批量处理
    """
    # 收集输入文件
    if len(sys.argv) >= 2:
        input_files = sys.argv[1:]
    else:
        # 无命令行参数，回退到 .env 的 INPUT_PPTX
        default_input = os.getenv("INPUT_PPTX", "input.pptx")
        input_files = [default_input]

    logger.info(f"待处理文件: {len(input_files)} 个")
    for f in input_files:
        logger.info(f"  - {f}")

    success_count = 0
    fail_count = 0

    for pptx_file in input_files:
        try:
            if process_single_pptx(pptx_file):
                success_count += 1
            else:
                fail_count += 1
        except Exception as e:
            logger.error(f"处理 {pptx_file} 时发生未预期错误: {e}", exc_info=True)
            fail_count += 1

    # 汇总
    logger.info("=" * 60)
    logger.info(f"批量处理完成: 成功 {success_count} 个, 失败 {fail_count} 个")
    logger.info(f"所有输出存放在: {Path(OUTPUT_ROOT).resolve()}/")
    logger.info("=" * 60)

    sys.exit(0 if fail_count == 0 else 1)


if __name__ == "__main__":
    main()
