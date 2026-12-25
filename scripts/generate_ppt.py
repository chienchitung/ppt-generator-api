import io
import json
import logging
import os
import re
import unicodedata
import warnings

import requests
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt

logging.basicConfig(level=logging.INFO, encoding='utf-8')
logger = logging.getLogger(__name__)

# Logo downloads use verify=False (some app-store CDNs serve bad certs); suppress the resulting warning.
warnings.filterwarnings("ignore", category=requests.packages.urllib3.exceptions.InsecureRequestWarning)

# Color palette, matched to AppReviews AI's own product (app-reviews-ai-v3.vercel.app)
# "競品分析" section: ink-on-paper with a single highlighter-yellow accent, plus the
# site's own positive/negative sentiment colors.
COLOR_BG = RGBColor(0xF1, 0xF4, 0xF3)        # 頁面底色：淺薄荷灰
COLOR_CARD = RGBColor(0xFF, 0xFF, 0xFF)      # 卡片/內容底色：白
COLOR_BORDER = RGBColor(0xD9, 0xDF, 0xDD)    # 邊框：灰綠
COLOR_INK = RGBColor(0x14, 0x1C, 0x1A)       # 主要文字/標題：墨黑綠
COLOR_INK_SOFT = RGBColor(0x4A, 0x56, 0x52)  # 次要文字：淺墨色
COLOR_ACCENT = RGBColor(0xFF, 0xDE, 0x59)    # 強調色：螢光筆黃
COLOR_POSITIVE = RGBColor(0x1F, 0x5B, 0x94)  # 正面：藍
COLOR_NEGATIVE = RGBColor(0xB0, 0x38, 0x24)  # 負面：磚紅
COLOR_TRACK = RGBColor(0xEB, 0xEF, 0xED)     # 長條圖底軌：淺灰綠

FONT_NAME = "Microsoft JhengHei"
NO_DATA = "無資料"

# 版面（單位：英吋，投影片為 16 x 9）
MARGIN = 1.0
CONTENT_WIDTH = 14.0
CONTENT_TOP = 2.0
CONTENT_HEIGHT = 6.2
GAP = 0.4
PADDING = 0.4

LINE_HEIGHT = 1.35  # 行高相對字級的倍數，用來估算文字高度


def set_slide_size_to_16x9(prs):
    prs.slide_width = Inches(16)
    prs.slide_height = Inches(9)


# ---- 資料整理：缺少的欄位以 None 或空清單表示，不會中斷生成 ----

def safe_get(data, *keys, default=None):
    """依序取巢狀欄位，任一層缺失或型別不符就回傳 default，不會拋例外"""
    current = data
    for key in keys:
        if isinstance(current, dict) and key in current:
            current = current[key]
        else:
            return default
    return current


def to_number(value):
    """數值可能是 55、"55"、"55%" 或 "N/A"；無法辨識時回傳 None"""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"-?\d+(?:\.\d+)?", str(value).replace(",", ""))
    return float(match.group()) if match else None


def to_list(value):
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list):
        return []
    return [str(item).strip() for item in value if item is not None and str(item).strip()]


def format_number(value):
    return f"{value:,.0f}" if value == int(value) else f"{value:,.1f}"


# ---- 文字 ----

def text_units(text):
    """估算文字寬度，以一個全形字為 1"""
    return sum(1.0 if unicodedata.east_asian_width(char) in "WFA" else 0.6 for char in text)


def count_lines(text, size, width):
    units_per_line = max(1.0, width * 72 / size)
    return max(1, -int(-text_units(text) // units_per_line))


def shorten(text, max_units):
    if text_units(text) <= max_units:
        return text
    while text and text_units(text) > max_units - 1:
        text = text[:-1]
    return text.rstrip() + "…"


def blocks_height(blocks, size, width):
    """估算一組段落的高度（英吋）。blocks 為 (樣式, 文字) 清單，樣式為 heading / bullet / text"""
    points = 0.0
    for index, (style, text) in enumerate(blocks):
        font_size = size + 4 if style == "heading" else size
        usable = width - (size * 1.2 / 72 if style == "bullet" else 0)
        points += count_lines(text, font_size, usable) * font_size * LINE_HEIGHT + size * 0.35
        if style == "heading" and index > 0:
            points += size * 0.8
    return points / 72


def fit_blocks(blocks, width, height, max_size, min_size=12):
    """選出放得下的最大字級；最小字級仍放不下時，截短最長的段落"""
    for size in range(max_size, min_size - 1, -1):
        if blocks_height(blocks, size, width) <= height:
            return blocks, size
    blocks = list(blocks)
    while blocks_height(blocks, min_size, width) > height:
        index = max(range(len(blocks)), key=lambda i: len(blocks[i][1]))
        style, text = blocks[index]
        if len(text) <= 12:
            blocks.pop()  # 段落都已經很短，代表項目過多
            continue
        blocks[index] = (style, text.rstrip("…")[:int(len(text) * 0.85)] + "…")
    return blocks, min_size


def style_run(run, size, color, bold=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT_NAME
    # font.name 只設定西文字型，中文字型須另外指定
    properties = run._r.get_or_add_rPr()
    east_asian = properties.makeelement(
        "{http://schemas.openxmlformats.org/drawingml/2006/main}ea", {"typeface": FONT_NAME}
    )
    properties.find("{http://schemas.openxmlformats.org/drawingml/2006/main}latin").addnext(east_asian)


def make_text_frame(slide, left, top, width, height, anchor=MSO_ANCHOR.TOP):
    frame = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height)).text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    return frame


def add_line(slide, text, left, top, width, height, size, color=COLOR_INK, bold=False,
             anchor=MSO_ANCHOR.TOP, min_size=14):
    """單行文字；過長時縮小字級，再放不下就截短"""
    text = str(text)
    while size > min_size and count_lines(text, size, width) > 1:
        size -= 1
    while count_lines(text, size, width) > 1:
        text = text.rstrip("…")[:-2] + "…"
    frame = make_text_frame(slide, left, top, width, height, anchor)
    run = frame.paragraphs[0].add_run()
    run.text = text
    style_run(run, size, color, bold)


def add_blocks(slide, blocks, left, top, width, height, max_size=20):
    blocks, size = fit_blocks(blocks, width, height, max_size)
    frame = make_text_frame(slide, left, top, width, height)
    for index, (style, text) in enumerate(blocks):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(size * 0.35)
        if style == "heading" and index > 0:
            paragraph.space_before = Pt(size * 0.8)
        if style == "bullet":
            indent = int(Pt(size * 1.2))
            properties = paragraph._p.get_or_add_pPr()
            properties.set("marL", str(indent))
            properties.set("indent", str(-indent))
            properties.append(properties.makeelement(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", {"char": "•"}
            ))
        run = paragraph.add_run()
        run.text = text
        if style == "heading":
            style_run(run, size + 4, COLOR_INK, bold=True)
        else:
            style_run(run, size, COLOR_INK_SOFT)


def section(title, items):
    """小標題加上清單；沒有內容時標示無資料"""
    bullets = [("bullet", item) for item in to_list(items)]
    return [("heading", title)] + (bullets or [("text", NO_DATA)])


# ---- 圖形 ----

def add_rect(slide, left, top, width, height, fill, border=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    # 移除預設樣式，否則會帶入佈景主題的陰影
    style = shape._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if style is not None:
        shape._element.remove(style)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if border is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = border
        shape.line.width = Pt(1)
    return shape


def add_card(slide, left, top, width, height):
    add_rect(slide, left, top, width, height, COLOR_CARD, COLOR_BORDER)


def add_accent(slide, left, top, width=1.5):
    """標題下方的螢光筆黃線，與標題左緣對齊"""
    add_rect(slide, left, top, width, 0.08, COLOR_ACCENT)


def add_blank_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = COLOR_BG
    return slide


def download_logo(url, app_name):
    """下載 App 圖示並轉成 PNG；失敗時回傳 None，簡報仍會照常產生"""
    if not url:
        return None
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        response = requests.get(url, headers=headers, verify=False, timeout=10)
        response.raise_for_status()
        with Image.open(io.BytesIO(response.content)) as image:
            image = image.convert('RGBA')
            flattened = Image.new('RGB', image.size, (255, 255, 255))
            flattened.paste(image, mask=image.split()[3])
        output = io.BytesIO()
        flattened.save(output, 'PNG')
        return output.getvalue()
    except Exception as e:
        logger.error(f"Error downloading logo for {app_name}: {str(e)}")
        return None


def add_logo(slide, logo, left, top, size):
    slide.shapes.add_picture(io.BytesIO(logo), Inches(left), Inches(top), Inches(size), Inches(size))


# ---- 投影片 ----

def add_cover_slide(prs, title, subtitle):
    slide = add_blank_slide(prs)
    add_line(slide, title, MARGIN, 3.0, CONTENT_WIDTH, 1.1, 54, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    add_accent(slide, MARGIN, 4.35, 3.0)
    add_line(slide, subtitle, MARGIN, 4.75, CONTENT_WIDTH, 0.7, 28, COLOR_INK_SOFT)


def add_app_header_slide(prs, app_name, logo):
    slide = add_blank_slide(prs)
    if logo:
        add_rect(slide, MARGIN, 2.3, 1.8, 1.8, COLOR_CARD, COLOR_BORDER)
        add_logo(slide, logo, MARGIN + 0.2, 2.5, 1.4)
    add_line(slide, app_name, MARGIN, 4.4, CONTENT_WIDTH, 0.9, 44, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    add_accent(slide, MARGIN, 5.5, 3.0)
    add_line(slide, "應用程式分析", MARGIN, 5.85, CONTENT_WIDTH, 0.6, 24, COLOR_INK_SOFT)


def add_content_header(prs, title, logo=None):
    slide = add_blank_slide(prs)
    width = CONTENT_WIDTH - (1.4 if logo else 0)
    add_line(slide, title, MARGIN, 0.6, width, 0.75, 34, bold=True, anchor=MSO_ANCHOR.BOTTOM, min_size=20)
    add_accent(slide, MARGIN, 1.5)
    if logo:
        add_logo(slide, logo, MARGIN + CONTENT_WIDTH - 1.0, 0.6, 1.0)
    return slide


def add_text_card(slide, blocks, left, top, width, height, max_size=20):
    add_card(slide, left, top, width, height)
    add_blocks(slide, blocks, left + PADDING, top + PADDING, width - PADDING * 2, height - PADDING * 2, max_size)


def column_positions(count):
    width = (CONTENT_WIDTH - GAP * (count - 1)) / count
    return width, [MARGIN + index * (width + GAP) for index in range(count)]


def add_overview_slide(prs, app, app_name, logo):
    slide = add_content_header(prs, f"{app_name} - 概述", logo)
    width, lefts = column_positions(3)

    # 評分為 0 代表商店沒有提供評分
    ratings = [to_number(safe_get(app, 'ratings', store)) for store in ('ios', 'android')]
    count = to_number(safe_get(app, 'reviews', 'count'))
    stats = [
        ("App Store 評分", f"{ratings[0]:.1f}" if ratings[0] else NO_DATA),
        ("Google Play 評分", f"{ratings[1]:.1f}" if ratings[1] else NO_DATA),
        ("分析評論數", f"{format_number(count)} 則" if count is not None else NO_DATA),
    ]
    stat_height = 1.7
    for left, (label, value) in zip(lefts, stats):
        add_card(slide, left, CONTENT_TOP, width, stat_height)
        inner = width - PADDING * 2
        add_line(slide, label, left + PADDING, CONTENT_TOP + 0.25, inner, 0.35, 16, COLOR_INK_SOFT)
        add_line(slide, value, left + PADDING, CONTENT_TOP + 0.65, inner, 0.8, 38, bold=True)

    top = CONTENT_TOP + stat_height + GAP
    for left, (title, key) in zip(lefts, [("核心功能", 'core'), ("主要優勢", 'advantages'), ("待改進項目", 'improvements')]):
        add_text_card(slide, section(title, safe_get(app, 'features', key)),
                      left, top, width, CONTENT_HEIGHT - stat_height - GAP)


UX_LABELS = [
    ('memberlogin', "會員登入"), ('search', "搜尋功能"), ('product', "商品相關"),
    ('checkout', "結帳付款"), ('service', "客戶服務"), ('other', "其他"),
]


def add_ux_slide(prs, app, app_name, logo):
    slide = add_content_header(prs, f"{app_name} - 用戶體驗分析", logo)
    width, lefts = column_positions(2)

    # 左側：六個面向的分數長條圖
    left = lefts[0]
    add_card(slide, left, CONTENT_TOP, width, CONTENT_HEIGHT)
    add_line(slide, "體驗分數（滿分 100）", left + PADDING, CONTENT_TOP + PADDING, width - PADDING * 2, 0.45, 22, bold=True)
    label_width, value_width = 1.5, 0.95
    bar_left = left + PADDING + label_width
    bar_width = width - PADDING * 2 - label_width - value_width
    row_height = (CONTENT_HEIGHT - PADDING * 2 - 0.75) / len(UX_LABELS)
    for index, (key, label) in enumerate(UX_LABELS):
        score = to_number(safe_get(app, 'uxScores', key))
        middle = CONTENT_TOP + PADDING + 0.75 + row_height * (index + 0.5)
        add_line(slide, label, left + PADDING, middle - 0.25, label_width, 0.5, 18,
                 COLOR_INK_SOFT, anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, bar_left, middle - 0.13, bar_width, 0.26, COLOR_TRACK)
        if score is not None:
            score = min(100.0, max(0.0, score))
            if score > 0:
                add_rect(slide, bar_left, middle - 0.13, bar_width * score / 100, 0.26, COLOR_INK)
        add_line(slide, "無評論" if score is None else format_number(score),
                 bar_left + bar_width + 0.2, middle - 0.25, value_width - 0.2, 0.5,
                 20 if score is not None else 14, COLOR_INK if score is not None else COLOR_INK_SOFT,
                 bold=score is not None, anchor=MSO_ANCHOR.MIDDLE, min_size=12)

    # 右側：文字分析
    analysis = safe_get(app, 'uxAnalysis', default={})
    blocks = section("優勢", safe_get(analysis, 'strengths')) + section("改進建議", safe_get(analysis, 'improvements'))
    blocks += [("heading", "摘要"), ("text", safe_get(analysis, 'summary') or NO_DATA)]
    add_text_card(slide, blocks, lefts[1], CONTENT_TOP, width, CONTENT_HEIGHT)


def add_review_slide(prs, app, app_name, logo):
    slide = add_content_header(prs, f"{app_name} - 評論分析", logo)
    width, lefts = column_positions(2)
    inner = width - PADDING * 2

    # 左側：正負面比例與摘要
    left = lefts[0]
    add_card(slide, left, CONTENT_TOP, width, CONTENT_HEIGHT)
    positive = to_number(safe_get(app, 'reviews', 'stats', 'positive'))
    negative = to_number(safe_get(app, 'reviews', 'stats', 'negative'))
    for offset, label, value, color in [
        (0, "正面評論", positive, COLOR_POSITIVE), (inner / 2, "負面評論", negative, COLOR_NEGATIVE)
    ]:
        add_line(slide, label, left + PADDING + offset, CONTENT_TOP + PADDING, inner / 2, 0.35, 16, COLOR_INK_SOFT)
        add_line(slide, NO_DATA if value is None else f"{format_number(value)}%",
                 left + PADDING + offset, CONTENT_TOP + PADDING + 0.4, inner / 2, 0.8, 38, color, bold=True)
    bar_top = CONTENT_TOP + PADDING + 1.4
    add_rect(slide, left + PADDING, bar_top, inner, 0.26, COLOR_TRACK)
    share = lambda value: min(100.0, max(0.0, value or 0)) / 100
    positive_width = inner * share(positive)
    negative_width = min(inner * share(negative), inner - positive_width)
    if positive_width > 0:
        add_rect(slide, left + PADDING, bar_top, positive_width, 0.26, COLOR_POSITIVE)
    if negative_width > 0:
        add_rect(slide, left + PADDING + inner - negative_width, bar_top, negative_width, 0.26, COLOR_NEGATIVE)
    summary_top = bar_top + 0.7
    analysis = safe_get(app, 'reviews', 'analysis', default={})
    add_blocks(slide, [("heading", "摘要"), ("text", safe_get(analysis, 'summary') or NO_DATA)],
               left + PADDING, summary_top, inner, CONTENT_TOP + CONTENT_HEIGHT - PADDING - summary_top)

    # 右側：好評與問題
    add_text_card(slide,
                  section("用戶好評", safe_get(analysis, 'advantages')) + section("用戶反映的問題", safe_get(analysis, 'improvements')),
                  lefts[1], CONTENT_TOP, width, CONTENT_HEIGHT)


def add_summary_slide(prs, summary):
    slide = add_content_header(prs, "競品分析總結")
    width, lefts = column_positions(3)
    for left, (title, key) in zip(lefts, [("關鍵數據", 'dataSupport'), ("關鍵發現", 'keyFindings'), ("具體建議", 'recommendations')]):
        add_text_card(slide, section(title, safe_get(summary, key)), left, CONTENT_TOP, width, CONTENT_HEIGHT)


def add_app_slides(prs, app):
    app_name = str(app.get('name') or '未知應用')
    logo = download_logo(app.get('logo'), app_name)
    add_app_header_slide(prs, app_name, logo)
    app_name = shorten(app_name, 20)  # 內容頁標題要留位置給頁名
    add_overview_slide(prs, app, app_name, logo)
    add_ux_slide(prs, app, app_name, logo)
    add_review_slide(prs, app, app_name, logo)


def generate_competitive_analysis_ppt(input_file: str, output_file: str):
    """Generate a competitive analysis PowerPoint presentation."""
    try:
        logger.info(f"Starting PPT generation with input file: {input_file}")
        
        # Load and validate input data
        try:
            with open(input_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
                logger.info("Successfully loaded input JSON file")
        except Exception as e:
            logger.error(f"Error loading input file: {str(e)}")
            raise ValueError(f"Failed to load input file: {str(e)}")

        # Validate required fields
        required_fields = ['title', 'date', 'apps']
        missing_fields = [field for field in required_fields if field not in data]
        if missing_fields:
            error_msg = f"Missing required fields in input data: {', '.join(missing_fields)}"
            logger.error(error_msg)
            raise ValueError(error_msg)

        # Create presentation
        try:
            prs = Presentation()
            set_slide_size_to_16x9(prs)
            logger.info("Created new presentation with 16:9 aspect ratio")
        except Exception as e:
            logger.error(f"Error creating presentation: {str(e)}")
            raise RuntimeError(f"Failed to create presentation: {str(e)}")

        # Add title slide
        try:
            add_cover_slide(prs, data['title'], data['date'])
            logger.info("Added title slide")
        except Exception as e:
            logger.error(f"Error adding title slide: {str(e)}")
            raise RuntimeError(f"Failed to add title slide: {str(e)}")

        # Add content for each app. Each app is processed independently so that
        # a problem with one app's data doesn't discard the slides already
        # generated for the others.
        for app in data['apps']:
            if not isinstance(app, dict):
                logger.warning(f"Skipping invalid app entry (not an object): {app!r}")
                continue
            app_name = app.get('name', 'Unknown')
            logger.info(f"Processing app: {app_name}")
            try:
                add_app_slides(prs, app)
            except Exception as e:
                logger.error(f"Error processing app '{app_name}', skipping this app: {str(e)}", exc_info=True)

        # Add summary slide
        try:
            if 'summary' in data:
                add_summary_slide(prs, data['summary'])
                logger.info("Added summary slide")
        except Exception as e:
            logger.error(f"Error adding summary slide: {str(e)}")
            raise RuntimeError(f"Failed to add summary slide: {str(e)}")

        # Add ending slide
        try:
            add_cover_slide(prs, "謝謝聆聽", "如有任何問題，歡迎提出討論")
            logger.info("Added ending slide")
        except Exception as e:
            logger.error(f"Error adding ending slide: {str(e)}")
            raise RuntimeError(f"Failed to add ending slide: {str(e)}")

        # Save presentation
        try:
            # Ensure the output directory exists
            os.makedirs(os.path.dirname(output_file), exist_ok=True)
            prs.save(output_file)
            logger.info(f"Successfully saved presentation to: {output_file}")
        except Exception as e:
            logger.error(f"Error saving presentation: {str(e)}")
            raise RuntimeError(f"Failed to save presentation: {str(e)}")

    except Exception as e:
        logger.error(f"Error in generate_competitive_analysis_ppt: {str(e)}", exc_info=True)
        raise

    return output_file 