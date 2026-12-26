import json
import logging
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
import requests
import warnings
from PIL import Image
import tempfile
import os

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
COLOR_INK = RGBColor(0x14, 0x1C, 0x1A)       # 主要文字/標題：墨黑綠，同時作為分隔頁的深色底
COLOR_INK_SOFT = RGBColor(0x46, 0x52, 0x4E)  # 次要文字：淺墨色
COLOR_ACCENT = RGBColor(0xFF, 0xDE, 0x59)    # 強調色：螢光筆黃
COLOR_ACCENT_TINT = RGBColor(0xFD, 0xF6, 0xDC)  # 強調色淺底：取代色條的淺黃色塊
COLOR_POSITIVE = RGBColor(0x1F, 0x5B, 0x94)  # 正面：藍
COLOR_NEGATIVE = RGBColor(0xB0, 0x38, 0x24)  # 負面：磚紅
COLOR_LIGHT_TEXT = RGBColor(0xFF, 0xFF, 0xFF)       # 深色底上的主要文字：白
COLOR_LIGHT_TEXT_SOFT = RGBColor(0xB9, 0xC2, 0xBE)  # 深色底上的次要文字：淺灰綠

ROUND_RADIUS = 0.05  # 卡片圓角比例，讓版面不要太方正生硬

# ---------------------------------------------------------------------------
# 版面輔助函式：顧問報告常見的標題列 / 卡片 / KPI 方塊 / 重點洞察 / 頁尾
# ---------------------------------------------------------------------------

def add_background(shapes, prs):
    background = shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = COLOR_BG
    background.line.fill.background()
    return background

def add_dark_background(shapes, prs):
    """深色底，用於標題／每個 App 的分隔頁／結尾頁，跟其餘淺色內容頁形成明暗對比的「三明治」節奏。"""
    background = shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = COLOR_INK
    background.line.fill.background()
    return background

def add_card(shapes, left, top, width, height, fill=COLOR_CARD):
    """圓角卡片 + 灰綠邊框，呼應網站的卡片風格，無陰影。圓角取代純直角，降低生硬感。"""
    card = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.adjustments[0] = ROUND_RADIUS
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = COLOR_BORDER
    card.line.width = Pt(1)
    card.shadow.inherit = False
    return card

def kicker_chip_width(text):
    return Inches(0.3) + Inches(0.1) * len(text)

def add_kicker_chip(shapes, text, left, top):
    """標籤膠囊（kicker/eyebrow label），取代標題底線／色條，作為貫穿全簡報一致的版面強調元素。"""
    height = Inches(0.34)
    width = kicker_chip_width(text)
    chip = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    chip.adjustments[0] = 0.5
    chip.fill.solid()
    chip.fill.fore_color.rgb = COLOR_ACCENT
    chip.line.fill.background()
    chip.shadow.inherit = False
    tf = chip.text_frame
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = COLOR_INK
    p.alignment = PP_ALIGN.CENTER
    return height

def truncate_title(prefix, suffix, width_in, font_pt):
    """標題過長（例如極長的 App 名稱）時只截斷 prefix（App 名稱）並加上省略號，
    保留 suffix（頁面類型，如「用戶體驗分析」）完整不被吃掉，避免換行撐破固定高度的
    標題區域，同時讀者仍看得出這是哪一個段落。"""
    chars_per_line = max(int(width_in * 72 / font_pt), 6)
    full = f"{prefix} {suffix}"
    if len(full) <= chars_per_line:
        return full
    keep = max(chars_per_line - len(suffix) - 2, 1)
    return f"{prefix[:keep].rstrip()}… {suffix}"

def add_slide_heading(shapes, kicker, title, left, top, width, font_size=Pt(32)):
    """內容頁標題區塊：小標籤膠囊 + 主標題，取代原本的底線強調。回傳內容區域可開始的 y 座標。"""
    chip_h = add_kicker_chip(shapes, kicker, left, top)
    title_top = top + chip_h + Inches(0.12)
    title_box = shapes.add_textbox(left, title_top, width, Inches(0.7))
    p = title_box.text_frame.paragraphs[0]
    p.text = title
    p.font.size = font_size
    p.font.bold = True
    p.font.color.rgb = COLOR_INK
    return title_top + Inches(0.65)

def add_top_right_icon(shapes, prs, logo_path):
    """在投影片右上角放置已下載好的 App 圖示本機檔案（白底圓角框），回傳是否成功加入（用於縮短標題寬度避免重疊）。"""
    if not (logo_path and os.path.exists(logo_path)):
        return False
    try:
        frame_size = Inches(1.1)
        frame_left = prs.slide_width - Inches(1.5) - Inches(0.2)
        frame_top = Inches(0.45)
        add_card(shapes, frame_left, frame_top, frame_size, frame_size)
        icon_size = Inches(0.8)
        shapes.add_picture(
            logo_path,
            frame_left + (frame_size - icon_size) / 2,
            frame_top + (frame_size - icon_size) / 2,
            height=icon_size
        )
        return True
    except Exception as e:
        logger.error(f"Error adding app icon from local file: {str(e)}")
        return False

def to_inches(length):
    """將 EMU 數值轉換成英吋的浮點數。多數 Length 之間的四則運算在這個 python-pptx
    版本會退化成一般的 int/float（不保留 Length 型別，也就不再有 .inches 屬性），
    所以統一用 914400 EMU = 1 吋 直接換算，而不是依賴 .inches。"""
    return length / 914400

def fit_bullet_font_size(sections, box_width_in, box_height_in, default_size=14, min_size=10):
    """粗略估算條列內容塞進卡片所需的總高度（以字元數估計換行數），
    字級太大會溢出卡片時就逐級縮小，避免文字跑出卡片邊界。"""
    for size in range(default_size, min_size - 1, -2):
        chars_per_line = max(int(box_width_in * 72 / size), 5)
        heading_line_in = (size + 4) * 1.3 / 72
        bullet_line_in = size * 1.35 / 72
        total_in = 0.0
        for heading, items in sections:
            total_in += heading_line_in
            for item in items:
                lines = max(1, -(-len(str(item)) // chars_per_line))
                total_in += lines * bullet_line_in
        if total_in <= box_height_in:
            return size
    return min_size

def add_insight_banner(shapes, left, top, width, text):
    """重點洞察：淺黃色塊底色（取代色條），呼應顧問報告常見的『結論先行』手法。"""
    height = Inches(0.9)
    banner = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    banner.adjustments[0] = ROUND_RADIUS
    banner.fill.solid()
    banner.fill.fore_color.rgb = COLOR_ACCENT_TINT
    banner.line.fill.background()
    banner.shadow.inherit = False

    tf = shapes.add_textbox(left + Inches(0.3), top, width - Inches(0.6), height).text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = f"重點洞察：{text}"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = COLOR_INK
    return top + height

def add_kpi_tile(shapes, left, top, width, height, label, value):
    """大數字 KPI 卡片，常見於顧問報告的關鍵指標列。"""
    add_card(shapes, left, top, width, height)

    value_box = shapes.add_textbox(left, top + Inches(0.15), width, Inches(0.7))
    value_para = value_box.text_frame.paragraphs[0]
    value_para.text = str(value)
    value_para.font.size = Pt(28)
    value_para.font.bold = True
    value_para.font.color.rgb = COLOR_INK
    value_para.alignment = PP_ALIGN.CENTER

    label_box = shapes.add_textbox(left, top + Inches(0.8), width, Inches(0.4))
    label_para = label_box.text_frame.paragraphs[0]
    label_para.text = label
    label_para.font.size = Pt(13)
    label_para.font.color.rgb = COLOR_INK_SOFT
    label_para.alignment = PP_ALIGN.CENTER

def add_bullet_section(tf, heading, items, first=False, bullet_size=14):
    """在既有 text_frame 中加入一個小節：粗體標題 + 條列內容。bullet_size 可由 fit_bullet_font_size 動態決定。"""
    p = tf.paragraphs[0] if first and not tf.paragraphs[0].runs else tf.add_paragraph()
    p.text = heading
    p.font.bold = True
    p.font.size = Pt(bullet_size + 4)
    p.font.color.rgb = COLOR_INK
    for item in items:
        bullet = tf.add_paragraph()
        bullet.text = f"• {item}"
        bullet.font.size = Pt(bullet_size)
        bullet.level = 1
        bullet.font.color.rgb = COLOR_INK_SOFT
        bullet.space_after = Pt(4)

def add_footer(slide, prs, page_num, total_pages):
    footer_top = prs.slide_height - Inches(0.45)

    left_box = slide.shapes.add_textbox(Inches(0.6), footer_top, Inches(6), Inches(0.3))
    left_para = left_box.text_frame.paragraphs[0]
    left_para.text = "AppReviews AI ｜ 機密文件，僅供內部討論使用"
    left_para.font.size = Pt(9)
    left_para.font.color.rgb = COLOR_INK_SOFT

    right_box = slide.shapes.add_textbox(prs.slide_width - Inches(2.1), footer_top, Inches(1.5), Inches(0.3))
    right_para = right_box.text_frame.paragraphs[0]
    right_para.text = f"{page_num} / {total_pages}"
    right_para.font.size = Pt(9)
    right_para.font.color.rgb = COLOR_INK_SOFT
    right_para.alignment = PP_ALIGN.RIGHT

def set_slide_size_to_16x9(prs):
    prs.slide_width = Inches(16)
    prs.slide_height = Inches(9)

def add_title_slide(prs, title, subtitle):
    """封面頁：深色底，呼應結尾頁與每個 App 分隔頁，跟淺色內容頁形成明暗對比的節奏。"""
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    shapes = slide.shapes
    add_dark_background(shapes, prs)

    add_kicker_chip(shapes, "COMPETITIVE ANALYSIS", Inches(2), Inches(2.5))

    title_box = shapes.add_textbox(Inches(2), Inches(3), Inches(12), Inches(1.5))
    title_para = title_box.text_frame.paragraphs[0]
    title_para.text = title
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = COLOR_LIGHT_TEXT
    title_para.alignment = PP_ALIGN.LEFT

    subtitle_box = shapes.add_textbox(Inches(2), Inches(4.1), Inches(12), Inches(1))
    subtitle_para = subtitle_box.text_frame.paragraphs[0]
    subtitle_para.text = subtitle
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = COLOR_LIGHT_TEXT_SOFT
    subtitle_para.alignment = PP_ALIGN.LEFT

def download_and_convert_image(url, app_name):
    """Download image and convert to PNG if needed, saving it to a temp file to ensure reliability"""
    try:
        logger.info(f"Downloading and processing image for {app_name} from: {url}")
        
        # Create temporary directory
        temp_dir = tempfile.mkdtemp()
        temp_input_path = os.path.join(temp_dir, f"{app_name}_original")
        temp_output_path = os.path.join(temp_dir, f"{app_name}_converted.png")
        
        # Download image
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        response = requests.get(url, headers=headers, verify=False, timeout=10)
        response.raise_for_status()
        
        # Save original image
        with open(temp_input_path, 'wb') as f:
            f.write(response.content)
        
        # Open and convert
        with Image.open(temp_input_path) as img:
            logger.info(f"Image format: {img.format}, mode: {img.mode}, size: {img.size}")
            
            # Convert to RGB
            if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
                background = Image.new('RGBA', img.size, (255, 255, 255))
                if img.mode == 'RGBA':
                    background.paste(img, mask=img.split()[3])
                else:
                    background.paste(img)
                img = background.convert('RGB')
            else:
                img = img.convert('RGB')
                
            # Save as PNG
            img.save(temp_output_path, 'PNG')
            logger.info(f"Image saved to: {temp_output_path}")
            
            # Return file path for adding to slide
            return temp_output_path
    except Exception as e:
        logger.error(f"Error in download_and_convert_image: {str(e)}")
        return None

def cleanup_temp_image(logo_path, app_name):
    """清理 download_and_convert_image 產生的暫存檔與暫存目錄。"""
    try:
        os.remove(logo_path)
        original_path = os.path.join(os.path.dirname(logo_path), f"{app_name}_original")
        if os.path.exists(original_path):
            os.remove(original_path)
        temp_dir = os.path.dirname(logo_path)
        if os.path.exists(temp_dir):
            os.rmdir(temp_dir)
    except Exception as cleanup_error:
        logger.warning(f"Error cleaning up temp files: {str(cleanup_error)}")

def add_overview_slide(prs, app_name, app, logo_path=None):
    """概述頁：KPI 卡片（評分／評論數）+ 三欄式功能卡片，取代純條列文字。"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_background(shapes, prs)

    has_icon = add_top_right_icon(shapes, prs, logo_path)
    title_width = Inches(11) if has_icon else Inches(13)
    content_bottom = add_slide_heading(shapes, "APP OVERVIEW", truncate_title(app_name, "－ 概述", to_inches(title_width), 32), Inches(1), Inches(0.5), title_width)

    total_width = Inches(14)
    gap = Inches(0.3)
    col_width = (total_width - 2 * gap) / 3

    # KPI 列：關鍵指標一眼可見
    kpi_top = content_bottom + Inches(0.3)
    kpi_height = Inches(1.2)
    kpis = [
        ("iOS 評分", format_rating(safe_get(app, 'ratings', 'ios'))),
        ("Android 評分", format_rating(safe_get(app, 'ratings', 'android'))),
        ("總評論數", f"{safe_get(app, 'reviews', 'count', default='N/A')} 則"),
    ]
    for i, (label, value) in enumerate(kpis):
        left = Inches(1) + i * (col_width + gap)
        add_kpi_tile(shapes, left, kpi_top, col_width, kpi_height, label, value)

    # 三欄式卡片：核心功能 / 主要優勢 / 待改進項目
    card_top = kpi_top + kpi_height + Inches(0.3)
    card_height = Inches(4.6)
    sections = [
        ("核心功能", format_list(safe_get(app, 'features', 'core'))),
        ("主要優勢", format_list(safe_get(app, 'features', 'advantages'))),
        ("待改進項目", format_list(safe_get(app, 'features', 'improvements'))),
    ]
    for i, (heading, items) in enumerate(sections):
        left = Inches(1) + i * (col_width + gap)
        add_card(shapes, left, card_top, col_width, card_height)
        box_width = col_width - Inches(0.5)
        box_height = card_height - Inches(0.4)
        font_size = fit_bullet_font_size([(heading, items)], to_inches(box_width), to_inches(box_height))
        tf = shapes.add_textbox(
            left + Inches(0.25), card_top + Inches(0.2), box_width, box_height
        ).text_frame
        tf.word_wrap = True
        add_bullet_section(tf, heading, items, first=True, bullet_size=font_size)

    return slide

def add_ux_analysis_slide(prs, app_name, app, logo_path=None):
    """用戶體驗分析頁：左側六大面向長條圖，右側優勢／改進建議。"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_background(shapes, prs)

    has_icon = add_top_right_icon(shapes, prs, logo_path)
    title_width = Inches(11) if has_icon else Inches(13)
    content_bottom = add_slide_heading(shapes, "UX ANALYSIS", truncate_title(app_name, "－ 用戶體驗分析", to_inches(title_width), 32), Inches(1), Inches(0.5), title_width)

    banner_top = content_bottom + Inches(0.25)
    summary = safe_get(app, 'uxAnalysis', 'summary')
    body_top = add_insight_banner(shapes, Inches(1), banner_top, Inches(14), summary) + Inches(0.25) if summary else banner_top
    body_height = Inches(8.0) - body_top

    # 左：六大面向體驗評分長條圖
    chart_left = Inches(1)
    chart_width = Inches(7.3)
    add_card(shapes, chart_left, body_top, chart_width, body_height)

    categories = ['會員登入', '搜尋功能', '商品相關', '結帳付款', '客戶服務', '其他功能']
    keys = ['memberlogin', 'search', 'product', 'checkout', 'service', 'other']
    values = [safe_get(app, 'uxScores', k, default=0) or 0 for k in keys]

    chart_data = CategoryChartData()
    chart_data.categories = categories
    chart_data.add_series('使用者體驗評分 (%)', values)

    chart_frame = shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        chart_left + Inches(0.3), body_top + Inches(0.3),
        chart_width - Inches(0.6), body_height - Inches(0.6),
        chart_data
    )
    chart = chart_frame.chart
    chart.has_legend = False
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.number_format = '0"%"'
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.font.size = Pt(12)
    plot.data_labels.font.color.rgb = COLOR_INK
    series = chart.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = COLOR_POSITIVE
    chart.category_axis.tick_labels.font.size = Pt(12)
    chart.category_axis.tick_labels.font.color.rgb = COLOR_INK
    chart.value_axis.tick_labels.font.size = Pt(10)
    chart.value_axis.tick_labels.font.color.rgb = COLOR_INK_SOFT
    chart.value_axis.maximum_scale = 100
    chart.value_axis.minimum_scale = 0

    # 右：優勢分析 / 改進建議
    text_left = chart_left + chart_width + Inches(0.3)
    text_width = Inches(15) - text_left
    add_card(shapes, text_left, body_top, text_width, body_height)
    strengths = format_list(safe_get(app, 'uxAnalysis', 'strengths'))
    improvements = format_list(safe_get(app, 'uxAnalysis', 'improvements'))
    box_width = text_width - Inches(0.6)
    box_height = body_height - Inches(0.5)
    font_size = fit_bullet_font_size(
        [("優勢分析", strengths), ("改進建議", improvements)], to_inches(box_width), to_inches(box_height)
    )
    tf = shapes.add_textbox(text_left + Inches(0.3), body_top + Inches(0.25), box_width, box_height).text_frame
    tf.word_wrap = True
    add_bullet_section(tf, "優勢分析", strengths, first=True, bullet_size=font_size)
    add_bullet_section(tf, "改進建議", improvements, bullet_size=font_size)

    return slide

def add_review_analysis_slide(prs, app_name, app, logo_path=None):
    """評論分析頁：左側正面／負面評價圓餅圖，右側好評項目與反饋問題。"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_background(shapes, prs)

    has_icon = add_top_right_icon(shapes, prs, logo_path)
    title_width = Inches(11) if has_icon else Inches(13)
    content_bottom = add_slide_heading(shapes, "REVIEW ANALYSIS", truncate_title(app_name, "－ 評論分析", to_inches(title_width), 32), Inches(1), Inches(0.5), title_width)

    banner_top = content_bottom + Inches(0.25)
    summary = safe_get(app, 'reviews', 'analysis', 'summary')
    body_top = add_insight_banner(shapes, Inches(1), banner_top, Inches(14), summary) + Inches(0.25) if summary else banner_top
    body_height = Inches(8.0) - body_top

    # 左：正面／負面評價圓餅圖
    chart_left = Inches(1)
    chart_width = Inches(6.3)
    add_card(shapes, chart_left, body_top, chart_width, body_height)

    positive = safe_get(app, 'reviews', 'stats', 'positive', default=0) or 0
    negative = safe_get(app, 'reviews', 'stats', 'negative', default=0) or 0

    chart_data = CategoryChartData()
    chart_data.categories = ['正面評價', '負面評價']
    chart_data.add_series('評價比例', (positive, negative))

    chart_frame = shapes.add_chart(
        XL_CHART_TYPE.PIE,
        chart_left + Inches(0.3), body_top + Inches(0.3),
        chart_width - Inches(0.6), body_height - Inches(0.6),
        chart_data
    )
    chart = chart_frame.chart
    chart.has_title = False
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(12)
    chart.legend.font.color.rgb = COLOR_INK
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.number_format = '0"%"'
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.font.size = Pt(14)
    plot.data_labels.font.bold = True
    plot.data_labels.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    plot.data_labels.position = XL_LABEL_POSITION.INSIDE_END
    points = chart.series[0].points
    points[0].format.fill.solid()
    points[0].format.fill.fore_color.rgb = COLOR_POSITIVE
    points[1].format.fill.solid()
    points[1].format.fill.fore_color.rgb = COLOR_NEGATIVE

    # 右：用戶好評項目 / 用戶反饋問題
    text_left = chart_left + chart_width + Inches(0.3)
    text_width = Inches(15) - text_left
    add_card(shapes, text_left, body_top, text_width, body_height)
    advantages = format_list(safe_get(app, 'reviews', 'analysis', 'advantages'))
    problems = format_list(safe_get(app, 'reviews', 'analysis', 'improvements'))
    box_width = text_width - Inches(0.6)
    box_height = body_height - Inches(0.5)
    font_size = fit_bullet_font_size(
        [("用戶好評項目", advantages), ("用戶反饋問題", problems)], to_inches(box_width), to_inches(box_height)
    )
    tf = shapes.add_textbox(text_left + Inches(0.3), body_top + Inches(0.25), box_width, box_height).text_frame
    tf.word_wrap = True
    add_bullet_section(tf, "用戶好評項目", advantages, first=True, bullet_size=font_size)
    add_bullet_section(tf, "用戶反饋問題", problems, bullet_size=font_size)

    return slide

def add_ending_slide(prs):
    """結尾頁：與封面頁呼應的深色底，形成整份簡報明暗交替的節奏。"""
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    shapes = slide.shapes
    add_dark_background(shapes, prs)

    add_kicker_chip(shapes, "THANK YOU", Inches(2), Inches(2.5))

    title_box = shapes.add_textbox(Inches(2), Inches(3), Inches(12), Inches(1.5))
    title_para = title_box.text_frame.paragraphs[0]
    title_para.text = "謝謝聆聽"
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = COLOR_LIGHT_TEXT
    title_para.alignment = PP_ALIGN.LEFT

    subtitle_box = shapes.add_textbox(Inches(2), Inches(4.1), Inches(12), Inches(1))
    subtitle_para = subtitle_box.text_frame.paragraphs[0]
    subtitle_para.text = "如有任何問題，歡迎提出討論"
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = COLOR_LIGHT_TEXT_SOFT
    subtitle_para.alignment = PP_ALIGN.LEFT

def add_numbered_badge(shapes, number, left, top, size=Inches(0.5)):
    """圓形編號徽章（icon-in-circle），取代底線強調，用在執行摘要的三個欄位標題上。"""
    badge = shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    badge.fill.solid()
    badge.fill.fore_color.rgb = COLOR_ACCENT
    badge.line.fill.background()
    badge.shadow.inherit = False
    tf = badge.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = str(number)
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = COLOR_INK
    p.alignment = PP_ALIGN.CENTER
    return badge

def add_summary_slide(prs, summary_data):
    """執行摘要頁：移到簡報最前面（標題頁之後），呼應顧問報告「結論先行」的慣例。"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_background(shapes, prs)
    add_slide_heading(shapes, "EXECUTIVE SUMMARY", "執行摘要", Inches(1), Inches(0.5), Inches(14))

    # 三個方框的佈局
    column_width = Inches(4.5)
    column_height = Inches(5.3)
    gap = Inches(0.7)

    # 計算三個方框的起始位置，確保居中
    total_width = column_width * 3 + gap * 2
    start_left = (prs.slide_width - total_width) / 2
    top = Inches(2.3)  # 位於標題下方

    columns = [
        (start_left, "關鍵數據", summary_data.get('dataSupport') or []),
        (start_left + column_width + gap, "關鍵發現", summary_data.get('keyFindings') or []),
        (start_left + 2 * (column_width + gap), "具體建議", summary_data.get('recommendations') or []),
    ]

    for i, (col_left, col_title, col_items) in enumerate(columns, start=1):
        add_card(shapes, col_left, top, column_width, column_height)

        # 編號徽章 + 標題並排（icon + text row），取代置中標題＋底線
        badge_size = Inches(0.5)
        badge_left = col_left + Inches(0.3)
        badge_top = top + Inches(0.3)
        add_numbered_badge(shapes, i, badge_left, badge_top, badge_size)

        title_box = shapes.add_textbox(
            badge_left + badge_size + Inches(0.15), badge_top,
            column_width - badge_size - Inches(0.6), badge_size
        )
        title_tf = title_box.text_frame
        title_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        title_para = title_tf.paragraphs[0]
        title_para.text = col_title
        title_para.font.size = Pt(20)
        title_para.font.bold = True
        title_para.font.color.rgb = COLOR_INK

        # 內容
        content_top = badge_top + badge_size + Inches(0.2)
        content_box = shapes.add_textbox(
            col_left + Inches(0.3), content_top,
            column_width - Inches(0.6), top + column_height - content_top - Inches(0.2)
        )
        content_box.text_frame.word_wrap = True
        for j, item in enumerate(col_items):
            p = content_box.text_frame.paragraphs[0] if j == 0 else content_box.text_frame.add_paragraph()
            p.text = f"• {item}"
            p.font.size = Pt(16)
            p.font.color.rgb = COLOR_INK_SOFT
            p.space_after = Pt(10)  # 段落間距

    return slide

def average_ux_score(app):
    """六大面向使用者體驗分數的平均值，缺資料的面向不計入平均。"""
    keys = ['memberlogin', 'search', 'product', 'checkout', 'service', 'other']
    values = [safe_get(app, 'uxScores', k) for k in keys]
    values = [v for v in values if isinstance(v, (int, float))]
    return round(sum(values) / len(values), 1) if values else None

def add_comparison_matrix_slide(prs, apps):
    """競品比較矩陣：把各 App 的關鍵指標並排對照成一張表，取代分頁翻閱比較。"""
    valid_apps = [a for a in apps if isinstance(a, dict)]
    if not valid_apps:
        return None

    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_background(shapes, prs)
    add_slide_heading(shapes, "COMPETITIVE MATRIX", "競品比較矩陣", Inches(1), Inches(0.5), Inches(13))

    criteria = [
        ("iOS 評分", lambda a: safe_get(a, 'ratings', 'ios'), lambda v: f"{v} ⭐"),
        ("Android 評分", lambda a: safe_get(a, 'ratings', 'android'), lambda v: f"{v} ⭐"),
        ("總評論數", lambda a: safe_get(a, 'reviews', 'count'), lambda v: f"{v} 則"),
        ("正面評價", lambda a: safe_get(a, 'reviews', 'stats', 'positive'), lambda v: f"{v}%"),
        ("負面評價", lambda a: safe_get(a, 'reviews', 'stats', 'negative'), lambda v: f"{v}%"),
        ("用戶體驗平均分", average_ux_score, lambda v: f"{v}%"),
    ]

    rows = len(criteria) + 1
    cols = len(valid_apps) + 1
    table_top = Inches(1.8)
    table_width = Inches(14)
    table_height = Inches(5.6)

    table = shapes.add_table(rows, cols, Inches(1), table_top, table_width, table_height).table

    label_col_width = Inches(3)
    app_col_width = Emu(int((table_width - label_col_width) / len(valid_apps)))
    table.columns[0].width = label_col_width
    for col_i in range(1, cols):
        table.columns[col_i].width = app_col_width
    row_height = Emu(int(table_height / rows))
    for row in table.rows:
        row.height = row_height

    def style_cell(cell, bg, color, size, bold=False, align=PP_ALIGN.LEFT):
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.alignment = align

    white = RGBColor(0xFF, 0xFF, 0xFF)
    table.cell(0, 0).text = "比較項目"
    style_cell(table.cell(0, 0), COLOR_INK, white, 16, bold=True, align=PP_ALIGN.CENTER)
    for col_i, app in enumerate(valid_apps, start=1):
        cell = table.cell(0, col_i)
        cell.text = app.get('name') or '未知應用'
        style_cell(cell, COLOR_INK, white, 16, bold=True, align=PP_ALIGN.CENTER)

    for row_i, (label, getter, formatter) in enumerate(criteria, start=1):
        label_cell = table.cell(row_i, 0)
        label_cell.text = label
        style_cell(label_cell, COLOR_BG, COLOR_INK, 14, bold=True)

        is_positive = '正面' in label
        is_negative = '負面' in label
        value_color = COLOR_POSITIVE if is_positive else COLOR_NEGATIVE if is_negative else COLOR_INK

        for col_i, app in enumerate(valid_apps, start=1):
            value = getter(app)
            cell = table.cell(row_i, col_i)
            cell.text = formatter(value) if value is not None else "N/A"
            style_cell(cell, COLOR_CARD, value_color, 14, bold=(is_positive or is_negative), align=PP_ALIGN.CENTER)

    return slide

def add_app_header_slide(prs, app_name, logo_path=None, app_index=None, app_total=None):
    """每個 App 的分隔頁：深色底，與封面／結尾頁呼應，形成明暗交替的節奏（圖示須已下載為本機檔案）"""
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    shapes = slide.shapes
    add_dark_background(shapes, prs)

    kicker_text = f"APP {app_index:02d} / {app_total:02d}" if app_index and app_total else "APP ANALYSIS"

    # 垂直置中的位置計算：logo（可選）→ 標籤膠囊 → 標題
    vertical_center = prs.slide_height / 2
    logo_size = Inches(1.6)
    kicker_height = Inches(0.34)
    title_height = Inches(1.0)
    gap_logo_kicker = Inches(0.35)
    gap_kicker_title = Inches(0.2)

    has_logo = bool(logo_path and os.path.exists(logo_path))
    total_height = kicker_height + gap_kicker_title + title_height
    if has_logo:
        total_height += logo_size + gap_logo_kicker
    start_y = vertical_center - (total_height / 2)

    if has_logo:
        logo_left = (prs.slide_width - logo_size) / 2
        add_card(shapes, logo_left, start_y, logo_size, logo_size)
        icon_size = Inches(1.15)
        shapes.add_picture(
            logo_path,
            logo_left + (logo_size - icon_size) / 2,
            start_y + (logo_size - icon_size) / 2,
            width=icon_size
        )
        kicker_top = start_y + logo_size + gap_logo_kicker
    else:
        kicker_top = start_y

    kicker_left = (prs.slide_width - kicker_chip_width(kicker_text)) / 2
    add_kicker_chip(shapes, kicker_text, kicker_left, kicker_top)

    title_top = kicker_top + kicker_height + gap_kicker_title
    title_width = Inches(10)
    title_left = (prs.slide_width - title_width) / 2
    title_box = shapes.add_textbox(title_left, title_top, title_width, title_height)
    title_para = title_box.text_frame.paragraphs[0]
    title_para.text = truncate_title(app_name, "應用程式分析", to_inches(title_width), 40)
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = COLOR_LIGHT_TEXT
    title_para.alignment = PP_ALIGN.CENTER

    return slide

    return slide

def safe_get(data, *keys, default=None):
    """依序取巢狀欄位,任一層缺失或型別不符就回傳 default,不會拋例外"""
    current = data
    for key in keys:
        if isinstance(current, dict) and key in current:
            current = current[key]
        else:
            return default
    return current

def format_rating(value):
    return f"{value} ⭐" if value is not None else "N/A"

def format_list(value):
    return value if isinstance(value, list) and value else ["（無資料）"]

def add_app_analysis_slide(prs, app, app_index=None, app_total=None):
    """向簡報添加應用分析頁面。缺少的欄位會以「N/A」或「（無資料）」呈現，不會中斷整體生成。"""
    app_name = app.get('name') or '未知應用'

    # Logo 在這裡只下載一次，四張投影片（標題頁＋概述／UX／評論三個內容頁）共用同一份本機檔案，
    # 避免每頁各自重新下載同一張圖造成不必要的網路請求。
    logo_url = app.get('logo')
    logo_path = download_and_convert_image(logo_url, app_name) if logo_url else None
    try:
        # 首先添加應用標題頁
        add_app_header_slide(prs, app_name, logo_path, app_index, app_total)

        # 然後添加標準內容頁面（KPI／圖表取代純文字條列，呼應顧問報告風格）
        add_overview_slide(prs, app_name, app, logo_path)
        add_ux_analysis_slide(prs, app_name, app, logo_path)
        add_review_analysis_slide(prs, app_name, app, logo_path)
    finally:
        if logo_path and os.path.exists(logo_path):
            cleanup_temp_image(logo_path, app_name)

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
            add_title_slide(prs, data['title'], data['date'])
            logger.info("Added title slide")
        except Exception as e:
            logger.error(f"Error adding title slide: {str(e)}")
            raise RuntimeError(f"Failed to add title slide: {str(e)}")

        # Add executive summary slide right after the cover, so the conclusion
        # leads the report instead of trailing at the end (consulting-report convention).
        try:
            summary_data = data.get('summary')
            if isinstance(summary_data, dict):
                add_summary_slide(prs, summary_data)
                logger.info("Added executive summary slide")
            elif 'summary' in data:
                logger.warning("'summary' field is not an object; skipping summary slide")
        except Exception as e:
            logger.error(f"Error adding summary slide: {str(e)}")
            raise RuntimeError(f"Failed to add summary slide: {str(e)}")

        # Add content for each app. Each app is processed independently so that
        # a problem with one app's data doesn't discard the slides already
        # generated for the others.
        valid_app_total = sum(1 for app in data['apps'] if isinstance(app, dict))
        valid_app_index = 0
        for app in data['apps']:
            if not isinstance(app, dict):
                logger.warning(f"Skipping invalid app entry (not an object): {app!r}")
                continue
            valid_app_index += 1
            app_name = app.get('name', 'Unknown')
            logger.info(f"Processing app: {app_name}")
            try:
                add_app_analysis_slide(prs, app, valid_app_index, valid_app_total)
            except Exception as e:
                logger.error(f"Error processing app '{app_name}', skipping this app: {str(e)}", exc_info=True)

        # Add a side-by-side comparison matrix of all apps. This is supplementary,
        # so a problem here shouldn't discard everything generated so far.
        try:
            add_comparison_matrix_slide(prs, data['apps'])
            logger.info("Added comparison matrix slide")
        except Exception as e:
            logger.error(f"Error adding comparison matrix slide: {str(e)}", exc_info=True)

        # Add ending slide
        try:
            add_ending_slide(prs)
            logger.info("Added ending slide")
        except Exception as e:
            logger.error(f"Error adding ending slide: {str(e)}")
            raise RuntimeError(f"Failed to add ending slide: {str(e)}")

        # Add page-number footer to every slide except the cover and closing slide
        try:
            total_pages = len(prs.slides)
            for page_num, slide in enumerate(prs.slides, start=1):
                if page_num in (1, total_pages):
                    continue
                add_footer(slide, prs, page_num, total_pages)
            logger.info("Added page-number footers")
        except Exception as e:
            logger.error(f"Error adding footers: {str(e)}")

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