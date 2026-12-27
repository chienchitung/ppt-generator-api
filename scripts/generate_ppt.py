"""把競品分析資料做成 PowerPoint。

設計原則：
- 每一頁的標題就是結論，由資料算出來，不用「概述」「分析」這種標籤式標題。
- 同一種資訊全份只用一種圖：情緒用 100% 堆疊橫條，分數用熱度表與長條圖。
- 黃色只用來標出「這一頁最該看的地方」，不當裝飾。
- 文字、表格與圖表都是 PowerPoint 原生物件，下載後可以再改。
"""
import io
import json
import logging
import os
import unicodedata

import requests
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

logging.basicConfig(level=logging.INFO, encoding="utf-8")
logger = logging.getLogger(__name__)

INK = RGBColor(0x10, 0x20, 0x1C)       # 標題、封面底色、主要長條
SOFT = RGBColor(0x55, 0x62, 0x5D)      # 次要文字
LINE = RGBColor(0xD9, 0xDF, 0xDD)      # 分隔線
PALE = RGBColor(0xF1, 0xF4, 0xF3)      # 淺底
MUTED = RGBColor(0xB4, 0xBE, 0xBA)     # 中立評論、對照組
MARKER = RGBColor(0xFF, 0xDE, 0x59)    # 重點標記
POSITIVE = RGBColor(0x24, 0x68, 0xA8)
NEGATIVE = RGBColor(0xC8, 0x43, 0x2E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

LATIN_FONT, CJK_FONT = "Arial", "Microsoft JhengHei"
MARGIN, WIDTH = 0.6, 12.13             # 左右邊界與內容寬度（英吋）
NO_DATA = "沒有資料"

CATEGORIES = [("memberlogin", "會員登入"), ("search", "搜尋功能"), ("product", "商品相關"),
              ("checkout", "結帳付款"), ("service", "客戶服務"), ("other", "其他")]


# ---------- 資料 ----------

def number(value):
    """數字或數字字串轉成 float；空字串、None、布林值都當作沒有資料。"""
    if isinstance(value, bool):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def show(value, unit=""):
    value = number(value)
    return NO_DATA if value is None else f"{value:g}{unit}"


def mapping(value):
    return value if isinstance(value, dict) else {}


def texts(value, limit):
    items = value if isinstance(value, list) else [value]
    return [str(item).strip().rstrip("。") for item in items if item and str(item).strip()][:limit]


def read_app(raw):
    reviews, ux = mapping(raw.get("reviews")), mapping(raw.get("uxAnalysis"))
    stats, analysis = mapping(reviews.get("stats")), mapping(reviews.get("analysis"))
    ratings, scores = mapping(raw.get("ratings")), mapping(raw.get("uxScores"))
    positive, negative = number(stats.get("positive")), number(stats.get("negative"))
    return {
        "name": str(raw.get("name") or "未命名 App").strip(),
        "logo": raw.get("logo"),
        "ios": ratings.get("ios"), "android": ratings.get("android"), "count": reviews.get("count"),
        "positive": positive, "negative": negative,
        "has_sentiment": positive is not None and negative is not None and positive + negative > 0,
        "scores": {key: number(scores.get(key)) for key, _ in CATEGORIES},
        "praise": texts(analysis.get("advantages"), 3),
        "complaints": texts(analysis.get("improvements"), 5),
        "todo": texts(ux.get("improvements"), 3),
        "priorities": [
            {key: str(item.get(key) or "").strip().rstrip("。") for key in ("title", "step", "quote")}
            for item in ux.get("priorities") or [] if isinstance(item, dict) and item.get("title")
        ][:3],
        "profile": mapping(raw.get("profile")),
        "source": mapping(raw.get("source")),
    }


def average(values):
    values = [value for value in values if value is not None]
    return sum(values) / len(values) if values else None


# ---------- 文字 ----------

def text_width(text):
    """以全形字為 1 的估計寬度。"""
    return sum(1 if unicodedata.east_asian_width(char) in "WFA" else 0.56 for char in text)


def clip(text, limit):
    if text_width(text) <= limit:
        return text
    kept = ""
    for char in text:
        if text_width(kept + char) > limit - 1:
            break
        kept += char
    return kept.rstrip(" ，、") + "…"


def fit(text, width, size, lines=1):
    """在指定寬度（英吋）與行數內放得下的文字，超過就加省略號。"""
    return clip(text, width * 72 / size * lines * (0.97 if lines == 1 else 0.92))


def style(run, size, color=INK, bold=False):
    run.font.size, run.font.bold, run.font.color.rgb = Pt(size), bold, color


def write(slide, text, left, top, width, height, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, lines=1):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = anchor
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = fit(text, width, size, lines)
    style(run, size, color, bold)
    return box


def write_list(slide, items, left, top, width, size=16, gap=10, lines=2, mark="•"):
    """真正的項目符號清單，在 PowerPoint 裡可以直接增減。mark 為 None 時自動編號。"""
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.5 * max(len(items), 1)))
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    for index, item in enumerate(items or [NO_DATA]):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(gap)
        run = paragraph.add_run()
        run.text = fit(item, width - 0.3, size, lines)
        style(run, size, INK if items else SOFT)
        if items:
            properties = paragraph._p.get_or_add_pPr()
            properties.set("marL", str(Inches(0.3)))
            properties.set("indent", str(-Inches(0.3)))
            bullet = properties.makeelement(qn("a:buChar" if mark else "a:buAutoNum"),
                                            {"char": mark} if mark else {"type": "arabicPeriod"})
            properties.append(bullet)
    return box


# ---------- 版面 ----------

def set_up(prs):
    """字型與標題樣式改在主題和母片，之後要換字型或移動標題只需要改一個地方。"""
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    master = prs.slide_masters[0]
    theme = next(rel.target_part for rel in master.part.rels.values() if rel.reltype.endswith("/theme"))
    xml = theme.blob.decode("utf-8")
    xml = xml.replace('<a:latin typeface="Calibri"/>', f'<a:latin typeface="{LATIN_FONT}"/>')
    theme._blob = xml.replace('<a:ea typeface=""/>', f'<a:ea typeface="{CJK_FONT}"/>').encode("utf-8")

    layout = prs.slide_layouts[5]  # 只有標題
    for shape in list(layout.placeholders):
        if shape.placeholder_format.type != 1:
            shape._element.getparent().remove(shape._element)
    for owner in (master, layout):
        title = next(shape for shape in owner.placeholders if shape.placeholder_format.type == 1)
        title.left, title.top, title.width, title.height = Inches(MARGIN), Inches(0.5), Inches(WIDTH), Inches(0.8)
        frame = title.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    level = master._element.find(".//" + qn("p:titleStyle") + "/" + qn("a:lvl1pPr"))
    level.set("algn", "l")
    level.find(qn("a:defRPr")).set("sz", "3000")
    level.find(qn("a:defRPr")).set("b", "1")
    return layout


def new_slide(prs, layout, title, title_left=MARGIN):
    slide = prs.slides.add_slide(layout)
    shape = slide.shapes.title
    width = WIDTH - (title_left - MARGIN)
    if title_left != MARGIN:
        shape.left, shape.top, shape.width, shape.height = Inches(title_left), Inches(0.5), Inches(width), Inches(0.8)
    size = 30 if text_width(title) <= width * 72 / 30 * 0.97 else 24
    run = shape.text_frame.paragraphs[0].add_run()
    run.text = fit(title, width, size)
    style(run, size, INK, True)
    return slide


def add_footer(slide, title, page):
    write(slide, title, MARGIN, 7.02, 8, 0.25, 11, SOFT)
    write(slide, str(page), MARGIN + WIDTH - 1, 7.02, 1, 0.25, 11, SOFT, align=PP_ALIGN.RIGHT)


def flat(shape):
    """拿掉主題預設的陰影與外框樣式。"""
    preset = shape._element.find(qn("p:style"))
    if preset is not None:
        shape._element.remove(preset)


def block(slide, left, top, width, height, color=PALE, kind=MSO_SHAPE.RECTANGLE):
    shape = slide.shapes.add_shape(kind, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    flat(shape)
    return shape


def add_icon(slide, app, left, top, size):
    """App 圖示用商店原本的圓角方形，不裁成圓形，也不另外加白色外框。"""
    if app.get("image"):
        shape = slide.shapes.add_picture(io.BytesIO(app["image"]), Inches(left), Inches(top), Inches(size), Inches(size))
        shape.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
        shape._element.nvPicPr.cNvPr.set("descr", f"{app['name']} 圖示")
        shape.line.color.rgb, shape.line.width = LINE, Pt(0.75)
    else:  # 沒有圖示時用名稱的第一個字
        shape = block(slide, left, top, size, size, MARKER, MSO_SHAPE.ROUNDED_RECTANGLE)
        frame = shape.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        run = frame.paragraphs[0].add_run()
        run.text = app["name"][0].upper()
        style(run, int(size * 32), INK, True)
    geometry = shape._element.spPr.find(qn("a:prstGeom"))
    for child in list(geometry):
        geometry.remove(child)
    values = geometry.makeelement(qn("a:avLst"), {})
    values.append(values.makeelement(qn("a:gd"), {"name": "adj", "fmla": "val 22000"}))
    geometry.append(values)


def load_icon(url):
    if not url:
        return None
    try:
        response = requests.get(url, timeout=10)
        response.raise_for_status()
        with Image.open(io.BytesIO(response.content)) as source:
            image = source.convert("RGBA")
        canvas = Image.new("RGBA", image.size, "white")
        canvas.alpha_composite(image)
        canvas.thumbnail((512, 512))
        output = io.BytesIO()
        canvas.convert("RGB").save(output, "PNG")
        return output.getvalue()
    except Exception as error:
        logger.warning("無法下載圖示 %s: %s", url, error)
        return None


# ---------- 圖表 ----------

def quiet_axes(chart, maximum):
    values, names = chart.value_axis, chart.category_axis
    values.minimum_scale, values.maximum_scale = 0, maximum
    values.visible = values.has_major_gridlines = False
    names.reverse_order = True
    names.tick_labels.font.size, names.tick_labels.font.color.rgb = Pt(14), INK
    names.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    names.major_tick_mark = XL_TICK_MARK.NONE
    names.format.line.fill.background()
    names.has_major_gridlines = False


def add_legend(chart, position):
    chart.has_legend = True
    chart.legend.position, chart.legend.include_in_layout = position, False
    chart.legend.font.size, chart.legend.font.color.rgb = Pt(12), SOFT


def label_series(series, color, position, size=14):
    labels = series.data_labels
    labels.show_value, labels.position = True, position
    labels.font.size, labels.font.bold, labels.font.color.rgb = Pt(size), True, color


def hide_label(series, index):
    label = series.points[index].data_label._get_or_add_dLbl()
    for child in list(label)[1:]:  # 第一個是 idx，刪除標籤時只能留下它
        label.remove(child)
    label.append(label.makeelement(qn("c:delete"), {"val": "1"}))


def sentiment_chart(slide, apps, left, top, width, height, names=True):
    """100% 堆疊橫條：正評、中立、負評一起畫，加總一定是 100%。"""
    data = CategoryChartData(number_format='0"%"')
    # 區塊太窄時數字會被切掉，改寫在 App 名稱下方；只有一個 App 時寫在圖例
    narrow = 7 if names else 12

    def category(app):
        hidden = [f"{label} {app[key]:g}%" for label, key in (("正評", "positive"), ("負評", "negative")) if app[key] < narrow]
        return "\n".join([clip(app["name"], 9), *hidden])

    def legend(label, key):
        return label if names or apps[0][key] >= narrow else f"{label} {apps[0][key]:g}%"

    data.categories = [category(app) for app in apps]
    data.add_series(legend("正評", "positive"), [app["positive"] for app in apps])
    data.add_series("中立", [max(0, 100 - app["positive"] - app["negative"]) for app in apps])
    data.add_series(legend("負評", "negative"), [app["negative"] for app in apps])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100, Inches(left), Inches(top), Inches(width), Inches(height), data).chart
    chart.has_title = False
    quiet_axes(chart, 1)
    if not names:
        chart.category_axis.visible = False
    add_legend(chart, XL_LEGEND_POSITION.TOP)
    plot = chart.plots[0]
    plot.gap_width, plot.overlap = 70, 100
    for series, color, key in zip(plot.series, (POSITIVE, MUTED, NEGATIVE), ("positive", None, "negative")):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color
        series.format.line.color.rgb = WHITE
        if color != MUTED:  # 中立通常很窄，數字放不下，由圖例說明
            label_series(series, WHITE, XL_LABEL_POSITION.CENTER)
            for index, app in enumerate(apps):
                if app[key] < narrow:
                    hide_label(series, index)


def score_chart(slide, app, others, left, top, width, height):
    """這個 App 的分數對照其他 App 的平均。"""
    rows = [(label, app["scores"][key], average([other["scores"][key] for other in others])) for key, label in CATEGORIES]
    rows = [row for row in rows if row[1] is not None]
    if not rows:
        write(slide, "評論數不足，沒有功能分數", left, top + 0.6, width, 0.4, 16, SOFT)
        return
    data = CategoryChartData(number_format="0")
    data.categories = [row[0] for row in rows]
    data.add_series(clip(app["name"], 12), [row[1] for row in rows])
    compared = any(row[2] is not None for row in rows)
    if compared:
        data.add_series("其他 App 平均", [row[2] for row in rows])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(left), Inches(top), Inches(width), Inches(height), data).chart
    chart.has_title = False
    quiet_axes(chart, 100)
    if compared:
        add_legend(chart, XL_LEGEND_POSITION.TOP)
    else:
        chart.has_legend = False
    plot = chart.plots[0]
    plot.gap_width, plot.overlap = 60, -5
    for series, fill, text in zip(plot.series, (INK, MUTED), (INK, SOFT)):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = fill
        label_series(series, text, XL_LABEL_POSITION.OUTSIDE_END, 12)


# ---------- 每一頁 ----------

def add_cover(prs, title, date, apps):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = INK
    size = min(1.25, (WIDTH - 0.3 * (len(apps) - 1)) / max(len(apps), 1))
    for index, app in enumerate(apps):
        add_icon(slide, app, MARGIN + index * (size + 0.3), 1.3, size)
    heading = slide.shapes.title
    heading.left, heading.top, heading.width, heading.height = Inches(MARGIN), Inches(3.2), Inches(WIDTH), Inches(1.1)
    run = heading.text_frame.paragraphs[0].add_run()
    run.text = fit(title, WIDTH, 54)
    style(run, 54, WHITE, True)
    write(slide, "、".join(app["name"] for app in apps), MARGIN, 4.45, WIDTH, 0.8, 22, WHITE, lines=2)
    write(slide, date, MARGIN, 6.6, WIDTH, 0.35, 16, MUTED)


def add_overview(prs, layout, apps, summary):
    rated = sorted((app for app in apps if app["has_sentiment"]), key=lambda app: -app["positive"])
    if not rated:
        return
    first, last = rated[0], rated[-1]
    if len(rated) == 1:
        title = f"{first['name']}：正評 {first['positive']:g}%，負評 {first['negative']:g}%"
    elif first["positive"] == last["positive"]:
        title = f"正評比例相同，都是 {first['positive']:g}%"
    else:
        title = f"{first['name']}的正評最多，{last['name']}最少"
    slide = new_slide(prs, layout, title)
    write(slide, "正負評比例，依正評由高到低", MARGIN, 1.5, 7, 0.35, 14, SOFT)
    sentiment_chart(slide, rated, MARGIN - 0.1, 1.9, 7.3, min(4.8, 1.2 + 1.1 * len(rated)))

    findings = texts(mapping(summary).get("keyFindings"), 5)
    if not findings:
        return
    write(slide, "各 App 的狀況", 8.4, 1.5, 4.33, 0.35, 14, SOFT)
    step = min(1.55, 4.9 / len(findings))
    for index, finding in enumerate(findings):
        name, _, detail = finding.partition("：")
        top = 1.98 + index * step
        write(slide, name if detail else "", 8.4, top, 4.33, 0.3, 16, INK, True)
        write(slide, detail or name, 8.4, top + 0.32, 4.33, step - 0.42, 14, SOFT, lines=3 if step > 1.2 else 2)


def fill_cell(table, row, column, text, size, color=INK, fill=WHITE, bold=False, align=PP_ALIGN.LEFT, edge="FFFFFF"):
    cell = table.cell(row, column)
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = cell.text_frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    style(run, size, color, bold)
    properties = cell._tc.get_or_add_tcPr()
    for position, side in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        line = properties.makeelement(qn(side), {"w": "19050" if edge == "FFFFFF" else "9525"})
        # 內容表格只畫橫線，分數表用白線把色塊分開
        if edge != "FFFFFF" and (side in ("a:lnL", "a:lnR") or (side == "a:lnT" and row == 0)):
            line.append(line.makeelement(qn("a:noFill"), {}))
        else:
            solid = line.makeelement(qn("a:solidFill"), {})
            solid.append(solid.makeelement(qn("a:srgbClr"), {"val": edge}))
            line.append(solid)
        properties.insert(position, line)


def add_table(slide, rows, widths, top, heights):
    table = slide.shapes.add_table(rows, len(widths), Inches(MARGIN), Inches(top), Inches(sum(widths)), Inches(sum(heights))).table
    table._tbl.tblPr.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # 無樣式
    for index, width in enumerate(widths):
        table.columns[index].width = Inches(width)
    for index, height in enumerate(heights):
        table.rows[index].height = Inches(height)
    return table


def add_positioning(prs, layout, apps):
    """每個 App 提供什麼、給誰用。整列都沒有資料就不顯示。"""
    def value(app, key):
        found = app["profile"].get(key)
        return "、".join(texts(found, 4)) if found else ""

    fields = (("purpose", "用途"), ("audience", "目標客群"), ("features", "主打功能"),
              ("developer", "開發商"), ("installs", "Google Play 下載量"), ("released", "上架時間"))
    rows = [(label, [value(app, key) for app in apps]) for key, label in fields]
    rows = [row for row in rows if any(row[1])]
    if not any(value(app, key) for app in apps for key in ("purpose", "installs")):
        return
    slide = new_slide(prs, layout, "產品定位")
    size = 16 if len(apps) <= 3 else 12
    widths = [2.1] + [(WIDTH - 2.1) / len(apps)] * len(apps)
    inner = widths[1] - 0.2

    def lines(text):
        return max(1, min(4, -(-text_width(text) // (inner * 72 / size * 0.92))))

    heights = [0.55] + [max(lines(text) for text in values) * size * 1.25 / 72 + 0.28 for _, values in rows]
    spare = 5.2 - sum(heights)
    if spare > 0:
        heights = [heights[0]] + [height + min(0.35, spare / len(rows)) for height in heights[1:]]
    table = add_table(slide, len(rows) + 1, widths, 1.5, heights)
    fill_cell(table, 0, 0, "", 14, edge=str(LINE))
    for column, app in enumerate(apps, 1):
        fill_cell(table, 0, column, fit(app["name"], inner, size + 2), size + 2, bold=True, edge=str(LINE))
    for index, (label, values) in enumerate(rows, 1):
        fill_cell(table, index, 0, label, 14, SOFT, edge=str(LINE))
        for column, text in enumerate(values, 1):
            fill_cell(table, index, column, fit(text, inner, size, 4) or NO_DATA, size, INK if text else SOFT, edge=str(LINE))


def add_sources(prs, layout, apps, notes):
    """評論期間、則數與計算方式，讓讀者判斷結論能用到什麼程度。"""
    rows = [app for app in apps if app["source"].get("from")]
    if not rows:
        return
    slide = new_slide(prs, layout, "資料來源")
    widths = [4.4, 4.13, 1.8, 1.8]
    table = add_table(slide, len(rows) + 1, widths, 1.5, [0.5] * (len(rows) + 1))
    for column, label in enumerate(("App", "評論期間", "App Store", "Google Play")):
        fill_cell(table, 0, column, label, 14, SOFT, edge=str(LINE), align=PP_ALIGN.RIGHT if column > 1 else PP_ALIGN.LEFT)
    for index, app in enumerate(rows, 1):
        source = app["source"]
        fill_cell(table, index, 0, fit(app["name"], widths[0] - 0.2, 16), 16, bold=True, edge=str(LINE))
        fill_cell(table, index, 1, f"{source['from']} 至 {source.get('to') or ''}", 16, edge=str(LINE))
        for column, key in ((2, "ios"), (3, "android")):
            count = number(source.get(key))
            fill_cell(table, index, column, "未列入" if count is None else f"{count:g} 則", 16, SOFT if count is None else INK,
                      edge=str(LINE), align=PP_ALIGN.RIGHT)
    write_list(slide, texts(notes, 5), MARGIN, 1.5 + 0.5 * (len(rows) + 1) + 0.45, WIDTH, 14, 8)


def tint(score):
    """分數越高顏色越深，單一色系，黑白列印也讀得出高低。"""
    ratio = max(0, min(score, 100)) / 100
    low, high = (0xEE, 0xF4, 0xFA), (0x24, 0x68, 0xA8)
    return RGBColor(*(round(a + (b - a) * ratio) for a, b in zip(low, high)))


def add_score_table(prs, layout, apps):
    rows = [(label, [app["scores"][key] for app in apps]) for key, label in CATEGORIES]
    rows = [row for row in rows if average(row[1]) is not None]
    if not rows:
        return
    named = [row for row in rows if row[0] != "其他"] or rows
    weakest = min(named, key=lambda row: average(row[1]))
    mean = f"{average(weakest[1]):.0f}"
    title = f"{weakest[0]}是共同弱點，平均只有 {mean} 分" if sum(score is not None for score in weakest[1]) > 1 else f"{weakest[0]}分數最低，只有 {mean} 分"
    slide = new_slide(prs, layout, title)
    write(slide, "各功能分數，滿分 100，顏色越深分數越高", MARGIN, 1.5, WIDTH, 0.35, 14, SOFT)

    column_width = (WIDTH - 2.4) / len(apps)
    table = add_table(slide, len(rows) + 1, [2.4] + [column_width] * len(apps), 1.98, [4.8 / (len(rows) + 1)] * (len(rows) + 1))
    center = PP_ALIGN.CENTER
    fill_cell(table, 0, 0, "", 14)
    for column, app in enumerate(apps, 1):
        fill_cell(table, 0, column, fit(app["name"], column_width - 0.25, 16), 16, bold=True, align=center)
    for index, (label, scores) in enumerate(rows, 1):
        highlight = label == weakest[0]
        fill_cell(table, index, 0, label, 16, INK, MARKER if highlight else WHITE, highlight)
        for column, score in enumerate(scores, 1):
            if score is None:
                fill_cell(table, index, column, NO_DATA, 14, SOFT, PALE, align=center)
            else:
                fill_cell(table, index, column, f"{score:.0f}", 20, WHITE if score >= 60 else INK, tint(score), True, center)


def add_voice(prs, layout, app):
    """使用者說了什麼：稱讚與抱怨。"""
    title = app["complaints"][0] if app["complaints"] else "使用者的稱讚與抱怨"
    slide = new_slide(prs, layout, f"{clip(app['name'], 9)}：{title}", MARGIN + 1.0)
    add_icon(slide, app, MARGIN, 0.52, 0.76)

    block(slide, MARGIN, 1.6, 3.7, 5.15)
    # 沒有上架或沒有評分的商店直接略過
    facts = [(store, show(app[key])) for store, key in (("App Store", "ios"), ("Google Play", "android")) if number(app[key]) is not None]
    facts.append(("分析的評論", show(app["count"], " 則")))
    for index, (label, value) in enumerate(facts):
        top = 1.9 + index * 0.95
        write(slide, label, MARGIN + 0.35, top, 3, 0.3, 14, SOFT)
        write(slide, value, MARGIN + 0.35, top + 0.3, 3, 0.45, 24 if value != NO_DATA else 18, INK, True)
    if app["has_sentiment"]:
        sentiment_chart(slide, [app], MARGIN + 0.2, 4.95, 3.3, 1.55, names=False)

    write(slide, "稱讚", 4.8, 1.6, 3.5, 0.4, 20, POSITIVE, True)
    write_list(slide, app["praise"], 4.8, 2.2, 3.5)
    write(slide, "抱怨", 8.75, 1.6, 3.98, 0.4, 20, NEGATIVE, True)
    write_list(slide, app["complaints"], 8.75, 2.2, 3.98)


def add_priorities(prs, layout, app, others):
    """功能分數與該先處理的事。"""
    gaps = [(app["scores"][key] - average([other["scores"][key] for other in others]), label)
            for key, label in CATEGORIES
            if key != "other" and app["scores"][key] is not None and average([other["scores"][key] for other in others]) is not None]
    named = [(app["scores"][key], label) for key, label in CATEGORIES if key != "other" and app["scores"][key] is not None]
    if gaps and max(gaps)[0] >= 1 and min(gaps)[0] <= -1:
        title = f"{max(gaps)[1]}領先同業，{min(gaps)[1]}落後最多"
    elif gaps and min(gaps)[0] >= 1:
        title = f"每個功能都贏過同業平均，{max(gaps)[1]}領先最多"
    elif gaps and max(gaps)[0] <= -1:
        title = f"每個功能都輸給同業平均，{min(gaps)[1]}差最多"
    elif named:
        title = f"{min(named)[1]}分數最低，只有 {min(named)[0]:.0f} 分"
    else:
        title = "該先處理的事"
    slide = new_slide(prs, layout, f"{clip(app['name'], 9)}：{title}", MARGIN + 1.0)
    add_icon(slide, app, MARGIN, 0.52, 0.76)
    write(slide, "各功能分數，滿分 100", MARGIN, 1.6, 7, 0.35, 14, SOFT)
    score_chart(slide, app, others, MARGIN - 0.1, 1.95, 6.2, 4.85)

    rows = sum(1 if text_width(item) <= 3.65 * 72 / 18 * 0.95 else 2 for item in app["todo"]) or 1
    items = app["priorities"] or [{"title": title, "step": "", "quote": ""} for title in app["todo"]]
    left, width = 7.3, 5.43
    write(slide, "優先改善", left, 1.55, width, 0.4, 20, INK, True)
    if not items:
        write(slide, NO_DATA, left, 2.15, width, 0.35, 16, SOFT)
    top = 2.05
    for index, item in enumerate(items, 1):
        write(slide, f"{index}. {item['title']}", left, top, width, 0.32, 18, INK, True)
        top += 0.36
        if item["step"]:
            lines = 1 if text_width(item["step"]) <= width * 72 / 14 * 0.92 else 2
            write(slide, item["step"], left, top, width, 0.25 * lines, 14, INK, lines=2)
            top += 0.24 * lines + 0.08
        if item["quote"]:
            quote = f"「{fit(item['quote'], width - 0.3, 12, 2)}」"
            lines = 1 if text_width(quote) <= (width - 0.3) * 72 / 12 * 0.92 else 2
            box = block(slide, left, top, width, 0.18 * lines + 0.14)
            frame = box.text_frame
            frame.word_wrap = True
            frame.margin_left = frame.margin_right = Inches(0.15)
            frame.margin_top = frame.margin_bottom = 0
            frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            run = frame.paragraphs[0].add_run()
            frame.paragraphs[0].alignment = PP_ALIGN.LEFT
            run.text = quote
            style(run, 12, SOFT)
            top += 0.18 * lines + 0.14
        top += 0.2


def add_next_steps(prs, layout, apps):
    rows = [app for app in apps if app["todo"]]
    if not rows:
        return
    slide = new_slide(prs, layout, "優先改善項目")
    step = min(1.55, 5.2 / len(rows))
    for index, app in enumerate(rows):
        top = 1.6 + index * step
        icon = min(0.9, step - 0.3)
        add_icon(slide, app, MARGIN, top + (step - icon) / 2, icon)
        left, width = MARGIN + 1.3, WIDTH - 1.3
        write(slide, app["todo"][0], left, top + step / 2 - 0.4, width, 0.42, 22, INK, True)
        reason = f"，使用者抱怨：{app['complaints'][0]}" if app["complaints"] else ""
        write(slide, f"{app['name']}{reason}", left, top + step / 2 + 0.08, width, 0.32, 14, SOFT)
        if index:
            rule = slide.shapes.add_connector(1, Inches(MARGIN), Inches(top), Inches(MARGIN + WIDTH), Inches(top))
            rule.line.color.rgb, rule.line.width = LINE, Pt(1)
            flat(rule)


def generate_competitive_analysis_ppt(input_file: str, output_file: str):
    with open(input_file, "r", encoding="utf-8") as source:
        data = json.load(source)
    if not isinstance(data, dict):
        raise ValueError("Input data must be an object")
    missing = [field for field in ("title", "date", "apps") if field not in data]
    if missing:
        raise ValueError(f"Missing required fields in input data: {', '.join(missing)}")

    apps = [read_app(raw) for raw in data["apps"] if isinstance(raw, dict)] if isinstance(data["apps"], list) else []
    if not apps:
        raise ValueError("Input data must contain at least one app")
    for app in apps:
        app["image"] = load_icon(app["logo"])

    prs = Presentation()
    layout = set_up(prs)
    title = str(data["title"])
    add_cover(prs, title, str(data["date"]), apps)
    add_positioning(prs, layout, apps)
    add_overview(prs, layout, apps, data.get("summary"))
    add_score_table(prs, layout, apps)
    for app in apps:
        others = [other for other in apps if other is not app]
        add_voice(prs, layout, app)
        add_priorities(prs, layout, app, others)
    add_next_steps(prs, layout, apps)
    add_sources(prs, layout, apps, data.get("sourceNotes"))
    for page, slide in enumerate(prs.slides, 1):
        if page > 1:
            add_footer(slide, title, page)

    os.makedirs(os.path.dirname(os.path.abspath(output_file)), exist_ok=True)
    prs.save(output_file)
    logger.info("Saved presentation to %s", output_file)
    return output_file
