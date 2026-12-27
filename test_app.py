import pytest
from fastapi.testclient import TestClient
from app import app
import json
import os
from pptx import Presentation
from scripts.generate_ppt import generate_competitive_analysis_ppt

client = TestClient(app)

def test_root():
    response = client.get("/")
    assert response.status_code == 200
    assert response.json() == {"message": "Welcome to PPT Generator API. Use /docs for API documentation."}

def test_generate_ppt_invalid_json():
    # Test with invalid JSON
    response = client.post(
        "/generate-ppt/",
        files={"input_file": ("test.json", "invalid json content", "application/json")}
    )
    assert response.status_code == 400
    assert "Invalid JSON file" in response.json()["detail"]

def test_generate_ppt_valid_json():
    # Create a valid test JSON
    test_data = {
        "title": "Test Analysis",
        "date": "2024-03-21",
        "apps": [
            {
                "name": "Test App",
                "ratings": {
                    "ios": 4.5,
                    "android": 4.3
                },
                "reviews": {
                    "stats": {
                        "positive": 85,
                        "negative": 15
                    },
                    "analysis": {
                        "advantages": ["Good UI"],
                        "improvements": ["Slow loading"],
                        "summary": "Overall good"
                    }
                },
                "features": {
                    "core": ["Feature 1"],
                    "advantages": ["Advantage 1"],
                    "improvements": ["Improvement 1"]
                },
                "uxScores": {
                    "memberlogin": 90,
                    "search": 85,
                    "product": 88,
                    "checkout": 92,
                    "service": 87,
                    "other": 86
                },
                "uxAnalysis": {
                    "strengths": ["Strength 1"],
                    "improvements": ["Improvement 1"],
                    "summary": "Good UX"
                }
            }
        ]
    }
    
    response = client.post(
        "/generate-ppt/",
        files={"input_file": ("test.json", json.dumps(test_data), "application/json")}
    )
    assert response.status_code == 200
    assert "file_path" in response.json()
    
    # Clean up generated file
    file_path = response.json()["file_path"]
    if os.path.exists(file_path):
        os.remove(file_path)

def test_download_nonexistent_file():
    response = client.get("/download/nonexistent.pptx")
    assert response.status_code == 404
    assert "File not found" in response.json()["detail"]

def test_generate_ppt_long_and_missing_data(tmp_path):
    long_text = "使用者反覆提到這個狀況在版本更新之後更加明顯" * 8
    data = {
        "title": "競品分析報告",
        "date": "2026-12-25",
        "summary": None,
        "apps": [
            {"name": "沒有資料的應用"},
            {
                "name": "名稱很長的應用程式" * 5,
                "uxScores": {"search": 80, "service": None},
                "uxAnalysis": {"strengths": [long_text] * 6, "improvements": [long_text] * 6, "summary": long_text},
            },
        ],
    }
    source, output = tmp_path / "input.json", tmp_path / "output.pptx"
    source.write_text(json.dumps(data), encoding="utf-8")
    generate_competitive_analysis_ppt(str(source), str(output))

    slides = Presentation(str(output)).slides
    assert len(slides) == 7  # 封面、功能分數、兩個應用各 2 頁、下一步（summary 為 None 且沒有正負評，跳過總覽）
    titles = [slide.shapes.title.text_frame.text for slide in slides]
    # 極長的 App 名稱要縮短，結論必須完整保留
    assert any("…：" in title and title.endswith("只有 80 分") for title in titles)


def test_positioning_priorities_and_sources(tmp_path):
    app = {
        "name": "A", "ratings": {"ios": "", "android": "4.4"},
        "profile": {"purpose": "線上購物", "audience": "", "features": ["免運", "直播"], "installs": "1,000 萬以上"},
        "source": {"from": "2026-11-06", "to": "2026-12-25", "ios": None, "android": 150},
        "uxAnalysis": {"priorities": [{"title": "修好登入", "step": "加上 Email 驗證", "quote": "登不進去"}]},
    }
    data = {"title": "t", "date": "d", "apps": [app], "sourceNotes": ["說明"]}
    source, output = tmp_path / "input.json", tmp_path / "output.pptx"
    source.write_text(json.dumps(data), encoding="utf-8")
    generate_competitive_analysis_ppt(str(source), str(output))
    slides = {slide.shapes.title.text_frame.text: slide for slide in Presentation(str(output)).slides}
    cells = lambda title: [cell.text for shape in slides[title].shapes if shape.has_table for cell in shape.table.iter_cells()]
    assert "免運、直播" in cells("產品定位") and "目標客群" not in cells("產品定位")
    assert "未列入" in cells("資料來源") and "150 則" in cells("資料來源")
    words = [shape.text_frame.text for slide in slides.values() for shape in slide.shapes if shape.has_text_frame]
    assert "加上 Email 驗證" in words and "「登不進去」" in words
    # 沒有上架的商店不顯示評分
    assert "Google Play" in words and "App Store" not in words


def test_narrow_sentiment_labels_move_out_of_the_bar(tmp_path):
    def raw(name, positive, negative):
        return {"name": name, "reviews": {"count": 150, "stats": {"positive": positive, "negative": negative}}}

    output = str(tmp_path / "narrow.pptx")
    source = tmp_path / "narrow.json"
    source.write_text(json.dumps({"title": "t", "date": "d", "apps": [raw("Foodpanda", 2, 96), raw("Keeta", 28, 68)]}), encoding="utf-8")
    generate_competitive_analysis_ppt(str(source), output)
    charts = [shape.chart for slide in Presentation(output).slides for shape in slide.shapes if shape.has_chart]
    compare = next(chart for chart in charts if len(list(chart.plots[0].categories)) == 2 and len(chart.plots[0].series) == 3)
    assert set(compare.plots[0].categories) == {"Keeta", "Foodpanda\n正評 2%"}
    assert 'c:delete val="1"' in compare.plots[0].series[0]._element.xml
    assert any(series.name == "正評 2%" for chart in charts for series in chart.plots[0].series)
