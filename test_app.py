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


def test_missing_rating_is_labelled(tmp_path):
    data = {"title": "t", "date": "d", "apps": [{"name": "A", "ratings": {"ios": "", "android": "4.4"}}]}
    source, output = tmp_path / "input.json", tmp_path / "output.pptx"
    source.write_text(json.dumps(data), encoding="utf-8")
    generate_competitive_analysis_ppt(str(source), str(output))
    words = [shape.text_frame.text for slide in Presentation(str(output)).slides for shape in slide.shapes if shape.has_text_frame]
    assert "沒有資料" in words and "4.4" in words
