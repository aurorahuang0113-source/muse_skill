#!/usr/bin/env python3
"""
Amazon Ads Analyzer Web Workbench (FastAPI Backend)
===================================================
Provides an interactive web UI and REST API around `amazon_ads_analyzer.py`.
Run with:
    uvicorn workbench_app:app --host 0.0.0.0 --port 8000 --reload
"""

from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from amazon_ads_analyzer import AmazonAdsAnalyzer, AnalyzerConfig, export_to_excel

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_DIR = BASE_DIR / "sample_data"
STATIC_DIR = BASE_DIR / "static"

app = FastAPI(title="Amazon Ads Analyzer Workbench", version="1.0.0")
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def _load_config(config_json: Optional[str]) -> AnalyzerConfig:
    if not config_json or not config_json.strip():
        return AnalyzerConfig()
    try:
        data = json.loads(config_json)
        return AnalyzerConfig.from_dict(data)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"配置 JSON 解析失败: {exc}") from exc


async def _resolve_inputs(
    use_demo: bool,
    template_file: Optional[UploadFile],
    placement_file: Optional[UploadFile],
    converted_file: Optional[UploadFile],
):
    if use_demo:
        tpl_path = SAMPLE_DIR / "自定义模板.csv"
        plc_path = SAMPLE_DIR / "Placement.csv"
        cvt_path = SAMPLE_DIR / "Converted_product.csv"
        if not (tpl_path.exists() and plc_path.exists() and cvt_path.exists()):
            raise HTTPException(status_code=404, detail="示例数据文件缺失")
        return tpl_path.read_bytes(), plc_path.read_bytes(), cvt_path.read_bytes()

    if not template_file or not placement_file or not converted_file:
        raise HTTPException(
            status_code=400,
            detail="请上传全部 3 个 CSV 报表（自定义模板、Placement、Converted_product），或启用示例数据。",
        )
    return (
        await template_file.read(),
        await placement_file.read(),
        await converted_file.read(),
    )


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    html_path = STATIC_DIR / "index.html"
    if not html_path.exists():
        return HTMLResponse("<h1>Workbench UI not found</h1>", status_code=404)
    return HTMLResponse(html_path.read_text(encoding="utf-8"))


@app.get("/api/config/default")
async def get_default_config():
    example_path = BASE_DIR / "analyzer_config.example.json"
    if example_path.exists():
        return json.loads(example_path.read_text(encoding="utf-8"))
    return AnalyzerConfig().to_dict()


@app.post("/api/analyze")
async def analyze_ads(
    use_demo: bool = Form(False),
    config_json: Optional[str] = Form(None),
    template_file: Optional[UploadFile] = File(None),
    placement_file: Optional[UploadFile] = File(None),
    converted_file: Optional[UploadFile] = File(None),
):
    config = _load_config(config_json)
    tpl_bytes, plc_bytes, cvt_bytes = await _resolve_inputs(
        use_demo, template_file, placement_file, converted_file
    )
    try:
        analyzer = AmazonAdsAnalyzer(config)
        result = analyzer.analyze(tpl_bytes, plc_bytes, cvt_bytes)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"分析执行失败: {exc}") from exc

    return {
        "summary": result["summary"],
        "sheets": result["sheets_json"],
        "config": result["config"],
    }


@app.post("/api/export")
async def export_ads_excel(
    use_demo: bool = Form(False),
    config_json: Optional[str] = Form(None),
    template_file: Optional[UploadFile] = File(None),
    placement_file: Optional[UploadFile] = File(None),
    converted_file: Optional[UploadFile] = File(None),
):
    config = _load_config(config_json)
    tpl_bytes, plc_bytes, cvt_bytes = await _resolve_inputs(
        use_demo, template_file, placement_file, converted_file
    )
    try:
        analyzer = AmazonAdsAnalyzer(config)
        result = analyzer.analyze(tpl_bytes, plc_bytes, cvt_bytes)
        buf = io.BytesIO()
        export_to_excel(result["sheets"], buf)
        buf.seek(0)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"导出 Excel 失败: {exc}") from exc

    filename = f"Amazon_Ads_Analyzer_{config.marketplace}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("workbench_app:app", host="0.0.0.0", port=8000, reload=True)
