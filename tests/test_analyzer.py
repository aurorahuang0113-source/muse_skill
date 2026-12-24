import io
from pathlib import Path

from fastapi.testclient import TestClient

from amazon_ads_analyzer import (
    AmazonAdsAnalyzer,
    AnalyzerConfig,
    clean_id,
    export_to_excel,
    parse_numeric,
)
from workbench_app import app

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"


def test_clean_id_and_parse_numeric():
    assert clean_id('="B0FRG1ZHPT"') == "B0FRG1ZHPT"
    assert clean_id("='1001001'") == "1001001"
    assert clean_id("  -- ") == ""
    assert parse_numeric("€14,70") == 14.70
    assert parse_numeric("$1,234.50") == 1234.50
    assert parse_numeric("--") == 0.0


def test_full_analysis_on_sample_data():
    cfg = AnalyzerConfig.from_json(Path(__file__).resolve().parent.parent / "analyzer_config.example.json")
    analyzer = AmazonAdsAnalyzer(cfg)
    result = analyzer.analyze(
        SAMPLE_DIR / "自定义模板.csv",
        SAMPLE_DIR / "Placement.csv",
        SAMPLE_DIR / "Converted_product.csv",
    )

    summary = result["summary"]
    assert summary["marketplace"] == "AMAZON_DE"
    assert summary["currency"] == "EUR"
    # UK row must be filtered out
    assert summary["prom_orders"] == 19
    assert summary["halo_orders"] == 6

    sheets = result["sheets"]
    assert list(sheets.keys()) == [
        "0_参数配置",
        "1_精准否定",
        "2_词组否定复核",
        "3_精准投放机会",
        "4_竞价调整建议",
        "5_广告位汇总",
        "6_广告位BidPlus建议",
    ]

    # Halo whitelist protection on "running earphones sport" (0 prom, 2 halo)
    neg_exact = sheets["1_精准否定"]
    protected_row = neg_exact[neg_exact["搜索词"] == "running earphones sport"]
    assert len(protected_row) == 1
    assert bool(protected_row.iloc[0]["halo_protect_flag"]) is True
    assert "保护" in protected_row.iloc[0]["建议动作"]

    # Zero-order non-halo term should be recommended for exact negation
    neg_row = neg_exact[neg_exact["搜索词"] == "cheap plastic headphones"]
    assert len(neg_row) == 1
    assert neg_row.iloc[0]["建议动作"] == "建议精准否定"

    # Harvest check: "wireless earbuds bluetooth" has existing exact match
    harvest = sheets["3_精准投放机会"]
    assert "wireless earbuds bluetooth" in set(harvest["搜索词"])
    wb_row = harvest[harvest["搜索词"] == "wireless earbuds bluetooth"].iloc[0]
    assert bool(wb_row["has_existing_exact"]) is True

    # Bid adjustments: halo ASIN backfill from Converted_product.csv
    bids = sheets["4_竞价调整建议"]
    halo_col = "光环转化ASIN(AMAZON_DE)"
    assert halo_col in bids.columns
    assert "B0HALO1111" in set(bids[bids["广告活动编号"] == "1001001"][halo_col])

    # Excel export produces valid non-empty bytes
    buf = io.BytesIO()
    export_to_excel(sheets, buf)
    assert buf.tell() > 2000


def test_workbench_api_endpoints():
    client = TestClient(app)

    res_cfg = client.get("/api/config/default")
    assert res_cfg.status_code == 200
    assert res_cfg.json()["marketplace"] == "AMAZON_DE"

    res_analyze = client.post("/api/analyze", data={"use_demo": "true"})
    assert res_analyze.status_code == 200
    payload = res_analyze.json()
    assert payload["summary"]["marketplace"] == "AMAZON_DE"
    assert "4_竞价调整建议" in payload["sheets"]

    res_export = client.post("/api/export", data={"use_demo": "true"})
    assert res_export.status_code == 200
    assert (
        res_export.headers["content-type"]
        == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    assert len(res_export.content) > 2000
