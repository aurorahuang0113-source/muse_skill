# 亚马逊广告分析器 & 工作台（Amazon Ads Analyzer Workbench）

适用于 **AMAZON_DE** 等多站点亚马逊广告数据复盘与策略调优，提供 **CLI 命令行引擎** 与 **交互式 Web 工作台**，支持双轨 ACOS、光环白名单防误杀、可配置判断阈值、阻尼式竞价调整以及广告位 Bid+ 建议。

## 核心特性

1. **双轨归因隔离**：区分 **总 ACOS**（含品牌光环）与 **本品 ACOS**（仅推广商品本身）；本品销售额为 0 时记为 `N/A`。
2. **光环白名单防误杀**：针对“只见光环”或跨组有成交的词自动打上 `halo_protect_flag` 保护标记。
3. **跨站点与字段清洗**：强制按 `marketplace`（如 `AMAZON_DE`）和 `currency`（如 `EUR`）过滤，自动清洗 `="..."` 格式 ID。
4. **参数外部化**：所有阈值与阻尼系数收口至 `AnalyzerConfig` / `analyzer_config.example.json`。
5. **7-Sheet 完整输出**：`0_参数配置`、`1_精准否定`、`2_词组否定复核`、`3_精准投放机会`、`4_竞价调整建议`、`5_广告位汇总`、`6_广告位BidPlus建议`。

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 启动 Web 工作台

```bash
uvicorn workbench_app:app --host 0.0.0.0 --port 8000 --reload
```

打开浏览器访问 `http://localhost:8000`，可直接点击 **「⚡ 加载示例数据并分析」** 体验完整流程，或上传自己的 3 份 CSV 报表并实时调整策略参数、预览 7 个分析 Sheet、导出 `.xlsx`。

### 3. CLI 命令行运行

```bash
# 使用默认参数运行
python3 amazon_ads_analyzer.py \
  --template sample_data/自定义模板.csv \
  --placement sample_data/Placement.csv \
  --converted sample_data/Converted_product.csv \
  --config analyzer_config.example.json \
  --output 德国站_分析输出.xlsx
```

## 运行测试

```bash
pytest -v
```
