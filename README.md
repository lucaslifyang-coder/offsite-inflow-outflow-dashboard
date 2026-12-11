# 异地流入流出看板

只做异地、按件。看货「扫到哪」（流入 = 查询省）和「从哪发出」（流出 = SCP 地区），再对当地 Sell out。口径对齐扫码率看板：箱内首次、Mapping 整箱总价/1000。2024、2025 全年与 2026 YTD 1–11 并排。点映射省后流入、流出拆开，不是同一列全国异地。

取价和去重复用根目录的 `build_bottle_dashboard.py`。成品 HTML 含业务汇总数，不进本仓库。

## 界面

数字已打码。左图三年总览（消耗 / 流入 / 流出分列），右图产品规格对比。

![三年总览](screenshots/overview.png)

![产品规格](screenshots/sku.png)

## 目录

```text
build_bottle_dashboard.py     扫码率脚本，供 import
流入流出/
  build_region_overview.py    大区地区三年总览（主入口）
  build_sku_flow.py           产品规格流入/流出
  build_flow_overview.py      被总览引用的 2026 口径
  china.json
  echarts.min.js
```

## 运行

把主档、Mapping、Sell out、2024/2025 扫码 Excel 放到仓库根目录（与 `三年数据分析` 相同布局），然后：

```text
pip install -r requirements.txt
cd 流入流出
python build_region_overview.py
python build_sku_flow.py
```

产出 `异地流入流出总览_大区地区_2026YTD1-11.html` 和 `异地产品规格流入流出_2026YTD1-11.html`。打开总览需要同目录的 `echarts.min.js`。
