# GMA 2026 Sales Forecast Dashboard

可直接打开 [index.html](index.html)，也可使用 GitHub Pages。页面内嵌发布时的销售数据，公开部署即公开这些数据。原始工作簿和浏览器中的修改不会随页面上传。

## 查看与维护

- 经营总览：点击指标或月份打开对应明细。2026 只统计已录实绩，暂定及已定排期单列。活动按开始月归属。
- 活动管理：列表和半年时间轴共用同一份记录。2025 按每场活动总额计一次，SKU 按原始 Rev 比例分摊。两笔返点与实际利润分列，缺项不作为零结算。
- 产品分析：按系列展开 SKU，查看销量排名、成交均价、累计贡献和独立库存快照。不同日期快照不相加。
- 目标管理：按 2025 基数及增长率计算，默认均分 12 个月。手动修改月份或 SKU 独立目标不改变年度目标，留空恢复自动分配。
- 编辑保存在当前浏览器的 localStorage。可撤销最近一次修改。换设备或访问地址前，在数据管理中导出 JSON 备份。Excel 用于分析，不用于恢复。

## 构建和测试

修改 `model.js`、`dashboard.js`、`dashboard.css` 或 `sales_updates.json` 后，运行 `python build_gma_dashboard.py` 与 `node test_dashboard.cjs`。构建依赖 openpyxl。第三方依赖与许可证见 assets。

默认构建使用现有 index.html 中的初始快照和增量报告。设置 XLSX_PATH 时从该工作簿生成独立 HTML，输出到工作簿所在目录。增量报告的 ID 用于去重及保留本机修改，不应重复使用。
