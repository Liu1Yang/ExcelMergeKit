# ExcelMergeKit

基于 pandas 的**多 Sheet Excel 聚合小工具**（个人练手项目）。

与工作里的 ERP/试产业务解耦：这里用**模拟业务表**练习数据清洗、合并、分组统计和格式化导出，方便写进简历「项目经历」，也便于面试演示。

## 功能规划（逐步完善）

- [x] 读取目录下多个 Excel / 多 Sheet
- [x] 清洗空行、统一列名、去重
- [x] 按维度分组统计并导出汇总表
- [ ] 命令行参数（输入目录、输出路径）
- [ ] 导出带表头样式的 xlsx
- [ ] 简单配置文件（YAML/JSON）

## 快速开始

```bash
pip install -r requirements.txt
python merge_report.py
```

默认读取 `sample_data/` 下的示例文件，输出到 `output/summary.xlsx`。

## 简历一句话

> 个人项目 **ExcelMergeKit**：用 Python + pandas 实现多 Sheet Excel 的清洗、合并与分组统计，命令行一键生成汇总报表。
