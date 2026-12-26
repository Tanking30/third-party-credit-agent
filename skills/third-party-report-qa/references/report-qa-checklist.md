# 报告 QA 检查清单

## 结构

- `测试综述`
- `画像`
- `画像24`
- `api 大盘增益`
- `信息流 大盘增益`
- `APP 大盘增益`
- `api 24增益`
- `信息流 24增益`
- `api 大盘lr增益`
- `信息流 大盘lr增益`
- `APP 大盘lr增益`
- `api 24lr增益`
- `信息流 24lr增益`
- `api 交叉分析`
- `信息流 交叉分析`
- `APP 交叉分析`

## 字段

- 所有三方分必须来自 `score_test.target_scores`。
- 画像 y 标来自 `portrait.label_cols`。
- 画像字段来自 `portrait.profile_cols`，输入表不存在的字段允许跳过，但 QA 应给 WARN。
- 交叉分析 y 标来自 `cross_analysis.label_cols`。

## 格式

- 画像和画像24每个表格前两行自动换行。
- 增益 sheet 每个表格首行和 month 表头行自动换行。
- 增益 sheet 包含 `MOB 计数`、`MOB COUNT`、`MOB BAD COUNT`。
- 色阶按小块执行，不对 count、KS、AUC 行做全局色阶。

## 产物

- `<task>_三方测试报告.xlsx`
- `<task>_通用三方测试报告.xlsx`
- `<task>_summary.md`
- `<folder_name>/` 标准明细文件夹
- `data/data_all.parquet`
