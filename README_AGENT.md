# 三方资信测试自动化 Agent

本项目将三方资信测试流程沉淀为 YAML 配置驱动的 Python pipeline。当前主流程支持两类任务：

- 分数类：输入已拼接总表和一个或多个三方分，直接生成标准三方测试报告。
- 特征类：输入已拼接总表和三方候选特征，先用 IV + 覆盖度筛选并训练 `new_score`，再复用分数类流程生成报告。

默认推荐输入是一张已拼接好的总表，可来自 MaxCompute/ODPS，也可来自本地 CSV、Excel、Parquet、Feather。

## 快速开始

在 Windows PowerShell 中使用 Python 3.11 创建独立环境并安装依赖。以下命令使用本次验证的 pandas、scikit-learn 和 LightGBM 版本。

```powershell
py -3.11 -m venv .venv-local
.\.venv-local\Scripts\python.exe -m pip install . pytest pandas==2.3.3 scikit-learn==1.7.2 lightgbm==4.7.0
.\.venv-local\Scripts\python.exe -m pytest -q
```

测试会重新生成示例数据和报告。执行以下命令可用 6,000 行合成数据运行两个示例。生成器同时创建空白样式模板，两个示例都从本次计算结果生成 16 张工作表，无需历史报告或 ODPS 凭证。

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli generate-demo --output-dir examples/data --rows 6000
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples/config_score_demo.yaml
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples/config_feature_demo.yaml
```

真实新公司建议从标准模板复制：

```powershell
Copy-Item examples\config_score_standard_template.yaml examples\config_score_<company>.yaml
Copy-Item examples\config_feature_standard_template.yaml examples\config_feature_<company>.yaml
```

运行：

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_score_<company>.yaml
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_feature_<company>.yaml
```

## 标准模板

- `examples/config_score_standard_template.yaml`：分数类标准模板。
- `examples/config_feature_standard_template.yaml`：特征类标准模板。

真实任务配置、业务数据、历史报告和凭证仅保留在本机。使用标准模板时请替换项目名、表名、字段和样式模板路径。连接 ODPS 还需安装 `pyodps`，并在本地配置 `odps_config.ini`。

## 已实现能力

- YAML 配置驱动任务。
- ODPS/MaxCompute、CSV、Excel、Parquet、Feather 数据读取。
- 已拼接总表直接测试，也保留基表与三方表 join 的 demo 能力。
- 字段别名 `field_aliases` 和默认字段 `field_defaults`。
- 多三方分 `target_scores` 自动适配。
- 特征类 IV + 覆盖度筛选、训练 `new_score`、复用分数类报告。
- API/信息流/APP 渠道 benchmark 映射。
- 大盘 LGB、24 LGB、大盘 LR、24 LR 四套增益。
- 画像、画像24、交叉分析。
- 动态 MOB 列裁剪，避免报告中残留空 MOB 列。
- 金额逾期可选输出。
- 含 `测试综述` 在内共 16 张工作表的合并报告。
- 标准明细报告文件夹同步输出。
- 报告色阶、表头自动换行、分块条件格式。
- 报告 QA 检查脚本。

## 标准输出

一次任务完成后，核心输出在：

```text
outputs/<task_name>/
  data/
    data_all.parquet
  metrics/
    metrics_tables.xlsx
  report/
    <task_name>_通用三方测试报告.xlsx
    <task_name>_三方测试报告.xlsx
    <task_name>_summary.md
    <task_name>_报告QA检查.md
    <company>联合数据建模/
```

特征类任务额外输出：

```text
outputs/<task_name>/feature/
  feature_iv_coverage.xlsx
  new_score.parquet
```

标准合并报告包含：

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

## 报告 QA

报告生成后建议执行：

```powershell
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_score_<company>.yaml
```

特征类同样适用：

```powershell
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_feature_<company>.yaml
```

默认输出：

```text
<output_dir>/report/<task_name>_报告QA检查.md
```

QA 会检查 sheet 完整性和顺序、三方分字段替换、画像字段、增益结构、MOB 裁剪、交叉分析字段、核心输出产物。

## 项目内 Skills

- `skills/third-party-agent-self-iteration/SKILL.md`：新三方测试报错、需要新增配置适配、报告不符合标准时使用。要求先复现和归因，优先配置适配，保持现有模型逻辑不变，并生成迭代报告。
- `skills/third-party-report-qa/SKILL.md`：报告生成后做一致性校验，并通过脚本输出 QA Markdown。

## 真实任务必改配置

分数类通常修改：

- `task.task_name`
- `paths.output_dir`
- `data_sources.joined.table` 或 `data_sources.joined.path`
- `data_sources.joined.columns`
- `score_test.target_scores`
- `score_test.benchmark_by_channel`
- `score_test.channel_groups`
- `portrait.profile_cols`
- `split.train_start/train_end/oot_start`
- `report_windows.*`
- `standard_reports.company_name/folder_name/template_path`

特征类在上述基础上，还要修改：

- `feature_test.candidate_features`
- `feature_test.exclude_cols`
- `feature_test.iv_threshold`
- `feature_test.min_coverage`
- `feature_test.max_features`

注意：特征类会自动生成 `new_score`，并在转入分数类流程时把 `score_test.target_scores` 覆盖为 `["new_score"]`。特征类模板中的 `join.keys` 是兼容当前流程所需，使用已拼接总表时也不要删除。

## 文档

- `docs/三方资信测试SOP.md`
- `docs/三方资信测试自动化Agent产品技术文档.md`
