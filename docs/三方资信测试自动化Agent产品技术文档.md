# 三方资信测试自动化 Agent 产品技术文档

## 1. 产品目标

三方测试 agent 用 YAML 配置驱动三方资信测试，支持从 MaxCompute/ODPS 或本地文件读取已拼接总表，自动完成分数评估、特征拟合分、组合分建模、Vintage 增益、画像、交叉分析、金额逾期可选输出和标准 Excel 报告生成。

当前标准产物是 含 `测试综述` 在内的 16 张工作表，并同步生成标准明细报告文件夹。运行 QA 脚本后另生成检查报告。

## 2. 当前自动化边界

已支持：

- ODPS/MaxCompute、CSV、Excel、Parquet、Feather 输入。
- 已拼接总表直接测试。
- 字段别名映射和默认字段补齐。
- 分数类多三方分自动适配。
- 特征类 IV + 覆盖度筛选、训练 `new_score`、复用分数类流程。
- API/信息流/APP 渠道 benchmark 自动匹配。
- 大盘 LGB、24 LGB、大盘 LR、24 LR 四套增益。
- 画像和画像24。
- 动态 MOB 列裁剪。
- 动态交叉分析。
- 金额逾期可选输出。
- 标准 16-sheet 样式报告。
- 报告色阶、分块条件格式、表头自动换行。
- 报告 QA 检查脚本。
- 自我迭代 skill 和迭代报告模板。

不保证：

- 自动判断业务接入结论完全正确。
- 自动修复输入表字段缺失。
- 自动推断所有公司字段语义。
- 与历史 notebook 报告逐单元格完全一致，除非输入数据、LightGBM 版本、参数、样本过滤、随机切分和报告窗口均一致。

## 3. 架构

```mermaid
flowchart LR
    A["YAML 配置"] --> B["CLI / Orchestrator"]
    B --> C["Config Validator"]
    B --> D["Data Loader"]
    D --> E["Field Alias / Defaults"]
    E --> F["Missing Value Handler"]
    F --> G{"Task Type"}
    G -->|feature| H["IV / Coverage Selection"]
    H --> I["Train new_score"]
    I --> J["Score Pipeline"]
    G -->|score| J
    J --> K["Time Split"]
    K --> L["LGB Blender"]
    K --> M["24 LGB Blender"]
    K --> N["LR Blender"]
    K --> O["24 LR Blender"]
    L --> P["Vintage / Gain"]
    M --> P
    N --> P
    O --> P
    J --> Q["Portrait / Portrait24"]
    J --> R["Cross Analysis"]
    J --> S["Amount Overdue Optional"]
    P --> T["Generic Excel"]
    Q --> T
    R --> T
    T --> U["Standard 16-sheet Report"]
    U --> V["Report QA"]
```

## 4. 关键代码模块

- `third_party_agent/cli.py`：命令行入口。
- `third_party_agent/orchestrator.py`：根据 `task.task_type` 选择 score/feature 流程。
- `third_party_agent/config.py`：配置加载、校验、路径解析、standard report 模式校验。
- `third_party_agent/io.py`：ODPS 和本地文件读取。
- `third_party_agent/pipelines.py`：主流程，包含数据准备、特征筛选、训练、Vintage、画像、交叉分析、报告调度。
- `third_party_agent/modeling.py`：LGB、LR、特征拟合分训练。
- `third_party_agent/metrics.py`：IV、KS、AUC、Vintage、相关性、交叉分析。
- `third_party_agent/reporting.py`：通用 Excel 报告和 summary。
- `third_party_agent/tencent_standard_report.py`：标准 16-sheet 报告重排、样式、色阶、文件夹同步。
- `third_party_agent/amount_overdue.py`：金额逾期汇总和图表。
- `skills/third-party-report-qa/scripts/report_qa.py`：报告 QA 检查脚本。

## 5. 标准配置文件

标准模板：

- `examples/config_score_standard_template.yaml`
- `examples/config_feature_standard_template.yaml`

当前样例：

- `examples/config_score_demo.yaml`
- `examples/config_feature_demo.yaml`

建议新任务从标准模板复制，不直接覆盖样例。

## 6. 配置项说明

### 6.1 `task`

| 配置 | 必填 | 说明 |
|---|---:|---|
| `task_name` | 是 | 任务名，影响输出目录和报告文件名 |
| `task_type` | 是 | `score` 或 `feature` |
| `label_y` | 是 | 建模目标，常用 `mob3_30` |
| `time_col` | 是 | 申请时间列 |
| `channel_col` | 是 | 渠道列，常用 `qudao3` |
| `id_col` | 是 | 主键，常用 `order_number` |
| `sample_label_col` | 否 | 防穿越/样本标签字段，配合 `split.exclude_labels` 使用 |

### 6.2 `paths`

| 配置 | 必填 | 说明 |
|---|---:|---|
| `output_dir` | 是 | 输出根目录，每个任务应独立 |

### 6.3 `data_sources.joined`

| 配置 | 必填 | 说明 |
|---|---:|---|
| `type` | 是 | `odps`、`parquet`、`csv`、`excel`、`feather` |
| `config` | ODPS 必填 | ODPS 配置文件 |
| `project` | ODPS 建议填 | MaxCompute project |
| `table` | ODPS 必填 | 拼接总表 |
| `path` | 文件输入必填 | 本地文件路径 |
| `where` | 否 | ODPS where 条件 |
| `columns` | 否 | 读取列清单，建议正式任务显式列出 |
| `sheet_name` | Excel 可选 | Excel sheet |
| `encoding` | CSV 可选 | CSV 编码 |
| `limit` | 否 | 调试抽样 |

### 6.4 `join`

已拼接总表模式不会重新 join，但特征类流程内部转分数类时仍读取：

```yaml
join:
  keys: ["order_number"]
```

因此特征类模板中不要删除 `join.keys`。

### 6.5 `field_aliases`

当输入字段名不标准时使用。例如：

```yaml
field_aliases:
  decision_time: ["apply_time", "created_time"]
  qudao3: ["channel"]
  sample_type: ["score_ee5_sample_type_1"]
```

逻辑：标准字段不存在且候选字段存在时，自动重命名为标准字段。三方分、特征字段、benchmark 字段通常直接在对应配置里写真实列名，不放入 `field_aliases`。

### 6.6 `field_defaults`

当字段不存在但流程需要时补默认值。最常用：

```yaml
field_defaults:
  sample_type: 1
```

表示没有 24 客群标记时，画像24和 24 增益默认等同全量样本。

### 6.7 `missing_values`

通用缺失码，例如：

```yaml
missing_values: ["", -1, -999, 999]
```

如果 `score_test.preserve_score_missing_markers: true`，三方分、`new_score` 和 benchmark 不会在加载阶段被这些缺失码清空，保持 notebook 训练口径。

### 6.8 `feature_test`

特征类必填。

| 配置 | 必填 | 说明 |
|---|---:|---|
| `candidate_features` | 是 | 候选特征列表，或 `"auto"` |
| `exclude_cols` | auto 时必改 | 自动候选时排除主键、时间、渠道、标签、benchmark、画像字段等 |
| `iv_bins` | 否 | IV 分箱数，默认 10 |
| `min_coverage` | 否 | 最低覆盖度，默认 0.2 |
| `iv_threshold` | 否 | 最低 IV，默认 0.02 |
| `max_features` | 否 | 最多入模特征数，默认 80 |

特征类输出：

- `feature/feature_iv_coverage.xlsx`
- `feature/new_score.parquet`

特征类会自动转成分数类配置，并把 `score_test.target_scores` 覆盖为 `["new_score"]`。

### 6.9 `score_test`

| 配置 | 分数类 | 特征类 | 说明 |
|---|---:|---:|---|
| `target_scores` | 必填 | 自动覆盖 | 待测三方分列表；特征类最终为 `new_score` |
| `benchmark_by_channel` | 必填 | 必填 | 每个报告渠道对应 benchmark |
| `channels` | 必填 | 必填 | 报告渠道列表 |
| `channel_groups` | 必填 | 必填 | 渠道归并，用于训练和 Vintage |
| `mob_list` | 必填 | 必填 | 增益 sheet 候选 MOB 列 |
| `preserve_score_missing_markers` | 建议 | 建议 | 保持分数/benchmark 特殊缺失码训练口径 |
| `vintage_filter_benchmark` | 建议 | 建议 | Vintage 前过滤 benchmark 非空 |
| `vintage_filter_benchmark_markers` | 建议 | 建议 | Vintage 前过滤 benchmark 缺失码 |
| `vintage_prefilter_first_target_score` | 建议 | 建议 | Vintage 前过滤第一个三方分非空 |
| `vintage_prefilter_scores` | 可选 | 可选 | 显式指定 Vintage 需要非空的分数字段 |
| `vintage_drop_duplicates` | 可选 | 可选 | 是否按 `id_col` 去重 |
| `blender_filter_benchmark` | 建议 | 建议 | 组合分训练前过滤 benchmark 非空 |
| `blender_params` | 建议 | 建议 | 大盘 LGB 参数 |
| `blender_24_params` | 建议 | 建议 | 24 LGB 参数 |
| `blender_lr_params` | 建议 | 建议 | LR 参数 |

### 6.10 `portrait`

| 配置 | 说明 |
|---|---|
| `bins` | 默认分箱数 |
| `bins_by_channel` | 指定渠道分箱数，如 API 20 |
| `ascending` | 分数排序方向 |
| `binning_method` | `rank` 或 `qcut` |
| `primary_combo_score` | 画像优先展示的组合分对应三方分，特征类填 `new_score` |
| `combo_display_suffix` | 组合分显示后缀，通常 `+A9` |
| `score_source_channel` | 画像分数块使用哪个渠道的 benchmark/组合分 |
| `prefilter_scores` | 画像样本过滤需要非空的分数，特征类填 `new_score` |
| `channel_groups` | 画像精确渠道口径 |
| `label_cols` | 画像 y 标 |
| `primary_filter_col` | 画像主过滤 label |
| `secondary_filter_col` | 画像24默认过滤 label |
| `sample_type_col` | 24 样本字段 |
| `sample_type_values` | 24 样本取值 |
| `profile_cols` | 画像字段 |
| `score_order` | 可选，自定义画像分数块顺序 |
| `score_display_map` | 可选，自定义画像分数显示名 |

### 6.11 `split`

| 配置 | 说明 |
|---|---|
| `train_start` | 训练开始日期 |
| `train_end` | 训练结束日期，含当天 |
| `oot_start` | OOT 开始日期 |
| `validation_method` | 推荐 `random` |
| `validation_frac` | 推荐 `0.2` |
| `random_seed` | 推荐 `0` |
| `exclude_labels` | 需要排除的样本标签 |

### 6.12 `report_windows`

| 配置 | 说明 |
|---|---|
| `portrait_start/end` | 画像 sheet 时间 |
| `portrait24_start/end` | 画像24 sheet 时间 |
| `vintage_start/end` | 增益 sheet 时间 |
| `cross_start/end` | 交叉分析 sheet 时间 |

这些只影响报告统计窗口，不改变训练切分。

### 6.13 `cross_analysis`

| 配置 | 说明 |
|---|---|
| `label_cols` | 交叉分析 y 标，数量可变 |
| `base_filter_col` | 交叉分析基础过滤 label |
| `benchmark_bins` | benchmark 分箱数 |
| `score_bins` | 三方分箱数 |

### 6.14 `amount_overdue`

| 配置 | 说明 |
|---|---|
| `enabled` | 是否生成金额逾期 |
| `denominator_col` | 出账金额来源列，常用 `due_amt` |
| `denominator_divisor` | 金额单位换算 |
| `bins` | 分箱数 |
| `mob_windows` | 金额逾期 MOB 窗口 |
| `score_cols` | 可选，指定金额逾期分数 |
| `channels` | 可选，指定金额逾期渠道 |

### 6.15 `standard_reports`

| 配置 | 说明 |
|---|---|
| `enabled` | 当前从总表计算模式填 `false` |
| `style_from_generic` | 当前推荐填 `true`，表示用本次计算结果套模板样式 |
| `use_existing_only` | 已有标准明细报告文件夹才填 `true` |
| `company_name` | 公司名 |
| `folder_name` | 明细报告文件夹名 |
| `template_path` | 标准样式模板报告 |
| `include_reference_sheet` | 是否带参考 sheet |
| `apply_color_scales` | 是否应用色阶 |
| `gain_mob_cols` | 可选，限制增益 MOB 列 |
| `report_dir` | 仅 `use_existing_only` 模式使用 |

约束：

- `style_from_generic: true` 时不要配置 `report_dir`。
- `use_existing_only: true` 时必须 `enabled: true`，且必须配置 `report_dir`。

## 7. 输出目录结构

```text
outputs/<task_name>/
  data/
    data_all.parquet
  metrics/
    metrics_tables.xlsx
  feature/
    feature_iv_coverage.xlsx
    new_score.parquet
  report/
    <task_name>_通用三方测试报告.xlsx
    <task_name>_三方测试报告.xlsx
    <task_name>_summary.md
    <task_name>_报告QA检查.md
    amount_overdue/
    <company>联合数据建模/
      资信标准产品测试_新客_增益_api_rh_a9mob3_30A9.xlsx
      资信标准产品测试_新客_增益_xxl_rh_a9mob3_30A9.xlsx
      资信标准产品测试_新客_增益_app_rh_a9mob3_30A9.xlsx
      24_lgb_...
      大盘_lr_...
      24_lr_...
      分段对比...
```

分数类通常没有 `feature/` 目录。金额逾期开关关闭时没有 `amount_overdue/`。

## 8. 运行和校验命令

分数类：

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_score_<company>.yaml
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_score_<company>.yaml
```

特征类：

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_feature_<company>.yaml
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_feature_<company>.yaml
```

配置校验：

```powershell
.\.venv-local\Scripts\python.exe -X utf8 -c "from third_party_agent.config import load_config, validate_config; c=load_config('examples/config_score_<company>.yaml'); validate_config(c); print('config_validate_ok')"
```

## 9. 项目内 Skills

### 9.1 自我迭代

路径：

```text
skills/third-party-agent-self-iteration/SKILL.md
```

使用场景：

- 新三方测试运行报错。
- 需要新增配置适配。
- 报告结构、字段或样式不符合标准。

约束：

- 先复现和归因。
- 优先通过 YAML、字段别名、默认值、动态适配解决。
- 不改变现有模型逻辑、指标公式和样本口径。
- 每次迭代生成报告：
  `docs/iteration_reports/YYYYMMDD_HHMMSS_<task_name>_迭代报告.md`

### 9.2 报告 QA

路径：

```text
skills/third-party-report-qa/SKILL.md
skills/third-party-report-qa/scripts/report_qa.py
```

检查内容：

- 16 个标准 sheet 和顺序。
- `target_scores` 或 `new_score` 是否出现在报告中。
- 是否残留历史 `score1` 到 `scoreN`。
- 画像 y 标、画像字段、前两行自动换行。
- 增益基础结构、MOB 计数、表头自动换行、MOB 裁剪。
- 交叉分析分数和 y 标。
- 标准明细文件夹、summary、`data_all.parquet`。

## 10. 适配不同公司的原则

- 分数变化只改 `score_test.target_scores`。
- 特征变化只改 `feature_test.candidate_features`，auto 模式同步维护 `exclude_cols`。
- benchmark 变化只改 `score_test.benchmark_by_channel`。
- 渠道口径变化优先改 `score_test.channel_groups` 和 `portrait.channel_groups`。
- 画像字段变化只改 `portrait.profile_cols`。
- 训练期/OOT 变化只改 `split`。
- 报告展示期变化只改 `report_windows`。
- 表字段不一致优先用 `field_aliases`。
- 缺少 24 字段但仍要生成 24 sheet，用 `field_defaults.sample_type: 1`。
- 是否金额逾期只由 `amount_overdue.enabled` 控制。

## 11. 验证清单

每次改配置或接新公司后至少验证：

1. 配置可加载，无 `ConfigError`。
2. 终端进度完整结束。
3. 分数类：`target_scores` 的字段名出现在最终报告增益 sheet 和交叉分析 sheet。
4. 特征类：`feature_iv_coverage.xlsx`、`new_score.parquet` 存在，最终报告出现 `new_score`。
5. 画像和画像24人数符合窗口和样本口径。
6. 大盘和 24 增益 sheet 的 `MOB COUNT`、`MOB BAD COUNT` 存在。
7. 无多余空 MOB 列。
8. 交叉分析随 y 标和三方分数量自动扩展。
9. 输出文件夹名符合 `standard_reports.folder_name`。
10. 报告 QA 无 `FAIL`，关键 `WARN` 已解释。
11. 金额逾期开关符合预期。
12. summary 中样本量、结论和关键指标可以解释。
