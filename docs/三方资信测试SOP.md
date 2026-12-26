# 三方资信测试 SOP

本文档描述当前“三方测试 agent”的标准作业流程。默认输入是一张已拼接好的总表，通过 YAML 配置完成分数类或特征类三方测试，并输出标准 含 `测试综述` 在内的 16 张工作表 的合并报告。

## 1. 适用范围

适用于两类三方测试：

- 分数类：三方返回分数、等级、概率分等可直接评估的字段。
- 特征类：三方返回多个特征，先通过 IV 和覆盖度筛选特征，训练 `new_score`，再复用分数类增益和报告流程。

标准报告 sheet：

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

同步输出通用报告、标准明细报告文件夹、summary Markdown、中间 parquet。特征类额外输出 `feature_iv_coverage.xlsx` 和 `new_score.parquet`。

## 2. 总流程

```mermaid
flowchart TD
    A["准备已拼接总表"] --> B{"任务类型"}
    B -->|分数类| C["复制 config_score_standard_template.yaml"]
    B -->|特征类| D["复制 config_feature_standard_template.yaml"]
    C --> E["填写表名、字段、渠道、时间窗口"]
    D --> F["填写候选特征、排除字段、筛选阈值"]
    E --> G["读取 ODPS/本地总表"]
    F --> G
    G --> H["字段别名、默认字段、缺失值处理"]
    H --> I{"特征类?"}
    I -->|是| J["计算覆盖度和 IV"]
    J --> K["筛选特征并训练 new_score"]
    K --> L["转入分数类流程"]
    I -->|否| L
    L --> M["训练大盘/24 LGB 和 LR 组合分"]
    M --> N["计算 Vintage、KS/AUC 增益、MOB count"]
    N --> O["生成画像、画像24、交叉分析"]
    O --> P["套模板生成 16 sheet + 测试综述"]
    P --> Q["执行报告 QA"]
```

## 3. 新公司接入步骤

### 3.1 分数类

复制模板：

```powershell
Copy-Item examples\config_score_standard_template.yaml examples\config_score_<company>.yaml
```

必改配置：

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

运行：

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_score_<company>.yaml
```

### 3.2 特征类

复制模板：

```powershell
Copy-Item examples\config_feature_standard_template.yaml examples\config_feature_<company>.yaml
```

必改配置：

- 分数类所有通用配置。
- `feature_test.candidate_features`
- `feature_test.exclude_cols`
- `feature_test.iv_threshold`
- `feature_test.min_coverage`
- `feature_test.max_features`

运行：

```powershell
.\.venv-local\Scripts\python.exe -m third_party_agent.cli run examples\config_feature_<company>.yaml
```

注意：特征类会生成 `new_score`，并把 `new_score` 当作唯一三方分进入后续报告。模板中的 `join.keys` 是当前特征类流程兼容项，已拼接总表场景也不要删除。

## 4. 输入数据要求

总表至少需要包含：

- 主键：`order_number`
- 时间：`decision_time`
- 渠道：`qudao3`
- benchmark：API、信息流、APP 各自 A9 概率分
- label：`mob1_30` 到需要展示的最大 MOB
- 24 客群字段：推荐 `sample_type`，没有时可用 `field_defaults.sample_type: 1`
- 画像字段：额度、多头、学历、收入、征信画像分等
- 分数类：一个或多个 `score_test.target_scores`
- 特征类：`feature_test.candidate_features` 中列出的候选特征
- 金额逾期字段：仅当 `amount_overdue.enabled: true` 时需要 `mobN_30_amt` 和 `due_amt`

字段名不一致时优先用 `field_aliases` 映射，不改代码。

## 5. 样本和模型口径

### 5.1 时间切分

- 训练期：`split.train_start <= decision_time <= split.train_end`
- OOT：`decision_time >= split.oot_start`
- 验证集：`validation_method: random` 且 `validation_frac: 0.2`

报告统计窗口由 `report_windows` 控制，不改变训练切分。

### 5.2 渠道口径

- `score_test.channels`：报告层渠道。
- `score_test.channel_groups`：训练、Vintage、增益使用的渠道归并口径。
- `portrait.channel_groups`：画像 sheet 精确渠道口径。

### 5.3 缺失值口径

推荐保持：

```yaml
missing_values: ["", -1, -999, 999]
score_test:
  preserve_score_missing_markers: true
  vintage_filter_benchmark: true
  vintage_filter_benchmark_markers: true
  vintage_prefilter_first_target_score: true
```

含义：

- 非分数字段按 `missing_values` 清洗。
- 三方分、`new_score` 和 benchmark 保留特殊缺失码参与训练口径。
- Vintage/增益统计前过滤 benchmark 空值和缺失码。
- 默认要求第一个三方分非空，特征类中即 `new_score` 非空。

## 6. 特征类流程

1. 确认 `feature_test.candidate_features`。推荐显式列出候选特征。
2. 如使用 `candidate_features: "auto"`，必须维护 `feature_test.exclude_cols`，排除主键、时间、渠道、标签、benchmark、画像字段和金额字段。
3. 计算每个候选特征的覆盖度和 IV。
4. 按 `min_coverage`、`iv_threshold`、`max_features` 选择特征。
5. 用训练期样本训练特征拟合分 `new_score`。
6. 输出：
   - `feature/feature_iv_coverage.xlsx`
   - `feature/new_score.parquet`
7. 自动转入分数类流程，报告中的三方分显示为 `new_score`。

## 7. 报告生成逻辑

### 7.1 增益

每个渠道分别训练三方分或 `new_score` 加对应 benchmark 的组合分。输出：

- KS Vintage
- KS 增益
- AUC Vintage
- AUC 增益
- MOB 计数
- MOB COUNT
- MOB BAD COUNT

大盘、24、大盘 LR、24 LR 分别生成独立 sheet。MOB 列按实际有值月份自动裁剪。

### 7.2 画像和画像24

画像按 `portrait.label_cols` 输出 count、逾期率、累计逾期率、KS/AUC、画像字段均值。画像24通过 `portrait.sample_type_col` 和 `portrait.sample_type_values` 过滤。

表格前两行自动换行，色阶按每个指标小块执行，count、KS、AUC 行不做全局色阶。

### 7.3 交叉分析

交叉分析按 `cross_analysis.label_cols` 自动生成多个 y 标结果。每个渠道、每个三方分、每个 label 都会生成 benchmark 分箱 x 三方分箱结果，并在标准报告中横向排布。

### 7.4 金额逾期

默认不生成。需要时配置：

```yaml
amount_overdue:
  enabled: true
  denominator_col: "due_amt"
  denominator_divisor: 100
  mob_windows: [1, 3]
```

## 8. 报告 QA

每次任务完成后运行：

```powershell
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_score_<company>.yaml
```

特征类：

```powershell
.\.venv-local\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_feature_<company>.yaml
```

QA 输出：

```text
<output_dir>/report/<task_name>_报告QA检查.md
```

QA 检查：

- 16 个标准 sheet 是否完整。
- sheet 顺序是否一致。
- 报告分数字段是否来自当前配置或 `new_score`。
- 是否残留历史 `score1` 到 `scoreN`。
- 画像 y 标、画像字段、表头换行是否符合配置。
- 增益基础结构、MOB COUNT、MOB BAD COUNT 是否存在。
- MOB 列是否按配置和实际数据裁剪。
- 交叉分析是否包含所有配置 y 标和所有三方分。
- 标准明细文件夹、summary、`data_all.parquet` 是否存在。

## 9. 常见调整场景

### 换一家三方

只改：

- `task.task_name`
- `paths.output_dir`
- `data_sources.joined.table/path`
- 分数类：`score_test.target_scores`
- 特征类：`feature_test.candidate_features`
- `standard_reports.company_name/folder_name`

### 三方分数量变化

只改 `score_test.target_scores`。报告中的分数块、增益块、交叉分析数量会自动变化。

### 特征数量变化

改 `feature_test.candidate_features`。如果使用 `auto`，同步维护 `feature_test.exclude_cols`。

### 画像字段变化

改 `portrait.profile_cols`。不存在的列会跳过；如果是字段别名，配置 `field_aliases`。

### 增益时间变化

改：

- `report_windows.vintage_start`
- `report_windows.vintage_end`
- `report_windows.cross_start`
- `report_windows.cross_end`

### 画像时间变化

改：

- `report_windows.portrait_start`
- `report_windows.portrait_end`
- `report_windows.portrait24_start`
- `report_windows.portrait24_end`

### 不生成金额逾期

保持：

```yaml
amount_overdue:
  enabled: false
```

## 10. 自我迭代

当新三方测试报错、需要新增配置适配、报告格式不符合标准时，使用项目内 skill：

- `skills/third-party-agent-self-iteration/SKILL.md`

要求：

- 先复现和归因。
- 优先通过 YAML、字段别名、默认值、动态适配解决。
- 不改变现有模型逻辑、指标公式和样本口径。
- 每次代码或配置迭代后生成迭代报告：
  `docs/iteration_reports/YYYYMMDD_HHMMSS_<task_name>_迭代报告.md`

## 11. 验收标准

每次任务完成后检查：

- 终端进度完整结束。
- `<task_name>_三方测试报告.xlsx` 存在。
- 标准报告 sheet 数和名称正确。
- QA 报告无 `FAIL`，关键 `WARN` 已解释。
- 分数类报告中的三方分等于 `score_test.target_scores`。
- 特征类报告中的三方分为 `new_score`。
- 画像/画像24人数符合时间窗口和样本口径。
- 增益 sheet 中无多余空 MOB 列。
- `MOB COUNT` 和 `MOB BAD COUNT` 存在。
- 交叉分析 sheet 自动包含所有配置 y 标和所有三方分。
- summary 中结论和关键指标可解释。
