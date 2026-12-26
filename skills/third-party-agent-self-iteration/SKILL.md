---
name: third-party-agent-self-iteration
description: Use this skill when running a new third-party credit test in the 三方测试agent project fails, a new company requires additional YAML configuration, report output is inconsistent with the standard 16-sheet layout, or the agent must self-iterate by diagnosing errors, making minimal compatible code/config updates, validating the run, and producing an iteration report while keeping the existing modeling logic unchanged.
metadata:
  short-description: 三方测试agent自我迭代与更新报告
---

# 三方测试 Agent 自我迭代

## 使用场景

当新三方测试出现以下情况时使用本 skill：

- 运行 `third_party_agent.cli run <config.yaml>` 报错。
- 新公司拼接总表字段不同，需要新增配置项或字段适配。
- 报告未按标准 16 个业务 sheet + `测试综述` 输出。
- 画像、增益、交叉分析的表格数量、字段名、时间窗口、色阶、换行等格式未随配置自动适配。
- 需要在不改变现有模型口径的前提下补强兼容性，并生成迭代/更新报告。

## 不可变约束

- 默认不得改变核心模型逻辑、指标公式和样本口径。
- 不得无依据修改 KS、AUC、Vintage、gain、LGB/LR 训练、分箱、缺失值保留策略。
- 不得为了“跑通”吞掉异常、静默跳过核心输出、用空表冒充结果。
- 不得覆盖用户已有配置和输出；新增配置应保持向后兼容。
- 若必须改变模型口径，必须有用户明确要求或 notebook/标准报告逐项对比证据，并在报告中写明。

## 工作流

1. **固定现场**
   - 记录用户命令、配置文件路径、任务名、输入表/文件、输出目录。
   - 读取相关 YAML、错误栈、最新输出目录、关键代码模块。
   - 如果涉及历史标准结果，先定位标准报告和当前生成报告。

2. **复现问题**
   - 优先运行配置校验：
     `.\.venv\Scripts\python.exe -X utf8 -c "from third_party_agent.config import load_config, validate_config; c=load_config('<config>'); validate_config(c); print('config_validate_ok')"`
   - 对运行报错，使用用户同一命令复现。
   - 对报告差异，先比较 sheet 名、维度、字段名、时间窗口，再比较数值。

3. **归因分类**
   - `配置问题`：表名、字段名、时间窗口、target_scores、benchmark、channel_groups、portrait、cross_analysis、standard_reports 等配置缺失或不匹配。
   - `数据问题`：输入表没有必须字段、日期非法、字段全空、渠道值和配置不一致。
   - `适配问题`：新公司的字段/分数/画像/y标数量和旧模板不同，但现有代码没有动态适配。
   - `报告格式问题`：样式、合并单元格、色阶、换行、空行列裁剪、sheet 映射问题。
   - `代码缺陷`：现有配置正确，但代码未按配置执行或存在边界错误。

4. **修复优先级**
   - 优先修改 YAML 配置或模板注释。
   - 其次增强配置校验、字段别名、默认值、动态识别、错误提示。
   - 再修改报告排版/样式/裁剪逻辑。
   - 最后才修改 pipeline/modeling/metrics，且必须保持默认行为和历史逻辑一致。

5. **代码修改原则**
   - 修改范围保持最小。
   - 新增配置项必须有默认值，默认值应复用现有行为。
   - 对不同公司差异使用 YAML 驱动，不写死公司名、分数字段、MOB 数量、画像字段数量。
   - 报告逻辑应从当前任务结果动态生成，不依赖固定 score1-scoreN。
   - 错误信息要直接指向可修改配置项，例如 `score_test.target_scores`、`report_windows.vintage_end`。

6. **验证**
   - 至少执行语法校验：`.\.venv\Scripts\python.exe -m py_compile <modified.py>`。
   - 至少执行配置校验：`load_config + validate_config`。
   - 如改了核心计算或报告生成，优先运行相关测试；没有测试时运行最小可复现脚本。
   - 如用户要求跑完整三方测试，应完整运行对应 YAML 并检查关键产物：
     - `<output>/report/<task>_三方测试报告.xlsx`
     - `<output>/report/<folder_name>/`
     - `<output>/report/<task>_summary.md`
     - `<output>/data/data_all.parquet`

7. **产出迭代报告**
   - 每次发生代码或配置迭代，都要生成 Markdown 报告。
   - 报告默认写入：`docs/iteration_reports/YYYYMMDD_HHMMSS_<task_name>_迭代报告.md`。
   - 若本次有任务输出目录，也可同步写入：`<output_dir>/report/<task_name>_迭代报告.md`。
   - 报告模板见 `references/iteration-report-template.md`。

## 常用检查点

- 新分数没有出现在报告中：检查 `score_test.target_scores`、数据列是否存在、standard report 是否从 generic 结果生成。
- 画像人数不一致：检查 `portrait.channel_groups`、`report_windows.portrait_*`、`portrait.prefilter_scores`、`sample_type_values`。
- 增益月份/MOB 不一致：检查 `report_windows.vintage_*`、`score_test.mob_list`、`standard_reports.gain_mob_cols`。
- 交叉分析数量不一致：检查 `cross_analysis.label_cols`、`target_scores`、渠道 benchmark 映射。
- `style_from_generic` 报错：`style_from_generic: true` 不能同时配置 `report_dir`。
- 日期报错：检查是否存在非法日期，例如 `2026-02-31`。

## 完成标准

只有同时满足以下条件才算完成：

- 问题已复现或能解释为什么无法复现。
- 根因已归类。
- 修复保持现有模型逻辑不变，或变更原因已明确记录。
- 配置/代码校验通过。
- 用户需要的报告能够生成，或明确说明未完整运行的原因。
- 已生成迭代/更新报告，并在最终回复中给出路径。
