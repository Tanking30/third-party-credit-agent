---
name: third-party-report-qa
description: Use this skill after a 三方测试agent run generates an Excel report, or when the user asks to check whether a third-party credit testing report matches the standard 16-sheet format, dynamic score replacement, portrait/gain/cross-analysis layout, color/wrap/style expectations, and output folder completeness. It provides a QA workflow and a bundled script that reads the YAML config plus generated workbook and writes a Markdown report QA checklist.
metadata:
  short-description: 三方测试报告一致性校验
---

# 三方测试报告一致性校验

## 使用场景

当用户要求检查三方测试报告、确认新公司报告是否合格、定位报告字段/格式不一致、或跑完新三方测试后做交付前 QA 时使用本 skill。

## 标准目标

报告应满足：

- 标准合并报告包含 16 个业务 sheet + `测试综述`。
- sheet 顺序和标准模板一致。
- 报告中的三方分来自 `score_test.target_scores`，不能残留历史 `score1` 到 `scoreN`。
- 画像和画像24根据 `portrait.label_cols`、`portrait.profile_cols`、`target_scores` 动态展示。
- 增益 sheet 根据当前任务的三方分数量和有效 MOB 自动排布、裁剪。
- 交叉分析根据 `cross_analysis.label_cols`、渠道、三方分数量自动生成。
- 输出目录包含标准合并报告、标准明细文件夹、summary、中间数据。

## 快速执行

在项目根目录运行：

```powershell
.\.venv\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_score_<company>.yaml
```

指定报告路径：

```powershell
.\.venv\Scripts\python.exe skills\third-party-report-qa\scripts\report_qa.py --config examples\config_score_<company>.yaml --report outputs\<task>\report\<task>_三方测试报告.xlsx
```

默认输出：

```text
<output_dir>/report/<task_name>_报告QA检查.md
```

## 人工复核流程

1. 读取 YAML：
   - `task.task_name`
   - `paths.output_dir`
   - `score_test.target_scores`
   - `score_test.benchmark_by_channel`
   - `score_test.mob_list`
   - `portrait.label_cols`
   - `portrait.profile_cols`
   - `cross_analysis.label_cols`
   - `standard_reports.folder_name`

2. 打开生成报告：
   - 检查 sheet 名和顺序。
   - 检查 `画像`、`画像24` 表头前两行自动换行。
   - 检查所有增益 sheet 表格首行自动换行。
   - 检查增益 sheet 是否有 `KS Vintage`、`KS 增益`、`AUC Vintage`、`AUC 增益`、`MOB 计数`、`MOB COUNT`、`MOB BAD COUNT`。
   - 检查交叉分析 sheet 是否按当前 label 和 target score 出现。

3. 处理结果：
   - `FAIL`：必须修复后再交付。
   - `WARN`：需要人工确认，通常是配置和报告展示口径不一致。
   - `PASS`：可进入数值抽查或交付。

## 与自我迭代 skill 的关系

如果 QA 出现 `FAIL` 或关键 `WARN`，并且需要修改配置或代码，继续使用 `third-party-agent-self-iteration`：

- 先复现问题。
- 判断是配置、数据、适配、格式还是代码缺陷。
- 保持现有模型逻辑不变进行最小修复。
- 生成迭代报告。

## 完成标准

- 生成 `报告QA检查.md`。
- 说明报告路径、配置路径、检查时间。
- 明确列出 PASS/WARN/FAIL。
- 对 FAIL 给出可操作修复建议。
