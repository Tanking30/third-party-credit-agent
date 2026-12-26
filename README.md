# 三方资信测试自动化 Agent

用 Python 和 YAML 评估第三方资信数据的价值。项目按渠道比较现有基准分与加入第三方数据后的组合分，计算 KS、AUC 和增益，生成 Excel 报告和 Markdown 摘要。

| 手里的数据 | 选择的流程 | 项目会做什么 |
| --- | --- | --- |
| 一个或多个第三方评分 | [分数类示例](examples/config_score_demo.yaml) | 逐个评估评分的覆盖率、区分能力，以及加入基准模型后的增益 |
| 一组候选特征 | [特征类示例](examples/config_feature_demo.yaml) | 按信息值（IV）和覆盖率筛选特征，训练出 `new_score`，再进入分数类流程 |

## 快速开始

以下命令适用于 Windows PowerShell 和 Python 3.11。两个示例都使用本地合成数据，无需 ODPS 账号或历史报告。

### 1. 安装依赖

```powershell
git clone https://github.com/Tanking30/third-party-credit-agent.git
cd third-party-credit-agent
py -3.11 -m venv .venv-local
$python = ".\.venv-local\Scripts\python.exe"
& $python -m pip install . pytest pandas==2.3.3 scikit-learn==1.7.2 lightgbm==4.7.0
```

### 2. 生成数据并运行示例

在同一个 PowerShell 窗口中执行。第一条命令生成 6,000 行合成数据和空白报告模板，之后可以任选一条流程运行。

```powershell
& $python -m third_party_agent.cli generate-demo --output-dir examples/data --rows 6000
& $python -m third_party_agent.cli run examples/config_score_demo.yaml
& $python -m third_party_agent.cli run examples/config_feature_demo.yaml
```

### 3. 查看结果

先打开任务目录下的 `report/*_summary.md` 查看各渠道指标，再打开合并报告核对画像、增益和交叉分析。合并报告包含 16 张工作表。

| 产物 | 相对仓库根目录的路径 |
| --- | --- |
| 分数类合并报告 | `outputs/demo_score_test/report/demo_score_test_三方测试报告.xlsx` |
| 特征类合并报告 | `outputs/demo_feature_test/report/demo_feature_test_三方测试报告.xlsx` |
| 特征筛选结果 | `outputs/demo_feature_test/feature/feature_iv_coverage.xlsx` |
| 每笔样本的拟合分 | `outputs/demo_feature_test/feature/new_score.parquet` |

示例中的接入建议仅用于演示。评估真实供应商时，请使用独立的时间外样本（OOT）复核增益。

## 接入自己的数据

1. 复制[分数类模板](examples/config_score_standard_template.yaml)或[特征类模板](examples/config_feature_standard_template.yaml)，为任务设置独立的名称和输出目录。
2. 配置已拼接总表。支持 CSV、Excel、Parquet 和 Feather。使用 MaxCompute 时，还需安装 `pyodps` 并在本机配置 `odps_config.ini`。
3. 填写目标标签、时间窗口、各渠道基准分和待测评分或候选特征。配置中的相对路径以 YAML 文件所在目录为准，记得替换 `standard_reports.template_path`。
4. 将示例命令中 `run` 后的路径换成新配置文件的路径。凭证、真实数据和业务报告请留在本机。

## 测试与文档

在仓库根目录运行 `& $python -m pytest -q` 可检查两条示例流程和金额逾期图表。**测试会用 1,200 行数据重新生成示例文件和报告**，如需保留之前的示例结果，请先备份。

- [运行手册与报告检查](README_AGENT.md)
- [三方资信测试标准作业流程](docs/三方资信测试SOP.md)
- [产品与技术文档](docs/三方资信测试自动化Agent产品技术文档.md)
