# 会员与服务侧基线指标口径定义与采集方案

一个只交付文档的仓库：16 个会员与服务侧基线指标的 12 字段口径表（Excel）、基线采集方案（Markdown）、口径易错点清单（Markdown），以及一个可复跑的字段完整性校验脚本。

- 口径表：`deliverables/metrics_definition.xlsx`（6 张工作表，含可得性/可信度下拉校验）
- 采集方案：`deliverables/baseline_plan.md`
- 易错点清单：`deliverables/metric_pitfalls.md`（P1–P9，每条带可代入的虚构数值示例）
- 校验脚本：`scripts/check_metrics.py`，实测输出见 `docs/checks/metrics-check.log`；扫描脚本 `scripts/hygiene_scan.py`，输出见 `docs/checks/hygiene-check.log`

所有企业、面积、工单、问卷数值均为虚构示例，不含任何真实企业、个人信息或客户名称。

## 1. 依赖与运行环境

| 项 | 要求 |
| --- | --- |
| 运行时 | Python 3.11 或以上（实测 3.11.9） |
| 依赖库 | openpyxl 3.1.5（仅读写 xlsx，无网络调用） |
| 操作系统 | Windows / Linux / macOS 均可（实测 Windows 11 26100 / Python 3.11.9：cp936 控制台与 UTF-8 重定向两种输出环境） |
| 控制台编码 | 无需设置 `PYTHONIOENCODING`：三个脚本入口都会把输出流切到 UTF-8（输出到终端时保留本地编码，仅把无法编码的字符降级），避免中文减号等字符触发 UnicodeEncodeError；cp936 控制台三脚本退码实录见 `docs/checks/console-encoding.log` |
| 外部账号 | 无。不需要数据库、不需要网络，也不需要任何平台凭据 |

安装与运行（仓库根目录执行）：

```
python -m pip install openpyxl
python scripts/build_workbook.py
python scripts/check_metrics.py
python scripts/hygiene_scan.py
```

预期输出（`build_workbook.py`）：

```
workbook=deliverables\metrics_definition.xlsx
sheets=['说明', '指标口径', '分子分母', '取数可行性', '易错点', '续约率口径说明']
metrics=16 pitfalls=9 size_kb=29.7
```

预期输出（`check_metrics.py`）末三行：

```
metrics=16 fields=12 missing=0 pitfalls=9
available=8 post_launch=8 sheets=6
RESULT=PASS
```

`check_metrics.py` 退出码：全部检查通过为 0，任一条 FAILED 为 1。它既校验 Excel 的结构与字段，也交叉核对两份 Markdown 的编号与关键段落，因此文档与表格改漏一处就会变红。

## 2. 文件结构

```
deliverables/
  metrics_definition.xlsx   口径表（说明 / 指标口径 / 分子分母 / 取数可行性 / 易错点 / 续约率口径说明）
  baseline_plan.md          基线采集方案：基线期选择、数据源与字段映射、缺失与样本量规则、口径治理
  metric_pitfalls.md        口径易错点清单 P1–P9
scripts/
  metrics_spec.py           指标口径唯一数据源（16 个指标的 12 字段与可行性、易错点数据）
  build_workbook.py         由数据源生成 xlsx
  check_metrics.py          一致性校验（字段齐全、公式可算、双口径在场、可得性合规、易错点带数值）
docs/checks/
  build.log                 build_workbook.py 的真实运行输出
  metrics-check.log         check_metrics.py 的真实运行输出
  hygiene-check.log         敏感串与禁词扫描结果（覆盖脚本自身）
  console-encoding.log      cp936 控制台、不设 PYTHONIOENCODING 时的三脚本退出码实录
```

Excel 与 Markdown 不是两套内容：口径数据只在 `scripts/metrics_spec.py` 里写一次，xlsx 由 `build_workbook.py` 生成；两份 Markdown 是给人读的展开版，其编号与关键段落由 `check_metrics.py` 反向核对。

## 3. 指标口径表怎么读

「指标口径」表前两行是双行表头：第一行中文，第二行 snake_case 字段名，数据从第 3 行开始，共 16 行。每个指标 12 个字段：

| 字段 | 英文 | 填写要求 |
| --- | --- | --- |
| 指标名 | metric_name | 中文名，两口径或两个分位数分别成行 |
| 英文标识 | metric_key | snake_case，全表唯一 |
| 业务定义 | definition | 一句话说清算什么；续约率两行必须写明适用场景 |
| 计算公式 | formula | 含除号或百分位算法，不能与分子/分母原文相同 |
| 分子 | numerator | 取数口径，含去重与计数单位 |
| 分母 | denominator | 取数口径，含状态过滤 |
| 统计周期 | period | 自然月/季度/单场等 |
| 排除规则 | exclusions | 至少写清不纳入的记录类型 |
| 数据来源（对象与字段） | data_source | 上线前写台账，上线后写表与字段 |
| 刷新频率 | refresh_frequency | 日 T+1、月度、季度、单场后 |
| 负责岗位 | owner_role | 出数责任人，口径归口另注 |
| 期望方向 | expected_direction | 越高/越低/适中，带目标阈值 |

「分子分母」表把 16 个指标拆成 32 行，逐行写取数口径、来源表与字段、过滤与排除，方便直接对着 SQL 或 Excel 公式实现。

「取数可行性」表 16 行：`available` 或 `post_launch` 二选一（下拉限定），available 行必须写来源与高中低可信度，post_launch 行必须写「上线后采集」与补齐方式。「续约率口径说明」表并列两口径的分子分母、适用场景、不适用场景、选错后果与差异示例。

## 4. 口径评审方法

1. 先跑 `python scripts/check_metrics.py`，结构性问题（缺字段、公式照抄、双口径缺失、可得性取值越界、易错点没数值）脚本会直接指出行号与字段名。
2. 人工评审只看三件事：业务定义是不是唯一可判定的、分子分母能不能真的取到数、排除规则能不能挡住最容易被放大的那一类记录。
3. 对每条易错点，让出数人用当期数据现场代入一次示例算法，能算通才算口径落地。
4. 口径变更走 baseline_plan.md 第 6 节的变更流程：书面确认、同步升版本、旧口径不覆盖。

## 5. 依赖工单的对接点（S1-INT 调研与访谈工具）

本单依赖 S1-INT 提供的系统盘点表或访谈纪要，当前未到位，按接口桩先行：

- 约定入口：给定盘点表或纪要标识，返回条目列表（对象名、字段名、是否有数、负责人、备注）。
- 当前替身：`deliverables/baseline_plan.md` 第 7 节描述条目结构；未接入前以文档中的虚构样例条目代替，不引入任何真实系统信息。
- 集成时替换点：`scripts/metrics_spec.py` 中 `AVAILABILITY` 的 `current_source` 与 `confidence_basis` 两列按盘点表逐条改写，改完重跑 `build_workbook.py` 与 `check_metrics.py`。
- 修订规则：盘点表与本文档冲突时以盘点表为准，可信度下调需写明理由，并在「取数可行性」表标注来源。

## 6. 数据与合规声明

- 全部数值示例为虚构，仅用于说明算法差异；不含真实企业名称、个人信息、联系方式或客户标识。
- 仓库不含任何访问凭据、令牌、连接串或内网地址，也不含数据库口令。
- 指标口径本身是通用定义，不涉及客户商业数据。

## 7. 复现步骤（干净环境）

```
git clone <仓库地址>
cd <仓库目录>
python -m pip install openpyxl
python scripts/build_workbook.py
python scripts/check_metrics.py
python scripts/hygiene_scan.py
```

若 `check_metrics.py` 输出了 `RESULT=FAILED`，按最后列出的失败项逐条修复；失败项名称就是检查项名称，例如「12 个字段逐格非空」会直接给出第几行第几个字段。
