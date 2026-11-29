# audit-workpaper-kit

把"底稿抽样 + 数据校验"这两件每天重复的事，做成一条可复核的命令行流水线。

> 全部使用**合成数据**演示，不包含任何客户信息，也不依赖任何一家事务所的底稿模板。

## 它解决什么

审计现场最耗时的两个动作：

1. **抽样**——从几万条序时账里挑出该查的那 25 张凭证，并在底稿上写清"为什么抽它"；
2. **校验**——借贷平不平、有没有期间外的、制单人和审核人是不是同一个人、金额有没有离群。

这两件事每天都要做，但每次都在 Excel 里手工重复。这个工具把它们变成：

```bash
python3 engine/workpaper.py run \
  --ledger demo/ledger.xlsx \
  --template demo/template.xlsx \
  --rules config/rules.example.json \
  --out out
```

输出三样东西：

| 文件 | 内容 |
|---|---|
| `out/workpaper_filled.xlsx` | 抽样结果回填进底稿模板，每行带**抽样理由** |
| `out/exceptions.xlsx` | 异常清单，按规则号 / 级别 / 凭证号 / 行号定位 |
| stdout JSON | 机读摘要：处理行数、抽样数、异常分级统计 |

## 快速开始

```bash
# 1. 生成一套合成账簿 + 空白底稿模板
python3 engine/workpaper.py demo --out demo

# 2. 抽样 + 校验
python3 engine/workpaper.py run \
  --ledger demo/ledger.xlsx --template demo/template.xlsx \
  --rules config/rules.example.json --out out

# 也可以分开跑
python3 engine/workpaper.py sample   --ledger ... --template ... --out out
python3 engine/workpaper.py validate --ledger ... --out out
```

依赖：Python 3.12 + openpyxl（其余为标准库）。

## 在 DeepSeek Harness 里用

这个仓库同时是一个 DSH 插件包（`package.json` 里的 `dsh.bundle.patch`）。装上之后多三个工具：

| 工具 | 作用 |
|---|---|
| `workpaper_demo` | 生成一套合成序时账与空白模板 |
| `workpaper_sample` | 打分抽样，回填底稿并写明抽样理由 |
| `workpaper_validate` | 跑 8 条校验，输出带行号的异常清单 |

安装：**Plugins → Add plugin** 选这个目录（或用 `plugin_manager` 的 `install_bundle`）。解释器按顺序自动探测：插件配置 `python` → `DSH_WORKPAPER_PYTHON` → `python3` → `python` → DSH 自带运行时。

```text
> workpaper_sample(ledger="demo/ledger.xlsx", template="demo/template.xlsx")
抽样完成
账簿分录: 401 行
抽样: 25 张凭证（每行带抽样理由）
输出: out/workpaper_filled.xlsx
```

## 抽样规则

每条分录打分，取同凭证中分数最高的一条，凭证不重复：

| 信号 | 加分 |
|---|---|
| 金额 ≥ 全样本 90 分位 | +3 |
| 科目属于关键科目（1001/1122/2202/6001） | +2 |
| 制单人 = 审核人 | +2 |
| 摘要含调整性关键词（调整/冲销/红字/重分类/暂估） | +1 |
| 日期落在期末 5 天内 | +1 |

分数相同按金额降序。全部为 0 时退化为按金额排序取前 N。规则全部放在 `rules.json`，不写死在代码里。

## 校验规则

| 规则号 | 级别 | 检查内容 |
|---|---|---|
| BAL-01 | 高 | 同一凭证借方合计 ≠ 贷方合计 |
| REQ-01 | 高 | 凭证号 / 日期 / 科目 / 制单人为空 |
| SOD-01 | 高 | 制单人与审核人为同一人 |
| PER-02 | 中 | 记账日期落在审计期间之外 |
| DUP-01 | 中 | 同一凭证号对应多个业务日期 |
| DUP-02 | 中 | 同一凭证下分录完全重复 |
| OUT-01 | 低 | 金额偏离均值超过 3σ |
| COV-01 | 信息 | 按金额降序取 N 张凭证的覆盖率 |

每条异常都带 **Excel 行号**，可以直接回原表定位。

## 设计取舍

- **只读输入、只写 `--out`**：不会改动原始账簿，避免误操作。
- **规则与代码分离**：换客户、换底稿模板只改 `rules.json` 的列映射。
- **结论可复核**：抽样给理由、异常给规则号和行号，不是"AI 说这里有问题"。
- **不做职业判断**：工具只负责"把可疑的挑出来"，是否构成错报仍由审计人员判断。

## 已知限制

- 只处理单表序时账；多主体、多币种、合并层面未覆盖。
- 期间外、重复、离群三类是统计/规则判断，会产生假阳性，清单里的"级别"只代表初筛优先级。
- 未实现抽样底稿的签字栏、索引号等版式要求（留给你自己的模板）。

## English

`audit-workpaper-kit` turns two repetitive audit tasks — sample selection and data validation — into one reviewable command-line pipeline. It scores each journal entry (amount, key accounts, segregation of duties, adjustment keywords, period-end timing), writes the top-N sample back into a workpaper template with a stated reason per row, then runs eight validation rules (balance, required fields, segregation of duties, out-of-period, duplicate voucher, duplicate line, amount outlier, coverage) and emits an exception list with the originating Excel row number. Inputs are read-only; all output goes to `--out`. Rules live in JSON, so a different client or template only needs a column-mapping change. All demo data is synthetic.

MIT licensed. Not a substitute for professional judgement.
