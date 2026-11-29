# 审计底稿助手

把审计现场两个每天重复的动作——**抽样**和**校验**——做成三个 Agent 工具。业务逻辑在 `engine/workpaper.py`，插件只负责参数整理与进程调用，所以命令行、Agent 工具、CI 跑的是同一份规则。

## 三个工具

| 工具 | 作用 | 主要参数 |
|---|---|---|
| `workpaper_demo` | 生成一套合成序时账与空白底稿模板 | `out` |
| `workpaper_sample` | 打分抽样，把样本与抽样理由回填进底稿模板 | `ledger`、`template`、`rules`、`out` |
| `workpaper_validate` | 跑 8 条校验规则，输出异常清单 | `ledger`、`rules`、`out` |

## 抽样怎么打分

每条分录累加：金额 ≥ 样本 90 分位（+3）、关键科目（+2）、制单人=审核人（+2）、摘要含调整/冲销/红字/重分类/暂估（+1）、期末 5 天内（+1）。同一凭证只抽一次，取该凭证下分数最高的分录，理由随样本一起写进底稿。

## 校验规则

BAL-01 借贷平衡（高）、REQ-01 必填缺失（高）、SOD-01 职责分离（高）、PER-02 期间外（中）、DUP-01 凭证号多日期（中）、DUP-02 分录重复（中）、OUT-01 金额离群 3σ（低）、COV-01 抽样覆盖率（信息）。每条异常带 **Excel 行号**，可以直接回原表定位。

## 用法

```
生成演示数据：  workpaper_demo(out="demo")
抽样：          workpaper_sample(ledger="demo/ledger.xlsx", template="demo/template.xlsx", rules="config/rules.example.json", out="out")
校验：          workpaper_validate(ledger="demo/ledger.xlsx", out="out")
```

相对路径按会话工作目录解析。输入文件只读，所有写入都落在 `out`。

## 依赖与限制

- 需要本机 `python3` 与 `openpyxl`；命令名可通过插件配置 `python` 覆盖（例如虚拟环境里的解释器）。
- 只处理单表序时账；多主体、多币种、合并层面未覆盖。
- 期间外、重复、离群是规则/统计判断，会有假阳性，"级别"只代表初筛优先级。
- 不生成签字栏、索引号等版式内容，留给使用方自己的模板。
- 工具只把可疑项挑出来，**是否构成错报仍由审计人员判断**。
- 演示数据全部为合成数据，仓库不含任何客户信息。
