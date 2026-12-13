# audit-flow 维护说明

## 生成流程

`run.py` 保留命令行入口。客户端文件经过路径、格式和适配器检查后，程序分别读取源控制数和标准记录，校验数据契约，再把同一份 `Ledger` 传给生成流程。每次运行的科目索引和 GL 索引独立，进程间不共享客户数据。

| 模块 | 负责的工作 |
| --- | --- |
| `adapters/`、`core/schema.py` | 被动读取、转换、字段约束、独立读取原始金额及行数 |
| `core/accounts.py`、`core/workpaper_data.py` | 科目层级、余额粒度、GL 索引和底层工作表字段顺序 |
| `core/pipeline/subjects.py` | 选择蓝图和科目，区分兼容应收布局与通用布局，提供共同的写入和校验接口 |
| `core/pipeline/runner.py` | 组织一次运行，依次生成科目底稿、汇总门禁和 Master TB |
| `core/validation/`、`core/reconcile.py` | 发生额勾稽和独立源控制，沿用既有五道门禁与报告布局 |
| `core/blueprint.py`、`core/fillers/`、`core/fill_workpaper.py` | 模板约束、五类填充原型、兼容应收布局 |
| `core/excel_writer.py`、`core/recalc.py`、`core/pipeline/calculation.py` | 执行写入计划、选择重算后端、核对公式和最终缓存 |
| `core/cas/`、`core/cas_routing.py` | 通用筛查、按需加载、证据范围、复核缺口、建议去重 |
| `core/reports/`、`core/master_tb.py` | CAS 工作表、控制台输出和总试算平衡表 |
| `core/pipeline/publication.py`、`core/run_lock.py` | 运行锁、临时目录和最终发布 |

原有的 `core.cas_checker` 继续提供筛查入口。单份应收采用原模板，沿用单文件发布。显式传入 `--subjects` 时使用蓝图原型，即使只选一个科目也会生成 Master TB。两种布局的明细归集方式可能不同，公共检查均按可比口径核对期初、借贷发生额和期末。

## 新增客户与底稿

1. 依照根目录 `SKILL.md` 运行脱敏探针。原始文件、客户配置和输出留在本地。用同结构合成记录验证新适配器。
2. 指定 `tb_columns` 六列和 `gl_columns` 中的 `debit`、`credit`，列名须与经确认的表头完全一致。默认不把空金额视为零。仅在确认空白借贷侧表示零时设置 `blank_gl_amounts_are_zero = True`，并使转换函数按同一规则处理。旧适配器未声明 GL 映射时，门禁 1 给出告警，门禁 3 继续执行。
3. 同一科目同时存在本级和下级非零记账时需复核粒度。若 GL 只提供上级发生额，在可比上级核对。未调度科目保留在底层数据和 Master TB，逐科目 GL 发生额核对只覆盖已选范围。层级规则须先与数据持有人确认。
4. 优先复用原型。新增原型需同时更新 `core.blueprint.ARCHETYPES` 与 `core.fillers.FILLERS`，补充合成样例及原生 Excel 测试。已有模板、受保护公式和蓝图变更应单独复核。
5. CAS 观察与建议候选分别记录。Master 在所选范围汇总观察，同一范围的客商归集重分类优先于重复的逐行候选。全账凭证不平提示和全账期初差异保留在 Master。报告中的 GL 行号可在科目底稿的 `Standard_GL` 定位。任何建议均不得自动改写 AJE。

## 校验及发布

- 动态公式按位置和内容匹配，接受 Excel 函数大小写、简单表名引号等同义改写。受保护公式保持原有校验。openpyxl 最终文件回读检查公式集合和已写入的缓存，原生 Excel 再次核对报告所依据的结果。
- 门禁失败或指定后端无法重算时退出 1，保留带 `.review.xlsx` 后缀的文件。公式内容偏离计划、原生最终结果不一致、输入契约错误或写入异常时退出 2 并停止发布。批量文件共用一次同盘目录重命名。
- 模板和生成物含有客户数据时，仅在本地授权环境执行。持续集成只使用仓库合成数据，原生 Excel 校验在装有 Excel 的 Windows 主机执行。

## 回归和性能对照

在独立 Python 3.11+ 环境中运行以下命令。

```sh
python -m pip install --require-hashes -r requirements-lock.txt
python -m pip check
python -B -m unittest discover -s tests
python -B -m scripts.benchmark_workpapers --rows 20000 --subjects 1122,6001
```

本机 Excel 集成测试可通过 PowerShell 开启。

```powershell
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "1"
python -B -m unittest discover -s tests
```

压测基于模拟账套追加零发生额记录，保持 TB 控制数不变。计时从创建科目索引开始，覆盖蓝图解析、校验计划和 openpyxl 首次保存。输出包含 Python 跟踪内存峰值、工作簿字节数及公式和控制数摘要。此计时不含读取客户文件、Office 重算、附加报告和最终发布，不能代表完整运行时间。对比版本时使用同一脚本和环境，顺序执行，先检查摘要，再比较耗时与峰值。

## 版本回滚

本次重构以单个提交发布。标签 `pre-refactor-20261212` 指向重构前的 `fc2f315`。在干净工作区中先取回版本并查看紧随基线的主线提交。

```sh
git fetch origin --tags
git switch main
git pull --ff-only origin main
git log --oneline --first-parent --reverse pre-refactor-20261212..HEAD
```

核对重构提交的编号和变更文件。将下面的 `<refactor-commit>` 替换成该编号。若已有后续提交，需核对影响并处理可能的冲突。测试通过后再推送回退提交，保留主分支历史。

```sh
git revert --no-edit <refactor-commit>
python -B -m unittest discover -s tests
git push origin main
```

回滚代码不会撤销已经生成的底稿。旧版本需要在独立环境中使用对应锁文件安装依赖。若要重新生成，请使用新的输出名称并保留原复核证据。
