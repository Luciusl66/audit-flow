# audit-flow

**审计底稿明细表/审定表自动刷数工具 | The audit workpaper auto-fill terminator**

audit-flow 在本地将科目余额表（TB）、序时账（GL）和可选的上年审定数转换为实质性底稿。明细随数据扩行，审定表保留 Excel 公式，批量运行生成 Master TB、勾稽报告和准则异常建议。

固定核心引擎负责标准字段契约、模板、Excel 重算与审计勾稽。各客户通过 Adapter 映射不同账套的导出格式。运行无需启用 VBA 宏。

## 生成与复核

- 默认应收底稿和 `--subjects` 共用生成、重算、校验和发布流程。原命令、模板与输出形式保留。默认应收入口新增期初和借贷发生额检查，此前仅期末相符的账套可能转为待复核。
- 各底稿均核对所选科目的 GL 和 TB 发生额。GL 只有表头时，仅在所选范围可比层级的借贷发生额均为零时通过此项检查。
- 批量 Master TB 汇总所选科目的 CAS 证据和待核范围，另保留已确认完整凭证后的全账套凭证不平提示以及全账套期初差异。重分类建议按证据去重，审计调整仍须人工确认。
- 维护说明见[项目架构与回归验证](docs/architecture.md)，包含新适配器配置、合成压测和版本回滚步骤。

## 数据安全与使用边界

| 环节 | 处理方式与边界 |
| --- | --- |
| 原始账表 | 真实 TB、GL 和真实表头清单放在本地 `data/raw/`。原始表由本地 Python 处理。Agent 只可调用脱敏探针或已审核的执行入口，严禁直接打开、预览、全文读取、截图、上传或粘贴原始账表。 |
| 脱敏画像 | 探针读取表头和随后最多十行。摘要抹除，客商替换为占位符，金额以保留格式的合成值替换。通用或经批准的表头、借贷方向和格式统计会保留。共享 JSON 前由数据持有人确认这些信息可公开。 |
| 本地底稿 | `data/output/` 中的工作簿及运行暂存文件包含标准化 TB、GL、摘要、客商或真实金额，应按原始账表的保密级别管理。真实账套的控制台默认仅输出门禁状态。仅限数据持有人在本地使用 `--local-amounts`，完整输出不得进入 Agent 上下文或公共日志。 |
| Git 与发布 | `.gitignore` 排除 `data/raw/` 和 `data/output/` 的内容，目录占位文件除外。仅提交代码、通用模板和合成样例。上传、强制添加文件、复制到其他目录以及已经写入 Git 历史的内容均需要单独管控。发布前核对暂存清单。 |
| 适配器和运行环境 | 只运行已审核的 Python Adapter 和可信模板。模板会检查外部关系及活动内容，重算在本地 Excel 或 LibreOffice 上执行。文件权限、磁盘加密、同步、Office 插件及网络访问由使用方管理。 |

## 使用 Skill 前

1. 从合成数据开始。为真实账套建立单独的本地目录。样例、测试和公开问题单均用合成材料。
2. 按 [SKILL.md](SKILL.md) 先跑本地脱敏探针，再用可公开画像生成 Adapter。列名从探针输出逐字复制。字段含义、期间、币种口径和层级规则由数据持有人确认。
3. 保持勾稽门禁和金额容差 `0.00`。用 Python 或 Excel 计算财务金额。失败时核对来源与 Adapter，并保留失败证据。
4. 由审计人员复核数据口径、未覆盖科目和准则建议。门禁通过表示本次自动勾稽通过。最终调整及审计结论由复核人确认。

## 快速运行

需要 Python 3.11+。当前 `python-calamine` 的最低版本要求 Python 3.11。Windows 可用 Microsoft Excel 和 xlwings，也可安装 LibreOffice 并使 `soffice` 可用。

~~~sh
python -m venv .venv
# 激活虚拟环境后执行
python -m pip install -r requirements.txt
python core/masker.py --input data/mock/demo_tb.xlsx
python core/masker.py --input data/mock/demo_gl.csv
python run.py --adapter demo_kingdee --tb data/mock/demo_tb.xlsx --gl data/mock/demo_gl.csv
python run.py --adapter demo_kingdee --subjects ALL --prior-tb data/mock/mock_prior_tb.xlsx --tb data/mock/mock_tb.xlsx --gl data/mock/mock_gl.csv
~~~

Windows 也可用 `.\.venv\Scripts\python.exe` 代替 `python`。仓库随附模板和模拟数据，`python -m scripts.generate_demo` 可重建这些文件。真实账表按项目放在 `data/raw/`，同次运行的 TB 和 GL 应来自同一个目录、同一账套、期间和货币单位。

- 探针支持 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`、`.xls`、`.xlsb`、`.ods` 和 `.csv`。工作表号与表头行号从 1 开始。CSV 默认 UTF-8，其他编码或分隔符用 `--encoding`、`--delimiter`。探针只采样表头和随后最多十行。`.xls`、`.xlsb` 和 `.ods` 只能用于脱敏探针。生成底稿前，从账套重新导出纯值 XLSX 或 CSV 并在本地核对金额。
- 探针原样公开通用表头和数据持有人批准的表头。其他表头返回 `null`。`--approved-headers` 接收 `data/raw/` 或 `data/mock/` 下经本地审核的 JSON 字符串数组，或列名到标准字段的映射。后者可为非标准摘要或客商列指定 `summary` 或 `aux_name`。摘要抹除，客商以本次画像内稳定的占位符替换，金额保持符号、括号、千分位习惯和小数位数。
- 省略 `--subjects` 时沿用原应收入口，`--ar-account` 默认采用 Adapter 设置。显式传 `--subjects` 可用单个蓝图编码、逗号分隔列表或 `ALL`。单份底稿支持 `--out` 指定 ASCII 文件名。`--recalc` 取 `auto`、`xlwings` 或 `libreoffice`。
- `--prior-tb` 提供同一账套的上年审定期末。省略时第 5 道门禁标记 `SKIPPED (未提供上年审定数)`，同比公式结果留空。
- `--engine` 选择写入引擎。默认 `openpyxl`，写入阶段在本地直接处理 XLSX。`xlwings` 需要 Windows 上的本机 Excel 和 xlwings，使用后台 Excel 实例插入明细行、保留模板结构和复制报告。Excel 不可用时提示原因并退出。选用 `xlwings` 写入时，`--recalc auto` 使用 Excel 保存的重算结果。
- 明细扩行可能影响模板中的合并区域、条件格式或已有引用时，使用 `--engine xlwings` 让 Excel 原生调整。原生写入遇到会被 Excel 截断的长文本时会提示改用 `--engine openpyxl`。
- `templates/blueprint.yaml` 锁定五类原型的模板、固定表头、写入锚点及保护公式。绑定精确总账编码、带 `*` 的总账编码前缀或列表，并按需在 `rules/cas_router.yaml` 配置规则。
- 批量 Master TB 覆盖完整账套，各总账科目只采用一个层级。建议调整用于 Master TB 期末模拟，金额留待复核后另行录入。每次批量运行在全部文件就绪后发布 `data/output/run_<id>/`，其中包含 `00_Master_TB.xlsx` 和本次科目底稿。任何门禁失败时整批使用 `*.review.xlsx`。
- 同名底稿和批量任务分别持有 `.claim-*` 运行锁。支持系统文件锁的本地目录可自动恢复元数据完整且已无人持有的本机锁。遇到旧版空锁、元数据损坏或状态不明时，错误会显示锁目录。请在本机确认该输出目录的相关任务均已停止，再手动移走提示中的锁目录并重试。
- 退出码 0 表示 `PASS`。退出码 1 表示勾稽或重算 `FAILED`，生成 `*.review.xlsx`。退出码 2 表示参数、输入、契约或执行异常。
- 模拟数据的终端输出可用于验收。真实数据默认只输出门禁状态，详细金额留在本地报告。数据持有人可在本地添加 `--local-amounts` 查看完整终端证据。

### 依赖锁

普通安装使用 `python -m pip install -r requirements.txt`，按直接依赖的兼容范围解析。复现固定版本时，在干净的虚拟环境中按锁文件安装并校验哈希。锁文件按 Python 3.11+ 与平台选择依赖，`xlwings` 及 `pywin32` 仅在 Windows 安装。内置适配器无需 pandas，依赖 pandas 的自定义适配器请单独声明并安装该依赖。

~~~sh
python -m pip install --require-hashes -r requirements-lock.txt
~~~

修改直接依赖或需要刷新锁定版本时，在独立的工具环境中运行以下命令。

~~~sh
python -m pip install uv==0.13.10
uv --no-config --no-python-downloads pip compile --universal --python-version 3.11 --generate-hashes --upgrade --output-file requirements-lock.txt requirements.txt
~~~

## 数据口径和 Excel 模板

| 契约 | 字段 |
| --- | --- |
| Standard_TB | `account_code`、`account_name`、`level`、`direction`、`open_debit`、`open_credit`、`period_debit`、`period_credit`、`close_debit`、`close_credit`、`aux_name`（可选） |
| Standard_GL | `date`、`voucher_no`、`summary`、`account_code`、`debit`、`credit`、`aux_name`、`is_profit_close`（可选） |
| Standard_Prior_TB | `account_code`、`account_name`、`prior_audited_debit`、`prior_audited_credit`、`aux_name`（可选） |

金额采用 Decimal 两位小数。示例 Adapter 支持千分位和括号负数，GL 空白借贷侧按导出口径转为零，TB 六列须显式提供。科目、凭证号以文本录入以保留前导零。示例接受同一账套、会计期间和货币单位内带一级与明细层级的 TB。科目层级依据编码前缀识别。目标一级科目需要一条无辅助核算的余额行。明细优先采用末级科目与客商行，源表层级汇总行全部保留在 `Raw_TB`，以源文件同一粒度核对清洗守恒。

审定表 `SUMIFS` 预置于模板，生成时保持公式文本原样，按一级科目从 `Raw_TB` 取值并从 `AJE` 汇总调整。明细从 `{{DATA_START}}` 插行，复制模板样式，写入该行期初、本期借贷和期末滚转公式。增加 AJE 调整金额后，Excel 动态更新审定数。底稿的勾稽报告为当次运行记录。

损益原型按经营借贷净额列报本期发生额，保留销售退回和红冲。客户 Adapter 可通过 `is_profit_close` 标记已经核实的损益结转分录。`demo_kingdee` 读取可选的「业务阶段」，旧版合成文件则依据完整平衡凭证中的 `4103` 与 `6` 类科目配对识别。全量序时账仍按借贷分别核对余额表。损益的上年发生额及同比需要单独的可比上年发生额数据，当前输入契约只提供上年期末余额。

| 门禁 | 验收内容 |
| --- | --- |
| 1. 清洗前后守恒 | 从原始 TB 独立读取六列借贷金额，与标准化合计及行数比对。配置了 `gl_columns` 时另核对原始 GL 行数和借贷合计。旧适配器未配置时列示告警。金额差异必须为 0.00 |
| 2. 未映射兜底 | 原始范围内的有效记录全部写入底层页，未纳入应收底稿的科目逐一列出告警 |
| 3. 跨表勾稽 | 核对审定表、明细和 TB 控制数。GL 在可比科目层级核对各自借贷发生额。Master TB 逐总账科目核对期初、本期发生和期末，并核对各阶段借贷平衡。父科目同时有非零辅助余额和下级科目时列为待复核 |
| 4. 公式健康度 | 逐格核对计划写入的动态公式，重算后检查错误值和缺少的缓存，保存后重新读取公式及缓存。公式与写入计划冲突或最终文件不一致时停止发布 |
| 5. 期初滚存勾稽 | 按科目编码和辅助核算比较本期未审期初与上年审定期末，差额必须为 0.00。缺少可比余额时列为待补明细，同一差异在汇总层和明细层同时出现时避免重复拟分录 |

新增客户见 `SKILL.md`。运行 `python -m unittest discover -s tests` 可验证脱敏、严格差额、未映射兜底、模板公式保留、缓存检查和运行锁恢复。无 Excel 环境照常运行这条命令。测试替身覆盖子进程调用和写入校验，实际 Excel 重算由原生集成测试验证。在安装本机 Microsoft Excel 的 Windows 环境中，设置 `AUDIT_FLOW_TEST_NATIVE_EXCEL=1` 可运行这组集成测试。

## CAS 准则异常筛查

`core/cas_checker.py` 默认使用 `rules/cas_general.yaml` 离线扫描标准 TB。第二张工作表 `01_准则异常与调整建议` 列出异常、依据、待复核的 RJE 或 AJE 及期初滚调建议。审阅重分类时核对合同和往来明细，审阅损益余额时先核对结转时点。门禁独立判定，分录由复核人确认后另行录入。

YAML 中的编码前缀采用一般企业常见科目编码。坏账准备科目可能覆盖多类应收资产。经核对后，在客户 Adapter 中设置 `cas_allowance_pairs = {"准备科目编码": ("应收原值科目编码",)}`。缺少配对或原值时，报告会提示补充资料。对经确认的配对，程序按对应范围内应收明细的借方净额合计筛查准备上限，调整金额由复核人根据 ECL 重算确定。

数据持有人可在运行时添加 `--cas-routed`，按余额表科目选择 `rules/cas_router.yaml` 匹配的规则模块。按科目筛查的下列参数须按本次数据逐项确认。

- `--complete-vouchers` 确认凭证已核对完整。
- `--period-closed` 确认相关损益结转已完成。
- `--currency-closed` 确认外币折算和汇兑结转已完成，且 TB 已统一为记账本位币。
- `--account-names FILE` 接收已核实的科目编码与名称的 UTF-8 JSON 对象，例如 `{"1122": "应收账款"}`。真实账套的映射保留在本地。

三个上下文确认默认关闭。规则因缺少确认、配对或汇总行而延后时，工作表底部的「待核规则」区块列出规则编号、原因和范围。「待人工复核范围」列出未匹配科目、占位模块及无自动规则的模块。以上两类与命中项数量、五道勾稽门禁独立统计。

**规则来源与致谢**

本项目的 CAS 实务卡片及异常筛查规则，主要依据《企业会计准则》及《企业会计准则应用指南》编写。相关准则资料的检索与版本整理参考了毛燕庆老师维护的审计文库（MaoDocs）。

感谢毛燕庆老师对准则资料的整理与维护。

## 开源许可

项目采用 [MIT 许可证](LICENSE)。客户输入、底稿、真实映射和运行证据由数据持有人按其保密要求管理。
