# V2 最小闭环

`run.py demo` 创建可重复的合成项目。专用账户使用 `isolated.py workspace`。两者复用同一条转换、勾稽、渲染及回读路径。安全部署见 [隔离说明](security.md)。

| 边界 | 模块 | 契约 |
| --- | --- | --- |
| 输入 | `adapters/declarative.py` | 纯值工作表、版本 1 JSON → `Import`，包含 `StandardData`、独立控制数、原行号和排除行 |
| 财务 | `core/schema.py`、`core/accounts.py`、`core/v2/model.py` | 标准 TB、GL、可选上年审定数 → Ledger → 不带坐标的 Row |
| 模板 | `core/v2/templates.py`、`formula.py` | 经过核对的模板字节及声明式写入范围 → 底稿副本、写入及缓存数量 |
| 批次 | `core/v2/workflow.py` | 复用勾稽门禁和准则筛查，汇总本地证据。所有副本验证后同盘重命名发布 |
| 隔离 | `core/v2/boundary.py`、`deploy/audit-flow` | 固定账户、固定路径、网络与进程限制、文件类型与大小、链接及压缩包检查 |

## 账表适配

在前 30 行寻找一层或两层表头。按通用字段和上下文组合提出候选，冲突由使用者指定。专用路径在运行前展示列号及原始表头供本人核对。`check_profile` 规定唯一接受的配置结构。适配器不解释代码、命令、模块名或配置内路径。

| 版本 1 字段 | 约束 |
| --- | --- |
| `version / confirmed` | 1 和 true。向导每次重新核对业务口径 |
| `year / currency / unit` | 同一公历年度，CNY，元、千元或万元。上年表如有期间列应为上一年 |
| `layout / date` | split、signed、directed。日期允许 YYYY-MM-DD、YYYY/MM/DD、YYYYMMDD 及原生日期 |
| `blank_zero / subtotals / complete` | 显式确认空白金额、排除汇总行、完整账套和完整凭证。汇总行只认无实际编码的“合计、总计、小计” |
| `tables` | tb、gl、可选 prior。每项含 format、sheet、header、depth、start、columns、headers、roles。工作表和列索引从 0 起，行从 1 起 |
| `roles / headers` | SHA-256 只覆盖字段角色序列和表类型。局部精确校验同时比较去空白后的表头。原表头随配置保密，不能分享 |

单次运行只接受明确的科目级次、方向与一个辅助核算列。余额按借正贷负展示，借贷发生额分别保留。金额须在源单位下能精确到分，单位转换后再次检查范围。TB 和上年表按科目加辅助去重，GL 完全相同行要求人工复核。控制数与转换分两次读取，同一金额规范化组件处理符号和单位。读取前后核对文件摘要。两次读取不能消除共同映射错误，仍须核对原表独立合计及科目范围。

## 模板包

`.afpack` 是本地 ZIP。`manifest.json` 保存版本、文件候选名、科目范围、分类、首行、列号、合计行、结构摘要及每个原工作簿的 SHA-256。重新导入时从模板重建计划并精确比较。摘要用于检测变化，不验证作者身份。须另行核对来源及授权。

- 可映射页须匹配已知标题、科目编码及期末余额或完整的借贷发生额。列别名见 `LABELS`。一个工作簿绑定一个一级科目集合。导引和审定页按一级汇总，明细按末级及辅助核算归集。未审数、上年审定数独立取值，缺失不补零。审计调整、重分类、审定结论及其他手工列不参与通用写入。
- 只写表头下一行至唯一合计行之前的空白映射单元格。无合计的空白简单表可追加。不插入或移动带引用的区域。保留整本结构须经确认。含危险内容或不支持的结构时整本停止。跳过的页仍接受安全和公式检查。
- `evaluate` 仅对直接数值引用和同表单列连续 SUM 计算 Decimal 缓存，拒绝缺失、循环及其他表达式。核对金额公式、汇总、公式集合、最终缓存、非目标值、合并范围和表状态。该子集不具备 Excel 全量计算能力，openpyxl 重存不能保证字节级保真。
- 门禁 1 核对独立控制数及行数，2 核对覆盖，3 核对滚转、层级、辅助及 GL，4 核对写入与公式，5 核对上年审定。门禁 4 失败不发布。其他差异发布待复核批次。未确认全账时不核完整凭证和全账平衡。
- 新增模板别名需补充正例和近似检查表反例。扩展公式需将原生 Excel 结果与本地独立数据对照。新功能冻结期间不接入新的专项引擎。

## 原有合成路径

保留 `core/pipeline` 的蓝图调度、`core/fillers` 五类原型、`core/master_tb.py`、AJE、CAS、`core/recalc.py` 和 Excel / LibreOffice 后端。兼容命令只接收发布时固定摘要的样例，重建 XLSX 会更改摘要。仅在干净的公开副本中测试，不加载未经审核的模板。

```sh
python -B run.py --adapter demo_kingdee --tb data/mock/mock_tb.xlsx --gl data/mock/mock_gl.csv --prior-tb data/mock/mock_prior_tb.xlsx --subjects ALL --engine xlwings
```

该命令需要 Windows、Excel 和 xlwings。旧流程的原生重算与 V2 的受限离线计算分开验收。准则卡片在 `references/`，规则和路由在 `rules/`，`core/cas_checker.py` 提供公共接口。所有建议仅作复核线索。
