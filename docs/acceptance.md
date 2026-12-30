# V2 最小闭环验收

## 2026-12-30 六册自动填报推送前复验

Windows、PowerShell 7.7.1、Python 3.12.16。在项目根目录使用合成数据复验，未开启原生 Excel。两次演示的回读命令同下节，仅取本轮两条命令各自返回的新批次路径。跨平台 CI 另查推送后的运行结果，未执行独立离线 Linux 现场验收。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_suite tests.test_v2_output tests.test_p0_regressions tests.test_v2_cleaning -v 2>&1 | Where-Object {$_ -notmatch ' \.\.\. ok$'}
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v 2>&1 | Where-Object {$_ -notmatch ' \.\.\. ok$'}
.\.venv\Scripts\python.exe -B run.py demo
.\.venv\Scripts\python.exe -B run.py demo-suite
git diff --check
git diff --cached --check
```

| 范围 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 |
| --- | --- | --- |
| 六册及相关专项 | 0 | 44 / 44 / 0 / 0 / 0 |
| 全量 | 0 | 187 / 184 / 0 / 0 / 3 |
| 两次演示、回读和差异检查 | 各 0 | 外部模板 3 页，六册 192 页。各批次文件数、两个摘要、公式缓存、抽核金额及五道门禁均通过 |

专项包含在全量中。两项批处理和一项单份写入因原生 Excel 测试开关关闭而跳过。

## 2026-12-28 六册自动填报本地验收

Windows PowerShell 7.7.1、Python 3.12.16、已有虚拟环境。使用合成账表在项目根目录执行。测试覆盖 93 项逐项非零发生额、上下级与辅助去重、跨表合计和缓存、映射复用与拒绝、损益结转及月度、缺失上年、分列一分钱差异待复核，以及末册公式改常量后全批不发布、清除暂存。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_suite -v
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_suite tests.test_v2_output tests.test_p0_regressions tests.test_v2_cleaning -v
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
.\.venv\Scripts\python.exe -B run.py demo
.\.venv\Scripts\python.exe -B run.py demo-suite
git diff --check
```

| 范围 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 |
| --- | --- | --- |
| 六册初测 | 1 | 6 / 5 / 1 / 0 / 0 |
| 六册及相关专项 | 0 | 44 / 44 / 0 / 0 / 0 |
| 全量 | 0 | 187 / 184 / 0 / 0 / 3 |
| 外部模板演示、内置六册演示、回读、差异检查 | 各 0 | 旧演示 5 件，新演示 10 件。两份报告各 5 道门禁通过 |

首次六册演示退出 2。内存遍历创建了左上角空白格，保存后首个实际单元格与内存维度起点不同。改为核对末行、末列、冻结位置及逐格内容并保留合并、可见性和公式缓存检查，复测退出 0。初测断言预期“跳过”，按既有报告状态“未执行”订正并增加全目录及辅助明细测试。未运行原生 Excel，两个批处理和一个单份测试跳过。跨平台 CI 结果未核，未进行现场 Linux 验收。未验收评审版复杂公式、跨项目分摊或真实数据。

回读只使用这次两条命令输出的新合成批次目录。以下 `$demoBatch`、`$suiteBatch` 分别取其相对路径，省略随机路径。

```powershell
@'
from contextlib import closing
from pathlib import Path
from sys import argv
from hashlib import sha256
from openpyxl import load_workbook
for i, batch in enumerate(map(Path, argv[1:])):
    books = sorted(batch.glob("[1-6]_*.xlsx" if i else "001_*.xlsx"))
    assert len(books) == (6 if i else 1)
    assert len(list(batch.iterdir())) == len(books)+4
    hashes = [r.split() for r in (batch/"校验值.txt").read_text(encoding="utf8").splitlines()]
    assert len(hashes) == 2
    for h, n in hashes:
        assert n in ("模板.afpack", "通用映射.json", "输入.adapter.json")
        assert sha256((batch/n).read_bytes()).hexdigest() == h
    with closing(load_workbook(batch/"勾稽与来源.xlsx", data_only=True)) as rep:
        assert [c.value for c in rep["勾稽结果"]["B"][1:]] == ["通过"]*5
    count = 0
    for file in books:
        with closing(load_workbook(file)) as book, closing(load_workbook(file, data_only=True)) as data:
            count += len(book.sheetnames)
            for sheet in book:
                for row in sheet:
                    for c in row:
                        if c.data_type == "f":
                            assert type(data[sheet.title][c.coordinate].value) in (float,int)
                        assert c.data_type != "e"
            if not i:
                assert all(data[s]["G3"].value == 150 for s in ["导引表","余额明细表"])
            elif file == books[0]:
                assert data.active["H6"].value == 160 and data.active["H9"].value == 100
                assert data["04 应收账款明细表"]["I7"].value == 60.01
            elif file == books[-1]:
                assert data.active["E6"].value == 100 and data["04 销售费用明细表"]["V7"].value == 10
    assert count == (192 if i else 3)
    print("OK",len(books),count)
'@ | .\.venv\Scripts\python.exe -B - $demoBatch $suiteBatch
```

## 2026-12-27 通用空表评审与项目回归

本地 Excel 评审稿分为六册，共 93 张明细表、93 张导引表和 6 张总览。营业收入、营业成本分别列示。余额按借正贷负，损益按各表注明的方向列示。调整后金额仅供复核。未将空表和生成工具纳入仓库。以下为独立表格检查与项目回归，二者验收范围不同。

- 六册重开后逐册用合成值在内存检查明细、导引、总览联动、缺失调整、明确零值、科目错配与金额精度。余额表另查一分钱滚转差额。抽查往来及费用表首末行、零基数、账龄与月度差额、独立控制数差一分钱。试填内容未保存。192 张表均核对工作表结构、公式引用、冻结窗格和错误值，成品压缩包与六册逐文件一致。首次用 Python 直接写压缩包被拒，改用 PowerShell 压缩后校验通过。
- 工作簿含条件判断、条件汇总、下拉列表和条件格式，供独立 Excel 评审。未作为 V2 自动写入模板验收。当前受限公式引擎不支持这些工作簿。未运行原生 Excel、跨平台 CI 或离线 Linux 现场验收。

Windows、PowerShell 7.7.1、Python 3.12.16，项目根目录合成回归命令如下。演示回读按下一节的完整命令，仅核本轮新合成批次。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_output tests.test_p0_regressions -v
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
.\.venv\Scripts\python.exe -B run.py demo
git diff --check
```

| 范围 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 |
| --- | --- | --- |
| 输出与关键回归复测 | 0 | 25 / 25 / 0 / 0 / 0 |
| 全量 | 0 | 179 / 176 / 0 / 0 / 3 |
| 演示及回读 | 各 0 | 五件产物、两份摘要、导引和明细金额及五道门禁通过 |

专项包含在全量中。跳过两项批处理和一项单份写入，原因是原生 Excel 开关关闭。

## 2026-12-27 项目状态复核

在 Windows、PowerShell 7.7.1、Python 3.12.16 的现有虚拟环境复测 `main` 的 `e38cca5`。仅用合成数据。下表两组测试有重叠。

| 范围 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 |
| --- | --- | --- |
| V2 专项及独立试验 | 0 | 49 / 49 / 0 / 0 / 0 |
| 全量 | 0 | 179 / 176 / 0 / 0 / 3 |

原生 Excel 开关关闭，两项批处理、一项单份写入跳过。演示和回读各退出 0。五件产物、两份摘要、导引与余额明细的期末未审数和合计、五道勾稽均通过。全量中也验证了复用输入配置与模板包。历史 Windows 重命名拒绝访问和兼容批处理退出码异常本轮未复现，原因待核。未重跑跨平台 CI，未做独立离线 Linux 现场验收。正式套件、模板包 v2 及复杂公式重算仍待定。

根目录命令如下。回读中的 `$batch` 仅取同一次演示成功返回的新合成批次相对路径，随机目录名省略。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
.\.venv\Scripts\python.exe -B -m unittest tests.test_p0_regressions tests.test_v2_input tests.test_v2_output tests.test_v2_cleaning tests.test_v2_reporting tests.test_v2_boundary tests.test_v2_injector tests.test_v2_slot_writer -v
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
$demo = .\.venv\Scripts\python.exe -B run.py demo
if ($LASTEXITCODE -ne 0) { throw '合成演示失败' }
$line = @($demo | Where-Object { $_ -like '合成演示 *' })
if ($line.Count -ne 1) { throw '未取得唯一合成路径' }
$batch = $line[0].Substring(5)
if ($batch -notmatch '^data[\\/]output[\\/]演示_[0-9a-f]{10}[\\/]批次_[0-9a-f]{12}$') { throw '合成路径异常' }
@'
from hashlib import sha256
from pathlib import Path
from sys import argv
from openpyxl import load_workbook

batch = Path(argv[1])
assert {p.name for p in batch.iterdir()} == {
    '输入.adapter.json', '模板.afpack', '校验值.txt', '勾稽与来源.xlsx', '001_底稿.xlsx'}
checks = [s.split() for s in (batch / '校验值.txt').read_text(encoding='utf8').splitlines()]
assert len(checks) == 2 and {n for h, n in checks} == {'模板.afpack', '输入.adapter.json'}
assert all(sha256((batch / n).read_bytes()).hexdigest() == h for h, n in checks)
book = load_workbook(batch / '001_底稿.xlsx', data_only=True)
for sheet in ('导引表', '余额明细表'):
    assert [book[sheet][c].value for c in ('G3', 'G4', 'G5')] == [150, -150, 0]
book.close()
report = load_workbook(batch / '勾稽与来源.xlsx', data_only=True)
assert [c.value for c in report['勾稽结果']['B'][1:]] == ['通过'] * 5
report.close()
print('OK')
'@ | .\.venv\Scripts\python.exe -B - $batch
git diff --check
```

## 2026-12-20 通用蓝图与 V2 合计复核

本轮在 Windows PowerShell、Python 3.12.16、已有虚拟环境中以公开代码和已知合成材料验收。以下为本轮结果，前次同日结果保留在下节。未运行原生 Excel、跨平台 CI、Linux 隔离冒烟或现场验收。

### 支持范围与测试迁移

移除五组绑定外部布局的蓝图、专用写入器、原生试填和对应命令，连同外部链接、固定模板摘要、旧格式输出分派、三组九份专用合成 CSV 及其独占的账龄和证券映射字段。未改动样例摘要白名单。兼容入口仅按科目选择，索引号只展示。四个批处理条目和独立单份应收条目解析后与基线逐项相等。缺少选中模板、未知类型或旧格式写入均停止。

| 退出的测试组 | 接手时用例数 | 退出原因与保留的检查 |
| --- | --- | --- |
| 资金分段 | 7 | 固定小计、专用鉴别、原生扩行、特定空值错误豁免随入口删除。逐户借贷分边错挂、GL 缺少余额科目分别由通用发生额和 V2 输出测试核对。 |
| 证券分段 | 2 | 专用分类及两段附表平移随布局删除。区域、授权列和跨表引用保留独立测试。 |
| 票据分类 | 4 | 专用分类、准备与旧格式快照随写入器删除。将替换公式、改动人工区的回读拒绝断言迁移至 V2 输出测试。 |
| 应收专用 | 3 | 专用索引、账龄证据与动态行退出。通用应收、往来归集和一分钱差异继续验证。 |
| 预付专用 | 3 | 专用性质、分档、来源和扩行退出。保留独立辅助勾稽、精度及单区扩行试验。 |

另将混合测试内的专用发布模拟改为未知科目和展示索引拒绝测试。原生批处理测试移除已退出布局的特定错误豁免，对所有入选通用科目要求公式扫描无错误。通用重算后端不可用时仍须完整生成待复核文件。V2 公式失败必须停止且无发布。

静态分析保留 BIFF8 普通和共享公式、小计、滚转与跨页引用核查，补充 OOXML 公式坐标、清单和原文件不变断言。通用合成账套用于同名换码、固定行重排和贷方滚转。静态扫描、只读依赖分析和数据页、坐标写入的独立合成试验均不构成新的发布入口。

### 命令与结果

以下命令在项目根执行。A 为兼容与静态分析，B 为合计专项，C 为 V2 与合成试验，D 为全量。各组有重叠，不能相加。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
# A
.\.venv\Scripts\python.exe -B -m unittest tests.test_pipeline tests.test_batch_workpapers tests.test_cli_cas tests.test_core tests.test_formula_integrity tests.test_run_lock tests.test_trial_mapping tests.test_turnover tests.test_workpaper_engines -v
# B
.\.venv\Scripts\python.exe -B -m unittest tests.test_p0_regressions.ReleaseTests.test_direct_total_cannot_omit_offsetting_amounts tests.test_p0_regressions.ReleaseTests.test_direct_total_omitting_zero_row_stops_demo_before_publication tests.test_p0_regressions.ReleaseTests.test_single_row_direct_total_with_spare_rows tests.test_p0_regressions.ReleaseTests.test_cross_sheet_guide_and_total_still_use_verified_detail -v
# C
.\.venv\Scripts\python.exe -B -m unittest tests.test_p0_regressions tests.test_v2_input tests.test_v2_output tests.test_v2_cleaning tests.test_v2_reporting tests.test_v2_boundary tests.test_v2_injector tests.test_v2_slot_writer -v
# D
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
git diff --check
```

| 组别 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 | 说明 |
| --- | --- | --- | --- |
| A | 0 | 92 / 89 / 0 / 0 / 3 | 未启动原生 Excel。额外验证不支持的命令和 XLS 文件在启动前拒绝 |
| B | 0 | 4 / 4 / 0 / 0 / 0 | 拒绝漏零行、抵消行。单行、完整 SUM、跨表导引及合计正常回读 |
| C | 0 | 49 / 49 / 0 / 0 / 0 | V2 输入、输出、边界、来源、勾稽、两项独立试验 |
| D | 0 | 179 / 176 / 0 / 0 / 3 | 22.529 秒。两项批处理与一项单份写入因原生 Excel 守卫跳过 |
| 差异检查 | 0 | 无空白错误 | 工作区换行符提示不影响检查结果 |

合计反例使用实际导入、写入和暂存路径。借方两行分别为 50 和 0，只引用首行的合计在修复前导致演示错误返回 0，修复后返回 2，未发布正常或待复核批次，暂存已清理。期末三行为 150、0、−150 时，单独引用中间零值也会被拒绝，包括显式同表名、绝对地址和小写列号。单行同列直接引用可带空白预留行。跨表导引继续核对每行及合计缓存与独立控制数。

中间执行记录如下，各次均未跳过失败断言或放宽发布条件。

- A 初次退出 1。执行 22 项，19 通过、0 失败、3 跳过，另有 9 个测试类初始化错误。移除专用蓝图时一并移走了共享报告锚点。将原定义移到通用条目并逐项比对后，91 项中 87 通过、0 失败、1 错误、3 跳过，退出 1。重跑 88 通过、0 失败、0 错误、3 跳过，退出 0。
- B 修复前两次各执行 4 项，2 通过、2 个用例失败、0 错误、0 跳过，退出 1。每次有 3 个子测试和 1 个独立用例报失败。初次抵消例引用位置与科目排序不符，校准到中间行并补齐上年零额后确认三种写法均会误放行。
- C 前两次各 49 项，48 通过、0 失败、1 错误、0 跳过，均退出 1。A 的一次批次发布、C 的两次不同用例均在目录重命名时出现 Windows 拒绝访问（WinError 5）。原命令复测通过，原因待核。
- D 在新增原生工作进程拒绝用例之前执行 178 项，174 通过、1 失败、0 错误、3 跳过，退出 1。兼容待复核批处理预期返回 1，实际返回 2，脱敏提示不足以确认根因。最终全量通过，未改发布逻辑来规避问题。

### 本次演示与回读

只读取本条命令返回的新合成目录。演示和回读均退出 0，五个文件、两个摘要、两页金额及五个门禁状态均通过。

```powershell
$demo = .\.venv\Scripts\python.exe -B run.py demo
$demoCode = $LASTEXITCODE
Write-Output "demo=$demoCode"
if ($demoCode -ne 0) { exit $demoCode }
$line = @($demo | Where-Object { $_ -like '合成演示 *' })
if ($line.Count -ne 1) { throw 'missing fresh demo path' }
$batch = $line[0].Substring(5)
if ($batch -notmatch '^data[\\/]output[\\/]演示_[0-9a-f]{10}[\\/]批次_[0-9a-f]{12}$') { throw 'unexpected demo path' }
.\.venv\Scripts\python.exe -B -c "from pathlib import Path;from hashlib import sha256;from openpyxl import load_workbook;batch=Path(r'$batch');assert {p.name for p in batch.iterdir() if p.is_file()}=={'输入.adapter.json','模板.afpack','校验值.txt','勾稽与来源.xlsx','001_底稿.xlsx'};checks=[line.split() for line in (batch/'校验值.txt').read_text(encoding='utf8').splitlines()];assert len(checks)==2 and {n for h,n in checks}=={'模板.afpack','输入.adapter.json'};assert all(sha256((batch/n).read_bytes()).hexdigest()==h for h,n in checks);book=load_workbook(batch/'001_底稿.xlsx',data_only=True);assert all([book[s][c].value for c in ('G3','G4','G5')]==[150,-150,0] for s in ('导引表','余额明细表'));book.close();report=load_workbook(batch/'勾稽与来源.xlsx',data_only=True);assert [c.value for c in report['勾稽结果']['B'][1:]]==['通过']*5;report.close();print('本次合成演示五文件、两摘要、两页金额与五道门禁回读通过')"
Write-Output "readback=$LASTEXITCODE"
```

待验收范围包括原生 Windows 合成重算、跨平台回归、更多纯值导出变体、专用终端与独立离线 Linux 现场隔离。正式原创套件、模板包 v2 与复杂公式后端未交付。专用模板退出后不再对其声明任何写入、试填或原生验收能力。

## 2026-12-20 恢复整改后的本地验收

基于 `main` 的 `1aca8c0` 及尚未提交的工作区增量。Windows PowerShell，Python 3.12.16，已有虚拟环境。仅使用仓库公开代码、仓库合成样例及临时生成的合成文件。未安装依赖、联网、启动 Excel 或操作隔离部署。下方旧版验收记录保留作历史对照。

### 命令与结果

所有命令均在项目根目录执行。编号对应下表，重复执行仅用于验证增量与修复。编号 1、2、4、10 包含已退出的专用用例，仅保留历史统计。

```powershell
$env:PYTHONUTF8 = "1"
$env:AUDIT_FLOW_TEST_NATIVE_EXCEL = "0"
# 3
.\.venv\Scripts\python.exe -B -m unittest tests.test_turnover tests.test_v2_input tests.test_v2_output tests.test_trial_mapping
# 5
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_reporting
# 6
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_input tests.test_v2_output tests.test_v2_reporting
# 7
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_cleaning -v
# 8
.\.venv\Scripts\python.exe -B -m unittest tests.test_v2_injector tests.test_v2_slot_writer -v
# 9
.\.venv\Scripts\python.exe -B -m unittest tests.test_pipeline.PipelineTest.test_missing_unselected_template_does_not_disable_catalog_or_bypass_selected_check tests.test_v2_cleaning.CleaningTest.test_auxiliary_multiple_sources_publish_and_round_trip tests.test_p0_regressions.ReleaseTests.test_restricted_and_approved_groups_side_by_side -v
# 11
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
# 12
.\.venv\Scripts\python.exe -B run.py demo
```

| 编号 | 退出码 | 总计 / 通过 / 失败 / 错误 / 跳过 | 验证内容 |
| --- | --- | --- | --- |
| 1 | 0 | 94 / 90 / 0 / 0 / 4 | 暂停前临时蓝图夹具和兼容路径基线 |
| 2 | 1 | 31 / 27 / 2 / 1 / 1 | 逐户核对产生新增差异，原有断言只统计科目级差异。补全原有断言的逐户期望后复测 |
| 3 | 0 | 29 / 29 / 0 / 0 / 0 | 分边发生额与模板适配 |
| 4 | 0 | 53 / 52 / 0 / 0 / 1 | 四项 P0 与现金、V2 回归 |
| 5 | 0 | 2 / 2 / 0 / 0 / 0 | 101 条以上异常、展示数、凭证定位和文件序号 |
| 6 | 0 | 10 / 10 / 0 / 0 / 0 | 版本 1 兼容与报告 |
| 7 初次 | 1 | 10 / 9 / 0 / 1 / 0 | 多份独立辅助表的第二次读取误用了总账行号列表，行号一致性检查成功阻断 |
| 7 修复后 | 0 | 10 / 10 / 0 / 0 / 0 | 按文件保存行号，复测两次读取、辅助控制数、清洗、GB18030 和受限 BIFF8 |
| 8 | 0 | 4 / 4 / 0 / 0 / 0 | 标准数据页与单区坐标扩行的独立试验 |
| 11 初次 | 0 | 185 / 181 / 0 / 0 / 4 | 补充最后三项用例之前的全量结果 |
| 9 | 0 | 3 / 3 / 0 / 0 / 0 | 缺件按选择阻断、多文件辅助往返、未审与调整后并列 |
| 10 最终聚焦 | 0 | 77 / 76 / 0 / 0 / 1 | 15.379 秒，跳过现金原生扩行 |
| 11 最终全量 | 0 | 188 / 184 / 0 / 0 / 4 | 48.445 秒，无失败或错误 |
| 12 | 0 | 合成批次成功 | 生成正常批次，未生成待复核批次 |

附加回读仅针对本次演示命令打印的相对目录。在同一环境用下列等价命令复核，`$batch` 取该条演示输出的批次相对路径。已核实五个文件、两个摘要、两页期末金额与五道门禁，退出码 0。

```powershell
.\.venv\Scripts\python.exe -B -c "from pathlib import Path;from hashlib import sha256;from openpyxl import load_workbook;batch=Path(r'$batch');assert all((batch/f).is_file() for f in ('输入.adapter.json','模板.afpack','校验值.txt','勾稽与来源.xlsx','001_底稿.xlsx'));assert all(sha256((batch/name).read_bytes()).hexdigest()==h for h,name in (line.split() for line in (batch/'校验值.txt').read_text(encoding='utf8').splitlines()));book=load_workbook(batch/'001_底稿.xlsx',data_only=True);assert all([s['G3'].value,s['G4'].value,s['G5'].value]==[150,-150,0] for s in book.worksheets[:2]);book.close();report=load_workbook(batch/'勾稽与来源.xlsx',data_only=True);assert [c.value for c in report['勾稽结果']['B'][1:]]==['通过']*5;report.close();print('合成演示文件、摘要、导引及明细、五道门禁回读通过')"
```

### 通过与未验证的边界

- `git diff --check` 退出 0，只有工作区换行符提示。复核时分支与提交未变，暂存区为空。暂停前 15 个已修改文件与 3 个未跟踪文件均保留，其中 13 个已修改文件内容不变，另 2 个测试文件在原有基础上补充验证。

- 数据区合并、审定或调整分组误写、闲置公式和合计漏算均有不发布反例。辅助错户、缺列或缺项导致门禁 3 未通过并生成待复核批次。原表、控制数、分列差异、来源行与排除原因分别核对。
- 默认守卫跳过 2 项批处理原生测试、1 项现金原生扩行和 1 项原生写入。兼容蓝图只保留公开配置。原生测试还须核实所需合法模板及环境，合成规划不能证明专用原件通过原生写入。项目根及测试目录未找到可选发布复测脚本 `test_audit_flow_release.py`。
- 标准数据页与单区动态明细仅在临时合成副本验证简单引用和单列 SUM。未验证复杂公式、原生 Office 重算、正式模板包 v2、跨平台 CI、独立 Linux 现场隔离。不得据此用于真实项目。

## 历史验收基线

本轮仅交付数据安全、输入适配和输出适配。验收数据均为合成数据。公开基线为 [e710452](https://github.com/Luciusl66/audit-flow/commit/e710452e53419a8fb97f65dcbe430f2e4f0d40d7)。本地未发布的专用模板、账表及对应定制修改未并入公开版。

| 项目 | 基线 | 本次 |
| --- | --- | --- |
| 数据边界 | 项目内 raw 目录、按名导入 Python | 专用账户和网络限制、失败拒绝、合成样例摘要、结构字段白名单 |
| 账表 | 固定客户适配器 | 版本化 JSON、交互确认、列重排、多层表头、三种余额、独立控制数及原行列 |
| 模板 | 固定蓝图与五类原型 | 保留旧合成路径，新增目录与 ZIP 批量识别、分类、科目绑定、受限公式验证及本地复用 |
| 文件 | `run.py`、`core/masker.py` | 增加 `isolated.py`、`deploy/`、`adapters/declarative.py`、`core/v2/`、`tests/test_v2_*.py`，更新说明及 CI |

## 实测

Windows，Python 3.12。干净公开副本的 `python -m pip check` 通过。

| 命令或场景 | 结果 |
| --- | --- |
| 基线 `python -B -m unittest discover -s tests` | 112 项，109 通过，3 项原生 Excel 跳过。开启 Excel 后 112 项通过 |
| V2 同一默认命令 | 124 项，121 通过，3 项原生 Excel 跳过 |
| `AUDIT_FLOW_TEST_NATIVE_EXCEL=1` 后加 `-k Native -v` | 10 项通过，包含上述 3 项本机 Excel 集成测试，其余 7 项与默认回归重合 |
| `python -B run.py demo` | 生成底稿、勾稽与来源、输入配置和模板包。回读明细和跨表公式，复用配置通过 |
| `python -B run.py workspace` | 当前 Windows 环境拒绝启动，符合预期 |
| 安全负例 | 旧入口越权、动态加载、压缩包越界及体积、硬链接、重复键、活动内容、异常回显、发布前异常清理和配置篡改均有合成测试 |
| 输入与输出负例 | 错列、缺失、跨年、重复、一分钱差异、公式错误、循环引用、人工占位均被拒绝或标记待复核 |
| Linux 专用系统 | [GitHub Actions 实测通过](https://github.com/Luciusl66/audit-flow/actions/runs/49595170245/job/152723044273)。独立低权限账户无法读取 0700 目录中的测试标记，父进程和新启动的子进程均无法创建 IPv4、IPv6 流套接字。相同限制下合成批次成功生成。现场隔离、物理断网及截屏防护未验收 |

公开提交 [b610591](https://github.com/Luciusl66/audit-flow/commit/b610591) 的 [Windows 3.12 与 Ubuntu 3.11 回归](https://github.com/Luciusl66/audit-flow/actions/runs/49595170245) 均通过。保留本地定制改动的另一次合成回归共 143 项，139 通过，4 项原生测试跳过，未发布的原版模板未作原生验收。

初次回归发现 CSV 换行导致样例摘要误拒绝、跨表公式文本干扰分类。已修正并通过重测。另用本机 Excel 独立重算 V2 合成演示，2 个跨表引用与 2 个 SUM 公式的结果均与离线缓存逐格相等。V2 的公式检查仅覆盖文档列出的子集。未知模板、特殊 XLS、复杂插行及未审核的新口径仍需人工处理。模板包无数字签名。新增专项测算、自动审计程序未交付。下一步优先扩大隔离部署的现场验证和模板反例库。

## 迁移与回滚

- 不在旧代码目录追加真实资料。由授权管理员清点并按保密制度处置既有原始文件、输出、日志和备份。在专用系统从合成数据开始，重新确认期间、单位、科目层级、辅助核算和模板区域。旧客户 Python 不作为配置导入。
- 可在独立的干净副本使用 `git switch --detach e710452` 对比旧版合成结果。正式回滚在新分支用 `git revert <提交号>` 按逆序撤销本次提交，保留历史并重跑合成回归。禁止切换有未提交工作的目录。旧版无新隔离保护，不能直接接管真实工作区。
- 不自动改写或删除原模板、历史批次与审核证据。输入配置与模板包版本不匹配时重新适配。
