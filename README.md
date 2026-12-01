# CDT 合并实验（traditional 版 + compare 版）

把 `cdt_traditional` 与 `cdt_compare` 两个版本合成**一次实验**：填写一次信息，按组别依次完成两个任务，最后**合并为一个 Excel 一起导出**。两个子任务的呈现、试次、指导语、作答方式、K 值计算与导出列规格均与源版本完全相同。

## 一、组别含义（本次变更）

| 组别 | 运行顺序 | 说明 |
|---|---|---|
| **1** | traditional 版 → compare 版 | 原来表示「先做 FCDT 后 CLT」，现已改为两个 CDT 版本的先后 |
| **2** | compare 版 → traditional 版 | 与组别 1 顺序相反 |
| **0** | traditional 版 → compare 版 | 调试组，沿用默认顺序；两个任务各 8 试次，不上传云端 |

组别仍填在填写界面的「组别 (Group)」输入框（`pattern="[012]"`），**反应映射下拉、研究编号、匿名被试编号等字段与 cdt_compare 完全一致，没有增删**。组别顺序由外壳 `shell.js` 决定，两个子程序本身不再各自解释组别。

## 二、运行流程

1. 打开 `CDT/index.html`，填写组别、反应映射（正式组必选）、研究编号（选填）；页面会预览自动生成的匿名编号，并提示该组别对应的任务顺序。
2. 点「开始实验」→ 进入第 1 个任务页面。该页**不再要求填写信息**，只显示任务名、组别、统一编号与「开始本任务（1/2）」按钮；点按后由该任务自己的启动逻辑请求全屏 / 指针锁定，与源版本完全一致。
3. 第 1 个任务跑完后出现「任务 1/2 已完成」提示，**不单独下载 Excel**，约 1.4 秒后自动进入第 2 个任务页面。
4. 第 2 个任务同样点「开始本任务（2/2）」。跑完后回到 `index.html?phase=done`，由外壳合并数据、一次下载、一次上传。

两个任务共用**同一个匿名编号**：外壳生成的编号作为「研究编号」传给两个子程序，两版都据此把 `subjectID` 设为同一值，因此数据可以合并到同一个被试名下。

> ⚠️ **必须通过 HTTP 打开**（GitHub Pages，或本地 `python -m http.server`）。会话数据存在同源 `localStorage`，直接用 `file://` 双击打开时浏览器可能不允许跨文件共享，导致无法合并。

## 三、合并导出的 Excel

文件名：`CDT_merged_<匿名编号>.xlsx`（调试组为 `DEBUG_CDT_merged_1111.xlsx`）。全场只产生这**一个**文件，共 **10 个 sheet**：

| sheet | 内容 |
|---|---|
| `Session Info` | 组别、组别含义、SessionID、统一匿名编号、研究编号、反应映射、任务运行顺序、各任务试次数、导出时间 |
| `All Trials` | 两个任务的试次合并成一张长表；`Task` 列区分任务（`exp1_fcdt_traditional` / `exp1_fcdt_compare`），`TaskOrder` 为 1/2，`Order` 为组别，`SubjectID` 为统一编号 |
| `1 Traditional - *` | traditional 版原有的 4 个 sheet（Trial Data / K Values / Summary SetSize / Grouped Trials），前缀中的 1/2 为实际运行序号 |
| `2 Compare - *` | compare 版原有的 4 个 sheet，列规格与 K 值结果原样保留 |

组别信息同时出现在 `Session Info`、`All Trials.Order` 以及两个任务原表的 `Order` 列里；任务区分同时体现在 sheet 名与 `All Trials.Task` 列里。

## 四、云端保存

两个任务**不分别上传**。结束时由外壳把两批试次合并后一次写入同一个 Supabase 项目（`public.vwm_data`），每行补 `subGroup` / `Order` / `experimentType`；调试组不上传。

- 若服务器缺少 compare 版 PR #2 新增的 5 个列（`responseMapping`、`plannedChangeSide`、`changeSide`、`correctClickSide`、`congruency`），完整行写入会失败，此时会按基础字段重试一次，并在结束页**明确提示**「已按基础字段上传；完整数据请以本地 Excel 为准」，不静默丢弃数据。正式收数据前建议在 Supabase SQL Editor 执行 `compare/supabase/add_spatial_mapping_columns.sql`。
- 无论云端是否成功，**本地 Excel 始终包含两个任务的完整数据**。

## 五、目录结构

```
CDT/
├── index.html              外壳：填写界面 + 结束/合并导出页
├── shell.js                组别校验、统一编号、顺序决策、跳转
├── merged-session.js       共享会话层（两子页面各引入一行）
├── merged-export.js        合并 workbook、一次下载、合并上传
├── style.css / vendor/     与源版本相同的样式与 xlsx 库
├── traditional/            cdt_traditional 完整副本（+ 合并钩子）
├── compare/                cdt_compare 完整副本（+ 合并钩子）
├── tests/merged.test.cjs   合并版回归测试
└── README.md / VERSION
```

## 六、相对源版本改了什么

「两半程序内容与设计完全不变」指的是刺激、试次矩阵、指导语、作答方式、计时、布局、K 值计算、Excel 列规格全部未动。实际改动只有以下几类：

1. 两个子 HTML 各加一行 `<script src="../merged-session.js"></script>`，并递增 `?v=` 防缓存标记；
2. 两个子 JS 各加 3 处**只在合并模式生效**的钩子：`saveWorkbookFile()` 改为暂存 workbook 而不下载、`finishExperiment()` 跳过单独上传、末尾把试次交给会话层并跳到下一任务；
3. 组别注释与 `GROUP_LABELS` 文案由 FCDT/CLT 改为 traditional/compare（本次需求要求）；
4. `traditional/tests/regression.cjs` 的版本号断言同步；`compare/README.md` 的组别说明同步。

**直接打开** `traditional/index.html` 或 `compare/index.html`（URL 不带 `merged=1`）时，会话层不介入，两个子程序与源版本等价地独立运行，仍各自导出自己的 Excel。

## 七、测试

```bash
cd CDT
node --test tests/merged.test.cjs          # 合并版 15 项
node --test traditional/tests/regression.cjs   # traditional 9 项
node --test compare/tests/data-quality.test.cjs  # compare 17 项
```

## 八、注意事项

- 断点续做：会话状态存在 `localStorage`；某任务页面中途刷新会重新从该任务开头开始，已完成的前一个任务的数据不会丢。
- 云端写入依赖表结构与 RLS 匿名 insert 策略；上线前请用调试组以外的被试完整跑一次，确认表中有新行。
- 页面设置了 no-store 且脚本带版本号；被试端如看到旧界面，请 `Ctrl+F5` 强刷。
