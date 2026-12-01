# exp0_CDT（traditional 版 + compare 版合并实验）

把 `cdt_traditional` 与 `cdt_compare` 两个版本合成**一次实验**：填写一次信息，按组别依次完成两个任务，中间强制休息 30 秒，第二个任务完成后出现结束语，最后**合并为一个 Excel 一起导出**。两个子任务的呈现、试次、指导语、作答方式、K 值计算与导出列规格均与源版本完全相同。

> 程序与文件夹已命名为 **`exp0_CDT`**（`exp0` = 合并外壳/`session`，`exp1` = 两个子任务）。

## 一、组别含义与匿名编号规则

### 组别（填写界面仍填 1 / 2，调试填 0）

| 组别 | 组别字母 | 运行顺序 | 说明 |
|---|---|---|---|
| **1** | **T** | traditional 版 → compare 版 | 先做 traditional 版，即 T 组 |
| **2** | **C** | compare 版 → traditional 版 | 先做 compare 版，即 C 组 |
| **0** | — | traditional 版 → compare 版 | 调试组；两个任务各 8 试次，不上传云端，编号固定 `1111` |

组别仍填在「组别 (Group)」输入框（`pattern="[012]"`）；**反应映射下拉、研究编号、匿名被试编号等字段与 cdt_compare 完全一致，没有增删**。顺序由外壳 `shell.js` 决定，两个子程序本身不再各自解释组别。

### 匿名被试编号自动生成规则

`<组别字母 T/C><左右映射字母 L/R><5 位随机数字>`，共 7 位，例如 `TL48291`、`CR03517`。

| 位 | 取值 | 来源 |
|---|---|---|
| 第 1 位 | `T` / `C` | 1 = 先做 traditional 版 → T；2 = 先做 compare 版 → C |
| 第 2 位 | `L` / `R` | 反应映射「左」(`change-left`) → L；「右」(`change-right`) → R |
| 第 3–7 位 | 5 位随机数字 | 每位 0–9 独立随机，允许前导 0 |

- 正式组必须选择反应映射，因此编号一定能完整编码组别与映射；调试组（0）固定为 `1111`，不按此规则生成。
- 若在填写界面填了合法的**研究编号**（6–64 位字母/数字/下划线/连字符，且以字母或数字开头），则以它作为统一匿名编号，便于跨任务配对；留空时才按上面的规则自动生成。
- 填写界面预览的编号与最终写入会话、导出文件的编号是**同一个值**（外壳缓存并复用）。
- 组别字母、映射字母、生成规则同时写入 Excel 的 `Session Info` sheet。

## 二、运行流程

1. 打开 `exp0_CDT/index.html`，填写组别、反应映射（正式组必选）、研究编号（选填）；页面会预览自动生成的匿名编号，并提示该组别对应的任务顺序。
2. 点「开始实验」→ 进入第 1 个任务页面。该页**不再要求填写信息**，只显示任务名、组别（含 T/C 字母）、统一编号与「开始本任务（1/2）」按钮；点按后由该任务自己的启动逻辑请求全屏 / 指针锁定，与源版本完全一致。
3. 第 1 个任务跑完 → 出现「任务 1/2 已完成」提示（**不单独下载 Excel**），随即进入两个任务之间的 **`between-rest.html` 强制休息 30 秒**：
   - 倒计时字体、`rest-nudge` 休息指导语字号、颜色等全部复用 `style.css` 中 `#break-phase.match-break` 的规则，**与 block 间休息界面完全一致**；
   - 正式组在 30 秒倒计时期间按 SPACE 无效，倒计时结束后显示等待提示，按 SPACE 进入第 2 个任务；
   - 调试组与 block 间调试一致，倒计时未按完也可按 SPACE 跳过。
4. 第 2 个任务同样点「开始本任务（2/2）」。
5. **第 2 个任务跑完后才出现结束语界面**（`index.html?phase=done`：「实验结束！感谢您的参与！」，沿用子程序 `#finished-phase.match-end` 的字体、字号、颜色），同时由外壳合并数据、一次下载、一次上传。两个子程序各自的「实验结束」界面在合并模式下被屏蔽，因此**任务 1 之后不会看到结束语**。

两个任务共用**同一个匿名编号**：外壳生成的编号作为「研究编号」传给两个子程序，两版都据此把 `subjectID` 设为同一值，因此数据可以合并到同一个被试名下。

> ⚠️ **必须通过 HTTP 打开**（GitHub Pages，或本地 `python -m http.server`）。会话数据存在同源 `localStorage`，直接用 `file://` 双击打开时浏览器可能不允许跨文件共享，导致无法合并。

## 三、合并导出的 Excel

文件名：`exp0_CDT_<匿名编号>.xlsx`（调试组为 `DEBUG_exp0_CDT_1111.xlsx`）。全场只产生这**一个**文件，共 **10 个 sheet**：

| sheet | 内容 |
|---|---|
| `Session Info` | 组别、组别含义、**组别字母 T/C**、统一匿名编号、**编号生成规则**、研究编号、**反应映射字母 L/R**、任务运行顺序、各任务试次数、导出时间 |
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
exp0_CDT/
├── index.html              外壳：填写界面 + 结束语 / 合并导出页
├── between-rest.html       两个任务之间的 30 秒强制休息页（与 block 间休息同样式）
├── merged-rest.js          休息页倒计时 / 按键控制
├── shell.js                组别校验、统一编号（预览与落库一致）、顺序决策、跳转
├── merged-session.js       共享会话层（休息页与两子页面各引入一行）
├── merged-export.js        合并 workbook、一次下载、合并上传
├── style.css / vendor/     与源版本相同的样式（新增 #done-phase.match-end）与 xlsx 库
├── traditional/            cdt_traditional 完整副本（+ 合并钩子）
├── compare/                cdt_compare 完整副本（+ 合并钩子）
├── tests/merged.test.cjs   exp0_CDT 回归测试
└── README.md / VERSION
```

## 六、相对源版本改了什么

「两半程序内容与设计完全不变」指的是刺激、试次矩阵、指导语、作答方式、计时、布局、K 值计算、Excel 列规格全部未动。实际改动只有以下几类：

1. 两个子 HTML 各加一行 `<script src="../merged-session.js"></script>`，并递增 `?v=` 防缓存标记（现为 `20261201-exp0cdt1`）；
2. 两个子 JS 各加**只在合并模式生效**的钩子：`saveWorkbookFile()` 改为暂存 workbook 而不下载、`finishExperiment()` 跳过单独上传、末尾把试次交给会话层；
3. **合并模式下屏蔽子程序自己的 `finished`（实验结束）界面**，结束语只在第二个任务完成后由外壳显示；
4. 组别注释与 `GROUP_LABELS` 文案由 FCDT/CLT 改为 traditional/compare，并补充 T/C 组别字母；
5. `traditional/tests/regression.cjs` 的版本号断言同步；`compare/README.md` 的组别说明同步；
6. 会话层的跳转 URL 会按当前页面层级补 `../`：从子任务页回顶层的休息页 / 结束页时不会把相对路径解析进子目录。

**直接打开** `traditional/index.html` 或 `compare/index.html`（URL 不带 `merged=1`）时，会话层不介入，两个子程序与源版本等价地独立运行，仍各自导出自己的 Excel、各自显示自己的结束语。

## 七、测试

```bash
cd exp0_CDT
node --test tests/merged.test.cjs             # exp0_CDT 23 项
node --test traditional/tests/regression.cjs  # traditional 9 项
node --test compare/tests/data-quality.test.cjs  # compare 17 项
```

## 八、注意事项

- 断点续做：会话状态存在 `localStorage`；某任务页面中途刷新会重新从该任务开头开始，已完成的前一个任务的数据不会丢。会话键为 `EXP0_CDT_SESSION_V2`，与旧 `CDT` 目录的会话互不干扰。
- 云端写入依赖表结构与 RLS 匿名 insert 策略；上线前请用调试组以外的被试完整跑一次，确认表中有新行。
- 页面设置了 no-store 且脚本带版本号；被试端如看到旧界面，请 `Ctrl+F5` 强刷。
- 若需上线：本目录是独立 git 仓库，当前改动只在本地；需新建 GitHub 库并启用 Pages 后才能用链接试跑。
