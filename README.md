# exp0_CDT：两种变化觉察任务的合并版

从本仓库根目录的 `index.html` 开始。Traditional 与 Compare 是本仓库的普通目录，分别运行各自的任务入口，不依赖其他仓库。请用同源 HTTP（GitHub Pages 或 `python -m http.server 8000`）访问，不要双击 `file://`，也不要在实验中途更换端口或清理浏览器站点数据。

## 组别、编号和任务流程

- **T**：先 Traditional，再 Compare；**C**：先 Compare，再 Traditional。类型 **L/R** 分别表示 Compare 的变化反应必须点击左/右半边的任意色块；不变反应点另一边。
- 正式被试编号由 T/C + L/R + 五位数字组成；同一组别和类型的预览会复用，其他手工修改不会成为正式编号。主试可直接在同一个「被试编号」框输入 `00000`，再按 SPACE，进入隐藏的调试模式。可选填 T/C 与 L/R 指定调试路线，留空的部分随机分配；调试工作表均用 `00000`，不上传。
- 两种任务的指导语为白底原生文字，并保留原内嵌 SVG 示意图和图注；窄屏可滚动阅读。填写信息和阅读指导语时不主动请求全屏；阅读后按 SPACE 时申请并确认全屏，成功后才呈现练习或正式试次。信息填写完成后按 SPACE 显示指导语和示意图，阅读后再次按 SPACE 开始本任务，不需要点击开始按钮。JATOS 在同一组件内切页保持全屏。若全屏或鼠标锁定被拒绝，指导语保持可见，可按 SPACE 重试。正式 Compare 开始时才请求指针锁定，失败不开始试次。调试也全屏，但不锁定指针。
- 正式每任务 60 次，变化/不变 × set size 4/6 每格 15 次，洗牌后分 3 组，每组 20 次。调试跳过练习，每任务 24 次，每格 6 次，分 3 组，每组 8 次。
- 组间反馈正确率后强制休息 15 秒。第一任务结束后自动暂存，在同一休息页显示末组和本任务总正确率、休息提示及 30 秒倒计时。正式和调试均不能跳过任务间倒计时；计时结束后按 SPACE 键结束休息，进入下一任务。第二任务同样先显示末组和总正确率，再按 Space 结束并导出。长按 Space 不代替下一次按键。
- Compare 的变化位置在全场变化试次中为左/右 15/15（调试 6/6）；正式单个 set size 的 15 次只能分成 7/8 或 8/7。相容性按实际刺激所在半边与设计要求的点击半边判定，不按被试实际作答判定。导出的 Compare 行包含实际变化项 `ChangeItem`（从 0 起，对应 `ItemLocs`）以及该色块中心 `ChangeItemX/Y`（画布像素，左上原点；按 `ItemLocs` 四舍五入）。`ClickedChangeTarget` 只在相容的变化试次、且实际点中了有效色块时取值：1 = 正是变色块，0 = 其他色块；不变、不相容、超时或中断留空。这个字段独立于 `Accuracy`，不要求被试点中变色块。另新增通用逐试次列 `MouseHitChangeTarget`：所有变化试次都按实际目标判定，命中为 1、点中其他色块或超时为 0；无变化目标或中断留空，不受相容性限制。新列保存在本地 Excel（含合并 `All Trials`）及 JATOS JSON，独立旧云表字段保持兼容。

## 变化色、结果与中断

- 先生成原有条件顺序和左右侧计划，再用独立的有种子随机流生成并洗牌**探测阵列中的新颜色**。九色在正式每任务出现 3 或 4 次，调试为 1 或 2 次；不平衡名额随机分给颜色。练习不占正式配额，记忆阵列不含该试次新色。变化试次只替换一个色块，不变试次不替换；变化前原色不设配额。
- 两个任务各自暂存工作簿。完成记录要求 3 个区块及全套唯一试次，并校验条件数；反应超时是已执行试次，浏览器中断不是。中断或暂存失败会留在当前任务，提示主试并提供可用的未完成备份；按提示确认后可从当前任务开头重做，不重做已完成的上一任务。请不要以未完成文件作为正式结果。
- 完成后下载一个 `exp0_CDT_<编号>.xlsx`（调试文件加 `DEBUG_` 前缀）。包括 `Session Info`、`All Trials` 和两个任务各自的试次表、K 值表、set size 汇总和分组表。分析逐试次时用 `All Trials`，不要把分任务的重复行再次拼入。两任务的新版本标记分别为 `cdt_traditional_exp0_v3` 和 `cdt_compare_spatial_v2_exp0_v3`。
- 本地 Excel 先下载，随后沿用现有正式合并上传流程，调试不上传。若浏览器未触发自动下载，可点结束页的下载链接。单独访问不带合并参数的子任务入口时仍走原有独立流程，旧云表字段不变，新增位置与点击字段以 Excel 或合并版 JATOS JSON 为准。

## 测试

```sh
node --test tests/*.test.cjs traditional/tests/regression.cjs compare/tests/data-quality.test.cjs
# 可选：安装 Python Playwright 与 Chromium 后运行
python tests/entry-controls.py
python tests/fullscreen-boundary.py
python tests/browser-rest-flow.py
```

测试无须克隆其他仓库。正式发布前建议在 Chrome 或 Edge 验收 T→C、C→T 两条路线（每份 120 条试次），并单独覆盖拒绝/退出指针锁定和中断备份。不要用仅走调试路径的结果替代正式浏览器验收。

## JATOS 单组件入口

1. 使用 JATOS **3.11.x** 创建 Study，把本仓库的网页根目录复制到该 Study 的资产目录，保持 `traditional/`、`compare/`、`vendor/` 和各共享脚本的相对路径。Study 只建 **一个组件**，HTML 路径设为 **`jatos.html`**，启用 **Reloadable / 可重新加载** 后保存。不要把两个子任务设成独立组件，也不要把 `index.html` 配成 JATOS 组件。
2. 从 JATOS 的运行链接启动。`jatos.html` 使用服务器提供的 `jatos.js`；请勿自行把其他环境的 `jatos.js` 放进资产目录。入口等待 JATOS 准备就绪，同源框架内只加载本仓库的四个实验页面，依原 T/C 顺序运行两个任务；不需要改服务器 CSP。JATOS 路径不加载 Supabase 或第三方字体资源；普通 HTTP 的 `index.html` 仍用原有本地和独立保存路径。
3. 两任务都完成后先下载原格式 Excel，再提交一次 JATOS Result Data JSON，并在保存确认后结束这次 Study。JSON 有两套共 120 条试次、原 K 值结果、实验版本和匿名会话/组别/反应映射；不含姓名、手机、身份证或 JATOS Worker ID，也不向 Batch Session 写数据。可在 JATOS Results 中导出 JSON。调试只有本地 Excel，不提交或结束 Study。
4. 若网络故障，结束页会保留本地 Excel 及重试入口。重试写入当前组件同一个 Result Data，不追加第二份；若数据已获确认，仅重试确认结束。出现中断时不提交、不结束 Study，保留可下载的未完成备份。刷新同一标签页可恢复同一 Study run 和组件对应的本地会话（JATOS 会给重载后的组件分配新 Component Result ID）：已完成的子任务不重做，尚未完成的子任务从头重做。关闭标签页、换设备、另开新的 Study run 均不等于跨设备续做。如果在服务端确认未知时强制刷新，JATOS 可能留下旧的 RELOADED 结果；对同一 JSON 的 sessionId 去重。已收到服务端确认的数据不会重传。
5. 正式部署前，请在隔离的 Study 里验收 T→C、C→T（分别 120 条），以及权限拒绝、中断和本地 Excel 兜底；确认 JATOS 的结果状态及数量后再开始招募。

JATOS 专项测试：`node --test tests/jatos.test.cjs`。参考 [JATOS 单组件配置](https://www.jatos.org/Adapt-pre-written-code-to-run-it-in-JATOS.html) 与 [提交／结束 API](https://www.jatos.org/jatos.js-Reference.html)。
