# Build Plan

## Visible Build Trace

| Phase | Status | Step | Evidence |
|-------|--------|------|----------|
| requirements | done | 需求、口径与形态边界（仅独立窗口）写入文档与 manifest | REQUIREMENTS.md、newmax.app.json |
| plan | done | 视觉方向、布局、组件与状态写入设计文档；读取内置设计规范 overview / layout / visual / interaction / acceptance | DESIGN_SYSTEM.md |
| generate | done | 核心计算模块、界面、示例数据、导出/快照/摘要 | src/lib/calc.js、src/lib/demo.js、src/app.js、src/styles.css、src/index.html、src/vendor/xlsx.full.min.js |
| run | done | node 校验计算：12.25 真实三表（1,088 缺口行、−197,693、需补 79,180、重点 112、恒等式 0 异常）、旧 11.16 成品表（704 行）、虚构示例（10 行） | ACCEPTANCE.md「验收条件逐条结果」#2 |
| validate | done | preview + 截图审阅（空状态/示例总览/真实总览 1074 与 1267 宽/窄窗 887/缺口全量/历史对比/AI 弹窗）+ evaluate_app 真实交互断言（筛选、搜索、排序、抽屉、快照、对比、导出、错误导入、AI 摘要、重载恢复） | ACCEPTANCE.md |
| snapshot | done | 清理测试数据与临时文件；重新 preview；complete_app | ACCEPTANCE.md「观察与限制」 |
| validate | done | 中宝在途口径收紧：只取中宝出库记录，基础表内中宝在途列一律不读；node 复核真实三表同结果 + 要塞入中宝在途列的对照计算 + UI 复核 | ACCEPTANCE.md「中宝在途来源口径复核」 |
| validate | done | 追进度（物流跟进）：新增第 4 个文件「乐药备货需求清单」、浙江睿择在途超 5 天预警、乐药到期未到（商品编码 = 乐药内码）与两张追货清单导出；node 复算 + UI 真实四表交互/截图复核 | ACCEPTANCE.md「追进度（物流跟进）复核」 |

## App Structure

```txt
app-b7080424-3d86-45e5-9c49-49bd42187b5d/
  newmax.app.json
  NEWMAX_APP.md
  REQUIREMENTS.md
  BUILD_PLAN.md
  ACCEPTANCE.md
  DESIGN_SYSTEM.md
  README.md
  src/
    index.html            窗口入口（entry.frontend）；无 surfaces、无 backend
    styles.css            暖灰纸面 + 深墨绿视觉系统、组件、响应式断点（1120 / 860 / 680）
    app.js                界面状态、渲染、导入/导出/快照/对比/AI 摘要
    lib/calc.js           纯函数：表头匹配、中宝出库记录/乐药备货需求/睿择解析、20 天口径计算（中宝在途只取中宝出库记录）、追进度（睿择在途超 5 天 / 乐药到期未到）、快照对比、导出 AOA
    lib/demo.js           虚构示例数据（13 行基础表 + 中宝出库记录 + 乐药备货需求清单 + 睿择清单）
    vendor/xlsx.full.min.js  SheetJS 本地内置（读 xlsx/xls/csv，写 xlsx）
```

- 持久化键：`current`（当前结果紧凑序列化）、`snapshots:index`（快照索引，最多 8 个）、`snap-YYYY-MM-DD`（快照明细）。
- 导出副本：`exports/<MM.DD>晨会补货优先级表.{xls,csv}`、`exports/<MM.DD>晨会补货重点.{xls,csv}`（经 `sdk.files.writeText`，返回绝对路径显示在界面）。
- 无远程字体、无 CDN、无网络依赖（仅 `ai.chat` 为显式用户操作的云端调用）。

## 主要验证路径

- 口径：`node tmp/test-calc.js`（已清理）对照 `build_morning_brief_1225.js` 结果与 12.25 晨会归档表结构。
- 计算模块：`src/lib/calc.js` 可在 node 中 `require`，与浏览器共用同一份代码。
- 界面：`newmax-app.preview_app` → `inspect_app_ui`（截图 + DOM）→ `evaluate_app`（真实 DOM 点击/输入/文件 change 事件断言）。
- 真实数据导入测试：临时把三份 12.25 源表放入 `src/__testdata__/`，在页面内 `fetch → File → DataTransfer → input.files → change`；测试后删除该目录与 `tmp/`。
- 中宝来源对照：node 对真实基础表追加一列「中宝在途」=999999 后重算，与不加列结果逐字段一致；不导入中宝出库记录时 `zbSum=0` 且不回退基础表列。
- 追进度数据源：乐药备货需求清单按「子公司→门店 + 睿择编码」匹配乐药仓配缺口行（`可备货` 且 `预计到货 ≤ 基准日`）；浙江睿择在途单号与中宝出库记录「快递单号」按最早「业务日期」关联（基准日 − 业务日期 > 5 天预警）。基准日变更时（本次会话有原始数据）自动重算超期天数。

## Future Edit Protocol

- 每次需求变更先更新 `REQUIREMENTS.md`（含 manifest.builder.requirements / acceptanceCriteria 同步）。
- 每次代码修改更新本文件的文件清单与验证路径。
- 每次交付更新 `ACCEPTANCE.md`，只写实际验证过的结论。
