<!-- newmax-app:app-b7080424-3d86-45e5-9c49-49bd42187b5d:start -->
# 补货作战台

[built by newmax](https://newmax.ai)

导入日销售备货表、中宝出库记录、乐药备货需求清单与浙江睿择品种清单，按 20 天口径计算缺口、紧急度与在途后仍需补货量（中宝在途只取中宝出库记录），按门店/档位/路径筛选，追进度（浙江睿择在途超 5 天预警、乐药到期未到追货清单含商品编码内码），保存每日快照对比变化并导出晨会表。

## 功能 / Features

- 导入日销售备货表（必需）、中宝出库记录（可选，中宝在途唯一来源 \+ 睿择在途业务日期来源）、乐药备货需求清单（可选，乐药到期未到来源）、浙江睿择品种清单（可选），自动识别文件类型并支持一次多选与拖放。
- 按 20 天口径计算缺口行：日均销量 = 近7天销量 ÷ 7；20天预估 = 日均 × 20；20天缺口 = 总库存 − 20天预估；在途 = max\(中宝出库在途, 浙江睿择在途\)，其中中宝出库在途只取中宝出库记录文件、不读取日销售备货表内的中宝在途列；在途后仍需补货量 = max\(0, 20天预估 − 总库存 − 在途\)；仅保留可用天数 &lt; 20 的行。
- 总览展示 KPI、晨会重点表（S/A 档且 P1）、门店分布、供应路径分布、补货建议分布、跨店品种聚合与恒等式校验。
- 缺口全量表支持门店、销量档、紧急度、供应路径筛选，关键词搜索、排序与行明细抽屉。
- 支持保存每日快照并在重新打开后保留当前结果与快照；支持当前结果与历史快照对比（KPI 变化、新增缺口、已缓解、扩大/缩小）。
- 支持导出全量缺口表与晨会重点表 xlsx。
- 「生成晨会摘要」按钮调用宿主当前配置的文本模型生成中文摘要草稿，失败时展示错误且不自动重试。
- 空状态提供导入引导与虚构示例数据；导入错误给出明确提示且保留已有结果。

## 源码 / Source

- [浏览应用源码 / Browse source](newmax-apps/app-b7080424-3d86-45e5-9c49-49bd42187b5d/)
- [应用原始文档 / App documentation](newmax-apps/app-b7080424-3d86-45e5-9c49-49bd42187b5d/README.md)
- 版本 / Version: 0\.1\.0
- NewMax runtime: ^1\.0\.0
- 权限 / Permissions: ai\.chat, data\.kv, files\.appData
- [本次发布 / Release](https://github.com/huxiaolin-516/newmax-app-shares1.0.2/releases/tag/app-2d2220da-5b40-4474-9ffc-964184f24fe4)

## 安装 / Install

1. 安装并打开 / Install and open [NewMax](https://newmax.ai).
2. 本地应用 → 激活应用。 / Local apps → Activate app.
3. 粘贴下方完整口令，等待下载校验。 / Paste the full code below and wait for verification.
4. 检查来源与权限后，点击「信任并安装」。 / Review the publisher and permissions, then choose Trust and install.

```text
NEWMAX-APP:1:huxiaolin-516/newmax-app-shares1.0.2/app-2d2220da-5b40-4474-9ffc-964184f24fe4:11df61f9a02d83142e649a4055e785e58d6d03a6c4fc3166c8517b072eb7cbaa
```

无需 GitHub 登录；安装后需手动打开应用。口令对应此版本，旧口令不会自动升级。
No GitHub sign-in is required. Open the app manually after installation. Each code installs a fixed snapshot.

## 使用说明 / Notes

这是依赖 NewMax 的应用源码，不是独立系统安装程序。个人数据、账号密钥与开发对话不随包分发；外部服务、连接器和依赖可能需要自行配置。
This app requires NewMax. Personal data, credentials and development chats are not included. External services, connectors and dependencies may need separate setup.

许可证请查看源码中的 LICENSE 或原始文档；此发布流程不会自动添加或修改许可。
See the source LICENSE or original documentation for licensing. Publishing does not assign or change a license.
<!-- newmax-app:app-b7080424-3d86-45e5-9c49-49bd42187b5d:end -->

# newmax-app-shares1.0.2
Public NewMax app shares
