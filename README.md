# Piggy Bank

纯前端、零依赖的多币种个人记账 PWA，支持离线使用、本地持久化与 Google Sheet 双向同步。

## 主要功能

- **多币种独立记账**：支持人民币（`CNY`）、港币（`HKD`）、美元（`USD`）独立记录与统计，不做汇率换算。
- **流水明细**：按月查看收支汇总与每日明细，支持左滑删除、右滑/长按编辑。
- **预算比较**：支持总预算与分类预算，区分「长期默认」与「仅本月临时」覆盖。
- **多维统计**：支持 **月度 / 年度**、**支出 / 收入**、**账户 / 类别** 自由组合统计。
- **设置与数据管理**：
  - 账户管理（支持关联币种与返现说明）
  - 预算快捷设置与自定义分类管理
  - JSON 完整备份导出 / 导入
  - 与 Google Sheet 同结构的 **4 表 CSV 导出**（`Records.csv`、`Accounts.csv`、`Budgets.csv`、`Categories.csv`）
- **Google Sheet 双向同步与 Agent 自动记账**：
  - 通过 Google Apps Script Web App 实现离线优先双向同步（`id` / `key` + `updatedAt` 合并与软删除）
  - 支持 Agent 直接向 `Records` 表追加行或调用 `add_record` 接口自动记账

## 文件说明

- `index.html`：应用主页面与全部前端逻辑（原生 HTML / CSS / JS，无构建步骤）
- `manifest.webmanifest`：PWA 清单文件
- `sw.js`：Service Worker 离线缓存（当前缓存版本 `v0.2.3`）
- `icons/`：应用图标（512×512、192×192、180×180 Apple Touch Icon、Maskable、SVG）
- `google-sheets-sync.gs`：Google Apps Script 同步代理脚本
- `GOOGLE-SHEET-SETUP.md`：Google Sheet 同步部署与 Agent 接入指南

## 快速开始

1. 将项目部署到任意静态托管（如 GitHub Pages、Cloudflare Pages、Vercel）或本地 HTTP 服务。
2. 在手机浏览器打开后，可「添加到主屏幕」作为独立 PWA 使用。
3. 如需启用云同步与 Agent 自动记账，请参考 [GOOGLE-SHEET-SETUP.md](GOOGLE-SHEET-SETUP.md) 完成 Apps Script 部署并在 App 顶部「同步」或「设置 → 数据与备份 → Google Sheet 同步」中配置。
