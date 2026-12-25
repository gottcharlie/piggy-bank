# Google Sheet 双向同步与 Agent 自动记账配置指南

## 1. 部署 Apps Script Web App（只需 2 分钟）

1. 新建（或打开）一个 Google Sheet。
2. 顶部菜单点击 **扩展程序 → Apps Script**。
3. 删除默认代码，将项目根目录的 [google-sheets-sync.gs](google-sheets-sync.gs) 全部粘贴进去，按 `Ctrl + S` 保存。
4. 左侧点击 **项目设置（齿轮图标）→ 脚本属性 → 添加脚本属性**：
   - 属性：`SYNC_TOKEN`
   - 值：自定义一串密钥（建议 16 位以上字母/数字）
5. 回到编辑器，顶部函数下拉选择 **`initSheets`**，点击 **运行** 并按提示完成授权。完成后回到表格可以看到自动创建的 4 张工作表：
   - `Records`（流水明细）
   - `Accounts`（账户列表）
   - `Budgets`（月度预算与长期默认预算）
   - `Categories`（自定义分类）
6. 右上角点击 **部署 → 新建部署 → 选择类型：Web 应用**：
   - 执行身份：**我**
   - 谁可以访问：**任何人**
   - 点击 **部署**，复制生成的 **Web 应用 URL**（形如 `https://script.google.com/macros/s/.../exec`）。

## 2. 在 Piggy Bank 中启用同步

1. 打开 Piggy Bank，点击右上角 **云同步（Google Sheet）** 图标（或在备份/导出菜单中打开）。
2. 填入 **Web 应用 URL** 与刚才设置的 **Token（`SYNC_TOKEN`）**。
3. 点击 **测试连接**，确认显示连接成功与 4 张表行数。
4. 首次接入：
   - 如果本地已有数据且 Google Sheet 是空的，点击 **首次上传覆盖云端**。
   - 如果 Google Sheet 已有数据且本地是空的，点击 **以云端为准覆盖本地**。
5. 开启 **自动双向同步**：以后打开 App 会自动拉取合并云端变更（包括 Agent 新记的账），你在 App 里的修改也会在 2.5 秒防抖后自动推送到表格。

> 提示：你也可以在「Google Sheet 同步」弹层里点击 **导出 Sheet 格式 (CSV)**，一次性导出 `Records.csv`、`Accounts.csv`、`Budgets.csv`、`Categories.csv`（带 UTF-8 BOM），方便直接上传到 Google Sheet。

## 3. Agent 自动记账方式

后续 Agent 有两种方式往 Google Sheet 写入数据：

### 方式 A：直接往表格追加行（Sheets API / MCP）

在 `Records` 表末尾追加一行，最少只需填业务字段，缺失的 `id` / `accountId` / `createdAt` / `updatedAt` / `deleted` 会在下次同步时自动补全：

| date | type | amount | currency | category | accountName | note |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `2026-12-25` | `expense` | `38.5` | `CNY` | `餐饮` | `支付宝` | `午餐` |

### 方式 B：调用同一个 Web App 接口 `add_record`

向 Web App URL 发送 `POST`（`Content-Type: text/plain;charset=utf-8` 或 `application/json`）：

```json
{
  "token": "你的SYNC_TOKEN",
  "action": "add_record",
  "record": {
    "date": "2026-12-25",
    "type": "expense",
    "amount": 38.5,
    "currency": "CNY",
    "category": "餐饮",
    "accountName": "支付宝",
    "note": "午餐"
  }
}
```

也支持批量追加 `"records": [ {...}, {...} ]`。
