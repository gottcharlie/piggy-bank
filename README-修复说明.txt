轻记账 · 修复版 v0.2.0

文件结构
- index.html：应用主页面与业务逻辑
- sw.js：离线缓存 Service Worker
- manifest.webmanifest：PWA 安装配置
- icons/：小猪存钱罐图标（SVG、192px、512px、maskable、Apple Touch Icon）

本次修复
1. Service Worker 只清理 pwa-ledger- 前缀的旧缓存，不再删除同域其他应用缓存。
2. 缓存写入纳入请求生命周期；静态资源采用缓存优先，导航采用网络优先并离线回退。
3. 补齐所有 PWA 图标文件，避免安装缓存因缺少图标而失败。
4. 导入数据时校验顶层结构，清洗账户、预算、记录字段；异常记录自动过滤。
5. 导入保存失败时恢复原状态，避免界面显示成功但数据没有写入。
6. 动态记录/账户 ID 写入 HTML 属性前统一转义，并限制导入 ID 格式。

部署
将 index.html、sw.js、manifest.webmanifest 和 icons 文件夹放在同一网站目录下，通过 HTTPS 或 localhost 访问。

说明
已完成 JavaScript 语法检查、Service Worker 语法检查、manifest JSON 检查与图标文件存在性检查。
未在真实 iOS/Android 浏览器及不同托管服务器环境执行端到端安装测试。首次升级后如旧 Service Worker 仍在控制页面，可关闭并重新打开网站，或在浏览器站点设置中清除该站点缓存后重试。
