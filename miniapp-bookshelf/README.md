# LLLLLL的书架 · 微信小程序

个人藏书统计与查询工具（工具类，数据全部打包本地，无服务器、无网络请求）。

## 导入微信开发者工具
1. 电脑安装「微信开发者工具」，用注册小程序的微信扫码登录。
2. 导入项目：选择本文件夹（miniapp-bookshelf）。
3. AppID：AppID 已填好（wxf9489a8fbafb336a），导入即可。
4. 点「编译」预览，真机调试扫码在手机看。
5. 点「上传」→ 后台「版本管理」提交审核 → 审核通过后发布。

## 更新藏书数据
网站数据更新后，重新生成 data.js 覆盖本目录 data.js，再上传新版本即可。

## 结构
- pages/overview 总览 / pages/ranking 排行榜 / pages/categories 分类 / pages/reading 阅读
- data.js 藏书数据（与网站 data.json 一致：334 行排行榜）

## 深色模式
跟随系统深色/浅色自动切换（app.json darkmode + theme.json + WXSS 媒体查询），无需手动开关。
