# LLLLLL的书架

藏书统计页：总览、书籍排行榜、分类明细、阅读记录。

## 文件说明

- `index.html` — 页面结构与样式
- `app.js` — 页面交互与数据渲染（排行榜筛选/排序/搜索、页签切换）
- `data.json` — 页面数据，由脚本预先生成，页面只读这一个文件
- `书.xlsx` / `排名.csv` — 藏书数据源（平时只改这两个）
- `tools/build-data.py` — 把数据源转成 `data.json` 的脚本
- `tools/mapping.json` — Excel 单元格与页面元素的对应表

## 更新藏书数据

1. 修改 `书.xlsx` / `排名.csv`
2. 在仓库根目录运行一条命令重新生成数据：

   ```
   python3 tools/build-data.py
   ```

   （首次运行需安装依赖：`pip install openpyxl`）
3. 把 `书.xlsx`、`排名.csv`、`data.json` 一起提交。

脚本会对取不到值的单元格打印警告；如果在 Excel 里增删行导致数据错位，
调整 `tools/mapping.json` 里对应的单元格地址后重新运行即可。


## 阅读记录（2025–2027）

- `reading-records.json` 是年度阅读记录唯一维护源，包含书名、页数、字数、阅读区间、完成状态及年度统计。
- 修改阅读记录后运行 `python3 tools/build-data.py`，会将阅读记录覆盖进 `data.json`；`排名.csv` 中的「是否已读」列用于排行榜已读标签。
- 电脑端与网页手机端共用 `index.html + data.json`；独立微信书架端由 `miniapp-bookshelf/data.js` 提供同一份生成数据。主小程序 `family-life/modules/books/data.js` 同步维护相同记录。
- `书.xlsx` 继续作为藏书统计与其他表格数据源；阅读记录以 `reading-records.json` 为准，避免旧工作簿缓存覆盖新版年度记录。
