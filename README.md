# Excel 表格格式扩展器 (Excel Format Extension)

为 Eagle 提供原生的 Excel（.xlsx/.xls/.xlsm/.csv/.ods）缩略图渲染与多工作表交互预览，纯本地离线解析，无需安装 Office 或 WPS。

## 支持格式

`.xlsx` · `.xls` · `.xlsm` · `.xlsb` · `.csv` · `.ods`

## 核心特性

- **原生离线缩略图**：基于 SheetJS + Canvas 2D 本地渲染，无需安装 Microsoft Office 或 WPS，自动兼容 UTF-8 与 Windows GBK/GB18030 中文 CSV。
- **多工作表交互预览**：支持工作表切换、单元格关键词高亮与「仅看匹配行」筛选、首行表头开关、公式栏检查、真实字号缩放（不破坏冻结表头）、一键复制单元格及导出 CSV。
- **完整中英双语 & 六大主题自适应**：严格声明 `fallbackLanguage` 与 `languages`，预览界面随 Eagle 宿主语言和六大官方主题自动切换。
- **跨平台零原生依赖**：`platform: "all"`、`arch: "all"`，同时兼容 macOS (Apple Silicon / Intel) 与 Windows。

## 本地开发与试装步骤

1. 在插件根目录安装纯生产依赖并自动清理冗余打包产物：
   ```bash
   npm run prepare-dist
   ```
   > 如需升级至 SheetJS 官方最新版（避免 npm 旧版 `0.18.5` 的安全提醒），可将 `package.json` 中的 `xlsx` 替换为官方发行包地址 `https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz` 后再执行 `npm run prepare-dist`。
2. 打开 **Eagle 4.0+** 客户端：
   - 菜单栏点击「插件」→「开发者选项」→「导入本地插件项目」
   - 选择包含 `manifest.json` 的插件根目录
3. 拖入真实 `.xlsx` / `.xls` / `.csv` 文件验证缩略图与双击/空格预览。

## GitHub 托管与 Eagle 插件中心发布

1. **推送到 GitHub（推荐）**：仓库中已包含 `.gitignore`，自动排除 `node_modules/` 与 `*.eagleplugin`；公开源码可填写到插件中心「主页/仓库」栏以提升审核通过率。
2. **打包 `.eagleplugin`**：确保本地已执行 `npm run prepare-dist`，然后在 Eagle 菜单点击「插件」→「开发者选项」→「打包插件」（根目录直接包含 `manifest.json`）。
3. **提交审核**：前往 Eagle 插件中心提交 `.eagleplugin`、`logo.png`（512×512）及 3–5 张不同主题的 1280×800 实机截图。

---
Version 1.0.0 · Author: zenos-666 · https://github.com/zenos-666/eagle-excel-format-extension
