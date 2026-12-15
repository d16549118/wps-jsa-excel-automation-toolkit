# WPS JSA & Excel Automation Toolkit

> 实用、可直接落地的 **Excel VBA 提速/拆表/发信模块** 与 **WPS 原生 JS 宏（JSA）合并/拆表脚本**（MIT 开源免费使用）。
> 由 **智表工坊 (SmartGrid Studio)** 维护 — 专注个人职场与企业团队的 Excel 公式、VBA 宏、WPS JS 宏、腾讯文档/WPS 在线智能表格及 Google Sheets 自动化。

- **官网与案例导航**：https://sheetvba.com/
- **繁體中文專區（香港 / 台灣 / 新加坡 / 海外華人）**：https://sheetvba.com/hk-tw
- **Google Sheets 公式與 Apps Script 專頁**：https://sheetvba.com/google-sheets-automation
- **免费 Excel VBA 代码在线生成器**：https://sheetvba.com/vba-generator
- **免费 Excel 公式与 VBA 报错速查器**：https://sheetvba.com/excel-error-helper

---

## 包含模块（Modules）

| 文件路径 | 适用环境 | 核心功能 |
| :--- | :--- | :--- |
| `vba/CleanGhostRowsAndCols.bas` | Windows / Mac Microsoft Excel | 自动定位真实数据边界，安全删除几十万行「幽灵空白行/空列」与冗余格式，解决大表体积暴涨与打开卡死问题 |
| `vba/SplitSheetToWorkbooks.bas` | Windows / Mac Microsoft Excel | 使用原生 `Collection`（规避 Mac 429 报错）按指定列一键拆分为多个独立 `.xlsx`，内置非法字符清洗、去空格与自动建子目录 |
| `vba/BatchOutlookEmailAndPayslips.bas` | Windows Excel + 经典 Outlook | 批量生成带独立附件的 Outlook 邮件草稿 + 用 `.Text` 保留格式自动拼装 HTML 电子工资条草稿（支持断点续跑状态回写） |
| `wps-jsa/MergeAllSheetsJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 采用 `Value2` 内存数组一次性读写，秒级合并当前工作簿内所有同结构分表，并自动标注来源工作表名 |
| `wps-jsa/SplitSheetToWorkbooksJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 内存中 `Map` 分组一次性写出独立 `.xlsx` 工作簿，自动清洗非法文件名字符并保留首行表头样式 |

---

## 快速上手（Quick Start）

### 1. 导入 Excel VBA 模块 (`vba/*.bas`)
1. 打开目标 Excel 工作簿，按 `Alt + F11`（Mac 按 `Fn + Option + F11`）打开 VBA 编辑器；
2. 点击顶部菜单 **文件 → 导入文件**，选择对应 `.bas` 模块文件；
3. 回到工作簿按 `Alt + F8`，选择对应宏名称点击 **运行** 即可。

### 2. 运行 WPS 原生 JS 宏 (`wps-jsa/*.js`)
1. 在 WPS 表格中点击 **开发工具 → WPS 宏编辑器**（确保切换为 JS 宏模式，无需安装任何第三方 VBA 插件）；
2. 新建模块并将对应 `.js` 文件代码完整粘贴进去；
3. 按 `F5` 运行对应函数即可秒级完成批量合并或拆表。

---

## 更多技术指南与在线免费工具

- **Excel VBA 与 WPS JS 宏 / Mac 兼容怎么选**：https://sheetvba.com/wps-vs-excel-vba
- **Excel VBA 自动化定制服务详解**：https://sheetvba.com/vba-automation
- **跨境电商与英文版 Office 多币种报表方案**：https://sheetvba.com/global-crossborder-excel
- **数据脱敏开发与定制验收避坑说明**：https://sheetvba.com/faq-data-security
- **兄弟开源仓库（几百份工作簿极速合并 + 批量导出 PDF）**：https://github.com/d16549118/excel-vba-fast-merge-toolkit

---

## License

MIT License © 2026 SmartGrid Studio (https://sheetvba.com/)
