# WPS JSA & Excel Automation Toolkit

> 实用、可直接落地的 **Excel VBA 提速/两表核对/拆表/批导 PDF/按表头合并/发信模块**、**Power Query M 脚本** 与 **WPS 原生 JS 宏（JSA）脚本**（MIT 开源免费使用）。
> 由 **智表工坊 (SmartGrid Studio)** 维护 — 专注个人职场与企业团队的 Excel 公式、VBA 宏、WPS JS 宏、腾讯文档/WPS 在线智能表格及 Google Sheets 自动化。

- **官网与案例导航**：https://sheetvba.com/
- **繁體中文專區（香港 / 台灣 / 新加坡 / 海外華人）**：https://sheetvba.com/hk-tw
- **Excel 轉 PDF 防變形 5 步規範與 VBA/JSA 批導專頁**：https://sheetvba.com/excel-to-pdf-vba-jsa
- **VLOOKUP `#N/A` 4 大隱形坑排查與防錯模板專頁**：https://sheetvba.com/vlookup-na-error-fix
- **Google Sheets 公式與 Apps Script 專頁**：https://sheetvba.com/google-sheets-automation
- **免费 Excel VBA 代码在线生成器**：https://sheetvba.com/vba-generator
- **免费 Excel 公式与 VBA 报错速查器**：https://sheetvba.com/excel-error-helper

---

## 包含模块（Modules — 共 12 套工程模块）

| 文件路径 | 适用环境 | 核心功能 |
| :--- | :--- | :--- |
| `vba/CompareTwoSheetsDiff.bas` | Windows / Mac Microsoft Excel | 使用原生 `Collection` 跨平台一键核对「旧表」与「新表」差异：自动在「新表」绿标新增行、红标变动单元格，并生成独立《核对差异清单》自动计算数值差额（保护超 15 位长编号不抹零） |
| `vba/CleanGhostRowsAndCols.bas` | Windows / Mac Microsoft Excel | 自动定位真实数据边界，安全删除几十万行「幽灵空白行/空列」与冗余格式，解决大表体积暴涨与打开卡死问题 |
| `vba/SplitSheetToWorkbooks.bas` | Windows / Mac Microsoft Excel | 使用原生 `Collection`（规避 Mac 429 报错）按指定列一键拆分为多个独立 `.xlsx`，内置非法字符清洗、去空格与自动建子目录 |
| `vba/BatchOutlookEmailAndPayslips.bas` | Windows Excel + 经典 Outlook | 批量生成带独立附件的 Outlook 邮件草稿 + 用 `.Text` 保留格式自动拼装 HTML 电子工资条草稿（支持断点续跑状态回写） |
| `vba/BatchExportPDFNoDistortion.bas` | Windows / Mac Microsoft Excel | 所有可见工作表 1 页宽无变形批导 PDF（`PrintCommunication` 提速）+ 按清单循环套模板批量导出独立 PDF 并回写路径 |
| `vba/MergeWorkbooksByHeaderName.bas` | Windows Microsoft Excel | 内存数组 + 列名字典动态映射高速合并文件夹内表头顺序不一致的工作簿（自动清洗表头隐形空格/全半角符号与自动扩列） |
| `wps-jsa/MergeAllSheetsJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 采用 `Value2` 内存数组一次性读写，秒级合并当前工作簿内所有同结构分表，并自动标注来源工作表名 |
| `wps-jsa/MergeSheetsByHeaderJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 按标准化表头名称智能对齐合并表头顺序打乱/新增扩展列的多张分表，自动跳过全空行 |
| `wps-jsa/SplitSheetToWorkbooksJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 内存中 `Map` 分组一次性写出独立 `.xlsx` 工作簿，自动清洗非法文件名字符并保留首行表头样式 |
| `wps-jsa/BatchExportPDFJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 免费原生 JS 宏一键将所有可见工作表按横向 1 页宽 + 重复顶端表头批量无变形导出为 PDF |
| `wps-jsa/CompareTwoSheetsDiffJSA.js` | WPS Office 个人免费版 / 专业版（免装 VBA 插件） | 使用内存数组 + `Map` 哈希索引一键核对「旧表」与「新表」差异：自动绿标新增行、红标变动格，并生成独立《核对差异清单》自动计算差额（保护超 15 位长编号不抹零） |
| `power-query/MergeMismatchedHeaders.pq` | Excel 2016+ / Office 365 Power Query | 读取文件夹内所有 `.xlsx`，自动清洗表头空格与全半角括号，按标准化列名无损追加合并 |

---

## 快速上手（Quick Start）

### 1. 导入 Excel VBA 模块 (`vba/*.bas`)
1. 打开目标 Excel 工作簿，按 `Alt + F11`（Mac 按 `Fn + Option + F11`）打开 VBA 编辑器；
2. 点击顶部菜单 **文件 → 导入文件**，选择对应 `.bas` 模块文件；
3. 回到工作簿按 `Alt + F8`，选择对应宏名称点击 **运行** 即可。

### 2. 运行 WPS 原生 JS 宏 (`wps-jsa/*.js`)
1. 在 WPS 表格中点击 **开发工具 → WPS 宏编辑器**（确保切换为 JS 宏模式，无需安装任何第三方 VBA 插件）；
2. 新建模块并将对应 `.js` 文件代码完整粘贴进去；
3. 按 `F5` 运行对应函数即可秒级完成批量合并、拆表或导出 PDF。

### 3. 导入 Power Query M 脚本 (`power-query/*.pq`)
1. 在 Excel 顶部点击 **数据 → 获取数据 → 从其他源 → 空查询**；
2. 点击 **高级编辑器**，将 `MergeMismatchedHeaders.pq` 内容粘贴进去并替换文件夹路径即可。

---

## 更多技术指南与在线免费工具

- **Excel 转 PDF 防切列变形 5 步锁死 + 双端批导源码**：https://sheetvba.com/excel-to-pdf-vba-jsa
- **VLOOKUP `#N/A` 4 个隐形坑排查与防翻车模板**：https://sheetvba.com/vlookup-na-error-fix
- **Excel VBA 与 WPS JS 宏 / Mac 兼容怎么选**：https://sheetvba.com/wps-vs-excel-vba
- **Excel VBA 自动化定制服务详解**：https://sheetvba.com/vba-automation
- **跨境电商与英文版 Office 多币种报表方案**：https://sheetvba.com/global-crossborder-excel
- **数据脱敏开发与定制验收避坑说明**：https://sheetvba.com/faq-data-security
- **兄弟开源仓库（几百份工作簿极速合并 + 批量导出 PDF）**：https://github.com/d16549118/excel-vba-fast-merge-toolkit

---

## License

MIT License © 2026 SmartGrid Studio (https://sheetvba.com/)
