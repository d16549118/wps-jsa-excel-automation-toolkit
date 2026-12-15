/**
 * SmartGrid Studio (https://sheetvba.com/) - MIT License
 * WPS JS Macro (JSA): Split active worksheet by column into separate .xlsx files.
 * Works natively in WPS Free Edition without any third-party VBA plugins.
 */
function SplitSheetToWorkbooksJSA() {
  const SPLIT_COL = 1; // 1 = Column A, 2 = Column B, adjust as needed
  const wbSrc = ThisWorkbook;
  const wsSrc = ActiveSheet;

  if (!wbSrc.Path) {
    alert("请先将当前总表保存到本地文件夹，再运行 JS 宏。");
    return;
  }

  const used = wsSrc.UsedRange;
  const vals = used.Value2;
  if (!Array.isArray(vals) || vals.length < 2) {
    alert("未检测到可拆分的数据行。");
    return;
  }

  const headers = vals[0];
  const colCount = headers.length;
  const groups = new Map();

  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const rawKey = row[SPLIT_COL - 1];
    if (rawKey === null || rawKey === undefined) continue;
    const key = String(rawKey).trim();
    if (!key) continue;

    if (!groups.has(key)) {
      groups.set(key, [headers]);
    }
    groups.get(key).push(row);
  }

  if (groups.size === 0) {
    alert("拆分列无有效数据。");
    return;
  }

  const sep = wbSrc.Path.includes("\\") ? "\\" : "/";
  let count = 0;

  Application.ScreenUpdating = false;
  Application.DisplayAlerts = false;

  try {
    for (const [key, rows] of groups.entries()) {
      const safeName = sanitizeFileNameJSA(key);
      const wbNew = Workbooks.Add();
      const wsNew = wbNew.Worksheets.Item(1);

      wsNew.Range(wsNew.Cells(1, 1), wsNew.Cells(rows.length, colCount)).Value2 = rows;

      wsSrc.Rows.Item(1).Copy();
      wsNew.Rows.Item(1).PasteSpecial(-4122); // xlPasteFormats
      wsNew.Columns.AutoFit();

      const fullPath = wbSrc.Path + sep + safeName + ".xlsx";
      wbNew.SaveAs(fullPath, 51); // 51 = xlOpenXMLWorkbook (.xlsx)
      wbNew.Close(false);
      count++;
    }
    alert("WPS JS 宏拆表完成！共生成 " + count + " 个独立 .xlsx 文件，保存在原表同目录。");
  } catch (err) {
    alert("拆表中断：" + err.message);
  } finally {
    Application.CutCopyMode = false;
    Application.DisplayAlerts = true;
    Application.ScreenUpdating = true;
  }
}

function sanitizeFileNameJSA(name) {
  let clean = String(name).replace(/[\\/:*?"<>|\r\n]/g, "_").trim();
  if (!clean) clean = "未命名";
  if (clean.length > 80) clean = clean.slice(0, 80);
  return clean;
}
