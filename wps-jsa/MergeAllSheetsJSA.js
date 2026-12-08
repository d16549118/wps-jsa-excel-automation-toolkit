/**
 * SmartGrid Studio (https://sheetvba.com/) - MIT License
 * WPS Native JS Macro (JSA): MergeAllSheetsJSA
 *
 * Purpose:
 *   Merge all data worksheets in the active WPS workbook into a single summary sheet
 *   using in-memory Value2 arrays (fast, zero VBA plugin required).
 */
function MergeAllSheetsJSA() {
  const wb = ThisWorkbook;
  const targetName = "汇总总表";
  let wsTarget = null;

  try {
    wsTarget = wb.Worksheets.Item(targetName);
    wsTarget.Cells.Clear();
  } catch (e) {
    wsTarget = wb.Worksheets.Add();
    wsTarget.Name = targetName;
  }

  const output = [];
  let headerAdded = false;

  for (let i = 1; i <= wb.Worksheets.Count; i++) {
    const ws = wb.Worksheets.Item(i);
    if (ws.Name === targetName) continue;

    const used = ws.UsedRange;
    const vals = used.Value2;
    if (!Array.isArray(vals) || vals.length < 2) continue;

    if (!headerAdded) {
      output.push(["来源工作表", ...vals[0]]);
      headerAdded = true;
    }

    for (let r = 1; r < vals.length; r++) {
      const row = vals[r];
      const hasData = row.some(
        (cell) => cell !== null && cell !== undefined && String(cell).trim() !== ""
      );
      if (hasData) {
        output.push([ws.Name, ...row]);
      }
    }
  }

  if (output.length > 0) {
    const rowCount = output.length;
    const colCount = output[0].length;
    wsTarget.Range(wsTarget.Cells(1, 1), wsTarget.Cells(rowCount, colCount)).Value2 = output;
    wsTarget.Columns.AutoFit();
    alert("合并完成：共汇总 " + (rowCount - 1) + " 行有效数据至「" + targetName + "」。");
  } else {
    alert("未检测到可合并的数据行，请确认源工作表至少包含表头与 1 行数据。");
  }
}
