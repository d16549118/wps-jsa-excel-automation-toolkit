/**
 * WPS 表格原生 JS 宏（JSA）：按表头名称自动对齐合并当前工作簿中所有分表
 * 特点：自动免疫列序打乱、新增扩展列、表头隐形空格与全半角括号差异
 * 维护者：智表工坊 (https://sheetvba.com/)
 * 开源协议：MIT
 */
function mergeAllSheetsByHeaderJSA() {
    var wb = ThisWorkbook;
    var outSheetName = "汇总结果";
    var colIndexMap = { "来源工作表": 0 };
    var headerList = ["来源工作表"];
    var mergedRows = [];
    var sheetProcessed = 0;

    function normalizeHeader(str) {
        if (str === null || str === undefined) return "";
        return String(str)
            .replace(/[\r\n\u00A0\s]+/g, "")
            .replace(/（/g, "(")
            .replace(/）/g, ")");
    }

    Application.ScreenUpdating = false;
    Application.DisplayAlerts = false;

    try {
        var count = wb.Worksheets.Count;
        for (var i = 1; i <= count; i++) {
            var ws = wb.Worksheets.Item(i);
            if (ws.Name === outSheetName || ws.Visible !== -1) continue;

            var used = ws.UsedRange;
            var values = used.Value2;
            if (!values || !Array.isArray(values) || values.length < 2) continue;

            var firstRow = values[0];
            var localToGlobal = {};
            for (var c = 0; c < firstRow.length; c++) {
                var h = normalizeHeader(firstRow[c]);
                if (!h) continue;
                if (colIndexMap[h] === undefined) {
                    colIndexMap[h] = headerList.length;
                    headerList.push(h);
                }
                localToGlobal[c] = colIndexMap[h];
            }

            for (var r = 1; r < values.length; r++) {
                var row = values[r];
                var hasData = false;
                for (var k = 0; k < row.length; k++) {
                    if (row[k] !== null && row[k] !== undefined && String(row[k]).trim() !== "") {
                        hasData = true;
                        break;
                    }
                }
                if (!hasData) continue;

                var mappedRow = [];
                mappedRow[0] = ws.Name;
                for (var cIdx in localToGlobal) {
                    mappedRow[localToGlobal[cIdx]] = row[Number(cIdx)];
                }
                mergedRows.push(mappedRow);
            }
            sheetProcessed++;
        }

        if (mergedRows.length === 0) {
            MsgBox("未找到可合并的有效数据行。");
            return;
        }

        var totalCols = headerList.length;
        var out2D = [headerList];
        for (var m = 0; m < mergedRows.length; m++) {
            var fullRow = new Array(totalCols);
            for (var n = 0; n < totalCols; n++) {
                fullRow[n] = mergedRows[m][n] === undefined ? "" : mergedRows[m][n];
            }
            out2D.push(fullRow);
        }

        var wsOut = null;
        try {
            wsOut = wb.Worksheets.Item(outSheetName);
            wsOut.Cells.Clear();
        } catch (err) {
            wsOut = wb.Worksheets.Add(undefined, wb.Worksheets.Item(wb.Worksheets.Count));
            wsOut.Name = outSheetName;
        }

        wsOut.Range("A1").Resize(out2D.length, totalCols).Value2 = out2D;
        wsOut.Rows.Item(1).Font.Bold = true;
        wsOut.Columns.AutoFit();

        MsgBox("JSA 按列名智能合并完成！共合并 " + sheetProcessed + " 张表、" + mergedRows.length + " 行、" + totalCols + " 列。");
    } catch (e) {
        MsgBox("合并过程异常：" + (e.message || e));
    } finally {
        Application.DisplayAlerts = true;
        Application.ScreenUpdating = true;
    }
}
