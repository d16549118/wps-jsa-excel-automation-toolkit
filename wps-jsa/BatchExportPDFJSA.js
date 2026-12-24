/**
 * WPS 表格原生 JS 宏（JSA）：批量将所有可见工作表按 1 页宽无变形导出为 PDF
 * 维护者：智表工坊 (https://sheetvba.com/excel-to-pdf-vba-jsa)
 * 开源协议：MIT
 */
function batchExportAllSheetsToPDF() {
    var wb = ThisWorkbook;
    var wbPath = wb.Path;
    if (!wbPath) {
        MsgBox("请先将当前工作簿保存到本地文件夹后再运行。");
        return;
    }

    var sep = wbPath.indexOf("/") !== -1 ? "/" : "\\";
    var outDir = wbPath + sep + "PDF导出_JSA" + sep;

    if (Dir(outDir, 16) === "") {
        MkDir(outDir);
    }

    Application.ScreenUpdating = false;
    Application.DisplayAlerts = false;

    var okCount = 0;
    var skipCount = 0;

    try {
        var sheetCount = wb.Worksheets.Count;
        for (var i = 1; i <= sheetCount; i++) {
            var ws = wb.Worksheets.Item(i);
            if (ws.Visible !== -1 || Application.WorksheetFunction.CountA(ws.Cells) === 0) {
                skipCount++;
                continue;
            }

            var ps = ws.PageSetup;
            ps.Orientation = 2;          // 2 = xlLandscape 横向（1 = 纵向）
            ps.PaperSize = 9;            // 9 = xlPaperA4
            ps.Zoom = false;             // 必须先关闭 Zoom，FitToPagesWide 才生效
            ps.FitToPagesWide = 1;       // 宽度锁死 1 页
            ps.FitToPagesTall = false;   // 高度自动分页
            ps.CenterHorizontally = true;
            ps.PrintTitleRows = "$1:$1"; // 第 1 行作为每页顶端重复表头

            var safeName = ws.Name.replace(/[\\/:*?"<>|]/g, "_").trim() || ("Sheet_" + i);
            var pdfPath = outDir + safeName + ".pdf";

            ws.ExportAsFixedFormat(0, pdfPath, 0, true, false, undefined, undefined, false);
            okCount++;
        }
        MsgBox("JSA 批量导出完成！成功生成 " + okCount + " 份 PDF（跳过隐藏/空表 " + skipCount + " 张）。\n保存位置：" + outDir);
    } catch (e) {
        MsgBox("导出异常：" + (e.message || e));
    } finally {
        Application.DisplayAlerts = true;
        Application.ScreenUpdating = true;
    }
}
