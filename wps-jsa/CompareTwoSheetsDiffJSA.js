/**
 * WPS 表格原生 JS 宏（JSA）：两表一键核对找差异小工具
 * 功能：自动对比「旧表」与「新表」——在新表上绿标新增行、红标变动单元格，
 *       并生成独立工作表《核对差异清单》（含新增/缺失/变动类型、旧值、新值、自动数值差额，锁定长编号不抹零）。
 * 适用环境：WPS Office 个人免费版 / 专业版（免装任何 VBA 插件，开发工具 -> 切换到 JS 环境直接运行）
 * 维护者：智表工坊 (https://sheetvba.com/)
 * 开源协议：MIT
 */
function compareOldAndNewSheetsJSA() {
    var wb = ThisWorkbook;
    var wsOld = null;
    var wsNew = null;

    try {
        wsOld = wb.Worksheets.Item("旧表");
        wsNew = wb.Worksheets.Item("新表");
    } catch (err) {
        MsgBox("请先确保当前工作簿中包含名为【旧表】和【新表】的两张工作表（第 1 行为表头，A 列为唯一编号/主键）。");
        return;
    }

    function normalizeKey(v) {
        if (v === null || v === undefined) return "";
        return String(v).replace(/[\u00A0\s]+/g, " ").trim();
    }

    function normalizeCell(v) {
        if (v === null || v === undefined) return "";
        return String(v).trim();
    }

    function formatCell(v) {
        if (v === null || v === undefined) return "";
        return String(v);
    }

    function calcDelta(vOld, vNew) {
        if (vOld === null || vOld === undefined || vOld === "" ||
            vNew === null || vNew === undefined || vNew === "") {
            return "-";
        }
        var nOld = Number(vOld);
        var nNew = Number(vNew);
        if (!isNaN(nOld) && !isNaN(nNew) && typeof vOld !== "boolean" && typeof vNew !== "boolean") {
            return Math.round((nNew - nOld) * 10000) / 10000;
        }
        return "-";
    }

    // BGR 颜色值（WPS / Excel COM Interior.Color 采用 BGR 顺序：R + G*256 + B*65536）
    var COLOR_GREEN_BG = 226 + 245 * 256 + 233 * 65536; // RGB(226, 245, 233) 浅绿新增行
    var COLOR_RED_BG = 254 + 226 * 256 + 226 * 65536;   // RGB(254, 226, 226) 浅红变动格
    var COLOR_HEADER_BG = 24 + 92 * 256 + 55 * 65536;   // RGB(24, 92, 55)    深绿表头
    var COLOR_WHITE = 255 + 255 * 256 + 255 * 65536;

    var t0 = Date.now();
    Application.ScreenUpdating = false;
    Application.DisplayAlerts = false;

    try {
        var oldValues = wsOld.UsedRange.Value2;
        var newValues = wsNew.UsedRange.Value2;

        if (!oldValues || !Array.isArray(oldValues) || oldValues.length < 2 ||
            !newValues || !Array.isArray(newValues) || newValues.length < 2) {
            MsgBox("【旧表】或【新表】缺少明细行（至少需要第 1 行表头 + 第 2 行数据）。");
            return;
        }

        var oldStartRow = wsOld.UsedRange.Row;
        var newStartRow = wsNew.UsedRange.Row;
        var newStartCol = wsNew.UsedRange.Column;
        var maxCol = Math.max(oldValues[0].length, newValues[0].length);

        // 清除「新表」上次核对底色
        wsNew.Range(
            wsNew.Cells.Item(newStartRow + 1, newStartCol),
            wsNew.Cells.Item(newStartRow + newValues.length - 1, newStartCol + maxCol - 1)
        ).Interior.ColorIndex = -4142; // xlNone

        // 1. 建立【唯一编号 -> 数组行下标】哈希索引（O(1) 查找）
        var oldMap = new Map();
        var newMap = new Map();

        for (var r = 1; r < oldValues.length; r++) {
            var kOld = normalizeKey(oldValues[r][0]);
            if (kOld && !oldMap.has(kOld)) {
                oldMap.set(kOld, r);
            }
        }
        for (var r2 = 1; r2 < newValues.length; r2++) {
            var kNew = normalizeKey(newValues[r2][0]);
            if (kNew && !newMap.has(kNew)) {
                newMap.set(kNew, r2);
            }
        }

        var diffRows = [];
        var cntAdded = 0;
        var cntDeleted = 0;
        var cntChanged = 0;

        // 2. 正向扫描「新表」：揪出【新增记录】与【字段变动】
        for (var i = 1; i < newValues.length; i++) {
            var keyStr = normalizeKey(newValues[i][0]);
            if (!keyStr) continue;

            var sheetRow = newStartRow + i;
            if (!oldMap.has(keyStr)) {
                wsNew.Range(
                    wsNew.Cells.Item(sheetRow, newStartCol),
                    wsNew.Cells.Item(sheetRow, newStartCol + maxCol - 1)
                ).Interior.Color = COLOR_GREEN_BG;

                diffRows.push(["新增记录", keyStr, "整行新增", "-", formatCell(newValues[i][1]), "-"]);
                cntAdded++;
            } else {
                var oldIdx = oldMap.get(keyStr);
                for (var c = 1; c < maxCol; c++) {
                    var vOld = oldValues[oldIdx][c];
                    var vNew = newValues[i][c];
                    if (normalizeCell(vOld) !== normalizeCell(vNew)) {
                        wsNew.Cells.Item(sheetRow, newStartCol + c).Interior.Color = COLOR_RED_BG;
                        var colTitle = formatCell(newValues[0][c]) || ("第" + (c + 1) + "列");
                        diffRows.push([
                            "字段变动",
                            keyStr,
                            colTitle,
                            normalizeCell(vOld),
                            normalizeCell(vNew),
                            calcDelta(vOld, vNew)
                        ]);
                        cntChanged++;
                    }
                }
            }
        }

        // 3. 反向扫描「旧表」：揪出【缺失/已删记录】
        for (var j = 1; j < oldValues.length; j++) {
            var oldKey = normalizeKey(oldValues[j][0]);
            if (oldKey && !newMap.has(oldKey)) {
                diffRows.push(["缺失/已删", oldKey, "新表未找到", formatCell(oldValues[j][1]), "-", "-"]);
                cntDeleted++;
            }
        }

        // 4. 输出独立工作表《核对差异清单》
        var outName = "核对差异清单";
        var wsDiff = null;
        try {
            wsDiff = wb.Worksheets.Item(outName);
            wsDiff.Cells.Clear();
        } catch (e) {
            wsDiff = wb.Worksheets.Add(undefined, wb.Worksheets.Item(wb.Worksheets.Count));
            wsDiff.Name = outName;
        }

        var header = [["差异类型", "唯一编号(主键)", "差异字段", "旧表值", "新表值", "数值差额(新-旧)"]];
        wsDiff.Range("A1:F1").Value2 = header;
        var hdRng = wsDiff.Range("A1:F1");
        hdRng.Font.Bold = true;
        hdRng.Font.Color = COLOR_WHITE;
        hdRng.Interior.Color = COLOR_HEADER_BG;

        if (diffRows.length > 0) {
            wsDiff.Columns.Item("B").NumberFormat = "@"; // 保护超 15 位长单号不抹零
            wsDiff.Range("A2").Resize(diffRows.length, 6).Value2 = diffRows;
        } else {
            wsDiff.Range("A2").Value2 = "两张表核对完全一致，未发现任何差异！";
        }

        wsDiff.Columns.Item("A:F").AutoFit();
        wsDiff.Activate();

        var sec = ((Date.now() - t0) / 1000).toFixed(2);
        MsgBox(
            "JSA 两表核对完成（耗时 " + sec + " 秒）！\n" +
            "• 新增记录：" + cntAdded + " 条（新表已标绿）\n" +
            "• 缺失/已删：" + cntDeleted + " 条\n" +
            "• 字段变动：" + cntChanged + " 处（新表已标红）"
        );
    } catch (ex) {
        MsgBox("核对过程出现异常：" + (ex.message || ex));
    } finally {
        Application.DisplayAlerts = true;
        Application.ScreenUpdating = true;
    }
}
