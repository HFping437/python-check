function 不达标填写运费业务承担() {
    function showMessage(msg) {
        try {
            if (typeof alert === "function") {
                alert(msg);
            }
        } catch (e) {
            // 某些 WPS 环境不支持 alert，忽略
        }
    }

    function colToLetter(col) {
        var letter = "";
        while (col > 0) {
            var mod = (col - 1) % 26;
            letter = String.fromCharCode(65 + mod) + letter;
            col = Math.floor((col - 1) / 26);
        }
        return letter;
    }

    function cellAddress(row, col) {
        return colToLetter(col) + row;
    }

    function getCellText(sheet, row, col) {
        var addr = cellAddress(row, col);
        var v = sheet.Range(addr).Text;
        if (v === null || v === undefined) return "";
        return String(v).trim();
    }

    function setCellValue(sheet, row, col, value) {
        var addr = cellAddress(row, col);
        sheet.Range(addr).Value2 = value;
    }

    function getHeaders(sheet) {
        var usedRange = sheet.UsedRange;
        var lastCol = usedRange.Column + usedRange.Columns.Count - 1;
        var headers = {};

        for (var col = 1; col <= lastCol; col++) {
            var headerValue = getCellText(sheet, 1, col);
            if (headerValue !== "") {
                headers[headerValue] = col;
            }
        }

        return headers;
    }

    try {
        var wb = Application.ActiveWorkbook;
        if (!wb) {
            throw new Error("未找到当前工作簿，请先打开文件。");
        }

        var sheetName = "Sheet1";
        var ws = null;

        for (var i = 1; i <= wb.Sheets.Count; i++) {
            var s = wb.Sheets(i);
            if (s.Name === sheetName) {
                ws = s;
                break;
            }
        }

        if (!ws) {
            throw new Error("未找到页签：" + sheetName);
        }

        var headers = getHeaders(ws);

        if (!headers["达标情况"]) {
            throw new Error("未找到必要列：达标情况");
        }

        if (!headers["操作员"]) {
            throw new Error("未找到必要列：操作员");
        }

        if (!headers["货号"]) {
            throw new Error("未找到必要列：货号");
        }

        var statusCol = headers["达标情况"];
        var operatorCol = headers["操作员"];
        var skuCol = headers["货号"];

        // 优先按表头找“银行”，找不到则默认 X 列
        var bankCol;
        if (headers["银行"]) {
            bankCol = headers["银行"];
        } else {
            bankCol = 24; // X列
        }

        var usedRange = ws.UsedRange;
        var lastRow = usedRange.Row + usedRange.Rows.Count - 1;
        var lastCol = usedRange.Column + usedRange.Columns.Count - 1;

        var businessBearCol;
        var createdBusinessBearCol = false;

        // 查找或新增“运费业务承担”列
        if (headers["运费业务承担"]) {
            businessBearCol = headers["运费业务承担"];
        } else {
            businessBearCol = lastCol + 1;
            setCellValue(ws, 1, businessBearCol, "运费业务承担");
            createdBusinessBearCol = true;
        }

        var handledCount = 0;
        var specialCount = 0;
        var skipBankCount = 0;
        var skipOtherCount = 0;
        var handledGroupCount = 0;
        var groups = {};

        for (var row = 2; row <= lastRow; row++) {
            var statusText = getCellText(ws, row, statusCol);
            var operatorText = getCellText(ws, row, operatorCol);
            var bankText = getCellText(ws, row, bankCol);
            var skuText = getCellText(ws, row, skuCol);

            // 银行为“原返”或“合件”不处理
            if (bankText === "原返" || bankText === "合件") {
                skipBankCount++;
                continue;
            }

            var groupKey = skuText !== "" ? skuText : "__EMPTY_SKU_ROW_" + row;
            if (!groups[groupKey]) {
                groups[groupKey] = { topRow: row, value: 0, hasUnqualified: false };
            }

            if (groups[groupKey].topRow > row) {
                groups[groupKey].topRow = row;
            }

            if (statusText === "不达标") {
                handledCount++;
                groups[groupKey].hasUnqualified = true;
                var v = operatorText === "山东中盈" ? 5 : 8;
                if (v > groups[groupKey].value) {
                    groups[groupKey].value = v;
                }
            } else {
                skipOtherCount++;
            }
        }

        for (var key in groups) {
            if (!groups.hasOwnProperty(key)) continue;
            var g = groups[key];
            if (!g.hasUnqualified) continue;
            setCellValue(ws, g.topRow, businessBearCol, g.value);
            handledGroupCount++;
            if (g.value === 5) specialCount++;
        }

        for (var row2 = 2; row2 <= lastRow; row2++) {
            var bankText2 = getCellText(ws, row2, bankCol);
            if (bankText2 === "原返" || bankText2 === "合件") continue;

            var skuText2 = getCellText(ws, row2, skuCol);
            var groupKey2 = skuText2 !== "" ? skuText2 : "__EMPTY_SKU_ROW_" + row2;
            var g2 = groups[groupKey2];
            if (!g2 || !g2.hasUnqualified) continue;
            if (row2 === g2.topRow) continue;

            var existing = getCellText(ws, row2, businessBearCol);
            if (existing === "5" || existing === "8") {
                setCellValue(ws, row2, businessBearCol, "");
            }
        }

        var msg = "处理完成！\n";
        msg += "按货号分组写入行数：" + handledGroupCount + "\n";
        msg += "不达标明细行数：" + handledCount + "\n";
        msg += "其中仅山东中盈(组内全部为山东中盈则按5元)组数：" + specialCount + "\n";
        msg += "因银行为原返/合件跳过行数：" + skipBankCount + "\n";
        msg += "其他未处理行数：" + skipOtherCount + "\n";

        if (createdBusinessBearCol) {
            msg += "已自动新增“运费业务承担”列。";
        } else {
            msg += "已使用原有“运费业务承担”列。";
        }

        showMessage(msg);

    } catch (e) {
        showMessage("运行出错：\n" + e.message);
        throw e;
    }
}
