function 原返合件达标情况() {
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

    function getCellValue(sheet, row, col) {
        var addr = cellAddress(row, col);
        return sheet.Range(addr).Value2;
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

        // 优先按表头找“银行”列；找不到则按 X 列处理
        var bankCol;
        if (headers["银行"]) {
            bankCol = headers["银行"];
        } else {
            bankCol = 24; // X列
        }

        if (!headers["运费合计"]) {
            throw new Error("未找到必要列：运费合计");
        }

        if (!headers["货号"]) {
            throw new Error("未找到必要列：货号");
        }

        var freightTotalCol = headers["运费合计"];
        var skuCol = headers["货号"];

        var usedRange = ws.UsedRange;
        var lastRow = usedRange.Row + usedRange.Rows.Count - 1;
        var lastCol = usedRange.Column + usedRange.Columns.Count - 1;

        var statusCol;
        var businessBearCol;
        var createdStatusCol = false;
        var createdBusinessBearCol = false;

        // 查找或新增“达标情况”列
        if (headers["达标情况"]) {
            statusCol = headers["达标情况"];
        } else {
            statusCol = lastCol + 1;
            setCellValue(ws, 1, statusCol, "达标情况");
            headers["达标情况"] = statusCol;
            lastCol = statusCol;
            createdStatusCol = true;
        }

        // 查找或新增“运费业务承担”列
        if (headers["运费业务承担"]) {
            businessBearCol = headers["运费业务承担"];
        } else {
            businessBearCol = lastCol + 1;
            setCellValue(ws, 1, businessBearCol, "运费业务承担");
            headers["运费业务承担"] = businessBearCol;
            lastCol = businessBearCol;
            createdBusinessBearCol = true;
        }

        var matchCount = 0;
        var skipCount = 0;
        var handledGroupCount = 0;
        var groups = {};

        for (var row = 2; row <= lastRow; row++) {
            var bankText = getCellText(ws, row, bankCol);
            var freightTotalValue = getCellValue(ws, row, freightTotalCol);
            var skuText = getCellText(ws, row, skuCol);

            var groupKey = skuText !== "" ? skuText : "__EMPTY_SKU_ROW_" + row;
            if (!groups[groupKey]) {
                groups[groupKey] = { topRow: row, sumFreight: 0, hasMatch: false };
            }

            if (groups[groupKey].topRow > row) {
                groups[groupKey].topRow = row;
            }

            if (bankText === "原返" || bankText === "合件") {
                setCellValue(ws, row, statusCol, "不达标");
                matchCount++;
                groups[groupKey].hasMatch = true;
                var n = Number(freightTotalValue);
                if (isNaN(n)) n = 0;
                groups[groupKey].sumFreight += n;
            } else {
                skipCount++;
            }
        }

        for (var key in groups) {
            if (!groups.hasOwnProperty(key)) continue;
            var g = groups[key];
            if (!g.hasMatch) continue;
            setCellValue(ws, g.topRow, businessBearCol, g.sumFreight);
            handledGroupCount++;
        }

        for (var row2 = 2; row2 <= lastRow; row2++) {
            var bankText2 = getCellText(ws, row2, bankCol);
            if (!(bankText2 === "原返" || bankText2 === "合件")) continue;

            var skuText2 = getCellText(ws, row2, skuCol);
            var groupKey2 = skuText2 !== "" ? skuText2 : "__EMPTY_SKU_ROW_" + row2;
            var g2 = groups[groupKey2];
            if (!g2 || !g2.hasMatch) continue;
            if (row2 === g2.topRow) continue;

            setCellValue(ws, row2, businessBearCol, "");
        }

        var msg = "处理完成！\n";
        msg += "命中规则行数：" + matchCount + "\n";
        msg += "按货号分组写入行数：" + handledGroupCount + "\n";
        msg += "未命中规则行数：" + skipCount + "\n";

        if (createdStatusCol) {
            msg += "已自动新增“达标情况”列。\n";
        } else {
            msg += "已使用原有“达标情况”列。\n";
        }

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
