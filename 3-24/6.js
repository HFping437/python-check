function 统计地县总计() {
    function showMessage(msg) {
        try {
            if (typeof alert === "function") {
                alert(msg);
            }
        } catch (e) {
            // 某些 WPS 环境不支持 alert，忽略
        }
    }

    function isSpecialSettleType(settleType) {
        return settleType.indexOf("代销") !== -1 || settleType.indexOf("公司") !== -1;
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

    function toNumber(value) {
        if (value === null || value === undefined || value === "") {
            return 0;
        }
        if (typeof value === "number") {
            return value;
        }
        var s = String(value).replace(/,/g, "").trim();
        var n = parseFloat(s);
        if (isNaN(n)) {
            return 0;
        }
        return n;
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

        var requiredCols = ["货号", "地县总", "地总价合计", "县总价合计", "结款方式", "达标情况"];
        for (var k = 0; k < requiredCols.length; k++) {
            if (!headers[requiredCols[k]]) {
                throw new Error("未找到必要列：" + requiredCols[k]);
            }
        }

        var itemCol = headers["货号"];
        var typeCol = headers["地县总"];
        var landPriceCol = headers["地总价合计"];
        var countyPriceCol = headers["县总价合计"];
        var payTypeCol = headers["结款方式"];
        var reachCol = headers["达标情况"];

        var usedRange = ws.UsedRange;
        var lastRow = usedRange.Row + usedRange.Rows.Count - 1;
        var lastCol = usedRange.Column + usedRange.Columns.Count - 1;

        var landTotalCol;
        var countyTotalCol;
        var createdLandTotal = false;
        var createdCountyTotal = false;

        if (headers["地总计"]) {
            landTotalCol = headers["地总计"];
        } else {
            landTotalCol = lastCol + 1;
            setCellValue(ws, 1, landTotalCol, "地总计");
            headers["地总计"] = landTotalCol;
            lastCol = landTotalCol;
            createdLandTotal = true;
        }

        if (headers["县总计"]) {
            countyTotalCol = headers["县总计"];
        } else {
            countyTotalCol = lastCol + 1;
            setCellValue(ws, 1, countyTotalCol, "县总计");
            headers["县总计"] = countyTotalCol;
            lastCol = countyTotalCol;
            createdCountyTotal = true;
        }

        // 按货号汇总
        var itemCountMap = {};
        var landSumMap = {};
        var countySumMap = {};

        for (var row = 2; row <= lastRow; row++) {
            var itemNo = getCellText(ws, row, itemCol);
            var totalType = getCellText(ws, row, typeCol);
            var settleType = getCellText(ws, row, payTypeCol);

            if (itemNo === "") {
                continue;
            }

            if (itemCountMap[itemNo] === undefined) {
                itemCountMap[itemNo] = 0;
            }
            itemCountMap[itemNo] += 1;

            var landAmount = 0;
			var countyAmount = 0;

			// 结款方式包含“代销”或“公司”时，地总价格和县总价格都按0计算
			if (!isSpecialSettleType(settleType)) {
    			landAmount = toNumber(getCellValue(ws, row, landPriceCol));
    			countyAmount = toNumber(getCellValue(ws, row, countyPriceCol));
			}

            if (landSumMap[itemNo] === undefined) {
                landSumMap[itemNo] = 0;
            }
            if (countySumMap[itemNo] === undefined) {
                countySumMap[itemNo] = 0;
            }

            if (totalType === "A") {
                landSumMap[itemNo] += landAmount;
            } else if (totalType === "B") {
                countySumMap[itemNo] += countyAmount;
            }
        }

        // 回填结果
        var fillLandCount = 0;
        var fillCountyCount = 0;

        for (var r = 2; r <= lastRow; r++) {
            var rowItemNo = getCellText(ws, r, itemCol);
            var rowType = getCellText(ws, r, typeCol);
            var rowSettleType = getCellText(ws, r, payTypeCol);

            if (rowItemNo === "") {
                continue;
            }

            if (isSpecialSettleType(rowSettleType) && itemCountMap[rowItemNo] === 1) {
                setCellValue(ws, r, reachCol, "不达标");
            }

            if (rowType === "A") {
                setCellValue(ws, r, landTotalCol, landSumMap[rowItemNo] || 0);
                fillLandCount++;
            } else if (rowType === "B") {
                setCellValue(ws, r, countyTotalCol, countySumMap[rowItemNo] || 0);
                fillCountyCount++;
            }
        }

        var msg = "处理完成！\n";
        msg += "已填写地总计行数：" + fillLandCount + "\n";
        msg += "已填写县总计行数：" + fillCountyCount + "\n";
        msg += "共处理数据行数：" + (lastRow - 1) + "\n";

        if (createdLandTotal) {
            msg += "已自动新增“地总计”列。\n";
        }
        if (createdCountyTotal) {
            msg += "已自动新增“县总计”列。\n";
        }
        if (!createdLandTotal && !createdCountyTotal) {
            msg += "已使用原有汇总列。";
        }

        showMessage(msg);

    } catch (e) {
        showMessage("运行出错：\n" + e.message);
        throw e;
    }
}
