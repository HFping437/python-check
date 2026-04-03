function 京东2业务承担() {
    function showMessage(msg) {
        try {
            if (typeof alert === "function") {
                alert(msg);
            }
        } catch (e) {
            // 某些 WPS 环境不支持 alert，忽略提示异常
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

    function toNumber(value) {
        if (value === null || value === undefined || value === "") {
            return null;
        }

        if (typeof value === "number") {
            return value;
        }

        var s = String(value).replace(/,/g, "").trim();
        if (s === "") {
            return null;
        }

        var n = parseFloat(s);
        if (isNaN(n)) {
            return null;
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

        var dataSheetName = "Sheet1";
        var standardSheetName = "京东2业务承担标准";

        var dataSheet = null;
        var standardSheet = null;

        for (var i = 1; i <= wb.Sheets.Count; i++) {
            var s = wb.Sheets(i);
            if (s.Name === dataSheetName) {
                dataSheet = s;
            }
            if (s.Name === standardSheetName) {
                standardSheet = s;
            }
        }

        if (!dataSheet) {
            throw new Error("未找到页签：" + dataSheetName);
        }

        if (!standardSheet) {
            throw new Error("未找到页签：" + standardSheetName);
        }

        // 主表表头
        var dataHeaders = getHeaders(dataSheet);
        var requiredDataCols = ["货站", "达标情况", "重量合计", "省区", "运费合计", "货号"];

        for (var k = 0; k < requiredDataCols.length; k++) {
            if (!dataHeaders[requiredDataCols[k]]) {
                throw new Error("主表中未找到必要列：" + requiredDataCols[k]);
            }
        }

        var stationCol = dataHeaders["货站"];
        var statusCol = dataHeaders["达标情况"];
        var weightCol = dataHeaders["重量合计"];
        var regionCol = dataHeaders["省区"];
        var freightTotalCol = dataHeaders["运费合计"];
        var skuCol = dataHeaders["货号"];

        // 查找或新增“运费业务承担”列
        var dataUsedRange = dataSheet.UsedRange;
        var dataLastRow = dataUsedRange.Row + dataUsedRange.Rows.Count - 1;
        var dataLastCol = dataUsedRange.Column + dataUsedRange.Columns.Count - 1;

        var businessBearCol;
        var createdBusinessBearCol = false;

        if (dataHeaders["运费业务承担"]) {
            businessBearCol = dataHeaders["运费业务承担"];
        } else {
            businessBearCol = dataLastCol + 1;
            setCellValue(dataSheet, 1, businessBearCol, "运费业务承担");
            createdBusinessBearCol = true;
        }

        // 标准表表头
        var standardHeaders = getHeaders(standardSheet);

        if (!standardHeaders["省区"]) {
            throw new Error("标准页签中未找到“省区”列");
        }

        if (!standardHeaders["京东2业务承担"]) {
            throw new Error("标准页签中未找到“京东2业务承担”列");
        }

        var standardRegionCol = standardHeaders["省区"];
        var standardValueCol = standardHeaders["京东2业务承担"];

        // 建立 省区 -> 京东2业务承担 映射
        var regionValueMap = {};
        var standardUsedRange = standardSheet.UsedRange;
        var standardLastRow = standardUsedRange.Row + standardUsedRange.Rows.Count - 1;

        var mapCount = 0;

        for (var row = 2; row <= standardLastRow; row++) {
            var regionText = getCellText(standardSheet, row, standardRegionCol);
            var value = getCellValue(standardSheet, row, standardValueCol);

            if (regionText === "" || value === null || value === undefined || value === "") {
                continue;
            }

            regionValueMap[regionText] = value;
            mapCount++;
        }

        // 按规则回填“运费业务承担”
        var fillByFreightTotalCount = 0;   // 新规则：京东2 + 不达标 -> 取运费合计
        var fillByStandardCount = 0;       // 原规则：京东2 + 达标 + 重量<2 -> 取标准表
        var noMatchRegionCount = 0;
        var noHitRuleCount = 0;
        var handledGroupCount = 0;
        var groups = {};

        for (var r = 2; r <= dataLastRow; r++) {
            var stationText = getCellText(dataSheet, r, stationCol);
            var statusText = getCellText(dataSheet, r, statusCol);
            var weightNum = toNumber(getCellValue(dataSheet, r, weightCol));
            var regionText2 = getCellText(dataSheet, r, regionCol);
            var freightTotalValue = getCellValue(dataSheet, r, freightTotalCol);
            var skuText = getCellText(dataSheet, r, skuCol);

            var groupKey = skuText !== "" ? skuText : "__EMPTY_SKU_ROW_" + r;
            if (!groups[groupKey]) {
                groups[groupKey] = { topRow: r, sumValue: 0, hasFill: false };
            }
            if (groups[groupKey].topRow > r) {
                groups[groupKey].topRow = r;
            }

            // 新规则优先：
            // 货站=京东2，达标情况=不达标，运费业务承担=运费合计
            if (stationText === "京东2" && statusText === "不达标") {
                fillByFreightTotalCount++;
                var n1 = toNumber(freightTotalValue);
                if (n1 !== null) {
                    groups[groupKey].sumValue += n1;
                    groups[groupKey].hasFill = true;
                }
                continue;
            }

            // 原规则：
            // 货站=京东2，达标情况=达标，重量合计>0且<2，按省区从标准表取“京东2业务承担”
            var hitOldRule = (
                stationText === "京东2" &&
                statusText === "达标" &&
                weightNum !== null &&
                weightNum < 2 &&
                weightNum > 0
            );

            if (!hitOldRule) {
                noHitRuleCount++;
                continue;
            }

            if (regionText2 !== "" && regionValueMap.hasOwnProperty(regionText2)) {
                fillByStandardCount++;
                var n2 = toNumber(regionValueMap[regionText2]);
                if (n2 !== null) {
                    groups[groupKey].sumValue += n2;
                    groups[groupKey].hasFill = true;
                }
            } else {
                noMatchRegionCount++;
            }
        }

        for (var key in groups) {
            if (!groups.hasOwnProperty(key)) continue;
            var g = groups[key];
            if (!g.hasFill) continue;
            setCellValue(dataSheet, g.topRow, businessBearCol, g.sumValue);
            handledGroupCount++;
        }

        for (var r2 = 2; r2 <= dataLastRow; r2++) {
            var stationText2 = getCellText(dataSheet, r2, stationCol);
            if (stationText2 !== "京东2") continue;

            var skuText2 = getCellText(dataSheet, r2, skuCol);
            var groupKey2 = skuText2 !== "" ? skuText2 : "__EMPTY_SKU_ROW_" + r2;
            var g2 = groups[groupKey2];
            if (!g2 || !g2.hasFill) continue;
            if (r2 === g2.topRow) continue;

            var statusText2 = getCellText(dataSheet, r2, statusCol);
            var weightNum2 = toNumber(getCellValue(dataSheet, r2, weightCol));
            var regionText3 = getCellText(dataSheet, r2, regionCol);

            var hitNewRule2 = statusText2 === "不达标";
            var hitOldRule2 = (
                statusText2 === "达标" &&
                weightNum2 !== null &&
                weightNum2 < 2 &&
                weightNum2 > 0 &&
                regionText3 !== "" &&
                regionValueMap.hasOwnProperty(regionText3)
            );

            if (hitNewRule2 || hitOldRule2) {
                setCellValue(dataSheet, r2, businessBearCol, "");
            }
        }

        var msg = "处理完成！\n";
        msg += "标准表省区映射数量：" + mapCount + "\n";
        msg += "按新规则（京东2+不达标=运费合计）填写行数：" + fillByFreightTotalCount + "\n";
        msg += "按原规则（京东2+达标+重量<2）填写行数：" + fillByStandardCount + "\n";
        msg += "按货号分组写入行数：" + handledGroupCount + "\n";
        msg += "命中原规则但未匹配到省区标准行数：" + noMatchRegionCount + "\n";
        msg += "未命中任何规则行数：" + noHitRuleCount + "\n";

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
