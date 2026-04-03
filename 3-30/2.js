function 生成底价金额() {
  function showMessage(msg) {
    try {
      Application.MsgBox(String(msg));
      return;
    } catch (e) {}

    try {
      if (typeof alert === "function") {
        alert(String(msg));
      }
    } catch (e2) {}
  }

  // =========================
  // 文本处理
  // =========================
  function normalizeText(value) {
    if (value === null || value === undefined) {
      return "";
    }
    if (typeof value === "function") {
      return "";
    }
    var s = String(value)
      .replace(/[\r\n\t]/g, "")
      .replace(/^\s+|\s+$/g, "");
    if (s !== "" && s.indexOf("[native code]") >= 0 && /^function\b/.test(s)) {
      return "";
    }
    if (s === "undefined" || s === "null") {
      return "";
    }
    return s;
  }

  function normalizeHeader(value) {
    var text = normalizeText(value);
    var chars = [" ", "/", "\\", "_", "-", "（", "）", "(", ")", ":", "："];
    for (var i = 0; i < chars.length; i++) {
      text = text.split(chars[i]).join("");
    }
    return text;
  }

  // =========================
  // 日期处理
  // =========================
  function normalizeDate(value) {
    if (value === null || value === undefined || value === "") {
      return "";
    }

    var text = normalizeText(value);

    if (typeof value === "number") {
      return excelSerialToDateString(value);
    }

    return text;
  }

  function excelSerialToDateString(serial) {
    var utc_days = Math.floor(serial - 25569);
    var utc_value = utc_days * 86400;
    var date_info = new Date(utc_value * 1000);

    var y = date_info.getUTCFullYear();
    var m = date_info.getUTCMonth() + 1;
    var d = date_info.getUTCDate();

    return y + "-" + pad2(m) + "-" + pad2(d);
  }

  function pad2(n) {
    return n < 10 ? "0" + n : String(n);
  }

  // =========================
  // 工作表范围工具
  // =========================
  function getLastUsedRow(ws) {
    try {
      return ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1;
    } catch (e) {
      return 1;
    }
  }

  function getLastUsedColumn(ws) {
    try {
      return ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1;
    } catch (e) {
      return 1;
    }
  }

  // =========================
  // 单元格读写兼容
  // =========================
  function getCellText(ws, row, col) {
    try {
      var t = normalizeText(ws.Cells(row, col).Text);
      if (t !== "") return t;
    } catch (e1) {}

    try {
      var v2 = normalizeText(ws.Cells(row, col).Value2);
      if (v2 !== "") return v2;
    } catch (e2) {}

    try {
      var v = normalizeText(ws.Cells(row, col).Value);
      if (v !== "") return v;
    } catch (e3) {}

    return "";
  }

  function getCellRaw(ws, row, col) {
    try {
      var v2 = ws.Cells(row, col).Value2;
      if (v2 !== null && v2 !== undefined && v2 !== "") return v2;
    } catch (e1) {}

    try {
      var v = ws.Cells(row, col).Value;
      if (v !== null && v !== undefined && v !== "") return v;
    } catch (e2) {}

    try {
      var t = ws.Cells(row, col).Text;
      if (t !== null && t !== undefined && t !== "") return t;
    } catch (e3) {}

    return "";
  }

  function setCellValue(ws, row, col, val) {
    try {
      ws.Cells(row, col).Value2 = val;
      return true;
    } catch (e1) {}

    try {
      ws.Cells(row, col).Formula = val;
      return true;
    } catch (e2) {}

    try {
      ws.Cells(row, col).Text = String(val);
      return true;
    } catch (e3) {}

    return false;
  }

  // =========================
  // 列查找
  // =========================
  function findColumn(headers, keywords) {
    for (var i = 0; i < headers.length; i++) {
      var text = normalizeHeader(headers[i]);
      for (var j = 0; j < keywords.length; j++) {
        if (text.indexOf(normalizeHeader(keywords[j])) >= 0) {
          return i + 1;
        }
      }
    }
    return null;
  }

  function hasMissing(arr) {
    for (var i = 0; i < arr.length; i++) {
      if (arr[i] === null || arr[i] === undefined) {
        return true;
      }
    }
    return false;
  }

  function joinHeaders(headers) {
    var arr = [];
    for (var i = 0; i < headers.length; i++) {
      var t = normalizeText(headers[i]);
      if (t !== "") {
        arr.push(t);
      }
    }
    return arr.join(" | ");
  }

  function debugHeaders(ws, sheetName) {
    var lastCol = getLastUsedColumn(ws);
    var arr = [];
    for (var col = 1; col <= lastCol; col++) {
      arr.push("第" + col + "列=" + getCellText(ws, 1, col));
    }
  }

  // =========================
  // 数值处理
  // =========================
  function toNumber(value) {
    if (value === null || value === undefined || value === "") {
      return 0.0;
    }

    if (typeof value === "number") {
      return value;
    }

    try {
      var text = normalizeText(value).split(",").join("");
      if (text === "") {
        return 0.0;
      }
      var num = parseFloat(text);
      if (isNaN(num)) {
        return 0.0;
      }
      return num;
    } catch (e) {
      return 0.0;
    }
  }

  try {
    var fileBook = Application.ActiveWorkbook;
    if (!fileBook) {
      showMessage("未找到当前工作簿，请先打开文件后再运行宏。");
      return;
    }


    var mainSheetName = "原表";
    var staffSheetName = "员工";

    var sheetMain = null;
    var sheetStaff = null;

    try {
      sheetMain = fileBook.Worksheets(mainSheetName);
    } catch (e1) {
      showMessage("未找到页签：" + mainSheetName);
      return;
    }

    try {
      sheetStaff = fileBook.Worksheets(staffSheetName);
    } catch (e2) {
      showMessage("未找到页签：" + staffSheetName);
      return;
    }

    var mainLastCol = getLastUsedColumn(sheetMain);
    var staffLastCol = getLastUsedColumn(sheetStaff);

    var mainHeaders = [];
    var staffHeaders = [];

    for (var c1 = 1; c1 <= mainLastCol; c1++) {
      mainHeaders.push(getCellText(sheetMain, 1, c1));
    }
    for (var c2 = 1; c2 <= staffLastCol; c2++) {
      staffHeaders.push(getCellText(sheetStaff, 1, c2));
    }

    var colSales = findColumn(mainHeaders, ["业务/营业员"]);
    var colCustomer = findColumn(mainHeaders, ["购货单位编号"]);
    var colCustomerName = findColumn(mainHeaders, ["购货单位"]);
    var colDate = findColumn(mainHeaders, ["日期"]);
    var colPay = findColumn(mainHeaders, ["付款方式"]);
    var colAmountA = findColumn(mainHeaders, ["价格一"]);
    var colAmountB = findColumn(mainHeaders, ["价格四"]);

    var colStaffName = findColumn(staffHeaders, ["业务员"]);
    var colStaffFlag = findColumn(staffHeaders, ["标记"]);

    var requiredCols = [
      colSales,
      colCustomer,
      colCustomerName,
      colDate,
      colPay,
      colAmountA,
      colAmountB,
      colStaffName,
      colStaffFlag
    ];

    if (hasMissing(requiredCols)) {
      debugHeaders(sheetMain, mainSheetName);
      debugHeaders(sheetStaff, staffSheetName);

      var mainHeadersText = joinHeaders(mainHeaders);
      var staffHeadersText = joinHeaders(staffHeaders);
      showMessage(
        "请检查列名是否正确。\n\n原表列名：\n" +
          mainHeadersText +
          "\n\n员工列名：\n" +
          staffHeadersText
      );
      return;
    }

    // 1. 构建 员工 -> 标记 映射
    var staffFlagMap = {};
    var staffLastRow = getLastUsedRow(sheetStaff);

    for (var r1 = 2; r1 <= staffLastRow; r1++) {
      var name = getCellText(sheetStaff, r1, colStaffName);
      var flag = getCellText(sheetStaff, r1, colStaffFlag).toUpperCase();

      if (name !== "") {
        staffFlagMap[name] = flag;
      }
    }

    // 2. 按 (购货单位编号, 日期) 分组汇总
    var groupSum = {};
    var mainLastRow = getLastUsedRow(sheetMain);

    for (var r2 = 2; r2 <= mainLastRow; r2++) {
      var name2 = getCellText(sheetMain, r2, colSales);
      var flag2 = staffFlagMap[name2];
      if (flag2 === undefined || flag2 === "") {
        flag2 = "A";
      }

      var customer = getCellText(sheetMain, r2, colCustomer);
      var customerName = getCellText(sheetMain, r2, colCustomerName);
      var rawDate = getCellRaw(sheetMain, r2, colDate);
      var dateKey = normalizeDate(rawDate);
      var pay = getCellText(sheetMain, r2, colPay);

      if (pay.indexOf("代销") >= 0 || pay.indexOf("公司") >= 0) {
        continue;
      }

      var amount = 0;
      if (flag2 === "A") {
        amount = toNumber(getCellRaw(sheetMain, r2, colAmountA));
      } else {
        amount = toNumber(getCellRaw(sheetMain, r2, colAmountB));
      }

      var customerKey = customer !== "" ? "CODE:" + customer : "NAME:" + customerName;
      var groupKey = customerKey + "||" + dateKey;
      if (!groupSum[groupKey]) {
        groupSum[groupKey] = 0;
      }
      groupSum[groupKey] += amount;
    }

    // 3. 找到底价金额列，没有则新增
    var colBottom = findColumn(mainHeaders, ["底价金额"]);
    if (colBottom === null) {
      colBottom = getLastUsedColumn(sheetMain) + 1;
      if (!setCellValue(sheetMain, 1, colBottom, "底价金额")) {
        showMessage("无法新增【底价金额】列，请检查文件是否只读或当前宏环境是否限制写入。");
        return;
      }
    }

    // 4. 写回底价金额
    var writeFailCount = 0;

    for (var r3 = 2; r3 <= mainLastRow; r3++) {
      var customer2 = getCellText(sheetMain, r3, colCustomer);
      var customerName2 = getCellText(sheetMain, r3, colCustomerName);
      var rawDate2 = getCellRaw(sheetMain, r3, colDate);
      var dateKey2 = normalizeDate(rawDate2);
      var customerKey2 =
        customer2 !== "" ? "CODE:" + customer2 : "NAME:" + customerName2;
      var groupKey2 = customerKey2 + "||" + dateKey2;
      var finalAmount = groupSum[groupKey2] ? groupSum[groupKey2] : 0;

      if (!setCellValue(sheetMain, r3, colBottom, finalAmount)) {
        writeFailCount++;
      }
    }

    try {
      fileBook.Save();
    } catch (saveErr) {}

    showMessage(
      "处理完成，已将【底价金额】写回原文件。\n" +
      "写入失败行数：" + writeFailCount
    );
  } catch (err) {
    showMessage("运行出错：\n" + (err && err.message ? err.message : err));
  }
}
