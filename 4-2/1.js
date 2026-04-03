function main() {
  function showMessage(msg) {
    try {
      if (typeof alert === "function") {
        alert(msg);
      }
    } catch (e) {
      // 某些 WPS 环境不支持 alert，忽略
    }
  }

  function _normHeader(v) {
    if (v === null || v === undefined) return "";
    var s = String(v);
    s = s.replace(/\u3000/g, " ");
    s = s.replace(/\s+/g, "");
    return s;
  }

  function _toNumber(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === "number") return v;
    var s = String(v).trim();
    if (!s || s === "-" || s === "--") return 0;
    s = s.replace(/,/g, "");
    s = s.replace(/[^\d\.\-]/g, "");
    var n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }

  function _sheetExists(wb, name) {
    try {
      var s = wb.Worksheets(name);
      return !!s;
    } catch (e) {
      return false;
    }
  }

  function _findHeaderRowAndCols(ws, requiredHeaders, scanRows) {
    var used = ws.UsedRange;
    var maxCol = used.Columns.Count;
    var maxRow = used.Rows.Count;
    var scan = scanRows || 30;
    if (scan > maxRow) scan = maxRow;

    var required = [];
    for (var i = 0; i < requiredHeaders.length; i++)
      required.push(_normHeader(requiredHeaders[i]));

    for (var r = 1; r <= scan; r++) {
      var cols = {};
      for (var c = 1; c <= maxCol; c++) {
        var key = _normHeader(ws.Cells(r, c).Value);
        if (key) cols[key] = c;
      }
      var ok = true;
      for (var j = 0; j < required.length; j++) {
        if (cols[required[j]] === undefined) {
          ok = false;
          break;
        }
      }
      if (ok)
        return { headerRow: r, cols: cols, maxRow: maxRow, maxCol: maxCol };
    }
    throw new Error("未在前 " + scan + " 行找到表头：" + required.join("、"));
  }

  function _getProvinceMappingFromExistingSheet(wb, sheetName) {
    var mapping = {};
    if (!_sheetExists(wb, sheetName)) return mapping;

    var ws = wb.Worksheets(sheetName);
    var info;
    try {
      info = _findHeaderRowAndCols(ws, ["省份", "业务/营业员"], 10);
    } catch (e) {
      return mapping;
    }

    var provinceCol = info.cols[_normHeader("省份")];
    var personCol = info.cols[_normHeader("业务/营业员")];

    for (var r = info.headerRow + 1; r <= info.maxRow; r++) {
      var person = ws.Cells(r, personCol).Value;
      if (person === null || person === undefined) continue;
      var personText = String(person).trim();
      if (!personText) continue;
      var province = ws.Cells(r, provinceCol).Value;
      var provinceText =
        province === null || province === undefined
          ? ""
          : String(province).trim();
      if (provinceText && mapping[personText] === undefined)
        mapping[personText] = provinceText;
    }

    return mapping;
  }

  function _ensureOutputSheet(wb, sheetName) {
    if (_sheetExists(wb, sheetName)) {
      var ws = wb.Worksheets(sheetName);
      ws.Cells.Clear();
      return ws;
    }
    return (
      (wb.Worksheets.Add(
        null,
        wb.Worksheets(wb.Worksheets.Count),
        1,
        null,
      ).Name = sheetName),
      wb.Worksheets(sheetName)
    );
  }

  try {
    var wb = Application.ActiveWorkbook;
    if (!wb) {
      showMessage(
        "未检测到已打开的工作簿。请先在 WPS 表格中打开“核算业务承担发票税点.xlsm”。",
      );
      return;
    }

    var sourceSheetName = "总部税金明细";
    var outputSheetName = "开发票占比";

    if (!_sheetExists(wb, sourceSheetName)) {
      showMessage("未找到输入页签：" + sourceSheetName);
      return;
    }

    Application.StatusBar = "正在汇总“" + sourceSheetName + "”数据，请稍候...";

    var ws = wb.Worksheets(sourceSheetName);
    var info = _findHeaderRowAndCols(
      ws,
      ["业务/营业员", "调整后金额", "开发票底价合计"],
      30,
    );

    var colPerson = info.cols[_normHeader("业务/营业员")];
    var colTotalSales = info.cols[_normHeader("调整后金额")];
    var colInvoiceAmount = info.cols[_normHeader("开发票底价合计")];

    var provinceByPerson = _getProvinceMappingFromExistingSheet(
      wb,
      outputSheetName,
    );

    var sumsTotalSales = {};
    var sumsInvoice = {};

    for (var r = info.headerRow + 1; r <= info.maxRow; r++) {
      var person = ws.Cells(r, colPerson).Value;
      if (person === null || person === undefined) continue;
      var personText = String(person).trim();
      if (!personText) continue;

      var totalSales = _toNumber(ws.Cells(r, colTotalSales).Value);
      var invoiceAmount = _toNumber(ws.Cells(r, colInvoiceAmount).Value);

      if (sumsTotalSales[personText] === undefined)
        sumsTotalSales[personText] = 0;
      if (sumsInvoice[personText] === undefined) sumsInvoice[personText] = 0;
      sumsTotalSales[personText] += totalSales;
      sumsInvoice[personText] += invoiceAmount;
    }

    var people = [];
    for (var p in sumsTotalSales)
      if (Object.prototype.hasOwnProperty.call(sumsTotalSales, p))
        people.push(p);

    people.sort(function (a, b) {
      var pa = provinceByPerson[a] || "";
      var pb = provinceByPerson[b] || "";
      if (pa !== pb) return pa.localeCompare(pb);
      return a.localeCompare(b);
    });

    var wsOut = _ensureOutputSheet(wb, outputSheetName);
    wsOut.Cells(1, 1).Value = "省份";
    wsOut.Cells(1, 2).Value = "业务/营业员";
    wsOut.Cells(1, 3).Value = "总销售额（含赠品）";
    wsOut.Cells(1, 4).Value = "开发票金额";
    wsOut.Cells(1, 5).Value = "开发票占比";

    for (var i = 0; i < people.length; i++) {
      var personName = people[i];
      var row = i + 2;
      var province = provinceByPerson[personName] || "";
      var total = sumsTotalSales[personName] || 0;
      var invoice = sumsInvoice[personName] || 0;
      var ratio = total === 0 ? 0 : invoice / total;

      wsOut.Cells(row, 1).Value = province;
      wsOut.Cells(row, 2).Value = personName;
      wsOut.Cells(row, 3).Value = total;
      wsOut.Cells(row, 4).Value = invoice;
      wsOut.Cells(row, 5).Value = ratio;
    }

    wsOut.Range("A2").Select();
    wsOut.Columns("A").ColumnWidth = 10;
    wsOut.Columns("B").ColumnWidth = 14;
    wsOut.Columns("C").ColumnWidth = 20;
    wsOut.Columns("D").ColumnWidth = 14;
    wsOut.Columns("E").ColumnWidth = 12;

    if (people.length > 0) {
      wsOut.Range("C2:C" + (people.length + 1)).NumberFormat = "#,##0.00";
      wsOut.Range("D2:D" + (people.length + 1)).NumberFormat = "#,##0.00";
      wsOut.Range("E2:E" + (people.length + 1)).NumberFormat = "0.00%";
      wsOut.Range("A1:E1").Font.Bold = true;
      wsOut.Range("A1:E" + (people.length + 1)).Borders.LineStyle = 1;
      wsOut.Range("A1:E" + (people.length + 1)).Columns.AutoFit();
    }

    Application.StatusBar = false;
    showMessage(
      "已生成页签：“" +
        outputSheetName +
        "”。\n口径：按“业务/营业员”汇总；总销售额=调整后金额求和；开发票金额=开发票底价合计求和；占比=开发票金额/总销售额。",
    );
  } catch (e) {
    Application.StatusBar = false;
    showMessage("执行失败：" + (e && e.message ? e.message : String(e)));
  }
}
