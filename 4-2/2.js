function main() {
  function showMessage(msg) {
    try {
      if (
        typeof Application !== "undefined" &&
        Application &&
        typeof Application.MsgBox === "function"
      ) {
        Application.MsgBox(msg);
        return;
      }
    } catch (e) {}
    try {
      if (typeof MsgBox === "function") {
        MsgBox(msg);
        return;
      }
    } catch (e) {}
    try {
      if (typeof alert === "function") {
        alert(msg);
        return;
      }
    } catch (e) {}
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
    if (s.charAt(s.length - 1) === "%") {
      var p = parseFloat(s.slice(0, -1));
      return isNaN(p) ? 0 : p / 100;
    }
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
    var scan = scanRows || 20;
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

  function _ensureCol(ws, headerRow, cols, headerName, maxColHint) {
    var key = _normHeader(headerName);
    if (cols[key] !== undefined) {
      var col = cols[key];
      ws.Cells(headerRow, col).Value = headerName;
      return col;
    }
    var newCol = (maxColHint || ws.UsedRange.Columns.Count) + 1;
    ws.Cells(headerRow, newCol).Value = headerName;
    cols[key] = newCol;
    return newCol;
  }

  try {
    var wb = Application.ActiveWorkbook;
    if (!wb) {
      showMessage(
        "未检测到已打开的工作簿。请先在 WPS 表格中打开“核算业务承担发票税点.xlsm”。",
      );
      return;
    }

    var sheetName = "开发票占比";
    if (!_sheetExists(wb, sheetName)) {
      showMessage("未找到页签：“" + sheetName + "”。");
      return;
    }

    var ws = wb.Worksheets(sheetName);
    Application.StatusBar = "正在计算“业务应承担税点”，请稍候...";

    var info = _findHeaderRowAndCols(ws, ["开发票占比"], 20);
    var colRatio = info.cols[_normHeader("开发票占比")];
    var colSales = info.cols[_normHeader("总销售额（含赠品）")];
    var colInvoice = info.cols[_normHeader("开发票金额")];

    var hasSales = colSales !== undefined;
    var hasInvoice = colInvoice !== undefined;

    var colTax = _ensureCol(
      ws,
      info.headerRow,
      info.cols,
      "业务应承担税点",
      info.maxCol,
    );

    for (var r = info.headerRow + 1; r <= info.maxRow; r++) {
      var ratioRaw = ws.Cells(r, colRatio).Value;
      var ratio = _toNumber(ratioRaw);

      var sales = hasSales ? _toNumber(ws.Cells(r, colSales).Value) : 0;
      var invoice = hasInvoice ? _toNumber(ws.Cells(r, colInvoice).Value) : 0;

      var tax;
      if (invoice <= 0) {
        tax = 0.15;
      } else if (sales <= 0) {
        tax = 0.13;
      } else {
        if (ratio <= 0) ratio = invoice / sales;
        tax = ratio >= 0.5 ? 0.13 : 0.15;
      }

      ws.Cells(r, colTax).Value = tax;
      ws.Cells(r, colTax).NumberFormat = "0.00%";
    }

    Application.StatusBar = false;
    showMessage(
      "已在页签“" +
        sheetName +
        "”生成/更新列“业务应承担税点”。\n规则：占比≥50%→13%；占比<50%→15%；仅有开发票金额无销售总额→13%；无开发票金额→15%。",
    );
  } catch (e) {
    try {
      Application.StatusBar = false;
    } catch (e2) {}
    showMessage("执行失败：" + (e && e.message ? e.message : String(e)));
  }
}
