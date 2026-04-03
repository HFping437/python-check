function 生成所属省份() {
  function showMessage(msg) {
    try {
      if (typeof alert === "function") {
        alert(msg);
      }
    } catch (e) {
      // 某些 WPS 环境不支持 alert，忽略
    }
  }

  // 获取第1行表头 => {表头名: 列号}
  function getHeaders(ws) {
    var headers = {};
    var lastCol = getLastUsedColumn(ws);

    for (var col = 1; col <= lastCol; col++) {
      var value = ws.Cells(1, col).Value;
      if (
        value !== null &&
        value !== undefined &&
        String(value).replace(/^\s+|\s+$/g, "") !== ""
      ) {
        headers[String(value).replace(/^\s+|\s+$/g, "")] = col;
      }
    }
    return headers;
  }

  // 文本标准化
  function normalizeText(value) {
    if (value === null || value === undefined) {
      return "";
    }
    return String(value).replace(/^\s+|\s+$/g, "");
  }

  // 获取已使用的最后一行
  function getLastUsedRow(ws) {
    try {
      return ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1;
    } catch (e) {
      return 1;
    }
  }

  // 获取已使用的最后一列
  function getLastUsedColumn(ws) {
    try {
      return ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1;
    } catch (e) {
      return 1;
    }
  }

  try {
    var inputWorkbook = Application.ActiveWorkbook;
    if (!inputWorkbook) {
      showMessage("未找到当前工作簿，请先打开文件后再运行宏。");
      return;
    }

    var employeeSheetName = "员工";
    var originSheetName = "原表";

    var originSalesmanHeader = "业务/营业员";
    var employeeSalesmanHeader = "业务员";
    var employeeProvinceHeader = "所属省份";
    var originProvinceHeader = "所属省份";

    // 检查页签是否存在
    var employeeWs = null;
    var originWs = null;

    try {
      employeeWs = inputWorkbook.Worksheets(employeeSheetName);
    } catch (e1) {
      showMessage("未找到页签：" + employeeSheetName);
      return;
    }

    try {
      originWs = inputWorkbook.Worksheets(originSheetName);
    } catch (e2) {
      showMessage("未找到页签：" + originSheetName);
      return;
    }

    // 读取表头
    var employeeHeaders = getHeaders(employeeWs);
    var originHeaders = getHeaders(originWs);

    if (!employeeHeaders[employeeSalesmanHeader]) {
      showMessage(JSON.stringify(employeeHeaders));
      showMessage(
        "员工页签中未找到“" + employeeSalesmanHeader + "”列。",
      );
      return;
    }

    if (!employeeHeaders[employeeProvinceHeader]) {
      showMessage(
        "员工页签中未找到“" + employeeProvinceHeader + "”列。",
      );
      return;
    }

    if (!originHeaders[originSalesmanHeader]) {
      showMessage("原表页签中未找到“" + originSalesmanHeader + "”列。");
      return;
    }

    var employeeSalesmanCol = employeeHeaders[employeeSalesmanHeader];
    var employeeProvinceCol = employeeHeaders[employeeProvinceHeader];
    var originSalesmanCol = originHeaders[originSalesmanHeader];
    var originProvinceCol = null;

    // 如果原表没有“所属省份”列，则自动新增
    if (originHeaders[originProvinceHeader]) {
      originProvinceCol = originHeaders[originProvinceHeader];
    } else {
      originProvinceCol = getLastUsedColumn(originWs) + 1;
      originWs.Cells(1, originProvinceCol).Value = originProvinceHeader;
    }

    // 构建：业务员 -> 所属省份 映射
    var salesmanProvinceMap = {};
    var employeeLastRow = getLastUsedRow(employeeWs);

    for (var row = 2; row <= employeeLastRow; row++) {
      var salesman = normalizeText(
        employeeWs.Cells(row, employeeSalesmanCol).Value,
      );
      var province = normalizeText(
        employeeWs.Cells(row, employeeProvinceCol).Value,
      );

      if (salesman !== "") {
        salesmanProvinceMap[salesman] = province;
      }
    }

    // 回填到原表
    var originLastRow = getLastUsedRow(originWs);
    var fillCount = 0;
    var skipCount = 0;

    for (var r = 2; r <= originLastRow; r++) {
      var originSalesman = normalizeText(
        originWs.Cells(r, originSalesmanCol).Value,
      );

      if (originSalesman === "") {
        skipCount++;
        continue;
      }

      var matchedProvince = salesmanProvinceMap[originSalesman];
      if (matchedProvince !== undefined && matchedProvince !== "") {
        originWs.Cells(r, originProvinceCol).Value = matchedProvince;
        fillCount++;
      }
    }

    showMessage(
      "处理完成！\n" +
        "已回填省份行数：" +
        fillCount +
        "\n" +
        "业务员为空跳过行数：" +
        skipCount +
        "\n" +
        "结果已写入当前工作簿。",
    );
  } catch (err) {
    showMessage("运行出错：\n" + err.message);
  }
}
