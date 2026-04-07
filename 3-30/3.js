function 检查违规数据() {
  function showMessage(msg) {
    try {
      if (typeof alert === "function") {
        alert(msg);
      }
    } catch (e) {
      // 某些 WPS 环境不支持 alert，忽略
    }
  }

  // =========================
  // 工具函数
  // =========================
  function trimText(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "function") return "";
    var s = String(v).replace(/^\s+|\s+$/g, "");
    if (s !== "" && s.indexOf("[native code]") >= 0 && /^function\b/.test(s)) {
      return "";
    }
    if (s === "undefined" || s === "null") return "";
    return s;
  }

  function getCellText(ws, row, col) {
    try {
      var t = trimText(ws.Cells(row, col).Text);
      if (t !== "") return t;
    } catch (e1) {}

    try {
      var v2 = trimText(ws.Cells(row, col).Value2);
      if (v2 !== "") return v2;
    } catch (e2) {}

    try {
      var v = trimText(ws.Cells(row, col).Value);
      if (v !== "") return v;
    } catch (e3) {}

    return "";
  }

  function getCellRaw(ws, row, col) {
    try {
      var v2 = ws.Cells(row, col).Value2;
      if (v2 !== null && v2 !== undefined && v2 !== "" && typeof v2 !== "function")
        return v2;
    } catch (e1) {}

    try {
      var v = ws.Cells(row, col).Value;
      if (v !== null && v !== undefined && v !== "" && typeof v !== "function")
        return v;
    } catch (e2) {}

    try {
      var t = ws.Cells(row, col).Text;
      if (t !== null && t !== undefined && t !== "" && typeof t !== "function")
        return t;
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

  function toNumber(v) {
    if (v === null || v === undefined || v === "") return 0;
    var s = String(v)
      .replace(/,/g, "")
      .replace(/^\s+|\s+$/g, "");
    if (s === "") return 0;
    var n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }

  function toInt(v) {
    return Math.round(toNumber(v));
  }

  function normalizeProductName(name) {
    name = trimText(name);
    var aliasMap = {
      维生素AE胶丸: "维生素AE胶丸",
      哈敦海鲁木勒十三味丸: "哈敦海鲁木勒十三味丸",
      小儿清肺八味丸: "小儿清肺八味丸",
      补肾丸: "补肾丸",
      诺氟沙星胶囊: "诺氟沙星胶囊",
    };
    return aliasMap[name] ? aliasMap[name] : name;
  }

  function isGiftPayment(paymentText) {
    paymentText = trimText(paymentText);
    return paymentText.indexOf("代销") >= 0 || paymentText.indexOf("公司") >= 0;
  }

  function toSet(arr) {
    var o = {};
    for (var i = 0; i < arr.length; i++) {
      o[arr[i]] = true;
    }
    return o;
  }

  function mergeSet(target, source) {
    for (var k in source) {
      if (source.hasOwnProperty(k)) {
        target[k] = true;
      }
    }
  }

  function addQty(mapObj, key, qty) {
    if (!mapObj[key]) mapObj[key] = 0;
    mapObj[key] += qty;
  }

  function getQty(mapObj, key) {
    return mapObj[key] ? mapObj[key] : 0;
  }

  function sumQtyBySet(mapObj, setObj) {
    var sum = 0;
    for (var k in mapObj) {
      if (mapObj.hasOwnProperty(k) && setObj[k]) {
        sum += mapObj[k];
      }
    }
    return sum;
  }

  function containsValue(arr, val) {
    for (var i = 0; i < arr.length; i++) {
      if (arr[i] === val) return true;
    }
    return false;
  }

  function mainAllowedQty(buyQty) {
    var base = 0;
    if (buyQty < 10) {
      base = 0;
    } else if (buyQty < 20) {
      base = 2;
    } else if (buyQty < 50) {
      base = 8;
    } else if (buyQty < 100) {
      base = 20;
    } else {
      base = 50;
    }

    var ratio104 = buyQty >= 20 ? Math.floor(buyQty / 10) * 4 : 0;
    var ratio21 = buyQty >= 100 ? Math.floor(buyQty / 2) : 0;

    return Math.max(base, ratio104, ratio21);
  }

  function donkeyAllowedQty(buyQty, province) {
    if (province === "安徽") {
      return Math.floor(buyQty / 20) * 4;
    }

    if (buyQty < 15) return 0;
    if (buyQty < 30) return 3;
    if (buyQty < 60) return 6;
    if (buyQty < 162) return 15;
    return 54;
  }

  function guilingAllowedQty(buyQty) {
    return Math.floor(buyQty / 10) * 2;
  }

  function aminoAllowedQty(buyQty) {
    var q50 = Math.floor(buyQty / 50);
    var r1 = buyQty % 50;
    var q20 = Math.floor(r1 / 20);
    var r2 = r1 % 20;
    var q10 = Math.floor(r2 / 10);
    return q50 * 8 + q20 * 3 + q10;
  }

  function fourAllowedQty(buyQty, province) {
    if (province === "黑龙江" || province === "辽宁" || province === "山东") {
      return Math.floor(buyQty / 10) * 5;
    }
    return Math.floor(buyQty / 20) * 10;
  }

  function liaoningBinglangAllowedQty(buyQty, province) {
    if (province !== "辽宁") return 0;
    return Math.floor(buyQty / 10) * 4;
  }

  function liaoningBaweiAllowedQty(buyQty, province) {
    if (province !== "辽宁") return 0;
    return Math.floor(buyQty / 10) * 2;
  }

  // 新增：补肾丸活动，买1送1，赠送本品
  function bushenAllowedQty(buyQty) {
    return buyQty;
  }

  function norfloxacinAllowedQty(buyQty) {
    return Math.floor(buyQty / 20);
  }

  function resultByCompare(actual, allowed, triggered) {
    if (!triggered) return "未触发";
    if (actual > allowed) return "不合格（多赠）";
    return "合格";
  }

  function appendActivityIssue(
    issueDetails,
    date_,
    customerCode,
    customerName,
    province,
    activityName,
    buyQty,
    allowed,
    actual,
    resultText
  ) {
    if (resultText === "不合格（多赠）") {
      issueDetails.push([
        date_,
        customerCode,
        customerName,
        province,
        "不合格（多赠）",
        "",
        actual,
        activityName +
        "：购买量=" +
        buyQty +
        "，允许赠送=" +
        allowed +
        "，实际赠送=" +
        actual,
      ]);
    }
  }

  function getOrCreateSheet(wb, sheetName) {
    var ws = null;
    try {
      ws = wb.Worksheets(sheetName);
    } catch (e) {
      ws = wb.Worksheets.Add();
      ws.Name = sheetName;
    }
    return ws;
  }

  function clearSheet(ws) {
    ws.Cells.Clear();
  }

  function write2DArray(ws, data) {
    for (var r = 0; r < data.length; r++) {
      for (var c = 0; c < data[r].length; c++) {
        setCellValue(ws, r + 1, c + 1, data[r][c]);
      }
    }
  }

  function autoFitSheet(ws) {
    try {
      ws.UsedRange.Columns.AutoFit();
    } catch (e) {}
  }

  try {
    var wb = Application.ActiveWorkbook;
    var ws = Application.ActiveSheet;

    if (!ws) {
      showMessage("未找到当前工作表，请先打开销售数据表。");
      return;
    }

    showMessage("开始检查数据，请稍候。数据量较大时可能需要几十秒。");

    var usedRange = ws.UsedRange;
    var rowCount = usedRange.Rows.Count;
    var colCount = usedRange.Columns.Count;

    if (rowCount < 2) {
      showMessage("当前工作表没有可检查的数据。");
      return;
    }

    // 读取表头
    var headers = {};
    for (var c = 1; c <= colCount; c++) {
      var h = getCellText(ws, 1, c);
      if (h !== "") {
        headers[h] = c;
      }
    }

    var requiredCols = [
      "日期",
      "购货单位编号",
      "购货单位",
      "通用名称",
      "数量",
      "付款方式",
      "所属省份",
      "底价金额",
    ];
    var missing = [];
    for (var i = 0; i < requiredCols.length; i++) {
      if (!headers[requiredCols[i]]) {
        missing.push(requiredCols[i]);
      }
    }

    if (missing.length > 0) {
      showMessage("缺少必要列：\n" + missing.join("、"));
      return;
    }

    // =========================
    // 基础配置
    // =========================
    var FREE_GIFT_WHITELIST = toSet([
      "公司资质",
      "小丁手提袋",
      "蛋白粉提袋",
      "新额木奇全产品手册",
    ]);

    var MAIN_BUY_PRODUCTS = toSet([
      "槟榔十三味丸",
      "清肝二十七味丸",
      "那如三味丸",
      "玉簪清咽十五味丸",
      "利肝和胃丸",
      "阿拉坦五味丸",
      "暖宫七味丸",
      "二十五味珊瑚丸",
      "二十五味珍珠丸",
      "十五味龙胆花丸",
      "吉祥安坤丸",
      "红花清肝十三味丸",
      "八味獐牙菜胶囊",
      "宁心宝胶囊",
      "哈敦海鲁木勒十三味丸",
      "小儿清肺八味丸",
      "云香十五味丸",
      "胡日查六味丸",
      "益智温肾十味丸",
      "盐酸萘替芬溶液",
    ]);

    var MAIN_ALLOWED_GIFTS = toSet([
      "益智温肾十味丸",
      "维生素AE胶丸",
      "胡日查六味丸",
      "二十五味珍珠丸",
      "阿拉坦五味丸",
      "玉簪清咽十五味丸",
      "小儿清肺八味丸",
      "哈敦海鲁木勒十三味丸",
      "云香十五味丸",
    ]);

    var FOUR_PRODUCTS = toSet([
      "胡日查六味丸",
      "二十五味珍珠丸",
      "益智温肾十味丸",
      "维生素AE胶丸",
    ]);

    var DONKEY_BLOOD_PRODUCT = "二十五味驴血胶囊";
    var GUILING_PRODUCT = "桂灵丸";
    var AMINO_PRODUCT = "盐酸氨基葡萄糖颗粒";

    // 新增：补肾丸活动
    var BUSHEN_PRODUCT = "补肾丸";

    // 新增：诺氟沙星胶囊活动
    var NORFLOXACIN_PRODUCT = "诺氟沙星胶囊";

    var ALL_ACTIVITY_PRODUCTS = {};
    mergeSet(ALL_ACTIVITY_PRODUCTS, MAIN_BUY_PRODUCTS);
    mergeSet(ALL_ACTIVITY_PRODUCTS, FOUR_PRODUCTS);
    ALL_ACTIVITY_PRODUCTS[DONKEY_BLOOD_PRODUCT] = true;
    ALL_ACTIVITY_PRODUCTS[GUILING_PRODUCT] = true;
    ALL_ACTIVITY_PRODUCTS[AMINO_PRODUCT] = true;
    ALL_ACTIVITY_PRODUCTS[BUSHEN_PRODUCT] = true;
    ALL_ACTIVITY_PRODUCTS[NORFLOXACIN_PRODUCT] = true;

    // =========================
    // 按组读取数据
    // =========================
    var groups = {};

    for (var r = 2; r <= rowCount; r++) {
      var rowObj = {};
      rowObj.rowIndex = r;
      rowObj.date = getCellText(ws, r, headers["日期"]);
      rowObj.customerCode = trimText(getCellText(ws, r, headers["购货单位编号"]));
      rowObj.customerName = trimText(getCellText(ws, r, headers["购货单位"]));
      rowObj.product = normalizeProductName(getCellText(ws, r, headers["通用名称"]));
      rowObj.qty = toInt(getCellRaw(ws, r, headers["数量"]));
      rowObj.payment = getCellText(ws, r, headers["付款方式"]);
      rowObj.province = getCellText(ws, r, headers["所属省份"]);
      rowObj.floorPrice = toNumber(getCellRaw(ws, r, headers["底价金额"]));
      rowObj.isGift = isGiftPayment(rowObj.payment);

      var customerKey =
        rowObj.customerCode !== "" ?
        "CODE:" + rowObj.customerCode :
        "NAME:" + rowObj.customerName;
      var groupKey = rowObj.date + "||" + customerKey;
      if (!groups[groupKey]) {
        groups[groupKey] = [];
      }
      groups[groupKey].push(rowObj);
    }

    // =========================
    // 结果容器
    // =========================
    var groupResults = [];
    var issueDetails = [];

    // =========================
    // 遍历每组进行检查
    // =========================
    for (var gk in groups) {
      if (!groups.hasOwnProperty(gk)) continue;

      var rows = groups[gk];
      if (rows.length === 0) continue;

      var first = rows[0];
      var date_ = first.date;
      var customerCode = first.customerCode;
      var customerName = first.customerName;
      var province = first.province;

      var buyQtyByProduct = {};
      var giftQtyByProduct = {};
      var groupFloorPrice = 0;
      var foundFloorPrice = false;

      for (var i2 = 0; i2 < rows.length; i2++) {
        var row = rows[i2];

        if (!foundFloorPrice && row.floorPrice !== 0) {
          groupFloorPrice = row.floorPrice;
          foundFloorPrice = true;
        }

        if (row.isGift) {
          addQty(giftQtyByProduct, row.product, row.qty);
        } else {
          addQty(buyQtyByProduct, row.product, row.qty);
        }
      }

      // 购买量统计
      var mainBuyQty = sumQtyBySet(buyQtyByProduct, MAIN_BUY_PRODUCTS);
      var donkeyBuyQty = getQty(buyQtyByProduct, DONKEY_BLOOD_PRODUCT);
      var guilingBuyQty = getQty(buyQtyByProduct, GUILING_PRODUCT);
      var aminoBuyQty = getQty(buyQtyByProduct, AMINO_PRODUCT);
      var fourBuyQty = sumQtyBySet(buyQtyByProduct, FOUR_PRODUCTS);
      var bushenBuyQty = getQty(buyQtyByProduct, BUSHEN_PRODUCT);
      var norfloxacinBuyQty = getQty(buyQtyByProduct, NORFLOXACIN_PRODUCT);

      var liaoningBinglangBuyQty = getQty(buyQtyByProduct, "槟榔十三味丸");
      var liaoningBaweiBuyQty = getQty(buyQtyByProduct, "八味獐牙菜胶囊");

      var otherBuyQty = 0;
      for (var p in buyQtyByProduct) {
        if (buyQtyByProduct.hasOwnProperty(p) && !ALL_ACTIVITY_PRODUCTS[p]) {
          otherBuyQty += buyQtyByProduct[p];
        }
      }
      var otherTriggered = otherBuyQty > 0 && groupFloorPrice > 800;

      // 允许赠送量
      var mainAllowed = mainAllowedQty(mainBuyQty);
      var donkeyAllowed = donkeyAllowedQty(donkeyBuyQty, province);
      var guilingAllowed = guilingAllowedQty(guilingBuyQty);
      var aminoAllowed = aminoAllowedQty(aminoBuyQty);
      var fourAllowed = fourAllowedQty(fourBuyQty, province);
      var bushenAllowed = bushenAllowedQty(bushenBuyQty);
      var norfloxacinAllowed = norfloxacinAllowedQty(norfloxacinBuyQty);
      var otherAllowed = otherTriggered ? 10 : 0;
      var liaoningBinglangAllowed = liaoningBinglangAllowedQty(
        liaoningBinglangBuyQty,
        province
      );
      var liaoningBaweiAllowed = liaoningBaweiAllowedQty(
        liaoningBaweiBuyQty,
        province
      );

      // 当前组触发的活动允许赠品合集
      var unionAllowedProducts = {};
      if (mainBuyQty > 0) mergeSet(unionAllowedProducts, MAIN_ALLOWED_GIFTS);
      if (donkeyBuyQty > 0) unionAllowedProducts[DONKEY_BLOOD_PRODUCT] = true;
      if (guilingBuyQty > 0) unionAllowedProducts[GUILING_PRODUCT] = true;
      if (aminoBuyQty > 0) unionAllowedProducts[AMINO_PRODUCT] = true;
      if (bushenBuyQty > 0) unionAllowedProducts[BUSHEN_PRODUCT] = true;
      if (norfloxacinBuyQty > 0) unionAllowedProducts[NORFLOXACIN_PRODUCT] = true;
      if (otherTriggered) unionAllowedProducts["维生素AE胶丸"] = true;
      if (province === "辽宁" && liaoningBinglangBuyQty > 0)
        unionAllowedProducts["胡日查六味丸"] = true;
      if (province === "辽宁" && liaoningBaweiBuyQty > 0)
        unionAllowedProducts["八味獐牙菜胶囊"] = true;
      if (fourBuyQty > 0) mergeSet(unionAllowedProducts, FOUR_PRODUCTS);

      // 逐条赠品检查违规赠品
      var invalidGiftCount = 0;

      for (var i3 = 0; i3 < rows.length; i3++) {
        var row2 = rows[i3];
        if (!row2.isGift) continue;

        if (FREE_GIFT_WHITELIST[row2.product]) {
          continue;
        }

        if (!unionAllowedProducts[row2.product]) {
          invalidGiftCount += row2.qty;
          issueDetails.push([
            date_,
            customerCode,
            customerName,
            province,
            "不合格（违规赠品）",
            row2.product,
            row2.qty,
            "该组未触发可赠送【" +
            row2.product +
            "】的活动，或该赠品不属于当前触发活动允许赠品范围。",
          ]);
        }
      }

      // 各活动实际赠送量
      var mainActual = sumQtyBySet(giftQtyByProduct, MAIN_ALLOWED_GIFTS);
      var donkeyActual = getQty(giftQtyByProduct, DONKEY_BLOOD_PRODUCT);
      var guilingActual = getQty(giftQtyByProduct, GUILING_PRODUCT);
      var aminoActual = getQty(giftQtyByProduct, AMINO_PRODUCT);
      var fourActual = sumQtyBySet(giftQtyByProduct, FOUR_PRODUCTS);
      var bushenActual = getQty(giftQtyByProduct, BUSHEN_PRODUCT);
      var norfloxacinActual = getQty(giftQtyByProduct, NORFLOXACIN_PRODUCT);
      var otherActual = otherTriggered ?
        getQty(giftQtyByProduct, "维生素AE胶丸") :
        0;
      var liaoningBinglangActual =
        province === "辽宁" ? getQty(giftQtyByProduct, "胡日查六味丸") : 0;
      var liaoningBaweiActual =
        province === "辽宁" ? getQty(giftQtyByProduct, "八味獐牙菜胶囊") : 0;

      // 活动结果
      var mainResult = resultByCompare(mainActual, mainAllowed, mainBuyQty > 0);
      var donkeyResult = resultByCompare(
        donkeyActual,
        donkeyAllowed,
        donkeyBuyQty > 0
      );
      var guilingResult = resultByCompare(
        guilingActual,
        guilingAllowed,
        guilingBuyQty > 0
      );
      var aminoResult = resultByCompare(
        aminoActual,
        aminoAllowed,
        aminoBuyQty > 0
      );
      var fourResult = resultByCompare(fourActual, fourAllowed, fourBuyQty > 0);
      var bushenResult = resultByCompare(
        bushenActual,
        bushenAllowed,
        bushenBuyQty > 0
      );
      var norfloxacinResult = resultByCompare(
        norfloxacinActual,
        norfloxacinAllowed,
        norfloxacinBuyQty > 0
      );
      var otherResult = resultByCompare(
        otherActual,
        otherAllowed,
        otherTriggered
      );
      var lnBinglangResult = resultByCompare(
        liaoningBinglangActual,
        liaoningBinglangAllowed,
        province === "辽宁" && liaoningBinglangBuyQty > 0
      );
      var lnBaweiResult = resultByCompare(
        liaoningBaweiActual,
        liaoningBaweiAllowed,
        province === "辽宁" && liaoningBaweiBuyQty > 0
      );

      // 记录多赠
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "主品活动",
        mainBuyQty,
        mainAllowed,
        mainActual,
        mainResult
      );
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "驴血活动",
        donkeyBuyQty,
        donkeyAllowed,
        donkeyActual,
        donkeyResult
      );
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "桂灵丸活动",
        guilingBuyQty,
        guilingAllowed,
        guilingActual,
        guilingResult
      );
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "氨基葡萄糖活动",
        aminoBuyQty,
        aminoAllowed,
        aminoActual,
        aminoResult
      );
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "四品活动",
        fourBuyQty,
        fourAllowed,
        fourActual,
        fourResult
      );
      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "补肾丸活动（买1送1）",
        bushenBuyQty,
        bushenAllowed,
        bushenActual,
        bushenResult
      );

      appendActivityIssue(
        issueDetails,
        date_,
        customerCode,
        customerName,
        province,
        "诺氟沙星胶囊活动",
        norfloxacinBuyQty,
        norfloxacinAllowed,
        norfloxacinActual,
        norfloxacinResult
      );

      if (otherTriggered) {
        appendActivityIssue(
          issueDetails,
          date_,
          customerCode,
          customerName,
          province,
          "其他产品活动",
          otherBuyQty,
          otherAllowed,
          otherActual,
          otherResult
        );
      }
      if (province === "辽宁" && liaoningBinglangBuyQty > 0) {
        appendActivityIssue(
          issueDetails,
          date_,
          customerCode,
          customerName,
          province,
          "辽宁专项-槟榔十三味丸",
          liaoningBinglangBuyQty,
          liaoningBinglangAllowed,
          liaoningBinglangActual,
          lnBinglangResult
        );
      }
      if (province === "辽宁" && liaoningBaweiBuyQty > 0) {
        appendActivityIssue(
          issueDetails,
          date_,
          customerCode,
          customerName,
          province,
          "辽宁专项-八味獐牙菜胶囊",
          liaoningBaweiBuyQty,
          liaoningBaweiAllowed,
          liaoningBaweiActual,
          lnBaweiResult
        );
      }

      // 综合结果
      var allResults = [
        mainResult,
        donkeyResult,
        guilingResult,
        aminoResult,
        fourResult,
        bushenResult,
        norfloxacinResult,
        otherResult,
        lnBinglangResult,
        lnBaweiResult,
      ];

      var hasInvalid = invalidGiftCount > 0;
      var hasOver = containsValue(allResults, "不合格（多赠）");

      var overallResult = "合格";
      if (hasInvalid) {
        overallResult = "不合格（违规赠品）";
      } else if (hasOver) {
        overallResult = "不合格（多赠）";
      }

      groupResults.push([
        date_,
        customerCode,
        customerName,
        province,

        mainBuyQty,
        mainAllowed,
        mainActual,
        mainResult,

        donkeyBuyQty,
        donkeyAllowed,
        donkeyActual,
        donkeyResult,

        guilingBuyQty,
        guilingAllowed,
        guilingActual,
        guilingResult,

        aminoBuyQty,
        aminoAllowed,
        aminoActual,
        aminoResult,

        fourBuyQty,
        fourAllowed,
        fourActual,
        fourResult,

        bushenBuyQty,
        bushenAllowed,
        bushenActual,
        bushenResult,

        norfloxacinBuyQty,
        norfloxacinAllowed,
        norfloxacinActual,
        norfloxacinResult,


        otherBuyQty,
        groupFloorPrice,
        otherAllowed,
        otherActual,
        otherResult,

        province === "辽宁" ? liaoningBinglangBuyQty : 0,
        province === "辽宁" ? liaoningBinglangAllowed : 0,
        province === "辽宁" ? liaoningBinglangActual : 0,
        province === "辽宁" ? lnBinglangResult : "未触发",

        province === "辽宁" ? liaoningBaweiBuyQty : 0,
        province === "辽宁" ? liaoningBaweiAllowed : 0,
        province === "辽宁" ? liaoningBaweiActual : 0,
        province === "辽宁" ? lnBaweiResult : "未触发",

        hasInvalid ? "是" : "否",
        overallResult,
      ]);
    }

    // 输出结果
    var wsGroup = getOrCreateSheet(wb, "分组结果");
    var wsIssue = getOrCreateSheet(wb, "问题明细");

    clearSheet(wsGroup);
    clearSheet(wsIssue);

    write2DArray(
      wsGroup,
      [
        [
          "日期",
          "购货单位编号",
          "购货单位",
          "所属省份",
          "主品购买量",
          "主品允许赠送量",
          "主品实际赠送量",
          "主品结果",
          "驴血购买量",
          "驴血允许赠送量",
          "驴血实际赠送量",
          "驴血结果",
          "桂灵丸购买量",
          "桂灵丸允许赠送量",
          "桂灵丸实际赠送量",
          "桂灵丸结果",
          "氨基葡萄糖购买量",
          "氨基葡萄糖允许赠送量",
          "氨基葡萄糖实际赠送量",
          "氨基葡萄糖结果",
          "四品购买量",
          "四品允许赠送量",
          "四品实际赠送量",
          "四品结果",
          "补肾丸购买量",
          "补肾丸允许赠送量",
          "补肾丸实际赠送量",
          "补肾丸结果",
          "诺氟沙星胶囊购买量",
          "诺氟沙星胶囊允许赠送量",
          "诺氟沙星胶囊实际赠送量",
          "诺氟沙星胶囊结果",
          "其他产品购买量",
          "底价金额(取组内一个)",
          "其他产品活动允许赠送量",
          "其他产品活动实际赠送量",
          "其他产品活动结果",
          "辽宁专项-槟榔购买量",
          "辽宁专项-槟榔允许赠送量",
          "辽宁专项-槟榔实际赠送量",
          "辽宁专项-槟榔结果",
          "辽宁专项-八味购买量",
          "辽宁专项-八味允许赠送量",
          "辽宁专项-八味实际赠送量",
          "辽宁专项-八味结果",
          "是否存在违规赠品",
          "综合结果",
        ],
      ].concat(groupResults)
    );

    write2DArray(
      wsIssue,
      [
        [
          "日期",
          "购货单位编号",
          "购货单位",
          "所属省份",
          "问题类型",
          "通用名称",
          "数量",
          "问题说明",
        ],
      ].concat(issueDetails)
    );

    autoFitSheet(wsGroup);
    autoFitSheet(wsIssue);

    showMessage("检查完成！\n已生成页签：分组结果、问题明细");
  } catch (e) {
    showMessage("运行出错：\n" + e.message);
  }
}
