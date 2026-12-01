(function (global) {
  function getXLSX() {
    if (typeof XLSX !== 'undefined') return XLSX;
    if (typeof require === 'function') return require('xlsx');
    throw new Error('SheetJS (XLSX) tidak ditemukan.');
  }

  function cleanStr(val) {
    if (val === null || val === undefined) return '';
    return String(val).replace(/\s+/g, ' ').replace(/^'+/, '').trim();
  }

  function isEmptyMarker(val) {
    var lower = val.toLowerCase();
    return (
      !val ||
      val === '-' ||
      val === '--' ||
      lower === 'n/a' ||
      lower === '#n/a'
    );
  }

  function formatExcelDate(val) {
    var xlsxLib = getXLSX();
    if (val === null || val === undefined) return null;
    if (val instanceof Date && !Number.isNaN(val.getTime())) {
      return val.toLocaleDateString('en-US', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
      });
    }
    if (typeof val === 'number' && val > 20000 && val < 90000) {
      var parsed = xlsxLib.SSF.parse_date_code(val);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        var dt = new Date(parsed.y, parsed.m - 1, parsed.d);
        return dt.toLocaleDateString('en-US', {
          day: '2-digit',
          month: 'short',
          year: 'numeric',
        });
      }
    }
    var str = cleanStr(val);
    if (isEmptyMarker(str)) return null;
    if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
      var d2 = new Date(str.slice(0, 10) + 'T00:00:00');
      if (!Number.isNaN(d2.getTime())) {
        return d2.toLocaleDateString('en-US', {
          day: '2-digit',
          month: 'short',
          year: 'numeric',
        });
      }
    }
    return str;
  }

  function formatRawExcelCell(val) {
    var xlsxLib = getXLSX();
    if (val === null || val === undefined) return '';
    if (val instanceof Date && !Number.isNaN(val.getTime())) {
      return val.toLocaleDateString('en-US', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
      });
    }
    if (typeof val === 'number' && val > 20000 && val < 90000) {
      var parsed = xlsxLib.SSF.parse_date_code(val);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        var dt = new Date(parsed.y, parsed.m - 1, parsed.d);
        return dt.toLocaleDateString('en-US', {
          day: '2-digit',
          month: 'short',
          year: 'numeric',
        });
      }
    }
    return cleanStr(val);
  }

  function findHeaderRow(rows) {
    for (var r = 0; r < Math.min(25, rows.length); r++) {
      var row = rows[r] || [];
      var joined = row.map(function (c) {
        return cleanStr(c).toUpperCase();
      }).join('|');
      if (joined.indexOf('PART NO') !== -1 && joined.indexOf('PART NAME') !== -1) {
        return r;
      }
    }
    return -1;
  }

  function buildColumnMap(rows, headerRow) {
    var maxHeaderRow = Math.min(headerRow + 6, rows.length - 1);
    var maxCols = Math.min(
      75,
      Math.max.apply(
        null,
        rows.slice(headerRow, maxHeaderRow + 1).map(function (r) {
          return r ? r.length : 0;
        })
      )
    );

    function colText(c, fromR, toR) {
      if (fromR === undefined) fromR = headerRow;
      if (toR === undefined) toR = maxHeaderRow;
      var parts = [];
      for (var r = fromR; r <= toR; r++) {
        var v = cleanStr(rows[r] && rows[r][c]);
        if (v) parts.push(v.toUpperCase());
      }
      return parts.join(' | ');
    }

    function findExact(label, fromR, toR) {
      if (fromR === undefined) fromR = headerRow;
      if (toR === undefined) toR = headerRow + 1;
      var target = label.toUpperCase();
      for (var c = 0; c < maxCols; c++) {
        for (var r = fromR; r <= Math.min(toR, maxHeaderRow); r++) {
          if (cleanStr(rows[r] && rows[r][c]).toUpperCase() === target) return c;
        }
      }
      return -1;
    }

    function findIncludes(substr, fromR, toR, startCol, endCol) {
      if (fromR === undefined) fromR = headerRow;
      if (toR === undefined) toR = maxHeaderRow;
      if (startCol === undefined) startCol = 0;
      if (endCol === undefined) endCol = maxCols - 1;
      var target = substr.toUpperCase();
      for (var c = startCol; c <= Math.min(endCol, maxCols - 1); c++) {
        if (colText(c, fromR, toR).indexOf(target) !== -1) return c;
      }
      return -1;
    }

    function findPlanActualPair(anchorCol, searchSpan) {
      if (searchSpan === undefined) searchSpan = 5;
      if (anchorCol === -1) return { co: -1, plan: -1, actual: -1 };
      var co = -1;
      var plan = -1;
      var actual = -1;
      for (var c = anchorCol; c <= Math.min(anchorCol + searchSpan, maxCols - 1); c++) {
        var txt = colText(c, headerRow + 2, maxHeaderRow);
        if (co === -1 && txt.indexOf('DWG CO') !== -1) {
          co = c;
        } else if (plan === -1 && (txt.indexOf('PLAN') !== -1 || txt.indexOf('PLANNING') !== -1)) {
          plan = c;
        } else if (actual === -1 && txt.indexOf('ACTUAL') !== -1) {
          actual = c;
        }
      }
      if (plan === -1) plan = co !== -1 ? co : anchorCol;
      if (actual === -1 && plan + 1 < maxCols) actual = plan + 1;
      return { co: co, plan: plan, actual: actual };
    }

    var no = findExact('NO.');
    var proto = findExact('PROTO');
    var partNo = findExact('PART NO');
    var ag = findExact('A/G');
    var partName = findExact('PART NAME');
    var supplier = findExact('SUPPLIER');
    var tracker = findExact('TRACKER');
    var design = findExact('DESIGN');
    var status = findExact('STATUS');
    var toolingOrder = findIncludes('TOOLING ORDER', headerRow, headerRow + 2);
    var drawingType = findIncludes('DRAWING TYPE', headerRow, headerRow + 3);

    var fAnchor = findIncludes('F-DWG', headerRow, headerRow + 3);
    if (fAnchor === -1) fAnchor = findExact('F', headerRow + 1, headerRow + 3);
    var gAnchor = findIncludes('G-DWG', headerRow, headerRow + 3);
    if (gAnchor === -1) gAnchor = findExact('G', headerRow + 1, headerRow + 3);
    var hAnchor = findIncludes('H-DWG', headerRow, headerRow + 3);
    if (hAnchor === -1) hAnchor = findExact('H', headerRow + 1, headerRow + 3);
    var rddpAnchor = findIncludes('RDDP', headerRow + 1, headerRow + 3, Math.max(0, drawingType + 1));

    var fPair = findPlanActualPair(fAnchor, 3);
    var gPair = findPlanActualPair(gAnchor, 3);
    var hPair = findPlanActualPair(hAnchor, 3);
    var rddpPair = findPlanActualPair(rddpAnchor, 3);

    var offToolAnchor = findIncludes('OFF TOOL (OT)', headerRow, maxHeaderRow);
    var cvAnchor = findIncludes('CV JOINT CHECK', headerRow, maxHeaderRow);
    var otopAnchor = findIncludes('OTOP 100%', headerRow, maxHeaderRow);
    var lvptAnchor = findIncludes('LVPT', headerRow, maxHeaderRow);

    var offToolPair = findPlanActualPair(offToolAnchor, 2);
    var cvPair = findPlanActualPair(cvAnchor, 2);
    var otopPair = findPlanActualPair(otopAnchor, 2);
    var lvptPair = findPlanActualPair(lvptAnchor, 2);

    var remarks = findIncludes('REMARKS', headerRow, headerRow + 2, 0, 65);
    var pic = findExact('PIC', headerRow, headerRow + 2);
    var dueDate = findIncludes('DUE DATE', headerRow, headerRow + 2, 0, 65);

    var dataStartRow = headerRow + 5;
    for (var r = headerRow + 3; r < Math.min(headerRow + 10, rows.length); r++) {
      var row = rows[r] || [];
      var pName = partName !== -1 ? cleanStr(row[partName]) : '';
      var pNo = partNo !== -1 ? cleanStr(row[partNo]) : '';
      var noVal = no !== -1 ? cleanStr(row[no]) : '';
      if (pName && pNo && noVal) {
        dataStartRow = r;
        break;
      }
    }

    return {
      no: no,
      proto: proto,
      partNo: partNo,
      ag: ag,
      partName: partName,
      supplier: supplier,
      tracker: tracker,
      design: design,
      status: status,
      toolingOrder: toolingOrder,
      drawingType: drawingType,
      dwgFPlan: fPair.plan,
      dwgFActual: fPair.actual,
      dwgGPlan: gPair.plan,
      dwgGActual: gPair.actual,
      dwgHPlan: hPair.plan,
      dwgHActual: hPair.actual,
      rddpPlan: rddpPair.plan,
      rddpActual: rddpPair.actual,
      offToolPlan: offToolPair.plan,
      offToolActual: offToolPair.actual,
      cvPlan: cvPair.plan,
      cvActual: cvPair.actual,
      otopPlan: otopPair.plan,
      otopActual: otopPair.actual,
      lvptPlan: lvptPair.plan,
      lvptActual: lvptPair.actual,
      remarks: remarks,
      pic: pic,
      dueDate: dueDate,
      dataStartRow: dataStartRow,
    };
  }

  function buildExcelColumns(rows, merges, headerRow, dataStartRow, startCol, endCol) {
    var maxHeaderR = Math.min(headerRow + 5, Math.max(headerRow, dataStartRow - 1));

    function getHeaderText(r, c) {
      var direct = cleanStr(rows[r] && rows[r][c]);
      if (direct) return direct;
      for (var i = 0; i < merges.length; i++) {
        var m = merges[i];
        if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) {
          var mergedVal = cleanStr(rows[m.s.r] && rows[m.s.r][m.s.c]);
          if (mergedVal) return mergedVal;
        }
      }
      return '';
    }

    var skipTopBanners = {
      'SPTT#1': true,
      'TECHNICAL MATERIAL STATUS': true,
      'SPTT DOCUMENT': true,
      '➀. TPR': true,
      'OFF TOOL PREAPARATION': true,
      'OFF TOOL OFF PROCESS PREPARATION': true,
    };

    var result = [];
    for (var c = startCol; c <= endCol; c++) {
      var rawLevels = [];
      for (var r = headerRow; r <= maxHeaderR; r++) {
        var txt = getHeaderText(r, c);
        if (txt && !/^\d+$/.test(txt) && rawLevels[rawLevels.length - 1] !== txt) {
          rawLevels.push(txt);
        }
      }
      var filtered = rawLevels.filter(function (t) {
        return !skipTopBanners[t.toUpperCase()];
      });
      var levels = filtered.length > 0 ? filtered : rawLevels;
      var group = '';
      var label = 'Col ' + c;
      if (levels.length === 1) {
        label = levels[0];
      } else if (levels.length >= 2) {
        group = levels[levels.length - 2];
        label = levels[levels.length - 1];
      }
      result.push({ key: 'c_' + c, group: group, label: label });
    }
    return result;
  }

  function getCell(row, col) {
    if (col < 0 || col >= row.length) return '';
    return row[col];
  }

  function parseMomFormSheet(rows, merges, sheetName, fileName) {
    var headerRow = findHeaderRow(rows);
    if (headerRow === -1) return null;

    var cols = buildColumnMap(rows, headerRow);
    var startCol = cols.no >= 0 ? cols.no : 1;
    var endCol =
      cols.dueDate >= startCol
        ? cols.dueDate
        : Math.min(60, ((rows[headerRow] && rows[headerRow].length) || 55) - 1);

    var excelColumns = buildExcelColumns(
      rows,
      merges,
      headerRow,
      cols.dataStartRow,
      startCol,
      endCol
    );

    var titleRow = rows[1] || [];
    var rawTitle = titleRow.map(cleanStr).filter(Boolean).join(' — ');
    var supplierHeader = cleanStr(rows[1] && rows[1][1]);
    var modelMatch =
      rawTitle.match(/\b([A-Z]\d{2,3}[A-Z]?)\b/) ||
      fileName.match(/\b([A-Z]\d{2,3}[A-Z]?)\b/);
    var modelName = modelMatch ? modelMatch[1] : 'D91N';

    var parts = [];
    var concernItems = [];
    var inConcernSection = false;
    var lastPartNo = '';
    var lastSupplier = '';
    var lastSpecialist = '';
    var lastStatus = '';

    for (var r = cols.dataStartRow; r < rows.length; r++) {
      var row = rows[r] || [];
      var colNo = cleanStr(getCell(row, cols.no));
      var colProto = cleanStr(getCell(row, cols.proto));
      var colPartNo = cleanStr(getCell(row, cols.partNo));
      var colAg = cleanStr(getCell(row, cols.ag));
      var colPartName = cleanStr(getCell(row, cols.partName));
      var colSupplier = cleanStr(getCell(row, cols.supplier));

      if (
        colNo.toLowerCase() === 'no.' ||
        colSupplier.toLowerCase().indexOf('concern item') !== -1
      ) {
        inConcernSection = true;
        continue;
      }

      if (inConcernSection) {
        if (colNo || colPartNo || colPartName) {
          concernItems.push({
            no: colNo || String(concernItems.length + 1),
            supplier: colPartNo || supplierHeader || 'Concern',
            description: colPartName || colSupplier,
          });
        }
        continue;
      }

      if (colNo.toLowerCase().indexOf('ex.') === 0) continue;
      if (!colPartName && !colNo) continue;
      if (!colPartNo && !colPartName) continue;

      var isSubRow = !colPartNo;
      var effectivePartNo = colPartNo || lastPartNo;
      var effectiveSupplier =
        colSupplier || (isSubRow ? lastSupplier : '') || supplierHeader || '(Blank)';
      var rawTracker = cleanStr(getCell(row, cols.tracker));
      var effectiveSpecialist =
        rawTracker || (isSubRow ? lastSpecialist : '') || '(Blank)';
      var rawStatus = cleanStr(getCell(row, cols.status));
      var effectiveStatus =
        rawStatus || (isSubRow ? lastStatus : '') || '(Blank)';
      var rawDesign = cleanStr(getCell(row, cols.design));
      var designCode = isEmptyMarker(rawDesign) ? '-' : rawDesign;

      if (colPartNo) {
        lastPartNo = colPartNo;
        lastSupplier = colSupplier;
        lastSpecialist = rawTracker;
        lastStatus = rawStatus;
      }

      var excelCells = {};
      for (var i = 0; i < excelColumns.length; i++) {
        var colDef = excelColumns[i];
        var colIdx = Number(colDef.key.slice(2));
        var formatted = formatRawExcelCell(getCell(row, colIdx));
        excelCells[colDef.key] = formatted || '-';
      }

      var remarks = cleanStr(getCell(row, cols.remarks));
      var isCancelled =
        remarks.toLowerCase().indexOf('cancel') !== -1 ||
        effectiveStatus.toLowerCase().indexOf('disuse') !== -1;

      parts.push({
        id: sheetName + '-' + r + '-' + effectivePartNo,
        no: colNo || String(parts.length + 1),
        excelCells: excelCells,
        protoNo: isEmptyMarker(colProto) ? '-' : colProto,
        partNo: effectivePartNo,
        agGroup: isEmptyMarker(colAg) ? '-' : colAg,
        partName: colPartName,
        supplierCode: effectiveSupplier,
        specialist: effectiveSpecialist,
        designCode: designCode,
        status: effectiveStatus,
        toolingOrder: cleanStr(getCell(row, cols.toolingOrder)) || '-',
        drawingType: cleanStr(getCell(row, cols.drawingType)) || '-',
        dwgFPlan:
          formatExcelDate(getCell(row, cols.dwgFPlan)) ||
          formatExcelDate(getCell(row, cols.dwgFPlan - 1)),
        dwgFActual: formatExcelDate(getCell(row, cols.dwgFActual)),
        dwgGPlan:
          formatExcelDate(getCell(row, cols.dwgGPlan)) ||
          formatExcelDate(getCell(row, cols.dwgGPlan - 1)),
        dwgGActual: formatExcelDate(getCell(row, cols.dwgGActual)),
        dwgHPlan:
          formatExcelDate(getCell(row, cols.dwgHPlan)) ||
          formatExcelDate(getCell(row, cols.dwgHPlan - 1)),
        dwgHActual: formatExcelDate(getCell(row, cols.dwgHActual)),
        rddpPlan:
          formatExcelDate(getCell(row, cols.rddpPlan)) ||
          formatExcelDate(getCell(row, cols.rddpPlan - 1)),
        rddpActual: formatExcelDate(getCell(row, cols.rddpActual)),
        offToolPlan: formatExcelDate(getCell(row, cols.offToolPlan)),
        offToolActual: formatExcelDate(getCell(row, cols.offToolActual)),
        cvPlan: formatExcelDate(getCell(row, cols.cvPlan)),
        cvActual: formatExcelDate(getCell(row, cols.cvActual)),
        otopPlan: formatExcelDate(getCell(row, cols.otopPlan)),
        otopActual: formatExcelDate(getCell(row, cols.otopActual)),
        lvptPlan: formatExcelDate(getCell(row, cols.lvptPlan)),
        lvptActual: formatExcelDate(getCell(row, cols.lvptActual)),
        remarks: remarks,
        isCancelled: isCancelled,
      });
    }

    return {
      sheetName: sheetName,
      modelName: modelName,
      title: rawTitle || modelName + ' Supplier Production Preparation',
      supplierHeader: supplierHeader,
      excelColumns: excelColumns,
      parts: parts,
      concernItems: concernItems,
    };
  }

  function parseExcelWorkbook(buffer, fileName) {
    var xlsxLib = getXLSX();
    var workbook = xlsxLib.read(buffer, { type: 'array', cellDates: true });
    var parsedSheets = [];

    for (var i = 0; i < workbook.SheetNames.length; i++) {
      var sheetName = workbook.SheetNames[i];
      var worksheet = workbook.Sheets[sheetName];
      if (!worksheet || !worksheet['!ref']) continue;

      var previewRows = xlsxLib.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: '',
        range: { s: { r: 0, c: 0 }, e: { r: 20, c: 20 } },
      });
      if (findHeaderRow(previewRows) === -1) continue;

      var rows = xlsxLib.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: '',
      });
      var merges = worksheet['!merges'] || [];
      var parsed = parseMomFormSheet(rows, merges, sheetName, fileName);
      if (parsed && parsed.parts.length > 0) {
        parsedSheets.push(parsed);
      }
    }

    var preferred =
      parsedSheets.find(function (s) {
        return s.sheetName.toLowerCase().indexOf('form') !== -1;
      }) ||
      parsedSheets.slice().sort(function (a, b) {
        return b.parts.length - a.parts.length;
      })[0];

    return {
      sheets: parsedSheets,
      defaultSheet: preferred ? preferred.sheetName : workbook.SheetNames[0] || '',
    };
  }

  function classifyDrawingStage(plan, actual) {
    var a = (actual || '').toUpperCase();
    var p = (plan || '').toUpperCase();
    if (a.indexOf('DISUSE') !== -1 || p.indexOf('DISUSE') !== -1) return 'DISUSE';
    if (actual) return 'Actual';
    if (plan) return 'Plan / CO';
    return 'Kosong (-)';
  }

  global.SPTTParser = {
    parseExcelWorkbook: parseExcelWorkbook,
    classifyDrawingStage: classifyDrawingStage,
  };
})(typeof window !== 'undefined' ? window : globalThis);
