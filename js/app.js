(function () {
  var PAGE_SIZE = 50;
  var PAGES = [
    { id: 'cv', label: 'SPTT KPI-CV' },
    { id: '1a', label: 'SPTT KPI-1A (Focus)' },
    { id: 'lvpt', label: 'SPTT KPI-LVPT' },
    { id: 'mpt', label: 'SPTT KPI-MPT' },
    { id: 'sop', label: 'SPTT KPI-SOP' },
  ];

  var PALETTE = [
    '#3B82F6', '#EC4899', '#10B981', '#F59E0B', '#8B5CF6',
    '#06B6D4', '#F97316', '#EF4444', '#84CC16', '#D946EF',
  ];
  var FIXED_COLORS = {
    New: '#3B82F6',
    SENT: '#06B6D4',
    Received: '#06B6D4',
    PREPARED: '#8B5CF6',
    REVISED: '#F59E0B',
    BUYER: '#F97316',
    CHECK: '#EAB308',
    'T-DWG': '#10B981',
    'DMC Drawing': '#10B981',
    'Toyota DRW': '#10B981',
    RDDP: '#EC4899',
    Actual: '#6366F1',
    'Plan / CO': '#14B8A6',
    'FLAG 2': '#0EA5E9',
    DISUSE: '#EF4444',
    'Kosong (-)': '#FB923C',
  };
  var LIGHT_COLORS = { '#F59E0B': 1, '#EAB308': 1, '#84CC16': 1, '#FB923C': 1 };

  var state = {
    history: [],
    activeEntryId: null,
    activeSheetName: '',
    activeRoute: 'overview',
    activePage: '1a',
    sidebarMini: false,
    slicerCollapsed: {
      status: true,
      toolingOrder: true,
      drawingType: true,
      ag: true,
      design: true,
      specialist: true,
      supplier: true,
    },
    slicerSearch: {},
    filters: {
      status: [],
      toolingOrder: [],
      drawingType: [],
      ag: [],
      design: [],
      specialist: [],
      supplier: [],
    },
    chartFilter: null,
    columnFilters: {},
    openColPopover: null,
    colPopoverSearch: '',
    tableSearch: '',
    tablePage: 1,
    showConcerns: true,
    selectedPart: null,
    historyOpen: false,
    chartInstance: null,
    timelineInstance: null,
    donutToolingInstance: null,
    donutStatusInstance: null,
  };

  function escHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function getActiveEntry() {
    for (var i = 0; i < state.history.length; i++) {
      if (state.history[i].id === state.activeEntryId) return state.history[i];
    }
    return state.history[0] || null;
  }

  function getActiveSheet() {
    var entry = getActiveEntry();
    if (!entry) return null;
    for (var i = 0; i < entry.sheets.length; i++) {
      if (entry.sheets[i].sheetName === state.activeSheetName) {
        return entry.sheets[i];
      }
    }
    return entry.sheets[0] || null;
  }

  function resetAllFilters() {
    state.filters = {
      status: [],
      toolingOrder: [],
      drawingType: [],
      ag: [],
      design: [],
      specialist: [],
      supplier: [],
    };
    state.chartFilter = null;
    state.columnFilters = {};
    state.openColPopover = null;
    state.tablePage = 1;
    render();
  }

  function filterParts(allParts, excludeKey) {
    var f = state.filters;
    return allParts.filter(function (p) {
      if (excludeKey !== 'status' && f.status.length && f.status.indexOf(p.status) === -1) return false;
      if (excludeKey !== 'toolingOrder' && f.toolingOrder.length && f.toolingOrder.indexOf(p.toolingOrder) === -1) return false;
      if (excludeKey !== 'drawingType' && f.drawingType.length && f.drawingType.indexOf(p.drawingType) === -1) return false;
      if (excludeKey !== 'ag' && f.ag.length && f.ag.indexOf(p.agGroup) === -1) return false;
      if (excludeKey !== 'design' && f.design.length && f.design.indexOf(p.designCode) === -1) return false;
      if (excludeKey !== 'specialist' && f.specialist.length && f.specialist.indexOf(p.specialist) === -1) return false;
      if (excludeKey !== 'supplier' && f.supplier.length && f.supplier.indexOf(p.supplierCode) === -1) return false;
      return true;
    });
  }

  function matchesChartFilter(p) {
    var cf = state.chartFilter;
    if (!cf) return true;
    var classify = window.SPTTParser.classifyDrawingStage;
    switch (cf.category) {
      case 'STATUS PART':
        return (p.status || '(Blank)') === cf.series;
      case 'TOOLING ORDER':
        return (p.toolingOrder || '(Blank)') === cf.series;
      case 'Drawing Type':
        return (p.drawingType || '(Blank)') === cf.series;
      case 'F-DWG':
        return classify(p.dwgFPlan, p.dwgFActual) === cf.series;
      case 'G-DWG':
        return classify(p.dwgGPlan, p.dwgGActual) === cf.series;
      case 'H-DWG':
        return classify(p.dwgHPlan, p.dwgHActual) === cf.series;
      case 'RDDP':
        return (
          p.drawingType.toUpperCase().indexOf('RDDP') !== -1 &&
          classify(p.rddpPlan, p.rddpActual) === cf.series
        );
      case 'Off Tool (OT)':
        return classify(p.offToolPlan, p.offToolActual) === cf.series;
      case 'OTOP 100% (SPTT#3.2)':
        return classify(p.otopPlan, p.otopActual) === cf.series;
      case 'CV Joint (SPTT#2.1)':
        return classify(p.cvPlan, p.cvActual) === cf.series;
      case 'LVPT (SPTT#3.3)':
        return classify(p.lvptPlan, p.lvptActual) === cf.series;
      default:
        return true;
    }
  }

  function buildSlicerOptions(parts, getter) {
    var map = {};
    parts.forEach(function (p) {
      var v = getter(p) || '(Blank)';
      map[v] = (map[v] || 0) + 1;
    });
    return Object.keys(map)
      .sort()
      .map(function (k) {
        return { value: k, count: map[k] };
      });
  }

  function getColor(name, idx) {
    if (FIXED_COLORS[name]) return FIXED_COLORS[name];
    if (name.indexOf('FLAG 4') === 0) return '#D946EF';
    return PALETTE[idx % PALETTE.length];
  }

  function groupColumn(parts, category, getter) {
    var map = {};
    parts.forEach(function (p) {
      var v = getter(p) || '(Blank)';
      map[v] = (map[v] || 0) + 1;
    });
    var sorted = Object.keys(map)
      .map(function (k) {
        return [k, map[k]];
      })
      .sort(function (a, b) {
        return b[1] - a[1];
      });
    return {
      category: category,
      segments: sorted.map(function (pair, idx) {
        return {
          name: pair[0],
          color: getColor(pair[0], idx),
          count: pair[1],
        };
      }),
    };
  }

  function buildChartBuckets(parts) {
    var classify = window.SPTTParser.classifyDrawingStage;
    var hasAnyDrawingType = parts.some(function (p) {
      return p.drawingType !== '-';
    });
    var rddpParts = hasAnyDrawingType
      ? parts.filter(function (p) {
          return p.drawingType.toUpperCase().indexOf('RDDP') !== -1;
        })
      : parts;

    var buckets = [
      groupColumn(parts, 'STATUS PART', function (p) { return p.status; }),
      groupColumn(parts, 'TOOLING ORDER', function (p) { return p.toolingOrder; }),
      groupColumn(parts, 'Drawing Type', function (p) { return p.drawingType; }),
      groupColumn(parts, 'F-DWG', function (p) { return classify(p.dwgFPlan, p.dwgFActual); }),
      groupColumn(parts, 'G-DWG', function (p) { return classify(p.dwgGPlan, p.dwgGActual); }),
      groupColumn(parts, 'H-DWG', function (p) { return classify(p.dwgHPlan, p.dwgHActual); }),
      groupColumn(rddpParts, 'RDDP', function (p) { return classify(p.rddpPlan, p.rddpActual); }),
    ];

    var hasOffTool = parts.some(function (p) { return Boolean(p.offToolPlan || p.offToolActual); });
    var hasOtop = parts.some(function (p) { return Boolean(p.otopPlan || p.otopActual); });
    var hasCv = parts.some(function (p) { return Boolean(p.cvPlan || p.cvActual); });
    var hasLvpt = parts.some(function (p) { return Boolean(p.lvptPlan || p.lvptActual); });

    if (state.activePage === 'cv' && hasCv) {
      buckets.push(groupColumn(parts, 'CV Joint (SPTT#2.1)', function (p) { return classify(p.cvPlan, p.cvActual); }));
    }
    if ((state.activePage === '1a' || state.activePage === 'mpt') && (hasOffTool || hasOtop)) {
      if (hasOffTool) buckets.push(groupColumn(parts, 'Off Tool (OT)', function (p) { return classify(p.offToolPlan, p.offToolActual); }));
      if (hasOtop) buckets.push(groupColumn(parts, 'OTOP 100% (SPTT#3.2)', function (p) { return classify(p.otopPlan, p.otopActual); }));
    }
    if (state.activePage === 'lvpt' && hasLvpt) {
      buckets.push(groupColumn(parts, 'LVPT (SPTT#3.3)', function (p) { return classify(p.lvptPlan, p.lvptActual); }));
    }

    return buckets;
  }

  function renderChart(slicerFilteredParts) {
    var container = document.getElementById('overall-chart');
    var legendEl = document.getElementById('chart-legend');
    if (!container || typeof echarts === 'undefined') return;

    var buckets = buildChartBuckets(slicerFilteredParts);
    var legendMap = {};
    var legendItems = [];
    buckets.forEach(function (b) {
      b.segments.forEach(function (s) {
        if (!legendMap[s.name]) {
          legendMap[s.name] = s.color;
          legendItems.push({ name: s.name, color: s.color });
        }
      });
    });

    if (legendEl) {
      legendEl.innerHTML = legendItems
        .map(function (item) {
          return (
            '<span class="legend-item"><span class="legend-dot" style="background:' +
            item.color +
            '"></span>' +
            escHtml(item.name) +
            '</span>'
          );
        })
        .join('');
    }

    if (!state.chartInstance) {
      state.chartInstance = echarts.init(container);
      window.addEventListener('resize', function () {
        if (state.chartInstance) state.chartInstance.resize();
      });
    } else {
      state.chartInstance.resize();
    }

    var categories = buckets.map(function (b) { return b.category; });
    var maxTotal = Math.max.apply(
      null,
      [1].concat(
        buckets.map(function (b) {
          return b.segments.reduce(function (acc, x) { return acc + x.count; }, 0);
        })
      )
    );

    var series = legendItems.map(function (item) {
      return {
        name: item.name,
        type: 'bar',
        stack: 'total',
        barWidth: 34,
        itemStyle: {
          color: item.color,
          borderColor: '#1F2937',
          borderWidth: 1,
        },
        label: {
          show: true,
          position: 'inside',
          fontSize: 11,
          fontWeight: 600,
          color: LIGHT_COLORS[item.color] ? '#0F172A' : '#FFFFFF',
          formatter: function (params) {
            var val = Number(params.value || 0);
            return val >= Math.max(1, maxTotal * 0.04) ? String(val) : '';
          },
        },
        data: buckets.map(function (b) {
          var seg = b.segments.find(function (s) { return s.name === item.name; });
          var count = seg ? seg.count : 0;
          var dimmed =
            state.chartFilter &&
            !(
              state.chartFilter.category === b.category &&
              state.chartFilter.series === item.name
            );
          return {
            value: count,
            itemStyle: { opacity: dimmed ? 0.3 : 1 },
          };
        }),
      };
    });

    series.push({
      name: '__total__',
      type: 'bar',
      stack: 'total',
      barWidth: 34,
      silent: true,
      tooltip: { show: false },
      itemStyle: { color: 'transparent', borderWidth: 0 },
      label: {
        show: true,
        position: 'top',
        distance: 4,
        fontSize: 11,
        fontWeight: 700,
        color: '#252423',
        formatter: function (params) {
          var b = buckets[params.dataIndex];
          if (!b) return '';
          return String(
            b.segments.reduce(function (acc, s) { return acc + s.count; }, 0)
          );
        },
      },
      data: buckets.map(function () { return 0; }),
    });

    state.chartInstance.setOption(
      {
        animationDuration: 220,
        tooltip: {
          trigger: 'axis',
          axisPointer: { type: 'shadow' },
          formatter: function (params) {
            var list = Array.isArray(params) ? params : [];
            var valid = list.filter(function (p) {
              return p.seriesName !== '__total__' && Number(p.value) > 0;
            });
            if (!valid.length) return '';
            var lines = valid.map(function (p) {
              return (
                '<div style="display:flex;justify-content:space-between;gap:14px;"><span><span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:' +
                p.color +
                ';margin-right:6px;"></span>' +
                escHtml(p.seriesName) +
                '</span><strong>' +
                p.value +
                '</strong></div>'
              );
            });
            return (
              '<div style="font-size:12px;"><div style="font-weight:700;margin-bottom:4px;">' +
              escHtml(valid[0].axisValue) +
              '</div>' +
              lines.join('') +
              '</div>'
            );
          },
        },
        grid: { left: 42, right: 14, top: 28, bottom: 50 },
        xAxis: {
          type: 'category',
          data: categories,
          axisLine: { lineStyle: { color: '#D2D0CE' } },
          axisTick: { show: false },
          axisLabel: {
            color: '#252423',
            fontWeight: 600,
            fontSize: 11,
            interval: 0,
            lineHeight: 14,
            formatter: function (val) {
              if (val === 'STATUS PART') return 'STATUS\nPART';
              if (val === 'TOOLING ORDER') return 'TOOLING\nORDER';
              if (val === 'Drawing Type') return 'Drawing\nType';
              return val;
            },
          },
        },
        yAxis: {
          type: 'value',
          minInterval: 1,
          max: Math.ceil(maxTotal * 1.15),
          splitLine: { lineStyle: { color: '#F3F2F1', type: 'dashed' } },
          axisLabel: { color: '#605E5C', fontSize: 11 },
        },
        series: series,
      },
      true
    );

    state.chartInstance.off('click');
    state.chartInstance.on('click', function (params) {
      if (!params.seriesName || params.seriesName === '__total__') return;
      if (Number(params.value || 0) <= 0) return;
      var cat = params.name || '';
      var ser = params.seriesName;
      if (
        state.chartFilter &&
        state.chartFilter.category === cat &&
        state.chartFilter.series === ser
      ) {
        state.chartFilter = null;
      } else {
        state.chartFilter = { category: cat, series: ser };
      }
      state.tablePage = 1;
      render();
    });
  }

  function renderKpiCards(parts) {
    var kpiEl = document.getElementById('kpi-grid');
    if (!kpiEl) return;
    var classify = window.SPTTParser.classifyDrawingStage;
    var total = parts.length;
    var pct = function (n) {
      return total ? ((n / total) * 100).toFixed(1) + '%' : '0%';
    };

    var newCount = parts.filter(function (p) { return p.status === 'New'; }).length;
    var sentCount = parts.filter(function (p) { return p.toolingOrder === 'SENT' || p.toolingOrder === 'Received'; }).length;
    var prepCount = parts.filter(function (p) { return p.toolingOrder === 'PREPARED'; }).length;
    var tdwgCount = parts.filter(function (p) { return p.drawingType === 'T-DWG'; }).length;
    var rddpCount = parts.filter(function (p) { return p.drawingType.toUpperCase().indexOf('RDDP') !== -1; }).length;
    var fActualCount = parts.filter(function (p) { return classify(p.dwgFPlan, p.dwgFActual) === 'Actual'; }).length;
    var attentionCount = parts.filter(function (p) { return p.status === 'DISUSE' || p.status === 'CHECK'; }).length;

    var cards = [
      { cls: 'kpi-purple', label: 'Total Part', val: total, sub: '100% data terfilter', cat: '', ser: '' },
      { cls: 'kpi-purple', label: 'STATUS: New', val: newCount, sub: pct(newCount) + ' dari total', cat: 'STATUS PART', ser: 'New' },
      { cls: 'kpi-blue', label: 'TOOLING: SENT', val: sentCount, sub: pct(sentCount) + ' dari total', cat: 'TOOLING ORDER', ser: 'SENT' },
      { cls: 'kpi-blue', label: 'TOOLING: PREPARED', val: prepCount, sub: pct(prepCount) + ' dari total', cat: 'TOOLING ORDER', ser: 'PREPARED' },
      { cls: 'kpi-cyan', label: 'Drawing: T-DWG', val: tdwgCount, sub: pct(tdwgCount) + ' dari total', cat: 'Drawing Type', ser: 'T-DWG' },
      { cls: 'kpi-cyan', label: 'Drawing: RDDP', val: rddpCount, sub: pct(rddpCount) + ' dari total', cat: 'Drawing Type', ser: 'RDDP' },
      { cls: 'kpi-green', label: 'F-DWG Actual', val: fActualCount, sub: pct(fActualCount) + ' sudah rilis', cat: 'F-DWG', ser: 'Actual' },
      { cls: 'kpi-green', label: 'DISUSE / CHECK', val: attentionCount, sub: pct(attentionCount) + ' perlu cek', cat: 'STATUS PART', ser: 'CHECK' },
    ];

    kpiEl.innerHTML = cards
      .map(function (c) {
        return (
          '<div class="kpi-card ' +
          c.cls +
          '" data-kpi-cat="' +
          escHtml(c.cat) +
          '" data-kpi-ser="' +
          escHtml(c.ser) +
          '">' +
          '<div class="kpi-label">' +
          escHtml(c.label) +
          '</div>' +
          '<div class="kpi-value">' +
          c.val +
          '</div>' +
          '<div class="kpi-sub">' +
          escHtml(c.sub) +
          '</div></div>'
        );
      })
      .join('');

    kpiEl.querySelectorAll('.kpi-card').forEach(function (el) {
      el.onclick = function () {
        var cat = el.getAttribute('data-kpi-cat');
        var ser = el.getAttribute('data-kpi-ser');
        if (!cat) {
          state.chartFilter = null;
        } else if (
          state.chartFilter &&
          state.chartFilter.category === cat &&
          state.chartFilter.series === ser
        ) {
          state.chartFilter = null;
        } else {
          state.chartFilter = { category: cat, series: ser };
        }
        state.tablePage = 1;
        render();
      };
    });
  }

  function renderDonut(elId, instanceKey, categoryName, parts, getter) {
    var el = document.getElementById(elId);
    if (!el || typeof echarts === 'undefined') return;
    if (!state[instanceKey]) {
      state[instanceKey] = echarts.init(el);
    } else {
      state[instanceKey].resize();
    }

    var map = {};
    parts.forEach(function (p) {
      var v = getter(p) || '(Blank)';
      map[v] = (map[v] || 0) + 1;
    });
    var data = Object.keys(map)
      .map(function (k, idx) {
        return {
          name: k,
          value: map[k],
          itemStyle: { color: getColor(k, idx) },
        };
      })
      .sort(function (a, b) {
        return b.value - a.value;
      });

    state[instanceKey].setOption(
      {
        title: {
          text: String(parts.length),
          subtext: 'Parts',
          left: 'center',
          top: '31%',
          itemGap: 2,
          textStyle: { fontSize: 20, fontWeight: 800, color: '#111418' },
          subtextStyle: { fontSize: 11, color: '#5f6670' },
        },
        tooltip: {
          trigger: 'item',
          formatter: '{b}: <strong>{c}</strong> ({d}%)',
        },
        legend: {
          bottom: 0,
          left: 'center',
          itemWidth: 10,
          itemHeight: 10,
          itemGap: 8,
          textStyle: { fontSize: 11, color: '#323130' },
          formatter: function (name) {
            var found = data.find(function (d) { return d.name === name; });
            return found ? name + ' (' + found.value + ')' : name;
          },
        },
        series: [
          {
            name: categoryName,
            type: 'pie',
            radius: ['42%', '65%'],
            center: ['50%', '39%'],
            avoidLabelOverlap: true,
            itemStyle: { borderColor: '#fff', borderWidth: 2 },
            label: { show: false },
            labelLine: { show: false },
            data: data,
          },
        ],
      },
      true
    );

    state[instanceKey].off('click');
    state[instanceKey].on('click', function (params) {
      var ser = params.name;
      if (
        state.chartFilter &&
        state.chartFilter.category === categoryName &&
        state.chartFilter.series === ser
      ) {
        state.chartFilter = null;
      } else {
        state.chartFilter = { category: categoryName, series: ser };
      }
      state.tablePage = 1;
      render();
    });
  }

  function renderTimelineChart(parts) {
    var el = document.getElementById('timeline-chart');
    if (!el || typeof echarts === 'undefined') return;
    if (!state.timelineInstance) {
      state.timelineInstance = echarts.init(el);
    } else {
      state.timelineInstance.resize();
    }

    var monthMap = {};
    function addDate(dateStr, seriesKey) {
      if (!dateStr) return;
      var dt = new Date(dateStr);
      if (Number.isNaN(dt.getTime())) return;
      var ym =
        dt.getFullYear() +
        '-' +
        String(dt.getMonth() + 1).padStart(2, '0');
      if (!monthMap[ym]) {
        monthMap[ym] = {
          label: dt.toLocaleDateString('en-US', { month: 'short', year: 'numeric' }),
          f: 0,
          g: 0,
          h: 0,
          rddp: 0,
        };
      }
      monthMap[ym][seriesKey] += 1;
    }

    parts.forEach(function (p) {
      addDate(p.dwgFActual || p.dwgFPlan, 'f');
      addDate(p.dwgGActual || p.dwgGPlan, 'g');
      addDate(p.dwgHActual || p.dwgHPlan, 'h');
      addDate(p.rddpActual || p.rddpPlan, 'rddp');
    });

    var sortedKeys = Object.keys(monthMap).sort();
    var labels = sortedKeys.map(function (k) { return monthMap[k].label; });

    state.timelineInstance.setOption(
      {
        tooltip: { trigger: 'axis' },
        legend: {
          top: 0,
          right: 8,
          textStyle: { fontSize: 11 },
        },
        grid: { left: 40, right: 16, top: 30, bottom: 26 },
        xAxis: {
          type: 'category',
          data: labels.length ? labels : ['Tidak ada tanggal'],
          axisLabel: { fontSize: 11, color: '#64748b' },
        },
        yAxis: {
          type: 'value',
          min: 0,
          minInterval: 1,
          splitLine: { lineStyle: { color: '#f1f5f9', type: 'dashed' } },
          axisLabel: { fontSize: 11, color: '#64748b' },
        },
        series: [
          {
            name: 'F-DWG',
            type: 'line',
            smooth: 0.15,
            symbolSize: 7,
            itemStyle: { color: '#1d4ed8' },
            areaStyle: { color: 'rgba(29,78,216,0.08)' },
            data: sortedKeys.map(function (k) { return monthMap[k].f; }),
          },
          {
            name: 'G-DWG',
            type: 'line',
            smooth: 0.15,
            symbolSize: 7,
            itemStyle: { color: '#06b6d4' },
            data: sortedKeys.map(function (k) { return monthMap[k].g; }),
          },
          {
            name: 'H-DWG',
            type: 'line',
            smooth: 0.15,
            symbolSize: 7,
            itemStyle: { color: '#8b5cf6' },
            data: sortedKeys.map(function (k) { return monthMap[k].h; }),
          },
          {
            name: 'RDDP',
            type: 'line',
            smooth: 0.15,
            symbolSize: 7,
            itemStyle: { color: '#10b981' },
            data: sortedKeys.map(function (k) { return monthMap[k].rddp; }),
          },
        ],
      },
      true
    );
  }

  function handleUploadFile(file) {
    if (!file) return;
    file.arrayBuffer().then(function (buffer) {
      try {
        var parsed = window.SPTTParser.parseExcelWorkbook(buffer, file.name);
        if (!parsed.sheets.length) {
          alert('File "' + file.name + '" tidak memiliki sheet format SPTT (PART NO / PART NAME).');
          return;
        }
        var primary =
          parsed.sheets.find(function (s) { return s.sheetName === parsed.defaultSheet; }) ||
          parsed.sheets[0];
        var suppliers = [];
        var seen = {};
        primary.parts.forEach(function (p) {
          if (!seen[p.supplierCode]) {
            seen[p.supplierCode] = true;
            suppliers.push(p.supplierCode);
          }
        });
        var entry = {
          id: 'upload-' + Date.now() + '-' + Math.random().toString(36).slice(2, 7),
          fileName: file.name,
          fileSize: file.size,
          uploadedAt: new Date().toISOString(),
          activeSheet: parsed.defaultSheet,
          sheets: parsed.sheets,
          totalParts: primary.parts.length,
          suppliers: suppliers,
          modelName: primary.modelName,
          isDefaultSample: false,
          rawBuffer: buffer,
        };
        window.SPTTHistory.saveUploadHistory(entry).then(function () {
          state.history.unshift(entry);
          state.activeEntryId = entry.id;
          state.activeSheetName = entry.activeSheet;
          resetAllFilters();
        });
      } catch (err) {
        alert('Gagal membaca file Excel: ' + (err && err.message ? err.message : err));
      }
    });
  }

  function exportCsv(sheet, rows) {
    if (!sheet || !rows.length) return;
    var cols = sheet.excelColumns;
    var headers = cols.map(function (c) {
      return c.group ? c.group + ' - ' + c.label : c.label;
    });
    var csvRows = [headers].concat(
      rows.map(function (p) {
        return cols.map(function (c) {
          return p.excelCells[c.key] || '';
        });
      })
    );
    var csv = csvRows
      .map(function (r) {
        return r
          .map(function (cell) {
            return '"' + String(cell).replace(/"/g, '""') + '"';
          })
          .join(',');
      })
      .join('\n');
    var blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = (sheet.modelName || 'SPTT') + '_parts_export.csv';
    a.click();
    URL.revokeObjectURL(url);
  }

  function render() {
    var entry = getActiveEntry();
    var sheet = getActiveSheet();
    var allParts = sheet ? sheet.parts : [];
    var slicerFiltered = filterParts(allParts, null);
    var chartFiltered = slicerFiltered.filter(matchesChartFilter);

    // Apply table search + per-column AutoFilters
    var q = state.tableSearch.trim().toLowerCase();
    var tableRows = chartFiltered.filter(function (p) {
      var colKeys = Object.keys(state.columnFilters);
      for (var i = 0; i < colKeys.length; i++) {
        var k = colKeys[i];
        var allowed = state.columnFilters[k];
        if (allowed && allowed.length && allowed.indexOf(p.excelCells[k] || '-') === -1) {
          return false;
        }
      }
      if (!q) return true;
      return (
        p.partNo.toLowerCase().indexOf(q) !== -1 ||
        p.protoNo.toLowerCase().indexOf(q) !== -1 ||
        p.partName.toLowerCase().indexOf(q) !== -1 ||
        p.supplierCode.toLowerCase().indexOf(q) !== -1 ||
        p.specialist.toLowerCase().indexOf(q) !== -1 ||
        p.designCode.toLowerCase().indexOf(q) !== -1 ||
        p.status.toLowerCase().indexOf(q) !== -1 ||
        p.remarks.toLowerCase().indexOf(q) !== -1
      );
    });

    var totalPages = Math.max(1, Math.ceil(tableRows.length / PAGE_SIZE));
    if (state.tablePage > totalPages) state.tablePage = totalPages;
    var startIdx = (state.tablePage - 1) * PAGE_SIZE;
    var pagedRows = tableRows.slice(startIdx, startIdx + PAGE_SIZE);

    var hasAnyFilter =
      state.filters.status.length ||
      state.filters.toolingOrder.length ||
      state.filters.drawingType.length ||
      state.filters.ag.length ||
      state.filters.design.length ||
      state.filters.specialist.length ||
      state.filters.supplier.length ||
      state.chartFilter ||
      Object.keys(state.columnFilters).length;

    // Topbar Actions (inside PE Digital Workspace navbar)
    var actionsEl = document.getElementById('topbar-actions');
    var sheetOpts = entry
      ? entry.sheets
          .map(function (s) {
            return (
              '<option value="' +
              escHtml(s.sheetName) +
              '"' +
              (s.sheetName === (sheet && sheet.sheetName) ? ' selected' : '') +
              '>' +
              escHtml(s.sheetName) +
              '</option>'
            );
          })
          .join('')
        : '';

    actionsEl.innerHTML =
      '<span class="active-file-pill" title="' +
      escHtml(entry ? entry.fileName : '') +
      '">📄 ' +
      escHtml(entry ? entry.fileName : '-') +
      '</span>' +
      (entry && entry.sheets.length > 1
        ? '<select id="sheet-select" class="sheet-select" title="Pilih Sheet">' +
          sheetOpts +
          '</select>'
        : '') +
      (hasAnyFilter
        ? '<button id="btn-reset-all" class="btn btn-danger-soft">↺ Reset Filter</button>'
        : '') +
      '<button id="btn-export-csv" class="btn">⬇ Export</button>' +
      '<button id="btn-open-history" class="btn btn-secondary">🕘 Riwayat <span class="badge-count">' +
      state.history.length +
      '</span></button>' +
      '<input id="file-upload-input" type="file" accept=".xls,.xlsx,.xlsm" style="display:none" />' +
      '<button id="btn-upload-excel" class="btn btn-primary">⬆ Upload Excel</button>';

    // Sidebar active state & mini mode
    var sidebarEl = document.getElementById('sidebar');
    if (sidebarEl) {
      sidebarEl.classList.toggle('mini', state.sidebarMini);
    }
    document.querySelectorAll('#sidebar-nav a[data-route]').forEach(function (a) {
      a.classList.toggle('active', a.getAttribute('data-route') === state.activeRoute);
    });

    var dashboardBody = document.getElementById('dashboard-body');
    var mainView = document.getElementById('main-view');
    var existingSoon = document.getElementById('soon-view');

    if (state.activeRoute !== 'overview') {
      dashboardBody.style.display = 'none';
      if (!existingSoon) {
        existingSoon = document.createElement('div');
        existingSoon.id = 'soon-view';
        existingSoon.style.width = '100%';
        mainView.appendChild(existingSoon);
      }
      var soonTitle =
        state.activeRoute === 'submission'
          ? 'Supplier Submission'
          : 'Risk Map Maker';
      existingSoon.style.display = 'block';
      existingSoon.innerHTML =
        '<div class="soonpage">' +
        '<div style="font-size:44px;">🚧</div>' +
        '<h2>' +
        soonTitle +
        ' <span style="font-size:13px;background:#fff3dc;color:#a45c00;padding:3px 10px;border-radius:999px;vertical-align:middle;">Coming Soon</span></h2>' +
        '<p>Fitur <strong>' +
        soonTitle +
        '</strong> sedang dalam tahap pengembangan di PE Digital Workspace.</p>' +
        '<button id="btn-back-overview" class="btn btn-primary">← Kembali ke Overview</button>' +
        '</div>';
      var backBtn = document.getElementById('btn-back-overview');
      if (backBtn) {
        backBtn.onclick = function () {
          state.activeRoute = 'overview';
          render();
        };
      }
      bindEvents(tableRows, sheet);
      return;
    }

    if (existingSoon) existingSoon.style.display = 'none';
    dashboardBody.style.display = 'flex';

    // Banner
    document.getElementById('hero-banner').innerHTML =
      '<h2>' +
      escHtml(sheet ? sheet.modelName : 'D91N') +
      ' Supplier Production Preparation</h2>' +
      '<span class="hero-total-pill">Total: ' +
      allParts.length +
      ' Parts</span>';

    // Active Filters Bar
    var activeBar = document.getElementById('active-filters-bar');
    var chips = [];
    var labelMap = {
      status: 'STATUS',
      toolingOrder: 'TOOLING ORDER',
      drawingType: 'Drawing Type',
      ag: 'A/G',
      design: 'DESIGN',
      specialist: 'TRACKER',
      supplier: 'SUPPLIER',
    };
    Object.keys(labelMap).forEach(function (k) {
      state.filters[k].forEach(function (val) {
        chips.push(
          '<span class="filter-chip">' +
            escHtml(labelMap[k] + ': ' + val) +
            ' <button data-rm-filter="' +
            k +
            '" data-rm-val="' +
            escHtml(val) +
            '">×</button></span>'
        );
      });
    });
    if (state.chartFilter) {
      chips.push(
        '<span class="filter-chip">' +
          escHtml('Grafik ' + state.chartFilter.category + ': ' + state.chartFilter.series) +
          ' <button id="btn-rm-chart-filter">×</button></span>'
      );
    }
    Object.keys(state.columnFilters).forEach(function (colKey) {
      var colObj = sheet && sheet.excelColumns.find(function (c) { return c.key === colKey; });
      var colName = colObj ? colObj.label : colKey;
      chips.push(
        '<span class="filter-chip">' +
          escHtml('Kolom ' + colName + ': ' + state.columnFilters[colKey].join(', ')) +
          ' <button data-rm-col="' +
          escHtml(colKey) +
          '">×</button></span>'
      );
    });

    if (chips.length > 0) {
      activeBar.style.display = 'flex';
      activeBar.innerHTML =
        '<span class="active-filters-title">Filter Aktif (' +
        tableRows.length +
        ' / ' +
        allParts.length +
        ' part):</span>' +
        chips.join('') +
        '<button id="btn-reset-bar" style="margin-left:auto;background:none;border:none;color:#a4262c;font-weight:700;font-size:11px;cursor:pointer;">Reset Semua</button>';
    } else {
      activeBar.style.display = 'none';
    }

    // KPI Cards + Chart Title + Charts
    renderKpiCards(slicerFiltered);
    document.getElementById('chart-title').textContent =
      '① Overall status : Ringkasan Kolom Excel (' + slicerFiltered.length + ' Part)';
    renderChart(slicerFiltered);
    renderTimelineChart(slicerFiltered);
    renderDonut('donut-tooling', 'donutToolingInstance', 'TOOLING ORDER', slicerFiltered, function (p) { return p.toolingOrder; });
    renderDonut('donut-status', 'donutStatusInstance', 'STATUS PART', slicerFiltered, function (p) { return p.status; });

    // Table Section
    var cols = sheet ? sheet.excelColumns : [];
    var headerGroups = [];
    cols.forEach(function (col) {
      var t = col.group || '';
      var last = headerGroups[headerGroups.length - 1];
      if (last && last.title === t) last.colSpan += 1;
      else headerGroups.push({ title: t, colSpan: 1 });
    });
    var hasGroups = headerGroups.some(function (g) { return g.title !== ''; });

    var tableCard = document.getElementById('table-section');
    var concernHtml = '';
    if (sheet && sheet.concernItems.length && state.showConcerns) {
      concernHtml =
        '<div class="concern-banner">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">' +
        '<strong style="color:#92400e;">⚠ Concern Items (' + sheet.concernItems.length + ')</strong>' +
        '<button id="btn-hide-concerns" style="background:none;border:none;color:#64748b;cursor:pointer;font-size:11px;">Tutup</button>' +
        '</div>' +
        '<ul style="margin:0;padding-left:18px;">' +
        sheet.concernItems
          .map(function (c) {
            return '<li><strong>' + escHtml(c.supplier) + ':</strong> ' + escHtml(c.description) + '</li>';
          })
          .join('') +
        '</ul></div>';
    }

    var theadHtml = '';
    if (hasGroups) {
      theadHtml +=
        '<tr class="group-row">' +
        headerGroups
          .map(function (g) {
            return '<th colspan="' + g.colSpan + '">' + escHtml(g.title) + '</th>';
          })
          .join('') +
        '</tr>';
    }
    theadHtml +=
      '<tr class="col-row">' +
      cols
        .map(function (col) {
          var isFiltered = Boolean(state.columnFilters[col.key] && state.columnFilters[col.key].length);
          var isOpen = state.openColPopover === col.key;
          var popoverHtml = '';
          if (isOpen) {
            var optMap = {};
            chartFiltered.forEach(function (p) {
              var v = p.excelCells[col.key] || '-';
              optMap[v] = (optMap[v] || 0) + 1;
            });
            var cq = state.colPopoverSearch.trim().toLowerCase();
            var opts = Object.keys(optMap)
              .sort()
              .filter(function (v) { return !cq || v.toLowerCase().indexOf(cq) !== -1; });
            popoverHtml =
              '<div class="col-popover" data-popover="1">' +
              '<div class="col-popover-head"><span>Filter: ' +
              escHtml(col.label) +
              '</span>' +
              (isFiltered
                ? '<button data-clear-col="' + escHtml(col.key) + '" style="background:none;border:none;color:#e11d48;font-size:10px;font-weight:700;cursor:pointer;">Clear</button>'
                : '') +
              '</div>' +
              '<div style="padding:6px;border-bottom:1px solid #e2e8f0;">' +
              '<input id="col-popover-search" type="text" value="' +
              escHtml(state.colPopoverSearch) +
              '" placeholder="Cari nilai..." style="width:100%;padding:4px 6px;font-size:11px;border:1px solid #cbd5e1;" />' +
              '</div>' +
              '<div class="col-popover-list">' +
              opts
                .map(function (v) {
                  var checked = (state.columnFilters[col.key] || []).indexOf(v) !== -1;
                  return (
                    '<label style="display:flex;justify-content:space-between;align-items:center;padding:3px 4px;font-size:11px;cursor:pointer;">' +
                    '<span style="display:flex;align-items:center;gap:5px;min-width:0;"><input type="checkbox" data-col-chk="' +
                    escHtml(col.key) +
                    '" data-col-val="' +
                    escHtml(v) +
                    '"' +
                    (checked ? ' checked' : '') +
                    ' style="accent-color:#0d9488;" /><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' +
                    escHtml(v) +
                    '</span></span><span style="color:#64748b;font-size:10px;">' +
                    optMap[v] +
                    '</span></label>'
                  );
                })
                .join('') +
              '</div>' +
              '<div style="padding:6px;border-top:1px solid #e2e8f0;background:#f8fafc;text-align:right;">' +
              '<button id="btn-close-popover" class="btn btn-primary" style="padding:2px 8px;font-size:11px;">Tutup</button>' +
              '</div></div>';
          }
          return (
            '<th><div class="th-inner"><span>' +
            escHtml(col.label) +
            '</span><button class="col-filter-btn ' +
            (isFiltered ? 'active' : '') +
            '" data-col-filter="' +
            escHtml(col.key) +
            '" title="Filter kolom ' +
            escHtml(col.label) +
            '">' +
            (isFiltered ? '⧩' : '▼') +
            '</button></div>' +
            popoverHtml +
            '</th>'
          );
        })
        .join('') +
      '</tr>';

    var tbodyHtml = pagedRows.length
      ? pagedRows
          .map(function (p) {
            return (
              '<tr class="' +
              (p.isCancelled ? 'row-cancelled' : '') +
              '" data-part-id="' +
              escHtml(p.id) +
              '">' +
              cols
                .map(function (col) {
                  var val = p.excelCells[col.key] || '-';
                  var cls = '';
                  if (col.label.toUpperCase() === 'PART NO') cls = 'part-no-cell';
                  if (col.label.toUpperCase() === 'PART NAME') cls = 'part-name-cell';
                  return '<td class="' + cls + '">' + escHtml(val) + '</td>';
                })
                .join('') +
              '</tr>'
            );
          })
          .join('')
      : '<tr><td colspan="' +
        Math.max(1, cols.length) +
        '" style="text-align:center;padding:24px;color:#64748b;">Tidak ada part yang sesuai dengan filter yang dipilih.</td></tr>';

    var paginationHtml =
      totalPages > 1
        ? '<div class="pagination-bar"><span>Baris ' +
          (startIdx + 1) +
          '–' +
          Math.min(startIdx + PAGE_SIZE, tableRows.length) +
          ' dari ' +
          tableRows.length +
          ' part</span><div style="display:flex;align-items:center;gap:6px;">' +
          '<button id="btn-prev-page" class="btn btn-secondary" style="padding:2px 8px;"' +
          (state.tablePage <= 1 ? ' disabled' : '') +
          '>‹</button>' +
          '<span>Hal ' +
          state.tablePage +
          ' / ' +
          totalPages +
          '</span>' +
          '<button id="btn-next-page" class="btn btn-secondary" style="padding:2px 8px;"' +
          (state.tablePage >= totalPages ? ' disabled' : '') +
          '>›</button></div></div>'
        : '';

    tableCard.innerHTML =
      '<div class="table-controls">' +
      '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">' +
      '<h2 class="card-title" style="text-decoration:underline;text-decoration-color:#0d9488;text-underline-offset:4px;">List :</h2>' +
      '<span style="font-size:12px;color:#475569;">Menampilkan <strong>' +
      tableRows.length +
      '</strong> dari ' +
      allParts.length +
      ' part (' +
      cols.length +
      ' kolom s/d DUE DATE)</span>' +
      '</div>' +
      '<input id="table-search-input" class="search-input" type="text" value="' +
      escHtml(state.tableSearch) +
      '" placeholder="Cari Part No, Proto, Nama, Supplier..." />' +
      '</div>' +
      concernHtml +
      '<div class="table-scroll"><table class="excel-table"><thead>' +
      theadHtml +
      '</thead><tbody>' +
      tbodyHtml +
      '</tbody></table></div>' +
      paginationHtml;

    // Right Slicers Panel
    var slicerDefs = [
      { key: 'status', title: 'STATUS', getter: function (p) { return p.status; }, searchable: true },
      { key: 'toolingOrder', title: 'TOOLING ORDER', getter: function (p) { return p.toolingOrder; }, searchable: false },
      { key: 'drawingType', title: 'Drawing Type', getter: function (p) { return p.drawingType; }, searchable: false },
      { key: 'ag', title: 'A/G', getter: function (p) { return p.agGroup; }, searchable: false },
      { key: 'design', title: 'DESIGN', getter: function (p) { return p.designCode; }, searchable: true },
      { key: 'specialist', title: 'TRACKER', getter: function (p) { return p.specialist; }, searchable: true },
      { key: 'supplier', title: 'SUPPLIER', getter: function (p) { return p.supplierCode; }, searchable: true },
    ];

    var slicersEl = document.getElementById('slicers-panel');
    slicersEl.innerHTML =
      '<div class="slicers-heading">Filter Data</div>' +
      slicerDefs
        .map(function (def) {
          var opts = buildSlicerOptions(filterParts(allParts, def.key), def.getter);
          if ((def.key === 'ag' || def.key === 'design') && !opts.some(function (o) { return o.value !== '-'; })) {
            return '';
          }
          var selected = state.filters[def.key];
          var isCol = state.slicerCollapsed[def.key];
          var sq = (state.slicerSearch[def.key] || '').trim().toLowerCase();
          var visibleOpts = sq
            ? opts.filter(function (o) { return o.value.toLowerCase().indexOf(sq) !== -1; })
            : opts;

          return (
            '<div class="slicer-card">' +
            '<div class="slicer-header" data-toggle-slicer="' + def.key + '">' +
            '<div class="slicer-title-row">' +
            '<span>' + (isCol ? '▸' : '▾') + '</span>' +
            '<span>' + escHtml(def.title) + '</span>' +
            '<span style="font-weight:400;color:#605e5c;font-size:10px;">(' + opts.length + ')</span>' +
            (selected.length ? '<span class="badge-count">' + selected.length + '</span>' : '') +
            '</div>' +
            (selected.length
              ? '<button class="icon-btn" data-clear-slicer="' + def.key + '" title="Reset ' + escHtml(def.title) + '">✕</button>'
              : '') +
            '</div>' +
            (isCol
              ? ''
              : '<div class="slicer-body">' +
                (def.searchable && opts.length > 6
                  ? '<input type="text" data-slicer-search="' +
                    def.key +
                    '" value="' +
                    escHtml(state.slicerSearch[def.key] || '') +
                    '" placeholder="Cari ' +
                    escHtml(def.title) +
                    '..." style="width:100%;padding:4px 8px;margin-bottom:6px;font-size:11px;border:1px solid #cbd5e1;border-radius:2px;" />'
                  : '') +
                '<div class="slicer-list">' +
                visibleOpts
                  .map(function (o) {
                    var chk = selected.indexOf(o.value) !== -1;
                    return (
                      '<div class="slicer-option ' +
                      (chk ? 'checked' : '') +
                      '"><label><input type="checkbox" data-slicer-chk="' +
                      def.key +
                      '" data-slicer-val="' +
                      escHtml(o.value) +
                      '"' +
                      (chk ? ' checked' : '') +
                      ' /><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' +
                      escHtml(o.value) +
                      '</span></label><span style="font-size:11px;color:#605e5c;">' +
                      o.count +
                      '</span></div>'
                    );
                  })
                  .join('') +
                '</div></div>') +
            '</div>'
          );
        })
        .join('');

    var uniqSup = buildSlicerOptions(slicerFiltered, function (p) { return p.supplierCode; }).length;
    var uniqDes = buildSlicerOptions(slicerFiltered, function (p) { return p.designCode; }).filter(function (o) { return o.value !== '-'; }).length;
    var uniqTrk = buildSlicerOptions(slicerFiltered, function (p) { return p.specialist; }).length;
    slicersEl.innerHTML +=
      '<div style="margin-top:6px;padding:10px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;font-size:11px;color:#475569;display:grid;gap:4px;">' +
      '<div style="font-weight:700;color:#0f172a;margin-bottom:2px;">Ringkasan Data Aktif</div>' +
      '<div style="display:flex;justify-content:space-between;"><span>Total Part</span><strong>' + slicerFiltered.length + '</strong></div>' +
      '<div style="display:flex;justify-content:space-between;"><span>Supplier Unik</span><strong>' + uniqSup + '</strong></div>' +
      '<div style="display:flex;justify-content:space-between;"><span>Design Code</span><strong>' + uniqDes + '</strong></div>' +
      '<div style="display:flex;justify-content:space-between;"><span>Tracker / PIC</span><strong>' + uniqTrk + '</strong></div>' +
      '</div>';

    // Part Detail Modal
    var modalRoot = document.getElementById('modal-root');
    if (state.selectedPart && sheet) {
      var sp = state.selectedPart;
      modalRoot.innerHTML =
        '<div id="part-modal-overlay" class="overlay center">' +
        '<div class="modal-box" id="part-modal-box">' +
        '<div class="modal-head">' +
        '<div><div style="font-size:11px;opacity:0.85;">SUPPLIER: ' +
        escHtml(sp.supplierCode) +
        ' • STATUS: ' +
        escHtml(sp.status) +
        ' • DESIGN: ' +
        escHtml(sp.designCode) +
        '</div><div style="font-weight:700;font-size:14px;">' +
        escHtml(sp.partNo + ' — ' + sp.partName) +
        '</div></div>' +
        '<button id="btn-close-modal" class="icon-btn" style="color:#fff;font-size:16px;">✕</button>' +
        '</div>' +
        '<div class="modal-grid">' +
        sheet.excelColumns
          .map(function (c) {
            return (
              '<div style="border-bottom:1px solid #f1f5f9;padding-bottom:6px;">' +
              '<div style="font-size:11px;color:#64748b;">' +
              escHtml(c.group ? c.group + ' — ' + c.label : c.label) +
              '</div><div style="font-weight:600;margin-top:2px;">' +
              escHtml(sp.excelCells[c.key] || '-') +
              '</div></div>'
            );
          })
          .join('') +
        '</div></div></div>';
    } else {
      modalRoot.innerHTML = '';
    }

    // History Drawer
    var drawerRoot = document.getElementById('drawer-root');
    if (state.historyOpen) {
      drawerRoot.innerHTML =
        '<div id="history-overlay" class="overlay right">' +
        '<div class="drawer-box" id="history-box">' +
        '<div style="padding:12px 16px;border-bottom:1px solid #e1dfdd;background:#faf9f8;display:flex;justify-content:space-between;align-items:center;">' +
        '<strong style="font-size:14px;">🕘 Riwayat Upload Excel (' + state.history.length + ')</strong>' +
        '<button id="btn-close-history" class="icon-btn" style="font-size:16px;">✕</button>' +
        '</div>' +
        '<div style="padding:14px;border-bottom:1px solid #e1dfdd;">' +
        '<input id="drawer-file-input" type="file" accept=".xls,.xlsx,.xlsm" style="display:none" />' +
        '<div id="drawer-dropzone" class="dropzone">' +
        '<div style="font-weight:600;color:#0f766e;">⬆ Klik atau drag & drop file Excel (.xls / .xlsx)</div>' +
        '<div style="font-size:11px;color:#605e5c;margin-top:4px;">Setiap file tersimpan di riwayat browser Anda</div>' +
        '</div></div>' +
        '<div style="flex:1;overflow-y:auto;padding:12px;display:flex;flex-direction:column;gap:8px;">' +
        state.history
          .map(function (item) {
            var isActive = entry && item.id === entry.id;
            return (
              '<div class="history-item ' + (isActive ? 'active' : '') + '">' +
              '<div style="display:flex;justify-content:space-between;gap:8px;">' +
              '<strong>📄 ' + escHtml(item.fileName) + '</strong>' +
              (isActive
                ? '<span style="background:#0f766e;color:#fff;font-size:10px;padding:1px 6px;border-radius:3px;">Aktif</span>'
                : '') +
              '</div>' +
              '<div style="font-size:11px;color:#605e5c;margin-top:4px;">Model: ' +
              escHtml(item.modelName) +
              ' • ' +
              item.totalParts +
              ' Parts • ' +
              new Date(item.uploadedAt).toLocaleString('id-ID') +
              '</div>' +
              '<div style="display:flex;justify-content:flex-end;gap:6px;margin-top:8px;">' +
              (item.rawBuffer
                ? '<button class="btn" data-dl-history="' + escHtml(item.id) + '" style="padding:3px 8px;font-size:11px;">⬇ Unduh</button>'
                : '') +
              (!item.isDefaultSample
                ? '<button class="btn btn-danger-soft" data-del-history="' + escHtml(item.id) + '" style="padding:3px 8px;font-size:11px;">Hapus</button>'
                : '') +
              (!isActive
                ? '<button class="btn btn-primary" data-use-history="' + escHtml(item.id) + '" style="padding:3px 10px;font-size:11px;">Buka</button>'
                : '') +
              '</div></div>'
            );
          })
          .join('') +
        '</div></div></div>';
    } else {
      drawerRoot.innerHTML = '';
    }

    bindEvents(tableRows, sheet);
  }

  function bindEvents(tableRows, sheet) {
    var el;
    if ((el = document.getElementById('sheet-select'))) {
      el.onchange = function (e) {
        state.activeSheetName = e.target.value;
        resetAllFilters();
      };
    }
    if ((el = document.getElementById('btn-reset-all'))) el.onclick = resetAllFilters;
    if ((el = document.getElementById('btn-reset-bar'))) el.onclick = resetAllFilters;
    if ((el = document.getElementById('btn-export-csv'))) {
      el.onclick = function () { exportCsv(sheet, tableRows); };
    }
    if ((el = document.getElementById('btn-open-history'))) {
      el.onclick = function () { state.historyOpen = true; render(); };
    }
    if ((el = document.getElementById('btn-upload-excel'))) {
      el.onclick = function () { document.getElementById('file-upload-input').click(); };
    }
    if ((el = document.getElementById('file-upload-input'))) {
      el.onchange = function (e) {
        if (e.target.files[0]) handleUploadFile(e.target.files[0]);
      };
    }
    if ((el = document.getElementById('collapse'))) {
      el.onclick = function () {
        state.sidebarMini = !state.sidebarMini;
        render();
        setTimeout(function () {
          if (state.chartInstance) state.chartInstance.resize();
          if (state.timelineInstance) state.timelineInstance.resize();
          if (state.donutToolingInstance) state.donutToolingInstance.resize();
          if (state.donutStatusInstance) state.donutStatusInstance.resize();
        }, 220);
      };
    }
    document.querySelectorAll('#sidebar-nav a[data-route]').forEach(function (a) {
      a.onclick = function (e) {
        e.preventDefault();
        state.activeRoute = a.getAttribute('data-route') || 'overview';
        render();
      };
    });
    document.querySelectorAll('[data-rm-filter]').forEach(function (btn) {
      btn.onclick = function () {
        var k = btn.getAttribute('data-rm-filter');
        var v = btn.getAttribute('data-rm-val');
        state.filters[k] = state.filters[k].filter(function (x) { return x !== v; });
        state.tablePage = 1;
        render();
      };
    });
    if ((el = document.getElementById('btn-rm-chart-filter'))) {
      el.onclick = function () { state.chartFilter = null; state.tablePage = 1; render(); };
    }
    document.querySelectorAll('[data-rm-col]').forEach(function (btn) {
      btn.onclick = function () {
        delete state.columnFilters[btn.getAttribute('data-rm-col')];
        state.tablePage = 1;
        render();
      };
    });
    if ((el = document.getElementById('btn-hide-concerns'))) {
      el.onclick = function () { state.showConcerns = false; render(); };
    }
    if ((el = document.getElementById('table-search-input'))) {
      el.oninput = function (e) {
        state.tableSearch = e.target.value;
        state.tablePage = 1;
        var pos = e.target.selectionStart;
        render();
        var inp = document.getElementById('table-search-input');
        if (inp) { inp.focus(); inp.setSelectionRange(pos, pos); }
      };
    }
    if ((el = document.getElementById('btn-prev-page'))) {
      el.onclick = function () { state.tablePage = Math.max(1, state.tablePage - 1); render(); };
    }
    if ((el = document.getElementById('btn-next-page'))) {
      el.onclick = function () { state.tablePage += 1; render(); };
    }

    // Column AutoFilter buttons
    document.querySelectorAll('[data-col-filter]').forEach(function (btn) {
      btn.onclick = function (e) {
        e.stopPropagation();
        var key = btn.getAttribute('data-col-filter');
        state.colPopoverSearch = '';
        state.openColPopover = state.openColPopover === key ? null : key;
        render();
      };
    });
    if ((el = document.getElementById('col-popover-search'))) {
      el.onclick = function (e) { e.stopPropagation(); };
      el.oninput = function (e) {
        state.colPopoverSearch = e.target.value;
        var pos = e.target.selectionStart;
        render();
        var inp = document.getElementById('col-popover-search');
        if (inp) { inp.focus(); inp.setSelectionRange(pos, pos); }
      };
    }
    document.querySelectorAll('[data-col-chk]').forEach(function (chk) {
      chk.onclick = function (e) { e.stopPropagation(); };
      chk.onchange = function () {
        var k = chk.getAttribute('data-col-chk');
        var v = chk.getAttribute('data-col-val');
        var cur = state.columnFilters[k] || [];
        if (chk.checked) {
          if (cur.indexOf(v) === -1) cur.push(v);
          state.columnFilters[k] = cur;
        } else {
          cur = cur.filter(function (x) { return x !== v; });
          if (cur.length) state.columnFilters[k] = cur;
          else delete state.columnFilters[k];
        }
        state.tablePage = 1;
        render();
      };
    });
    document.querySelectorAll('[data-clear-col]').forEach(function (btn) {
      btn.onclick = function (e) {
        e.stopPropagation();
        delete state.columnFilters[btn.getAttribute('data-clear-col')];
        state.tablePage = 1;
        render();
      };
    });
    if ((el = document.getElementById('btn-close-popover'))) {
      el.onclick = function (e) { e.stopPropagation(); state.openColPopover = null; render(); };
    }

    // Row click -> Part Detail Modal
    document.querySelectorAll('[data-part-id]').forEach(function (tr) {
      tr.onclick = function () {
        var id = tr.getAttribute('data-part-id');
        if (sheet) {
          state.selectedPart = sheet.parts.find(function (p) { return p.id === id; }) || null;
          render();
        }
      };
    });
    if ((el = document.getElementById('part-modal-overlay'))) {
      el.onclick = function () { state.selectedPart = null; render(); };
    }
    if ((el = document.getElementById('part-modal-box'))) {
      el.onclick = function (e) { e.stopPropagation(); };
    }
    if ((el = document.getElementById('btn-close-modal'))) {
      el.onclick = function () { state.selectedPart = null; render(); };
    }

    // Slicers
    document.querySelectorAll('[data-toggle-slicer]').forEach(function (hdr) {
      hdr.onclick = function () {
        var k = hdr.getAttribute('data-toggle-slicer');
        state.slicerCollapsed[k] = !state.slicerCollapsed[k];
        render();
      };
    });
    document.querySelectorAll('[data-clear-slicer]').forEach(function (btn) {
      btn.onclick = function (e) {
        e.stopPropagation();
        state.filters[btn.getAttribute('data-clear-slicer')] = [];
        state.tablePage = 1;
        render();
      };
    });
    document.querySelectorAll('[data-slicer-search]').forEach(function (inp) {
      inp.oninput = function (e) {
        var k = inp.getAttribute('data-slicer-search');
        state.slicerSearch[k] = e.target.value;
        var pos = e.target.selectionStart;
        render();
        var nextInp = document.querySelector('[data-slicer-search="' + k + '"]');
        if (nextInp) { nextInp.focus(); nextInp.setSelectionRange(pos, pos); }
      };
    });
    document.querySelectorAll('[data-slicer-chk]').forEach(function (chk) {
      chk.onchange = function () {
        var k = chk.getAttribute('data-slicer-chk');
        var v = chk.getAttribute('data-slicer-val');
        var arr = state.filters[k];
        if (chk.checked) {
          if (arr.indexOf(v) === -1) arr.push(v);
        } else {
          state.filters[k] = arr.filter(function (x) { return x !== v; });
        }
        state.tablePage = 1;
        render();
      };
    });

    // History Drawer
    if ((el = document.getElementById('history-overlay'))) {
      el.onclick = function () { state.historyOpen = false; render(); };
    }
    if ((el = document.getElementById('history-box'))) {
      el.onclick = function (e) { e.stopPropagation(); };
    }
    if ((el = document.getElementById('btn-close-history'))) {
      el.onclick = function () { state.historyOpen = false; render(); };
    }
    if ((el = document.getElementById('drawer-dropzone'))) {
      el.onclick = function () { document.getElementById('drawer-file-input').click(); };
      el.ondragover = function (e) { e.preventDefault(); el.classList.add('dragging'); };
      el.ondragleave = function () { el.classList.remove('dragging'); };
      el.ondrop = function (e) {
        e.preventDefault();
        el.classList.remove('dragging');
        if (e.dataTransfer.files[0]) handleUploadFile(e.dataTransfer.files[0]);
      };
    }
    if ((el = document.getElementById('drawer-file-input'))) {
      el.onchange = function (e) {
        if (e.target.files[0]) handleUploadFile(e.target.files[0]);
      };
    }
    document.querySelectorAll('[data-use-history]').forEach(function (btn) {
      btn.onclick = function () {
        var id = btn.getAttribute('data-use-history');
        var found = state.history.find(function (h) { return h.id === id; });
        if (found) {
          state.activeEntryId = found.id;
          state.activeSheetName = found.activeSheet;
          state.historyOpen = false;
          resetAllFilters();
        }
      };
    });
    document.querySelectorAll('[data-del-history]').forEach(function (btn) {
      btn.onclick = function () {
        var id = btn.getAttribute('data-del-history');
        window.SPTTHistory.deleteUploadHistory(id).then(function () {
          state.history = state.history.filter(function (h) { return h.id !== id; });
          if (state.activeEntryId === id && state.history.length) {
            state.activeEntryId = state.history[0].id;
            state.activeSheetName = state.history[0].activeSheet;
          }
          render();
        });
      };
    });
    document.querySelectorAll('[data-dl-history]').forEach(function (btn) {
      btn.onclick = function () {
        var id = btn.getAttribute('data-dl-history');
        var found = state.history.find(function (h) { return h.id === id; });
        if (found && found.rawBuffer) {
          var blob = new Blob([found.rawBuffer], { type: 'application/vnd.ms-excel' });
          var url = URL.createObjectURL(blob);
          var a = document.createElement('a');
          a.href = url;
          a.download = found.fileName;
          a.click();
          URL.revokeObjectURL(url);
        }
      };
    });
  }

  function init() {
    var defaults = window.__DEFAULT_EXCEL_DATASETS__ || [];
    window.SPTTHistory.getAllUploadHistory()
      .then(function (items) {
        var existingIds = {};
        items.forEach(function (i) { existingIds[i.id] = true; });
        var saves = defaults
          .filter(function (d) { return !existingIds[d.id]; })
          .map(function (d) { return window.SPTTHistory.saveUploadHistory(d); });
        return Promise.all(saves).then(function () {
          return window.SPTTHistory.getAllUploadHistory();
        });
      })
      .then(function (items) {
        state.history = items.length ? items : defaults;
        if (state.history.length) {
          var proj = state.history.find(function (i) { return i.id === 'default-d91n-project'; }) || state.history[0];
          state.activeEntryId = proj.id;
          state.activeSheetName = proj.activeSheet;
        }
        render();
      })
      .catch(function () {
        state.history = defaults;
        if (state.history.length) {
          state.activeEntryId = state.history[0].id;
          state.activeSheetName = state.history[0].activeSheet;
        }
        render();
      });
  }

  document.addEventListener('DOMContentLoaded', init);
})();
