(function () {
  window.runAamRtiExport = async function () {
    try {
      var tableEl = document.querySelector('#demo-dt-basic');
      if (!tableEl) {
        if (window.AndroidBridge) {
          window.AndroidBridge.onExportError('Daily Report table not found. Please open View Report -> Daily Entry Report first.');
        }
        return;
      }

      var CUTOFF_DATE = new Date(2025, 0, 1); // 1 January 2025
      var MONTHS = {
        january: 0, february: 1, march: 2, april: 3, may: 4, june: 5,
        july: 6, august: 7, september: 8, october: 9, november: 10, december: 11
      };

      function parseEntryDate(str) {
        var m = str.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/);
        if (m) {
          var day = parseInt(m[1], 10);
          var month = MONTHS[m[2].toLowerCase()];
          var year = parseInt(m[3], 10);
          if (month !== undefined) return new Date(year, month, day);
        }
        var d = new Date(str);
        return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
      }

      // Dynamically detect "OPD Total" column (defaults to index 4)
      var headers = Array.from(tableEl.querySelectorAll('thead th'))
        .map(function (th) { return th.childNodes[0].textContent.replace(/\s+/g, ' ').trim(); });
      var detectedIdx = headers.findIndex(function (h) { return /^opd\s*total$/i.test(h); });
      var opdTotalIdx = detectedIdx !== -1 ? detectedIdx : 4;

      var rowNodes = (window.jQuery && jQuery.fn.DataTable && jQuery.fn.DataTable.isDataTable(tableEl))
        ? jQuery(tableEl).DataTable().rows().nodes().toArray()
        : Array.from(tableEl.querySelectorAll('tbody tr'));

      var records = rowNodes.map(function (tr) {
        var tds = tr.querySelectorAll('td');
        if (tds.length <= opdTotalIdx) return null;

        var dateStr = tds[0].textContent.replace(/\s+/g, ' ').trim();
        var dateObj = parseEntryDate(dateStr);
        if (!dateObj || dateObj < CUTOFF_DATE) return null;

        var opdAttendance = parseInt(tds[opdTotalIdx].textContent.replace(/\s+/g, ' ').trim(), 10) || 0;
        var monthLabel = dateObj.toLocaleString('en-US', { month: 'long', year: 'numeric' });
        var monthSortKey = dateObj.getFullYear() * 100 + (dateObj.getMonth() + 1);

        return {
          dateStr: dateStr,
          dateObj: dateObj,
          opdAttendance: opdAttendance,
          monthLabel: monthLabel,
          monthSortKey: monthSortKey
        };
      }).filter(Boolean);

      if (!records.length) {
        if (window.AndroidBridge) {
          window.AndroidBridge.onExportError('No entries found from January 2025 onwards.');
        }
        return;
      }

      var monthMap = new Map();
      records.forEach(function (rec) {
        if (!monthMap.has(rec.monthLabel)) {
          monthMap.set(rec.monthLabel, { sortKey: rec.monthSortKey, rows: [] });
        }
        monthMap.get(rec.monthLabel).rows.push(rec);
      });

      var sortedMonths = Array.from(monthMap.entries())
        .sort(function (a, b) { return a[1].sortKey - b[1].sortKey; })
        .map(function (entry) {
          var label = entry[0];
          var group = entry[1];
          group.rows.sort(function (a, b) { return a.dateObj - b.dateObj; });
          var totalVal = group.rows.reduce(function (sum, r) { return sum + r.opdAttendance; }, 0);
          return {
            label: label,
            sheetName: label.slice(0, 31),
            rows: group.rows,
            totalVal: totalVal
          };
        });

      function loadXLSX() {
        return new Promise(function (resolve) {
          if (window.XLSX) return resolve(window.XLSX);
          var s = document.createElement('script');
          s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
          s.onload = function () { resolve(window.XLSX); };
          s.onerror = function () { resolve(null); };
          document.head.appendChild(s);
        });
      }

      var XLSX = await loadXLSX();

      if (XLSX) {
        var wb = XLSX.utils.book_new();
        wb.Workbook = { CalcPr: { fullCalcOnLoad: true } };

        // 1. Front Page: Monthly Summary (writes both formula 'f' and cached value 'v')
        var summaryData = [
          [],
          ['Facility Name: ', '', 'Data from: HMIS, AAM Portal, Offline Records'],
          ['Health Block: '],
          ['District: '],
          ['Facility Category: '],
          ['HFR ID: '],
          [],
          [],
          ['Month', 'Total OPD Attendance']
        ];

        sortedMonths.forEach(function (m) {
          var lastRow = m.rows.length + 1;
          summaryData.push([
            m.label,
            {
              t: 'n',
              v: m.totalVal,
              f: "SUM('" + m.sheetName + "'!B2:B" + lastRow + ")"
            }
          ]);
        });

        var summaryWs = XLSX.utils.aoa_to_sheet(summaryData);
        summaryWs['!cols'] = [{ wch: 23 }, { wch: 25 }, { wch: 42 }];
        XLSX.utils.book_append_sheet(wb, summaryWs, 'Monthly Summary');

        // 2. Month-wise Sheets (Jan 2025 onwards, no Total row at bottom)
        sortedMonths.forEach(function (m) {
          var sheetData = [
            ['Entry Date', 'OPD Attendance', '', 'New OPD Registrations', ''],
            [m.rows[0].dateStr, m.rows[0].opdAttendance, '', 'Follow-up OPD Visits', '']
          ];
          for (var i = 1; i < m.rows.length; i++) {
            sheetData.push([m.rows[i].dateStr, m.rows[i].opdAttendance]);
          }
          var ws = XLSX.utils.aoa_to_sheet(sheetData);
          ws['!cols'] = [{ wch: 19 }, { wch: 18 }, { wch: 5 }, { wch: 26 }, { wch: 17 }];
          XLSX.utils.book_append_sheet(wb, ws, m.sheetName);
        });

        var base64Xlsx = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
        window.AndroidBridge.saveExcelFile(base64Xlsx, 'AAM_RTI_OPD_Report_Jan2025_Onwards.xlsx');
      } else {
        // Fallback multi-sheet Excel XML (.xls) if CDN is blocked by network/CSP
        var esc = function (s) {
          return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        };
        var xml = '<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>' +
          '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">' +
          '<Worksheet ss:Name="Monthly Summary"><Table>' +
          '<Row/>' +
          '<Row><Cell><Data ss:Type="String">Facility Name: </Data></Cell><Cell/><Cell><Data ss:Type="String">Data from: HMIS, AAM Portal, Offline Records</Data></Cell></Row>' +
          '<Row><Cell><Data ss:Type="String">Health Block: </Data></Cell></Row>' +
          '<Row><Cell><Data ss:Type="String">District: </Data></Cell></Row>' +
          '<Row><Cell><Data ss:Type="String">Facility Category: </Data></Cell></Row>' +
          '<Row><Cell><Data ss:Type="String">HFR ID: </Data></Cell></Row>' +
          '<Row/><Row/>' +
          '<Row><Cell><Data ss:Type="String">Month</Data></Cell><Cell><Data ss:Type="String">Total OPD Attendance</Data></Cell></Row>';

        sortedMonths.forEach(function (m) {
          var n = m.rows.length;
          xml += '<Row><Cell><Data ss:Type="String">' + esc(m.label) + '</Data></Cell>' +
            '<Cell ss:Formula="=SUM(\'' + esc(m.sheetName) + '\'!R2C2:R' + (n + 1) + 'C2)"><Data ss:Type="Number">' + m.totalVal + '</Data></Cell></Row>';
        });
        xml += '</Table></Worksheet>';

        sortedMonths.forEach(function (m) {
          xml += '<Worksheet ss:Name="' + esc(m.sheetName) + '"><Table>' +
            '<Row><Cell><Data ss:Type="String">Entry Date</Data></Cell><Cell><Data ss:Type="String">OPD Attendance</Data></Cell><Cell/><Cell><Data ss:Type="String">New OPD Registrations</Data></Cell><Cell/></Row>' +
            '<Row><Cell><Data ss:Type="String">' + esc(m.rows[0].dateStr) + '</Data></Cell><Cell><Data ss:Type="Number">' + m.rows[0].opdAttendance + '</Data></Cell><Cell/><Cell><Data ss:Type="String">Follow-up OPD Visits</Data></Cell><Cell/></Row>';
          for (var i = 1; i < m.rows.length; i++) {
            xml += '<Row><Cell><Data ss:Type="String">' + esc(m.rows[i].dateStr) + '</Data></Cell><Cell><Data ss:Type="Number">' + m.rows[i].opdAttendance + '</Data></Cell></Row>';
          }
          xml += '</Table></Worksheet>';
        });
        xml += '</Workbook>';

        var base64Xml = btoa(unescape(encodeURIComponent(xml)));
        window.AndroidBridge.saveExcelFile(base64Xml, 'AAM_RTI_OPD_Report_Jan2025_Onwards.xls');
      }
    } catch (err) {
      if (window.AndroidBridge) {
        window.AndroidBridge.onExportError('Export failed: ' + err.message);
      }
    }
  };
})();
