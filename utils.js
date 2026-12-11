/**
 * utils.js
 * 负责本地 Excel/CSV 解析、时间日期格式统一清洗、HTML 表格渲染与 Excel/模板导出
 */

const ExcelUtils = (() => {
  /**
   * 读取本地 Excel 或 CSV 文件，返回首张工作表的 JSON 数组（按表头去空格）
   */
  function readExcelFile(file) {
    return new Promise((resolve, reject) => {
      if (typeof XLSX === 'undefined') {
        reject(new Error('未找到本地 Excel 解析库，请确认 lib/xlsx.full.min.js 已正确下载！'));
        return;
      }

      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          // 使用 raw: true 获取底层原始值，避免不同电脑时区导致的时间偏移
          const workbook = XLSX.read(data, { type: 'array', raw: true });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];

          const rawRows = XLSX.utils.sheet_to_json(worksheet, {
            defval: '',
            raw: true
          });

          // 清洗表头前后可能存在的隐藏空格
          const cleanedRows = rawRows.map((row) => {
            const cleanObj = {};
            Object.keys(row).forEach((key) => {
              cleanObj[String(key).trim()] = row[key];
            });
            return cleanObj;
          });

          resolve({
            sheetName: firstSheetName,
            rows: cleanedRows
          });
        } catch (err) {
          reject(new Error('表格解析失败：' + err.message));
        }
      };
      reader.onerror = () => reject(new Error('文件读取失败，请检查文件是否被占用'));
      reader.readAsArrayBuffer(file);
    });
  }

  /**
   * 补零辅助函数
   */
  function pad2(num) {
    return String(num).padStart(2, '0');
  }

  /**
   * 将 Excel 序列号（如 46359 或 46359.709722）无时区偏差地转为年月日时分秒对象
   */
  function excelSerialToParts(serial) {
    const days = Math.floor(serial);
    const frac = serial - days;
    // Excel 日期基准：1899-12-30（兼容 1900 闰年序列）
    const utcMs = Date.UTC(1899, 11, 30) + days * 86400000;
    const d = new Date(utcMs);

    const totalSeconds = Math.round(frac * 86400);
    const hours = Math.floor(totalSeconds / 3600) % 24;
    const minutes = Math.floor((totalSeconds % 3600) / 60);
    const seconds = totalSeconds % 60;

    return {
      year: d.getUTCFullYear(),
      month: d.getUTCMonth() + 1,
      day: d.getUTCDate(),
      hours,
      minutes,
      seconds
    };
  }

  /**
   * 统一日期格式为 'YYYY-MM-DD'
   * 支持：Excel 序列号、'2026-12-3'、'2026/12/03'、'2026-12-03 10:30:00' 等
   */
  function normalizeDate(val) {
    if (val === null || val === undefined || val === '') return '';

    if (typeof val === 'number' && !Number.isNaN(val)) {
      const p = excelSerialToParts(val);
      return `${p.year}-${pad2(p.month)}-${pad2(p.day)}`;
    }

    const str = String(val).trim();
    const match = str.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (match) {
      return `${match[1]}-${pad2(match[2])}-${pad2(match[3])}`;
    }
    return '';
  }

  /**
   * 统一时间格式为 'HH:MM'
   * 支持：Excel 小数时间 (0.33333 -> '08:00')、'8:00'、'08:00:00'、'2026-12-02 10:30-12:30'
   */
  function normalizeTimeHM(val) {
    if (val === null || val === undefined || val === '') return '';

    if (typeof val === 'number' && !Number.isNaN(val)) {
      const p = excelSerialToParts(val);
      return `${pad2(p.hours)}:${pad2(p.minutes)}`;
    }

    const str = String(val).trim();
    // 若包含完整日期，先去掉日期部分，避免误匹配
    const withoutDate = str.replace(/^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\s*/, '');
    const match = withoutDate.match(/(\d{1,2}):(\d{1,2})/);
    if (match) {
      return `${pad2(match[1])}:${pad2(match[2])}`;
    }
    return '';
  }

  /**
   * 从《学员补录详情》或《pclv》的课次时间（如 '2026-12-02 10:30-12:30'）
   * 提取统一格式的开始时间：'YYYY-MM-DD HH:MM'
   */
  function extractStartDateTime(val) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val === 'number') {
      const p = excelSerialToParts(val);
      return `${p.year}-${pad2(p.month)}-${pad2(p.day)} ${pad2(p.hours)}:${pad2(p.minutes)}`;
    }
    const str = String(val).trim();
    const datePart = normalizeDate(str);
    const timePart = normalizeTimeHM(str);
    if (datePart && timePart) {
      return `${datePart} ${timePart}`;
    }
    return '';
  }

  /**
   * 合并《取消课工单》的“取消课日期”与“起始时间”为 'YYYY-MM-DD HH:MM'
   */
  function combineDateAndTime(dateVal, timeVal) {
    const d = normalizeDate(dateVal);
    const t = normalizeTimeHM(timeVal);
    if (d && t) return `${d} ${t}`;
    return '';
  }

  /**
   * 将任意日期时间字段解析为本地 JS Date 对象（用于计算小时差）
   */
  function parseToDateObj(val) {
    if (val === null || val === undefined || val === '') return null;

    if (typeof val === 'number' && !Number.isNaN(val)) {
      const p = excelSerialToParts(val);
      return new Date(p.year, p.month - 1, p.day, p.hours, p.minutes, p.seconds);
    }

    const str = String(val).trim();
    const match = str.match(
      /(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/
    );
    if (match) {
      return new Date(
        Number(match[1]),
        Number(match[2]) - 1,
        Number(match[3]),
        Number(match[4] || 0),
        Number(match[5] || 0),
        Number(match[6] || 0)
      );
    }
    return null;
  }

  /**
   * 文本清洗（去首尾空格）
   */
  function cleanStr(val) {
    if (val === null || val === undefined) return '';
    return String(val).trim();
  }

  /**
   * HTML 转义，防止表格内容意外破坏标签结构
   */
  function escapeHtml(val) {
    return String(val ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /**
   * 通用可视化表格渲染
   * columns: [{ key: '字段名', label: '表头名', render?: (row) => htmlString }]
   */
  function renderTable(containerId, rows, columns, emptyText = '暂无符合条件的记录') {
    const container = document.getElementById(containerId);
    if (!container) return;

    if (!rows || rows.length === 0) {
      container.innerHTML = `<div class="empty-tip">${escapeHtml(emptyText)}</div>`;
      return;
    }

    const thead = `
      <thead>
        <tr>
          <th style="width:52px;">序号</th>
          ${columns.map((c) => `<th>${escapeHtml(c.label)}</th>`).join('')}
        </tr>
      </thead>
    `;

    const tbody = `
      <tbody>
        ${rows
          .map((row, idx) => {
            const tds = columns
              .map((col) => {
                if (typeof col.render === 'function') {
                  return `<td>${col.render(row)}</td>`;
                }
                return `<td>${escapeHtml(row[col.key])}</td>`;
              })
              .join('');
            return `<tr><td>${idx + 1}</td>${tds}</tr>`;
          })
          .join('')}
      </tbody>
    `;

    container.innerHTML = `<table>${thead}${tbody}</table>`;
  }

  /**
   * 导出多 Sheet Excel 文件
   * sheets: [{ name: 'Sheet名', rows: [对象数组] }]
   */
  function exportExcel(sheets, filename) {
    if (typeof XLSX === 'undefined') {
      alert('未找到本地 Excel 解析库，无法导出！');
      return;
    }

    const wb = XLSX.utils.book_new();
    sheets.forEach((sh) => {
      const data = sh.rows && sh.rows.length > 0 ? sh.rows : [{ 提示: '无数据' }];
      const ws = XLSX.utils.json_to_sheet(data);
      XLSX.utils.book_append_sheet(wb, ws, sh.name.slice(0, 31));
    });

    XLSX.writeFile(wb, filename);
  }

  /**
   * 导出仅包含第一行表头的空白 Excel 模板
   */
  function exportHeaderOnlyTemplate(headers, filename, sheetName = 'Sheet1') {
    if (typeof XLSX === 'undefined') {
      alert('未找到本地 Excel 解析库，无法导出模板！');
      return;
    }

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([headers]);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, filename);
  }

  return {
    readExcelFile,
    normalizeDate,
    normalizeTimeHM,
    extractStartDateTime,
    combineDateAndTime,
    parseToDateObj,
    cleanStr,
    escapeHtml,
    renderTable,
    exportExcel,
    exportHeaderOnlyTemplate
  };
})();