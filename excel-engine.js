// Excel Parsing (SheetJS) & Selective Styled Export (ExcelJS)

export const EXPORT_COLUMNS_CATALOG = [
  { key: 'day_number', label: 'Day', isPct: false, defaultSelected: true },
  { key: 'ts_target', label: 'TS Target', isPct: false, defaultSelected: true, highlightGreen: true },
  { key: 'ts_pct', label: 'TS%', isPct: true, defaultSelected: true },
  { key: 'casurance_pct', label: 'Casurance%', isPct: true, defaultSelected: true },
  { key: 'nupco_pct', label: 'Nupco %', isPct: true, defaultSelected: true },
  { key: 'own_brand_target', label: 'Own Brand Target', isPct: false, defaultSelected: true },
  { key: 'own_brand_ach_pct', label: 'Own Brand Ach%', isPct: true, defaultSelected: true },
  { key: 'own_brand_share', label: 'Own Brand Share', isPct: true, defaultSelected: true },
  { key: 'boosting_diamond_pct', label: 'Boosting Diamond %', isPct: true, defaultSelected: true },
  { key: 'boosting_gold_pct', label: 'Boosting Gold%', isPct: true, defaultSelected: true },
  { key: 'boosting_silver_pct', label: 'Boosting Silver%', isPct: true, defaultSelected: true },
  { key: 'monthly_growth', label: 'Monthly Growth', isPct: true, defaultSelected: true },
];

function toPctNumber(val) {
  const num = Number(val);
  if (!Number.isFinite(num)) return 0;
  // Excel stores percentages like 0.9986 for 99.86%, or occasionally already as 99.86
  const pct = Math.abs(num) <= 5 ? num * 100 : num;
  return Math.round(pct * 100) / 100;
}

function toCleanNumber(val) {
  const num = Number(val);
  if (!Number.isFinite(num)) return 0;
  return Math.round(num * 100) / 100;
}

function parseExcelMonth(rawMonth) {
  if (rawMonth instanceof Date && !Number.isNaN(rawMonth.getTime())) {
    // Shift +12h to avoid UTC-midnight timezone day/month rollback
    const safe = new Date(rawMonth.getTime() + 12 * 3600 * 1000);
    const y = safe.getUTCFullYear();
    const m = String(safe.getUTCMonth() + 1).padStart(2, '0');
    return `${y}-${m}`;
  }
  if (typeof rawMonth === 'number') {
    // Excel serial date
    const parsed = window.XLSX?.SSF?.parse_date_code?.(rawMonth);
    if (parsed && parsed.y && parsed.m) {
      return `${parsed.y}-${String(parsed.m).padStart(2, '0')}`;
    }
  }
  if (typeof rawMonth === 'string') {
    const match = rawMonth.match(/(20\d{2})[-/](\d{1,2})/);
    if (match) return `${match[1]}-${match[2].padStart(2, '0')}`;
  }
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
}

export function categorizeColumn(colName) {
  const n = colName.toLowerCase();
  if (n.includes('incentive') || n.includes('leap')) return 'incentives';
  if (n.includes('cash c-')) return 'cash';
  if (n.includes('casurance') || n.includes('own brand') || n.includes('nupco')) return 'programs';
  if (n.includes('diamond') || n.includes('gold') || n.includes('silver') || n.includes('profit')) return 'tiers';
  if (n.includes('ts ') || n === 'ts%' || n.includes('expected ts') || n.includes('mc ') || n === 'mc%') return 'sales';
  return 'meta';
}

export const EXPORTED_EXCEL_COLUMN_NAMES = new Set([
  'Days',
  'TS Target',
  'Expected TS%',
  'Casurance%',
  'Nupco%',
  'Own Brand Target',
  'Own Brand%',
  'Cash C-PL%',
  'Boosting Diamond%',
  'Boosting Gold%',
  'Boosting Silver%',
  'Monthly Growth',
]);

export const CATEGORY_LABELS = {
  meta: 'General & Store Info',
  sales: 'Sales & Targets (TS / MC)',
  tiers: 'Profit Tiers (Diamond / Gold / Silver)',
  programs: 'Programs (Casurance / OB / Nupco)',
  cash: 'Cash Contribution (Cash C-)',
  incentives: 'Incentives',
};

export async function parseSalesExcelFile(file) {
  const buffer = await file.arrayBuffer();
  const workbook = window.XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = window.XLSX.utils.sheet_to_json(sheet, { defval: null });

  if (!rows || rows.length === 0) {
    throw new Error('Excel file is empty or contains no data rows.');
  }

  // Filter out empty trailing rows
  const validRows = rows.filter((r) => Object.values(r).some((v) => v !== null && v !== ''));
  if (validRows.length === 0) {
    throw new Error('No valid data rows found in the first sheet.');
  }

  const parsedEntries = validRows.map((row) => {
    const rawCode = String(row['Location'] || row['Pharmacy'] || row['Code'] || '').trim().toUpperCase().replace(/[\s_-]+/g, '');
    const codeMatch = rawCode.match(/^P?0*(\d+)$/);
    const pharmacyCode = codeMatch ? `P${codeMatch[1].padStart(4, '0')}` : rawCode;
    const monthKey = parseExcelMonth(row['Month']);
    const dayNum = Math.max(1, Math.min(31, Math.round(Number(row['Days'] ?? row['Day'] ?? 1))));

    // Format raw snapshot cleanly (serialize Dates)
    const rawSnapshot = {};
    for (const [k, v] of Object.entries(row)) {
      if (v instanceof Date && !Number.isNaN(v.getTime())) {
        rawSnapshot[k] = v.toISOString().slice(0, 10);
      } else {
        rawSnapshot[k] = v;
      }
    }

    const mappedRecord = {
      pharmacy_code: pharmacyCode,
      month_key: monthKey,
      day_number: dayNum,
      ts_target: toCleanNumber(row['TS Target']),
      ts_pct: toPctNumber(row['Expected TS%'] ?? row['TS%']),
      casurance_pct: toPctNumber(row['Casurance%']),
      nupco_pct: toPctNumber(row['Nupco%'] ?? row['Nupco %']),
      own_brand_target: toCleanNumber(row['Own Brand Target']),
      own_brand_ach_pct: toPctNumber(row['Own Brand%'] ?? row['Own Brand Ach%']),
      own_brand_share: toPctNumber(row['Cash C-PL%'] ?? row['Own Brand Share']),
      boosting_diamond_pct: toPctNumber(row['Boosting Diamond%'] ?? row['Boosting Diamond %']),
      boosting_gold_pct: toPctNumber(row['Boosting Gold%'] ?? row['Boosting Gold %']),
      boosting_silver_pct: toPctNumber(row['Boosting Silver%'] ?? row['Boosting Silver %']),
      monthly_growth: toPctNumber(row['Monthly Growth'] ?? 0),
      region: row['Region'] ? String(row['Region']) : null,
      currency: row['Currency'] ? String(row['Currency']) : 'SAR',
      raw_excel_data: rawSnapshot,
      source_filename: file.name,
    };

    return {
      mappedRecord,
      rawSnapshot,
      sheetName,
    };
  });

  return parsedEntries;
}

export async function exportSelectedColumnsToXlsx({ pharmacyCode, monthKey, records, selectedKeys }) {
  const cols = EXPORT_COLUMNS_CATALOG.filter((c) => selectedKeys.includes(c.key));
  if (cols.length === 0) {
    throw new Error('Please select at least one column to export.');
  }

  const workbook = new window.ExcelJS.Workbook();
  workbook.creator = 'Mono Pharmacy Analytics';
  workbook.created = new Date();

  const sheet = workbook.addWorksheet(`${pharmacyCode}_${monthKey}`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  sheet.columns = cols.map((c) => ({
    header: c.label,
    key: c.key,
    width: Math.max(13, c.label.length + 4),
  }));

  // Style Header Row (matching yellow/green daily tracker sheet)
  const headerRow = sheet.getRow(1);
  headerRow.height = 28;
  headerRow.eachCell((cell, colNumber) => {
    const colMeta = cols[colNumber - 1];
    cell.font = { bold: true, size: 11, color: { argb: 'FF111827' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: colMeta?.highlightGreen ? 'FF4ADE80' : 'FFFACC15' },
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF374151' } },
      left: { style: 'thin', color: { argb: 'FF374151' } },
      bottom: { style: 'thin', color: { argb: 'FF374151' } },
      right: { style: 'thin', color: { argb: 'FF374151' } },
    };
  });

  // Sort records by day_number ascending
  const sorted = [...records].sort((a, b) => a.day_number - b.day_number);
  sorted.forEach((rec) => {
    const rowObj = {};
    cols.forEach((c) => {
      const val = rec[c.key] ?? 0;
      rowObj[c.key] = c.isPct ? `${Number(val).toFixed(2)}%` : Number(val);
    });
    const addedRow = sheet.addRow(rowObj);
    addedRow.height = 20;
    addedRow.eachCell((cell) => {
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        right: { style: 'thin', color: { argb: 'FFD1D5DB' } },
      };
    });
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Sales_Tracker_${pharmacyCode}_${monthKey}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
