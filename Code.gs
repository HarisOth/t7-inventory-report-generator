/**
 * PORTFOLIO DEMO VERSION
 * Anonymized sample of an automated inventory reporting workflow.
 * Uses synthetic warehouse identifiers and contains no personal email allowlist.
 * Review company permissions before publishing any derivative of workplace code.
 */


/**
 * AUTOMATED INVENTORY REPORT GENERATOR - PORTFOLIO DEMO *
 * Advanced Google Service - Drive API v3
 */

const CONFIG = {
  folderName: 'Automated Inventory Reports',


  columnGap: 20,
  descriptionMaxWidth: 450,

  headers: [
    'HU Number',
    'Delivery Number',
    'Warehouse',
    'Item',
    'Description',
    'Lot',
    'Location',
    'HU / Pallet ID',
    'On Hand',
    'Available',
    'Status',
    'Allocated',
    'Over Allocated',
    'Picked',
    'Pick In Process',
    'Quantity Pending In',
    'Quantity Expected',
    'Serials (Y/N)',
    'Gross Weight',
    'Net Weight',
    'Tare Weight',
    'HHS Code',
    'Colour Code',
    'HU',
    'Manufacturing Date',
    'Expiration Date',
    'Lottable 06',
    'Lottable 07',
    'ZB1 / K8',
    'K1',
    'Lottable 10',
    'Deliver By Date',
    'Best By Date',
    'External Lot'
  ],

  sites: [
    'WH_A',
    'WH_B',
    'WH_C',
    'WH_D',
    'WH_E',
    'WH_F'
  ],

  warehouseNames: {
    WH_A: 'Warehouse A',
    WH_B: 'Warehouse B',
    WH_C: 'Warehouse C',
    WH_D: 'Warehouse D',
    WH_E: 'Warehouse E',
    WH_F: 'Warehouse F'
  },

  quantityFields: [
    'On Hand',
    'Available',
    'Allocated',
    'Over Allocated',
    'Picked',
    'Pick In Process',
    'Quantity Pending In',
    'Quantity Expected',
    'Gross Weight',
    'Net Weight',
    'Tare Weight'
  ],

  dateFields: [
    'Manufacturing Date',
    'Expiration Date',
    'Lottable 07',
    'Deliver By Date',
    'Best By Date'
  ]
};


// ==========================================
// WEB APP
// ==========================================

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Automated Inventory Report Generator');
}


// ==========================================
// HELPER FUNCTIONS
// ==========================================

function norm(value) {
  return String(value == null ? '' : value)
    .trim()
    .toUpperCase();
}

function key(hu, sku) {
  return norm(hu) + '\u0001' + norm(sku);
}

function locate(headers, options) {
  const normalized = headers.map(header =>
    norm(header).replace(/[^A-Z0-9]/g, '')
  );

  for (const option of options) {
    const index = normalized.indexOf(
      norm(option).replace(/[^A-Z0-9]/g, '')
    );

    if (index >= 0) return index;
  }

  return -1;
}

function requireColumn(headers, names, context) {
  const index = locate(headers, names);

  if (index < 0) {
    throw new Error(
      context + ': Missing column ' + names.join(' / ')
    );
  }

  return index;
}


// ==========================================
// CLEAN IDENTIFIERS
// ==========================================

function cleanIdentifier(value) {
  if (value == null || value === '') return '';

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'dd/MM/yyyy'
    );
  }

  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return '';

    return Number.isInteger(value)
      ? value.toFixed(0)
      : String(value);
  }

  const text = String(value).trim();
  if (!text) return '';

  if (/^[+-]?\d+(\.\d+)?[eE][+-]?\d+$/.test(text)) {
    const number = Number(text);

    if (Number.isFinite(number)) {
      return Number.isInteger(number)
        ? number.toFixed(0)
        : String(number);
    }
  }

  if (/^\d+\.0+$/.test(text)) {
    return text.replace(/\.0+$/, '');
  }

  return text;
}


// ==========================================
// CLEAN QUANTITY
// ==========================================

function cleanQuantity(value) {
  if (value == null || value === '') return '';
  if (typeof value === 'number') return value;

  const text = String(value).trim();
  if (!text) return '';

  const number = Number(text.replace(/,/g, ''));

  return Number.isFinite(number) ? number : text;
}


// ==========================================
// CLEAN DATE
// ==========================================

function cleanDate(value) {
  if (value == null || value === '') return '';

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'dd/MM/yy'
    );
  }

  const text = String(value).trim();
  if (!text) return '';

  const number = Number(text);

  if (
    Number.isFinite(number) &&
    number >= 20000 &&
    number <= 80000
  ) {
    const milliseconds = Math.round(
      (number - 25569) * 86400000
    );

    return Utilities.formatDate(
      new Date(milliseconds),
      'GMT',
      'dd/MM/yy'
    );
  }

  return text;
}


// ==========================================
// CLEAN FIELD
// ==========================================

function cleanField(header, value) {
  if (CONFIG.quantityFields.includes(header)) {
    return cleanQuantity(value);
  }

  if (CONFIG.dateFields.includes(header)) {
    return cleanDate(value);
  }

  if (value == null) return '';

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'dd/MM/yy'
    );
  }

  return cleanIdentifier(value);
}


// ==========================================
// GOOGLE DRIVE FOLDER
// ==========================================

function getReportFolder() {
  const folders = DriveApp.getFoldersByName(
    CONFIG.folderName
  );

  return folders.hasNext()
    ? folders.next()
    : DriveApp.createFolder(CONFIG.folderName);
}




// ==========================================
// READ XLSX FILES
// ==========================================

function loadXlsx(payload, preferredSheet) {
  const blob = Utilities.newBlob(
    Utilities.base64Decode(payload.base64),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    payload.name
  );

  const file = Drive.Files.create(
    {
      name:
        'TEMP_INVENTORY_' +
        Date.now() +
        '_' +
        payload.name,

      mimeType: MimeType.GOOGLE_SHEETS
    },
    blob,
    {
      fields: 'id,name'
    }
  );

  try {
    const spreadsheet = SpreadsheetApp.openById(file.id);

    const sheet = preferredSheet
      ? spreadsheet.getSheets().find(
          s => norm(s.getName()) === norm(preferredSheet)
        )
      : spreadsheet.getSheets()[0];

    if (!sheet) {
      throw new Error(
        'Sheet "' + preferredSheet +
        '" not found in ' + payload.name
      );
    }

    return sheet.getDataRange().getValues();

  } finally {
    DriveApp.getFileById(file.id).setTrashed(true);
  }
}


// ==========================================
// MASTERLIST MATCHING
// ==========================================

function buildMaster(rows) {
  const headerRow = rows.findIndex(row =>
    locate(row, ['Handling Unit']) >= 0 &&
    locate(row, ['Material no.']) >= 0
  );

  if (headerRow < 0) {
    throw new Error(
      'Master Data: Header row not found'
    );
  }

  const headers = rows[headerRow];

  const huIndex = requireColumn(
    headers, ['Handling Unit'], 'Masterlist'
  );

  const skuIndex = requireColumn(
    headers, ['Material no.'], 'Masterlist'
  );

  const deliveryIndex = requireColumn(
    headers, ['Delivery'], 'Masterlist'
  );

  const masterMap = new Map();

  for (const row of rows.slice(headerRow + 1)) {
    const hu = cleanIdentifier(row[huIndex]);
    const sku = cleanIdentifier(row[skuIndex]);
    const delivery = cleanIdentifier(row[deliveryIndex]);

    if (!hu || !sku || !delivery) continue;

    const matchKey = key(hu, sku);

    if (!masterMap.has(matchKey)) {
      masterMap.set(matchKey, delivery);
    }
  }

  return masterMap;
}


// ==========================================
// INVENTORY PROCESSING
// ==========================================

function parseInventory(rows, site, masterMap) {
  const headerRow = rows.findIndex(row =>
    locate(row, ['Owner']) >= 0 &&
    locate(row, ['Item', 'SKU']) >= 0 &&
    locate(row, ['Location']) >= 0
  );

  if (headerRow < 0) {
    throw new Error(
      site + ': Inventory header row not found'
    );
  }

  const headers = rows[headerRow];

  const ownerIndex = requireColumn(
    headers, ['Owner'], site
  );

  const skuIndex = requireColumn(
    headers, ['Item', 'SKU'], site
  );

  const locationIndex = requireColumn(
    headers, ['Location'], site
  );

  const huIndex = requireColumn(
    headers, ['Lottable 03', 'HU'], site
  );

  const lpnIndex = requireColumn(
    headers, ['LPN', 'HU / Pallet ID'], site
  );

  const qtyIndex = requireColumn(
    headers, ['On Hand'], site
  );

  const aliases = {
    'HHS Code': ['Lottable 01', 'HHS Code', 'HS Code'],
    'Colour Code': ['Lottable 02', 'Colour Code'],
    'ZB1 / K8': ['Lottable 08', 'ZB1 / K8'],
    'K1': ['Lottable 09', 'K1']
  };

  const warehouseHeaders = [
    'Owner',
    ...CONFIG.headers.slice(3)
  ];

  const indexes = warehouseHeaders.map(header =>
    locate(headers, aliases[header] || [header])
  );

  const entries = [];

  for (const row of rows.slice(headerRow + 1)) {
    if (norm(row[ownerIndex]) !== 'SAMPLE_OWNER') continue;

    const sku = cleanIdentifier(row[skuIndex]);
    const hu = cleanIdentifier(row[huIndex]);
    const lpn = cleanIdentifier(row[lpnIndex]);

    if (!sku && !hu) continue;

    let warehouse = site;

    if (site === 'WH_C') {
      const location = norm(row[locationIndex]);

      if (location.includes('WH_E')) {
        warehouse = 'WH_E';
      } else if (location.includes('WH_D')) {
        warehouse = 'WH_D';
      } else {
        warehouse = 'WH_C';
      }
    }

    const delivery = masterMap.get(key(hu, sku)) || '';

    const warehouseRow = warehouseHeaders.map(
      (header, index) => {
        if (header === 'Owner') return 'SAMPLE_OWNER';
        if (header === 'HU / Pallet ID') return lpn;
        if (header === 'HU') return hu;

        const sourceIndex = indexes[index];

        return sourceIndex < 0
          ? ''
          : cleanField(header, row[sourceIndex]);
      }
    );

    const mainRow = [
      hu,
      delivery,
      CONFIG.warehouseNames[warehouse] || warehouse,
      ...warehouseRow.slice(1)
    ];

    entries.push({
      site: warehouse,
      hu: hu,
      sku: sku,
      qty: Number(cleanQuantity(row[qtyIndex])) || 0,
      mainRow: mainRow,
      warehouseRow: warehouseRow
    });
  }

  return entries;
}


// ==========================================
// FAST SHEET FORMATTING
// ==========================================

function writeSheet(ss, name, headers, data, options) {
  options = options || {};

  const hasTitle = !!options.title;
  const headerRow = hasTitle ? 2 : 1;
  const firstDataRow = headerRow + 1;

  const sheet = ss.insertSheet(name);
  const rowCount = headerRow + data.length;
  const colCount = headers.length;

  // Ensure sufficient rows and columns
  if (sheet.getMaxRows() < rowCount) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      rowCount - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < colCount) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      colCount - sheet.getMaxColumns()
    );
  }

  // Title row
  if (hasTitle) {
    const titleRange = sheet.getRange(1, 1, 1, colCount);
    titleRange.merge();

    titleRange
      .setValue(options.title)
      .setBackground('#204C70')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setFontFamily('Arial')
      .setFontSize(12)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(false);

    sheet.setRowHeight(1, 38);
  }

  // Header
  sheet.getRange(headerRow, 1, 1, colCount)
    .setValues([headers])
    .setBackground('#204C70')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(false);

  // Identifier columns as text
  const identifierHeaders = [
    'HU Number', 'Delivery Number', 'Item',
    'Lot', 'HU / Pallet ID', 'HU',
    'HHS Code', 'Colour Code', 'Lottable 06',
    'ZB1 / K8', 'K1', 'Lottable 10',
    'External Lot', 'SKU (Item)', 'Lottable 03'
  ];

  for (let c = 0; c < headers.length; c++) {
    if (identifierHeaders.includes(headers[c])) {
      sheet.getRange(
        firstDataRow,
        c + 1,
        Math.max(data.length, 1),
        1
      ).setNumberFormat('@');
    }
  }

  // Write data in batches
  for (let start = 0; start < data.length; start += 500) {
    const batch = data.slice(start, start + 500);

    sheet.getRange(
      firstDataRow + start,
      1,
      batch.length,
      colCount
    ).setValues(batch);
  }

  // Body formatting
  if (data.length > 0) {
    const body = sheet.getRange(
      firstDataRow, 1, data.length, colCount
    );

    body
      .setFontFamily('Arial')
      .setFontSize(10)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setWrap(false);

    // Format quantity columns
    // Use grouped number formats for better performance
    for (let c = 0; c < headers.length; c++) {
      if (!CONFIG.quantityFields.includes(headers[c])) {
        continue;
      }

      const formats = data.map(row => {
        const value = row[c];

        return [
          typeof value === 'number' &&
          !Number.isInteger(value)
            ? '#,##0.##########'
            : '#,##0'
        ];
      });

      sheet.getRange(
        firstDataRow,
        c + 1,
        data.length,
        1
      ).setNumberFormats(formats);
    }
  }

  sheet.setFrozenRows(headerRow);

  // AutoFit all columns with gap
  sheet.autoResizeColumns(1, colCount);

  for (let col = 1; col <= colCount; col++) {
    const currentWidth = sheet.getColumnWidth(col);
    const headerText = String(headers[col - 1] || '');
    const headerWidth = Math.ceil(headerText.length * 8) + 30;

    let width = Math.max(
      currentWidth,
      headerWidth
    ) + CONFIG.columnGap;

    if (headers[col - 1] === 'Description') {
      width = Math.min(width, CONFIG.descriptionMaxWidth);
    }

    sheet.setColumnWidth(col, width);
  }

  // Description only: allow wrapping
  const descriptionIndex = headers.indexOf('Description');

  if (descriptionIndex >= 0 && data.length > 0) {
    sheet.getRange(
      firstDataRow,
      descriptionIndex + 1,
      data.length,
      1
    ).setWrap(true);
  }

  // FAST ROW HEIGHT:
  // Set all rows in a single call
  sheet.setRowHeights(
    headerRow,
    rowCount - headerRow + 1,
    30
  );

  // AutoFit only if Description exists
  if (descriptionIndex >= 0 && data.length > 0) {
    for (
      let start = firstDataRow;
      start <= rowCount;
      start += 500
    ) {
      sheet.autoResizeRows(
        start,
        Math.min(500, rowCount - start + 1)
      );
    }
  }

  // Filter
  if (data.length > 0) {
    sheet.getRange(
      headerRow, 1, data.length + 1, colCount
    ).createFilter();
  }

  return sheet;
}


// ==========================================
// GENERATE REPORT
// ==========================================

function runReport(files) {
  const required = [
    'warehouseA', 'warehouseB', 'warehouseC', 'warehouseF', 'master'
  ];

  for (const id of required) {
    if (!files[id] || !files[id].base64) {
      throw new Error(
        'Please upload all 5 files. Missing: ' + id
      );
    }
  }

  const masterRows = loadXlsx(
    files.master,
    'Master Data'
  );

  const masterMap = buildMaster(masterRows);
  const entries = [];

  const inputs = [
    ['warehouseA', 'WH_A'],
    ['warehouseB', 'WH_B'],
    ['warehouseC', 'WH_C'],
    ['warehouseF', 'WH_F']
  ];

  for (const [fileId, site] of inputs) {
    const rows = loadXlsx(files[fileId]);

    entries.push(
      ...parseInventory(rows, site, masterMap)
    );
  }

  const now = new Date();

  const timestamp = Utilities.formatDate(
    now,
    Session.getScriptTimeZone(),
    'yyyyMMdd_HHmmss'
  );

  const reportDate = Utilities.formatDate(
    now,
    Session.getScriptTimeZone(),
    'dd/MM/yyyy'
  );

  const title = 'INVENTORY REPORT ' + timestamp;
  const ss = SpreadsheetApp.create(title);

  // Save to folder
  const folder = getReportFolder();
  const reportFile = DriveApp.getFileById(ss.getId());

  reportFile.moveTo(folder);


  // Group inventory
  const bySite = new Map(
    CONFIG.sites.map(site => [site, []])
  );

  for (const entry of entries) {
    bySite.get(entry.site).push(entry);
  }

  // Main inventory
  writeSheet(
    ss,
    'INVENTORY REPORT',
    CONFIG.headers,
    entries.map(entry => entry.mainRow),
    {
      title:
        'INVENTORY REPORT UPDATED AS ' +
        reportDate
    }
  );

  // Warehouse sheets
  const warehouseHeaders = [
    'Owner',
    ...CONFIG.headers.slice(3)
  ];

  for (const site of CONFIG.sites) {
    writeSheet(
      ss,
      site,
      warehouseHeaders,
      bySite.get(site).map(entry => entry.warehouseRow),
      {
        title:
          site +
          ' - INVENTORY REPORT UPDATED AS ' +
          reportDate
      }
    );
  }

  // Duplicate HU + SKU across warehouses
  const grouped = new Map();

  for (const entry of entries) {
    const matchKey = key(entry.hu, entry.sku);

    if (!grouped.has(matchKey)) {
      grouped.set(matchKey, {
        sku: entry.sku,
        hu: entry.hu,
        qty: new Map()
      });
    }

    const group = grouped.get(matchKey);

    group.qty.set(
      entry.site,
      (group.qty.get(entry.site) || 0) + entry.qty
    );
  }

  const duplicates = [];

  for (const group of grouped.values()) {
    if (group.qty.size <= 1) continue;

    duplicates.push([
      duplicates.length + 1,
      group.sku,
      group.hu,
      ...CONFIG.sites.map(site =>
        group.qty.has(site)
          ? group.qty.get(site)
          : ''
      ),
      group.qty.size
    ]);
  }

  writeSheet(
    ss,
    'Duplicate Inventory',
    [
      'No.',
      'SKU (Item)', 'Lottable 03',
      'WH_A Qty', 'WH_B Qty', 'WH_C Qty',
      'WH_D Qty', 'WH_E Qty', 'WH_F Qty',
      '# Warehouses'
    ],
    duplicates
  );

  // Remove default sheet
  const defaultSheet = ss.getSheets().find(
    sheet => sheet.getName() === 'Sheet1'
  );

  if (defaultSheet) {
    ss.deleteSheet(defaultSheet);
  }

  SpreadsheetApp.flush();

  return {
    sheetUrl: ss.getUrl(),
    spreadsheetId: ss.getId(),
    fileName: title,
    rows: entries.length,
    duplicates: duplicates.length,
    folderUrl: folder.getUrl()
  };
}