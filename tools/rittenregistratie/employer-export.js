(() => {
  'use strict';

  const button = document.getElementById('exportEmployer');
  const yearFilter = document.getElementById('yearFilter');
  const vehicleSelect = document.getElementById('vehicleSelect');
  if (!button || !yearFilter || !vehicleSelect) return;

  const API_BASE = './api';
  const FULL_REGISTRATION_FROM = '2027-01-01';
  const MONTHS = [
    ['01', 'Januari'], ['02', 'Februari'], ['03', 'Maart'], ['04', 'April'],
    ['05', 'Mei'], ['06', 'Juni'], ['07', 'Juli'], ['08', 'Augustus'],
    ['09', 'September'], ['10', 'Oktober'], ['11', 'November'], ['12', 'December']
  ];
  const encoder = new TextEncoder();

  function xmlEscape(value) {
    return String(value ?? '')
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('"', '&quot;');
  }

  function colName(index) {
    let value = index + 1;
    let result = '';
    while (value > 0) {
      value -= 1;
      result = String.fromCharCode(65 + (value % 26)) + result;
      value = Math.floor(value / 26);
    }
    return result;
  }

  function textCell(row, col, value, style = 0) {
    if (value === '' || value === null || value === undefined) return '';
    const ref = `${colName(col)}${row}`;
    const preserve = /^\s|\s$/.test(String(value)) ? ' xml:space="preserve"' : '';
    return `<c r="${ref}" t="inlineStr" s="${style}"><is><t${preserve}>${xmlEscape(value)}</t></is></c>`;
  }

  function numberCell(row, col, value, style = 0) {
    if (value === '' || value === null || value === undefined || !Number.isFinite(Number(value))) return '';
    return `<c r="${colName(col)}${row}" s="${style}"><v>${Number(value)}</v></c>`;
  }

  function blankCell(row, col, style = 0) {
    return `<c r="${colName(col)}${row}" s="${style}"/>`;
  }

  function rowXml(row, cells, height = null) {
    const heightAttrs = height ? ` ht="${height}" customHeight="1"` : '';
    return `<row r="${row}"${heightAttrs}>${cells.join('')}</row>`;
  }

  function formatDate(value) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value || ''));
    return match ? `${match[3]}-${match[2]}-${match[1]}` : String(value || '');
  }

  function normalizeRides(payload) {
    return Array.isArray(payload?.rides) ? payload.rides : [];
  }

  function normalizeVehicles(payload) {
    return Array.isArray(payload?.vehicles) ? payload.vehicles : [];
  }

  async function api(path) {
    const response = await fetch(`${API_BASE}${path}`, {
      cache: 'no-store',
      credentials: 'same-origin',
      headers: { Accept: 'application/json' }
    });
    if (!response.ok) throw new Error(`API-fout HTTP ${response.status}`);
    return response.json();
  }

  function odometers(rides) {
    return rides.flatMap((ride) => [Number(ride.startOdometer), Number(ride.endOdometer)]).filter(Number.isFinite);
  }

  function monthStats(allVehicleRides, monthRides, vehicle, year, month) {
    const businessRides = monthRides.filter((ride) => ride.type === 'business');
    const business = businessRides.reduce((sum, ride) => sum + Number(ride.distance || 0), 0);
    const monthOdometers = odometers(monthRides);
    const endOdometer = monthOdometers.length ? Math.max(...monthOdometers) : null;

    if (`${year}-${month}-01` >= FULL_REGISTRATION_FROM) {
      const privateKm = monthRides
        .filter((ride) => ride.type === 'private')
        .reduce((sum, ride) => sum + Number(ride.distance || 0), 0);
      return { business, privateKm, endOdometer, businessRides };
    }

    if (endOdometer === null) return { business, privateKm: 0, endOdometer, businessRides };

    const monthStart = `${year}-${month}-01`;
    const previousRides = allVehicleRides.filter((ride) => String(ride.date) < monthStart);
    const previousOdometers = odometers(previousRides);
    const baseline = previousOdometers.length
      ? Math.max(...previousOdometers)
      : Number(vehicle.initialOdometer);
    const privateKm = Number.isFinite(baseline) ? Math.max(0, endOdometer - baseline - business) : 0;
    return { business, privateKm, endOdometer, businessRides };
  }

  // The employer's 2026-12 workbook has rows 9–1500 and a separate annual
  // total sheet. Recreate its layout without uploading the supplied workbook
  // (which contains Office metadata) or adding a browser dependency.
  const LAST_TEMPLATE_ROW = 1500;
  const XML_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  function formulaCell(row, col, formula, cached, style = 0) {
    return '<c r="' + colName(col) + row + '" s="' + style + '"><f>' +
      xmlEscape(formula) + '</f><v>' + cached + '</v></c>';
  }

  function excelDate(value) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value || ''));
    if (!match) return '';
    const ms = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    return (ms - Date.UTC(1899, 11, 30)) / 86400000;
  }

  function excelTime(value) {
    const match = /^(\d{1,2}):([0-5]\d)(?::[0-5]\d)?$/.exec(String(value || ''));
    if (!match || Number(match[1]) > 23) return '';
    return (Number(match[1]) * 60 + Number(match[2])) / 1440;
  }

  function filledText(row, col, value, style) {
    return textCell(row, col, value, style) || blankCell(row, col, style);
  }

  function filledNumber(row, col, value, style) {
    return numberCell(row, col, value, style) || blankCell(row, col, style);
  }

  function columnsXml(widths) {
    return '<cols>' + widths.map(([min, max, width]) =>
      '<col min="' + min + '" max="' + max + '" width="' + width + '" customWidth="1"/>'
    ).join('') + '</cols>';
  }

  function mergesXml(refs) {
    return '<mergeCells count="' + refs.length + '">' + refs.map(ref =>
      '<mergeCell ref="' + ref + '"/>').join('') + '</mergeCells>';
  }

  function worksheetXml(dimension, rows, columns, merges, zoom = 100) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="' + XML_NS + '">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
      '<dimension ref="' + dimension + '"/>' +
      '<sheetViews><sheetView workbookViewId="0" zoomScale="' + zoom + '"/></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="14.5"/>' + columnsXml(columns) +
      '<sheetData>' + rows.join('') + '</sheetData>' + mergesXml(merges) +
      '<pageMargins left="0.25" right="0.25" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0" paperSize="9"/>' +
      '</worksheet>';
  }

  function monthlyData(vehicle, allVehicleRides, year, month) {
    const monthStart = year + '-' + month + '-01';
    const monthRides = allVehicleRides.filter(ride => String(ride.date).startsWith(year + '-' + month + '-'))
      .sort((a, b) => String(a.date).localeCompare(String(b.date)) ||
        Number(a.startOdometer) - Number(b.startOdometer) || Number(a.id || 0) - Number(b.id || 0));
    const stats = monthStats(allVehicleRides, monthRides, vehicle, year, month);
    // Keep the existing private-km policy: before 2027 the preceding end
    // odometer is the baseline; from 2027 only explicitly logged private rides count.
    const allOdometers = odometers(monthRides);
    let start = allOdometers.length ? Math.min(...allOdometers) : 0;
    if (monthStart < FULL_REGISTRATION_FROM && allOdometers.length) {
      const earlier = odometers(allVehicleRides.filter(ride => String(ride.date) < monthStart));
      const baseline = earlier.length ? Math.max(...earlier) : Number(vehicle.initialOdometer);
      if (Number.isFinite(baseline)) start = baseline;
    }
    const business = stats.businessRides.reduce((sum, ride) =>
      sum + Number(ride.endOdometer) - Number(ride.startOdometer), 0);
    return { ...stats, business, start, end: stats.endOdometer ?? 0, monthStart };
  }

  function sheetXml(vehicle, year, stats, employee) {
    const last = Math.max(LAST_TEMPLATE_ROW, 8 + stats.businessRides.length);
    // J3 must match the employer's fixed range, including on empty months.
    const startValues = stats.businessRides.slice(0, 992).map(ride => ride.startOdometer)
      .filter(value => value !== '' && value !== null && value !== undefined)
      .map(Number).filter(Number.isFinite);
    const startMinimum = startValues.length ? Math.min(...startValues) : 0;
    const endValues = stats.businessRides.map(ride => Number(ride.endOdometer));
    const startCell = formulaCell(3, 9, 'MIN(C9:C1000)', startMinimum, 9);
    // Keep the existing end-odometer policy for private rides.
    const endCell = endValues.length && Math.max(...endValues) === stats.end
      ? formulaCell(6, 9, 'MAX(D9:D' + last + ')', stats.end, 9)
      : numberCell(6, 9, stats.end, 9);
    const difference = stats.end - stats.start - stats.business;
    const privateCell = stats.monthStart < FULL_REGISTRATION_FROM
      ? (startMinimum === stats.start && difference >= 0 && difference === stats.privateKm
        ? formulaCell(12, 9, 'MAX(0,J6-J3-J9)', stats.privateKm, 9)
        : numberCell(12, 9, stats.privateKm, 9))
      : numberCell(12, 9, stats.privateKm, 9);
    const rows = [
      rowXml(1, [textCell(1, 0, 'Rittenregistratie ', 1), ...Array.from({length: 7}, (_, i) => blankCell(1, i + 1, 1))], 18.5),
      rowXml(2, [textCell(2, 0, 'Jaartal', 2), blankCell(2, 1, 2), textCell(2, 9, 'Begin kilometerstand ', 3)]),
      rowXml(3, [numberCell(3, 0, year, 5), blankCell(3, 1, 5), startCell]),
      rowXml(4, [textCell(4, 0, 'Merk', 2), blankCell(4, 1, 2), textCell(4, 2, 'Type', 2),
        blankCell(4, 3, 2), blankCell(4, 4, 2), textCell(4, 5, 'Kenteken ', 2), blankCell(4, 6, 2)]),
      rowXml(5, [filledText(5, 0, vehicle.make, 5), blankCell(5, 1, 5), filledText(5, 2, vehicle.model, 5),
        blankCell(5, 3, 5), blankCell(5, 4, 5), filledText(5, 5, vehicle.plate, 5), blankCell(5, 6, 5),
        textCell(5, 9, 'Eind kilometerstand ', 3)]),
      rowXml(6, [textCell(6, 0, 'Personeelsnummer', 2), blankCell(6, 1, 2), textCell(6, 2, 'Naam ', 2),
        blankCell(6, 3, 2), blankCell(6, 4, 2), textCell(6, 5, 'Team manager ', 2), blankCell(6, 6, 2), endCell]),
      rowXml(7, [
        filledText(7, 0, employee.number, 5), blankCell(7, 1, 5),
        filledText(7, 2, employee.name, 5), blankCell(7, 3, 5), blankCell(7, 4, 5),
        filledText(7, 5, employee.manager, 5), blankCell(7, 6, 5)
      ]),
      rowXml(8, ['Datum', 'Tijd dienstrit ', 'Begin kilometerstand', 'Eind kilometerstand',
        'Gereden zakelijke kilometers', 'Adres van vertrek', 'Adres van aankomst', 'Opmerking']
        .map((label, col) => textCell(8, col, label, 4)).concat(textCell(8, 9, 'Totaal zakelijk gereden', 3)))
    ];
    for (let row = 9; row <= last; row += 1) {
      const ride = stats.businessRides[row - 9];
      const cells = [
        filledNumber(row, 0, ride ? excelDate(ride.date) : '', 10),
        filledNumber(row, 1, ride ? excelTime(ride.departureTime) : '', 11),
        filledNumber(row, 2, ride?.startOdometer, 6),
        filledNumber(row, 3, ride?.endOdometer, 6),
        formulaCell(row, 4, 'IF(COUNT(C' + row + ':D' + row + ')=2,D' + row + '-C' + row + ',0)',
          ride ? Number(ride.endOdometer) - Number(ride.startOdometer) : 0, 6),
        filledText(row, 5, ride?.departureAddress, 5),
        filledText(row, 6, ride?.arrivalAddress, 5),
        filledText(row, 7, ride?.notes, 5)
      ];
      if (row === 9) cells.push(formulaCell(9, 9, 'SUM(E9:E' + last + ')', stats.business, 9));
      if (row === 11) cells.push(textCell(11, 9, 'Totaal prive gereden', 3));
      if (row === 12) cells.push(privateCell);
      rows.push(rowXml(row, cells));
    }
    return worksheetXml('A1:J' + last, rows,
      [[1,1,12.54296875],[2,2,14.54296875],[3,3,20],[4,4,18.26953125],[5,5,26.453125],
        [6,6,38.1796875],[7,8,38],[10,10,34.1796875]],
      ['A1:H1','A2:B2','A3:B3','A4:B4','A5:B5','A6:B6','A7:B7',
        'C4:E4','C5:E5','C6:E6','C7:E7','F4:G4','F5:G5','F6:G6','F7:G7'], 70);
  }

  function totalsXml(monthly) {
    const rows = [
      rowXml(1, [textCell(1, 1, 'ZAKELIJK', 12), blankCell(1, 2, 12), blankCell(1, 3, 12),
        textCell(1, 5, 'Privé', 12), blankCell(1, 6, 12), blankCell(1, 7, 12)], 15),
      rowXml(2, [blankCell(2, 1, 13), textCell(2, 3, 'Totaal zakelijke KM', 17),
        blankCell(2, 5, 13), textCell(2, 7, 'Totaal privé KM', 17)])
    ];
    MONTHS.forEach(([, name], i) => {
      const row = i + 3;
      const style = i % 2 === 0 ? 14 : 13;
      const sheet = "'" + name + "'";
      rows.push(rowXml(row, [textCell(row, 1, name, style), blankCell(row, 2, style),
        formulaCell(row, 3, sheet + '!J9', monthly[i].business, style),
        textCell(row, 5, name, style), blankCell(row, 6, style),
        formulaCell(row, 7, sheet + '!J12', monthly[i].privateKm, style)]));
    });
    rows.push(rowXml(15, [1,2,3,5,6,7].map(col => blankCell(15, col, 13))));
    rows.push(rowXml(16, [
      textCell(16, 1, 'Totaal zakelijke KM', 15), blankCell(16, 2, 15),
      formulaCell(16, 3, 'SUM(D3:D14)', monthly.reduce((sum, m) => sum + m.business, 0), 16),
      textCell(16, 5, 'Totaal privé KM', 15), blankCell(16, 6, 15),
      formulaCell(16, 7, 'SUM(H3:H14)', monthly.reduce((sum, m) => sum + m.privateKm, 0), 16)
    ], 15));
    return worksheetXml('B1:H16', rows, [[2,2,11],[4,4,27],[6,6,11],[8,8,27]], ['B1:D1','F1:H1']);
  }

  function stylesXml() {
    // Match the supplied model's Aptos Narrow font, grey fills, black monthly
    // summary headers, numeric dates/times and annual summary bands.
    const fonts = [[11,false,false,false],[14,true,false,false],[11,true,false,false],
      [11,false,true,false],[11,false,false,true]].map(([size,bold,white,italic]) =>
      '<font>' + (bold ? '<b/>' : '') + (italic ? '<i/>' : '') +
      '<sz val="' + size + '"/><color rgb="' + (white ? 'FFFFFFFF' : 'FF000000') +
      '"/><name val="Aptos Narrow"/><family val="2"/></font>');
    const fills = ['<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>'].concat(
      ['E8E8E8','F2F2F2','000000','D9D9D9'].map(color =>
        '<fill><patternFill patternType="solid"><fgColor rgb="FF' + color +
        '"/><bgColor indexed="64"/></patternFill></fill>'));
    const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
      .concat(['thin','medium'].map(weight => '<border>' +
        ['left','right','top','bottom'].map(side => '<' + side + ' style="' + weight +
          '"><color rgb="FF000000"/></' + side + '>').join('') + '<diagonal/></border>'));
    const specs = [
      [0,0,0,0,''],[0,1,2,1,''],[0,2,3,1,''],[0,3,4,0,''],[0,2,2,1,''],
      [0,0,0,1,''],[0,0,0,1,''],[0,0,0,1,'center'],[0,0,0,1,'center'],
      [0,0,0,1,''],[164,0,0,1,''],[165,0,0,1,''],[0,2,5,2,'center'],
      [0,0,0,0,''],[0,0,3,0,''],[0,2,0,0,''],[0,2,0,2,'center'],[0,4,0,0,'center']
    ];
    const xfs = specs.map(([num,font,fill,border,align]) => '<xf numFmtId="' + num +
      '" fontId="' + font + '" fillId="' + fill + '" borderId="' + border +
      '" xfId="0" applyFont="1" applyFill="1" applyBorder="1"' +
      (num ? ' applyNumberFormat="1"' : '') + (align ? ' applyAlignment="1"><alignment horizontal="' +
        align + '"/></xf>' : '/>'));
    const group = (name, values) => '<' + name + ' count="' + values.length + '">' + values.join('') + '</' + name + '>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="' + XML_NS + '">' +
      '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd-mm-yyyy"/><numFmt numFmtId="165" formatCode="hh:mm"/></numFmts>' +
      group('fonts',fonts) + group('fills',fills) + group('borders',borders) +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      group('cellXfs',xfs) + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  }

  function workbookXml() {
    const sheets = [...MONTHS, ['', 'Totaal']].map(([, name], index) =>
      `<sheet name="${name}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
    ).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="12000"/></bookViews>` +
      `<sheets>${sheets}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;
  }

  function workbookRelsXml() {
    const sheets = [...MONTHS, ['', 'Totaal']].map(([,], index) =>
      `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
    ).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets}` +
      `<Relationship Id="rId14" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `</Relationships>`;
  }

  function contentTypesXml() {
    const sheets = [...MONTHS, ['', 'Totaal']].map(([,], index) =>
      `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    ).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      sheets + `</Types>`;
  }

  function rootRelsXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`;
  }

  function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (const byte of bytes) {
      crc ^= byte;
      for (let i = 0; i < 8; i += 1) crc = (crc >>> 1) ^ (0xEDB88320 & -(crc & 1));
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function u16(value) {
    return Uint8Array.of(value & 255, (value >>> 8) & 255);
  }

  function u32(value) {
    return Uint8Array.of(value & 255, (value >>> 8) & 255, (value >>> 16) & 255, (value >>> 24) & 255);
  }

  function concat(parts) {
    const size = parts.reduce((sum, part) => sum + part.length, 0);
    const result = new Uint8Array(size);
    let offset = 0;
    for (const part of parts) {
      result.set(part, offset);
      offset += part.length;
    }
    return result;
  }

  function createZip(files) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const file of files) {
      const name = encoder.encode(file.name);
      const data = typeof file.data === 'string' ? encoder.encode(file.data) : file.data;
      const crc = crc32(data);
      const local = concat([
        u32(0x04034B50), u16(20), u16(0), u16(0), u16(0), u16(0),
        u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0), name, data
      ]);
      localParts.push(local);

      const central = concat([
        u32(0x02014B50), u16(20), u16(20), u16(0), u16(0), u16(0), u16(0),
        u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0), u16(0),
        u16(0), u16(0), u32(0), u32(offset), name
      ]);
      centralParts.push(central);
      offset += local.length;
    }

    const central = concat(centralParts);
    const end = concat([
      u32(0x06054B50), u16(0), u16(0), u16(files.length), u16(files.length),
      u32(central.length), u32(offset), u16(0)
    ]);
    return concat([...localParts, central, end]);
  }

  function buildWorkbook(vehicle, rides, year, employee) {
    const files = [
      { name: '[Content_Types].xml', data: contentTypesXml() },
      { name: '_rels/.rels', data: rootRelsXml() },
      { name: 'xl/workbook.xml', data: workbookXml() },
      { name: 'xl/_rels/workbook.xml.rels', data: workbookRelsXml() },
      { name: 'xl/styles.xml', data: stylesXml() }
    ];
    const monthly = MONTHS.map(([month]) => monthlyData(vehicle, rides, year, month));
    monthly.forEach((stats, index) => {
      files.push({ name: `xl/worksheets/sheet${index + 1}.xml`, data: sheetXml(vehicle, year, stats, employee) });
    });
    files.push({ name: 'xl/worksheets/sheet13.xml', data: totalsXml(monthly) });
    return createZip(files);
  }

  // Ask once per download; do not persist or send personnel details.
  function askEmployee() {
    const employee = {};
    const fields = [
      ['number', 'Personeelsnummer'],
      ['name', 'Naam'],
      ['manager', 'Naam team manager']
    ];
    for (const [key, label] of fields) {
      let value;
      do {
        const answer = window.prompt(label + ':', '');
        if (answer === null) return null;
        value = answer.trim();
        if (!value) window.alert('Vul ' + label.toLowerCase() + ' in of kies Annuleren.');
        else if (/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/.test(value)) {
          window.alert('Gebruik alleen geldige tekst voor ' + label.toLowerCase() + '.');
          value = '';
        }
      } while (!value);
      employee[key] = value;
    }
    return employee;
  }

  async function exportEmployerWorkbook() {
    const selectedVehicleId = Number(vehicleSelect.value);
    const year = String(yearFilter.value || '').trim();
    if (!Number.isInteger(selectedVehicleId) || selectedVehicleId <= 0) {
      window.alert('Kies eerst een voertuig. De werkgeversregistratie wordt per voertuig gemaakt.');
      return;
    }
    if (!/^\d{4}$/.test(year)) {
      window.alert('Kies eerst een geldig kalenderjaar.');
      return;
    }

    const employee = askEmployee();
    if (!employee) return;

    button.disabled = true;
    const oldText = button.textContent;
    button.textContent = 'Rittenregistratie maken…';
    try {
      const [ridesPayload, vehiclesPayload] = await Promise.all([api('/rides'), api('/vehicles')]);
      const vehicles = normalizeVehicles(vehiclesPayload);
      const vehicle = vehicles.find((item) => Number(item.id) === selectedVehicleId);
      if (!vehicle) throw new Error('Het geselecteerde voertuig bestaat niet meer.');
      const vehicleRides = normalizeRides(ridesPayload).filter((ride) => Number(ride.vehicleId) === selectedVehicleId);
      const workbook = buildWorkbook(vehicle, vehicleRides, year, employee);
      const blob = new Blob([workbook], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Rittenregistratie-${year}-${String(vehicle.plate || 'voertuig').replace(/[^A-Za-z0-9-]/g, '')}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    } catch (error) {
      console.error('Werkgeversregistratie kon niet worden gemaakt.', error);
      window.alert(`Rittenregistratie kon niet worden gemaakt: ${error.message}`);
    } finally {
      button.disabled = false;
      button.textContent = oldText;
    }
  }

  button.addEventListener('click', exportEmployerWorkbook);
})();