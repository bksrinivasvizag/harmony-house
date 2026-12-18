// Reads and writes the Harmony House workbook (.xlsx): the hub's list of apps, the people
// who may sign in with a PIN, who may open which app, and the activity log.
// Tabs: Apps, People, Access and Log. Row 1 of each tab holds the column names; the app
// finds columns by name, so columns can be moved in Excel. Columns the app doesn't know
// are kept as they are. Apps and People end with a hidden ID column that the app uses to
// find a row again; Access refers to those IDs in its hidden columns.
// Works in the browser (reading and writing) and in Node (writing only).
(function () {
  'use strict';

  // [key, column name, type, width, hidden]. Types: text, yesno (Yes / No), when (date and time as text), number.
  const SHEETS = [
    {name: 'Apps', key: 'apps', ids: true, columns: [
      ['name', 'Name', 'text', 28],
      ['group', 'Group', 'text', 18],
      ['url', 'Address', 'text', 48],
      ['icon', 'Icon', 'text', 12],
      ['show', 'Show', 'yesno', 8],
      ['notes', 'Notes', 'text', 30],
      ['order', 'Order', 'number', 8],
    ]},
    {name: 'People', key: 'people', ids: true, columns: [
      ['name', 'Name', 'text', 22],
      ['team', 'Team', 'text', 18],
      ['admin', 'Admin', 'yesno', 9],
      ['active', 'May sign in', 'yesno', 12],
      ['seen', 'Last seen', 'when', 18],
      ['pin', 'PIN check', 'text', 14, true],
      ['signedOut', 'Signed out at', 'when', 18, true],
    ]},
    {name: 'Access', key: 'access', columns: [
      ['personName', 'Person', 'text', 22],
      ['appName', 'App', 'text', 28],
      ['person', 'Person ID', 'text', 12, true],
      ['app', 'App ID', 'text', 12, true],
    ]},
    {name: 'Log', key: 'log', columns: [
      ['when', 'When', 'when', 18],
      ['who', 'Who', 'text', 20],
      ['what', 'What', 'text', 30],
      ['app', 'App', 'text', 26],
      ['device', 'Device', 'text', 22],
    ]},
  ];
  const ID = 'ID';
  const mainNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const relNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const utf8 = new TextEncoder();
  const decoder = new TextDecoder();
  const fail = message => { throw new Error(message); };
  const DAY = 86400000;

  // ---------------------------------------------------------------- columns
  const letter = index => {
    let text = '';
    for (index++; index > 0; index = Math.floor((index - 1) / 26)) text = String.fromCharCode(65 + (index - 1) % 26) + text;
    return text;
  };
  const columnNumber = ref => {
    const letters = /^[A-Z]+/.exec(ref)[0];
    let number = 0;
    for (const char of letters) number = number * 26 + char.charCodeAt(0) - 64;
    return number - 1;
  };
  const norm = text => String(text ?? '').trim().toLowerCase().replace(/\s+/g, ' ');

  // ---------------------------------------------------------------- dates
  const isoFromSerial = (serial, epoch) => new Date(epoch + Math.floor(serial) * DAY).toISOString().slice(0, 10);
  const timeFromSerial = serial => new Date(Math.round((serial - Math.floor(serial)) * DAY / 60000) * 60000).toISOString().slice(11, 16);

  // ---------------------------------------------------------------- zip
  const crcTable = Array.from({length: 256}, (_, byte) => {
    for (let bit = 0; bit < 8; bit++) byte = (byte >>> 1) ^ ((byte & 1) ? 0xedb88320 : 0);
    return byte;
  });
  function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
    return (crc ^ 0xffffffff) >>> 0;
  }
  function zip(files) {
    // Stored (uncompressed) entries: simple, and Excel opens them fine.
    const chunks = [], directory = [];
    let position = 0, directorySize = 0;
    const header = length => new DataView(new ArrayBuffer(length));
    const u16 = (view, at, value) => view.setUint16(at, value, true);
    const u32 = (view, at, value) => view.setUint32(at, value, true);
    for (const [path, text] of files) {
      const name = utf8.encode(path), bytes = utf8.encode(text), crc = crc32(bytes);
      const local = header(30);
      u32(local, 0, 0x04034b50); u16(local, 4, 20); u16(local, 6, 0x800); u16(local, 12, 33);
      u32(local, 14, crc); u32(local, 18, bytes.length); u32(local, 22, bytes.length); u16(local, 26, name.length);
      chunks.push(new Uint8Array(local.buffer), name, bytes);
      const central = header(46);
      u32(central, 0, 0x02014b50); u16(central, 4, 20); u16(central, 6, 20); u16(central, 8, 0x800); u16(central, 14, 33);
      u32(central, 16, crc); u32(central, 20, bytes.length); u32(central, 24, bytes.length); u16(central, 28, name.length);
      u32(central, 42, position);
      directory.push(new Uint8Array(central.buffer), name);
      directorySize += 46 + name.length;
      position += 30 + name.length + bytes.length;
    }
    const end = header(22);
    u32(end, 0, 0x06054b50); u16(end, 8, files.length); u16(end, 10, files.length);
    u32(end, 12, directorySize); u32(end, 16, position);
    const parts = [...chunks, ...directory, new Uint8Array(end.buffer)];
    const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    let at = 0;
    for (const part of parts) { out.set(part, at); at += part.length; }
    return out;
  }
  function unzip(buffer) {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const parts = new Map();
    let end = bytes.length - 22;
    while (end >= Math.max(0, bytes.length - 65557) && view.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0 || view.getUint32(end, true) !== 0x06054b50) fail('This is not a valid .xlsx file.');
    const count = view.getUint16(end + 10, true);
    let offset = view.getUint32(end + 16, true);
    for (let index = 0; index < count; index++) {
      if (view.getUint32(offset, true) !== 0x02014b50) fail('The Excel file has an unsupported ZIP format.');
      if (view.getUint16(offset + 8, true) & 1) fail('The Excel file is password-protected.');
      const method = view.getUint16(offset + 10, true);
      const length = view.getUint32(offset + 20, true);
      const nameLength = view.getUint16(offset + 28, true);
      const extra = view.getUint16(offset + 30, true);
      const comment = view.getUint16(offset + 32, true);
      const position = view.getUint32(offset + 42, true);
      const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
      const start = position + 30 + view.getUint16(position + 26, true) + view.getUint16(position + 28, true);
      parts.set(name, {method, bytes: bytes.subarray(start, start + length)});
      offset += 46 + nameLength + extra + comment;
    }
    return parts;
  }
  async function part(parts, name) {
    const entry = parts.get(name);
    if (!entry) return null;
    if (entry.method === 0) return decoder.decode(entry.bytes);
    if (entry.method !== 8) fail('The Excel file uses an unsupported compression.');
    if (typeof DecompressionStream === 'undefined') fail('Open the app in a current version of your browser.');
    const stream = new Blob([entry.bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return decoder.decode(await new Response(stream).arrayBuffer());
  }

  // ---------------------------------------------------------------- reading
  const kids = (node, name) => Array.from(node.children).filter(child => child.localName === name);
  const kid = (node, name) => kids(node, name)[0];
  const deep = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) fail('A part of the Excel file could not be read.');
    return doc;
  }
  // The file name in =HYPERLINK("name","label"), for files saved without the formula's result.
  function hyperlinkTarget(formula) {
    const m = /^\s*HYPERLINK\(\s*"((?:[^"]|"")*)"/i.exec(formula || '');
    return m ? m[1].replace(/""/g, '"') : '';
  }

  async function read(buffer) {
    const parts = unzip(buffer);
    const bookText = await part(parts, 'xl/workbook.xml');
    if (!bookText) fail('This file is not an Excel workbook.');
    const book = parseXml(bookText);
    const pr = deep(book, 'workbookPr')[0];
    const epoch = pr?.getAttribute('date1904') === '1' || pr?.getAttribute('date1904') === 'true'
      ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    const rels = parseXml(await part(parts, 'xl/_rels/workbook.xml.rels') || fail('The workbook is missing its tab list.'));
    const sharedText = await part(parts, 'xl/sharedStrings.xml');
    const strings = sharedText ? deep(parseXml(sharedText), 'si').map(si =>
      deep(si, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('')) : [];
    const result = {otherTabs: [], extra: {}};
    for (const schema of SHEETS) { result[schema.key] = []; result.extra[schema.key] = []; }
    for (const sheet of deep(book, 'sheet')) {
      const name = sheet.getAttribute('name');
      const schema = SHEETS.find(s => norm(s.name) === norm(name));
      if (!schema) { result.otherTabs.push(name); continue; }
      const rid = sheet.getAttributeNS(relNS, 'id') || sheet.getAttribute('r:id');
      const rel = deep(rels, 'Relationship').find(r => r.getAttribute('Id') === rid);
      if (!rel) continue;
      const target = rel.getAttribute('Target');
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      const text = await part(parts, path);
      if (!text) continue;
      readSheet(parseXml(text), schema, strings, epoch, result);
    }
    return result;
  }

  function readSheet(doc, schema, strings, epoch, result) {
    const data = deep(doc, 'sheetData')[0];
    if (!data) return;
    let fields = null; // column index -> field key, or {extra: header}
    const out = result[schema.key];
    let rowNumber = 0;
    for (const row of kids(data, 'row')) {
      rowNumber = Number(row.getAttribute('r')) || rowNumber + 1;
      const values = new Map();
      let col = -1;
      for (const cell of kids(row, 'c')) {
        const ref = cell.getAttribute('r');
        col = ref ? columnNumber(ref) : col + 1;
        const type = cell.getAttribute('t');
        const v = kid(cell, 'v')?.textContent ?? '';
        const f = kid(cell, 'f')?.textContent ?? '';
        let value;
        if (type === 's') value = strings[Number(v)] ?? '';
        else if (type === 'inlineStr') value = deep(cell, 't').map(t => t.textContent).join('');
        else if (type === 'str' || type === 'e') value = v;
        else if (type === 'b') value = v === '1' ? 'TRUE' : 'FALSE';
        else if (type === 'd') value = v.slice(0, 10);
        else value = v === '' ? '' : (Number.isFinite(Number(v)) ? Number(v) : v);
        if ((value === '' || value === null) && f) value = hyperlinkTarget(f);
        if (f && /^\s*HYPERLINK\(/i.test(f)) value = hyperlinkTarget(f) || value;
        values.set(col, value);
      }
      if (!fields) {
        if (![...values.values()].some(value => String(value).trim())) continue;
        fields = new Map();
        for (const [index, header] of values) {
          const label = String(header).trim();
          if (!label) continue;
          if (schema.ids && norm(label) === norm(ID)) { fields.set(index, 'id'); continue; }
          const column = schema.columns.find(([key, title]) => norm(title) === norm(label) || norm(key) === norm(label));
          if (column && ![...fields.values()].includes(column[0])) fields.set(index, column[0]);
          else {
            fields.set(index, {extra: label});
            if (!result.extra[schema.key].includes(label)) result.extra[schema.key].push(label);
          }
        }
        continue;
      }
      const record = {row: rowNumber, extra: {}};
      let any = false;
      for (const [index, field] of fields) {
        let value = values.get(index);
        if (value === undefined || value === null) value = '';
        if (typeof value === 'string') value = value.replace(/\r\n/g, '\n');
        if (String(value).trim() !== '' && field !== 'id') any = true;
        if (typeof field === 'object') { if (value !== '') record.extra[field.extra] = value; continue; }
        if (field === 'id') { record.id = String(value).trim(); continue; }
        const type = schema.columns.find(([key]) => key === field)[2];
        if (type === 'yesno') value = String(value).trim() === '' ? null : /^(yes|y|true|1|✓)$/i.test(String(value).trim());
        else if (type === 'when' && typeof value === 'number') value = isoFromSerial(value, epoch) + ' ' + timeFromSerial(value);
        else if (type === 'number') { const n = Number(String(value).trim()); value = String(value).trim() === '' || !Number.isFinite(n) ? null : n; }
        else value = String(value);
        record[field] = value;
      }
      if (any) out.push(record);
    }
  }

  // ---------------------------------------------------------------- writing
  const esc = text => String(text).replace(/[&<>"]/g, ch => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[ch]))
    // Characters XML doesn't allow
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  const STYLE = {text: 0, header: 1, money: 2, date: 3, link: 4, wrap: 5, number: 0};
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${mainNS}">
<numFmts count="2"><numFmt numFmtId="164" formatCode="[&gt;=10000000]##\\,##\\,##\\,##0;[&gt;=100000]##\\,##\\,##0;##,##0"/><numFmt numFmtId="165" formatCode="dd\\-mmm\\-yyyy"/></numFmts>
<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><color rgb="FF14233A"/><name val="Calibri"/><family val="2"/></font><font><u/><sz val="11"/><color rgb="FF1F5FBF"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE8F6"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

  function textCell(ref, value, style) {
    return `<c r="${ref}" t="inlineStr"${style ? ` s="${style}"` : ''}><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
  }
  function cell(ref, type, value) {
    if (type === 'yesno') return value === null || value === undefined ? '' : textCell(ref, value ? 'Yes' : 'No');
    if (value === null || value === undefined || value === '') return '';
    if (type === 'number') return Number.isFinite(Number(value)) ? `<c r="${ref}"><v>${Number(value)}</v></c>` : '';
    if (type === 'extra' && typeof value === 'number') return `<c r="${ref}"><v>${value}</v></c>`;
    return textCell(ref, value, String(value).includes('\n') ? STYLE.wrap : 0);
  }

  function sheetXml(schema, records, extraHeaders) {
    const columns = [...schema.columns.map(([key, title, type, width, hidden]) => ({key, title, type, width, hidden})),
      ...extraHeaders.map(title => ({extra: title, title, type: 'extra', width: 16})),
      ...(schema.ids ? [{key: 'id', title: ID, type: 'text', width: 12, hidden: true}] : [])];
    const last = letter(columns.length - 1);
    const rows = [`<row r="1">${columns.map((c, i) => textCell(letter(i) + '1', c.title, STYLE.header)).join('')}</row>`];
    records.forEach((record, index) => {
      const r = index + 2;
      const cells = columns.map((c, i) => cell(letter(i) + r, c.type,
        c.extra !== undefined ? record.extra?.[c.extra] : record[c.key])).join('');
      rows.push(`<row r="${r}">${cells}</row>`);
    });
    const cols = columns.map((c, i) =>
      `<col min="${i + 1}" max="${i + 1}" width="${c.width}" customWidth="1"${c.hidden ? ' hidden="1"' : ''}/>`).join('');
    const lastRow = Math.max(1, records.length + 1);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${mainNS}" xmlns:r="${relNS}"><dimension ref="A1:${last}${lastRow}"/>` +
      `<sheetViews><sheetView workbookViewId="0"${schema.key === 'apps' ? ' tabSelected="1"' : ''}><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${rows.join('')}</sheetData>` +
      `<autoFilter ref="A1:${last}${lastRow}"/><pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
  }

  // data: {apps, people, access, log, extra:{apps:[...headers], ...}} -> Uint8Array (.xlsx)
  function write(data) {
    const files = [];
    const sheetFiles = SHEETS.map((schema, index) => ['xl/worksheets/sheet' + (index + 1) + '.xml',
      sheetXml(schema, data[schema.key] || [], data.extra?.[schema.key] || [])]);
    const names = SHEETS.map(s => s.name);
    files.push(['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${
      sheetFiles.map(([path]) => `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
    }<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`]);
    files.push(['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`]);
    files.push(['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${mainNS}" xmlns:r="${relNS}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets>${
      names.map((name, i) => `<sheet name="${esc(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')
    }</sheets><definedNames>${
      names.map((name, i) => {
        const columns = SHEETS[i].columns.length + (data.extra?.[SHEETS[i].key]?.length || 0) + (SHEETS[i].ids ? 1 : 0);
        const rows = Math.max(1, (data[SHEETS[i].key] || []).length + 1);
        return `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${esc(name)}'!$A$1:$${letter(columns - 1)}$${rows}</definedName>`;
      }).join('')
    }</definedNames></workbook>`]);
    files.push(['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
      sheetFiles.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')
    }<Relationship Id="rId${sheetFiles.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`]);
    files.push(['xl/styles.xml', STYLES]);
    files.push(...sheetFiles);
    return zip(files);
  }

  globalThis.HHXlsx = {SHEETS, read, write};
})();
