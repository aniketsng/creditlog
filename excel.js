(function () {
  'use strict';

  const encoder = new TextEncoder();
  const decoder = new TextDecoder();
  const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const crcTable = Array.from({ length: 256 }, (_, value) => {
    let crc = value;
    for (let bit = 0; bit < 8; bit += 1) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
    return crc >>> 0;
  });

  function escapeXml(value) {
    return String(value ?? '').replace(/[&<>"']/g, (character) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;'
    })[character]);
  }

  function columnName(index) {
    let result = '';
    for (let number = index + 1; number; number = Math.floor((number - 1) / 26)) {
      result = String.fromCharCode(65 + (number - 1) % 26) + result;
    }
    return result;
  }

  function worksheetXml(headers, records) {
    const rows = [headers, ...records];
    const body = rows.map((row, rowIndex) => {
      const cells = row.map((value, columnIndex) => {
        const reference = `${columnName(columnIndex)}${rowIndex + 1}`;
        if (typeof value === 'number' && Number.isFinite(value)) {
          return `<c r="${reference}"><v>${value}</v></c>`;
        }
        return `<c r="${reference}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
      }).join('');
      return `<row r="${rowIndex + 1}">${cells}</row>`;
    }).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${namespace}"><sheetData>${body}</sheetData><autoFilter ref="A1:${columnName(headers.length - 1)}${Math.max(1, rows.length)}"/></worksheet>`;
  }

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) crc = crcTable[(crc ^ byte) & 255] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  function concatenate(parts) {
    const output = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    let offset = 0;
    for (const part of parts) {
      output.set(part, offset);
      offset += part.length;
    }
    return output;
  }

  function zip(files) {
    const localParts = [];
    const centralParts = [];
    let localOffset = 0;
    for (const [path, content] of files) {
      const name = encoder.encode(path);
      const bytes = encoder.encode(content);
      const checksum = crc32(bytes);
      const local = new Uint8Array(30);
      const localView = new DataView(local.buffer);
      localView.setUint32(0, 0x04034b50, true);
      localView.setUint16(4, 20, true);
      localView.setUint16(6, 0x0800, true);
      localView.setUint16(8, 0, true);
      localView.setUint32(14, checksum, true);
      localView.setUint32(18, bytes.length, true);
      localView.setUint32(22, bytes.length, true);
      localView.setUint16(26, name.length, true);
      localParts.push(local, name, bytes);

      const central = new Uint8Array(46);
      const centralView = new DataView(central.buffer);
      centralView.setUint32(0, 0x02014b50, true);
      centralView.setUint16(4, 20, true);
      centralView.setUint16(6, 20, true);
      centralView.setUint16(8, 0x0800, true);
      centralView.setUint16(10, 0, true);
      centralView.setUint32(16, checksum, true);
      centralView.setUint32(20, bytes.length, true);
      centralView.setUint32(24, bytes.length, true);
      centralView.setUint16(28, name.length, true);
      centralView.setUint32(42, localOffset, true);
      centralParts.push(central, name);
      localOffset += local.length + name.length + bytes.length;
    }
    const centralDirectory = concatenate(centralParts);
    const end = new Uint8Array(22);
    const endView = new DataView(end.buffer);
    endView.setUint32(0, 0x06054b50, true);
    endView.setUint16(8, files.length, true);
    endView.setUint16(10, files.length, true);
    endView.setUint32(12, centralDirectory.length, true);
    endView.setUint32(16, localOffset, true);
    return concatenate([...localParts, centralDirectory, end]);
  }

  function createWorkbook({ parties, entries }) {
    const contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>';
    const packageRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    const workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Parties" sheetId="1" r:id="rId1"/><sheet name="Entries" sheetId="2" r:id="rId2"/></sheets></workbook>';
    const relationships = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>';
    return zip([
      ['[Content_Types].xml', contentTypes],
      ['_rels/.rels', packageRels],
      ['xl/workbook.xml', workbook],
      ['xl/_rels/workbook.xml.rels', relationships],
      ['xl/worksheets/sheet1.xml', worksheetXml(
        ['Party ID', 'Name', 'Phone', 'Type', 'Notes'],
        parties.map((party) => [party.id, party.name, party.phone || '', party.type || 'Customer', party.notes || ''])
      )],
      ['xl/worksheets/sheet2.xml', worksheetXml(
        ['Entry ID', 'Party ID', 'Party Name', 'Date', 'Direction', 'Amount (INR)', 'Note'],
        entries.map((entry) => [
          entry.id, entry.partyId, parties.find((party) => party.id === entry.partyId)?.name || '',
          entry.date, entry.direction, Number(entry.amount), entry.note || ''
        ])
      )]
    ]);
  }

  async function inflate(bytes) {
    if (typeof DecompressionStream === 'undefined') throw new Error('This browser cannot read compressed Excel files. Please save the sheet as CSV and import that instead.');
    try {
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    } catch (error) {
      throw new Error('Could not decompress this Excel workbook. Try saving it again as .xlsx or importing CSV.');
    }
  }

  async function unzip(buffer) {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);
    let endOffset = -1;
    for (let offset = Math.max(0, bytes.length - 65557); offset <= bytes.length - 22; offset += 1) {
      if (view.getUint32(offset, true) === 0x06054b50) endOffset = offset;
    }
    if (endOffset < 0) throw new Error('This file is not a valid .xlsx workbook.');
    const count = view.getUint16(endOffset + 10, true);
    const directoryOffset = view.getUint32(endOffset + 16, true);
    if (count > 1000 || directoryOffset > bytes.length) throw new Error('This workbook archive has an unsupported structure.');
    const files = new Map();
    let totalSize = 0;
    let offset = directoryOffset;
    for (let index = 0; index < count; index += 1) {
      if (offset + 46 > bytes.length || view.getUint32(offset, true) !== 0x02014b50) throw new Error('The Excel workbook archive is damaged.');
      const method = view.getUint16(offset + 10, true);
      const compressedSize = view.getUint32(offset + 20, true);
      const uncompressedSize = view.getUint32(offset + 24, true);
      const nameLength = view.getUint16(offset + 28, true);
      const extraLength = view.getUint16(offset + 30, true);
      const commentLength = view.getUint16(offset + 32, true);
      const localOffset = view.getUint32(offset + 42, true);
      const expectedCrc = view.getUint32(offset + 16, true);
      const name = decoder.decode(bytes.slice(offset + 46, offset + 46 + nameLength));
      totalSize += uncompressedSize;
      if (totalSize > 50 * 1024 * 1024) throw new Error('This workbook contains too much data to import.');
      if (localOffset + 30 > bytes.length || view.getUint32(localOffset, true) !== 0x04034b50) throw new Error('The Excel workbook archive is damaged.');
      if (view.getUint16(localOffset + 6, true) & 1) throw new Error('Encrypted Excel workbooks are not supported.');
      const localNameLength = view.getUint16(localOffset + 26, true);
      const localExtraLength = view.getUint16(localOffset + 28, true);
      const dataOffset = localOffset + 30 + localNameLength + localExtraLength;
      if (dataOffset + compressedSize > bytes.length) throw new Error('The Excel workbook archive is incomplete.');
      const compressed = bytes.slice(dataOffset, dataOffset + compressedSize);
      let content;
      if (method === 0) content = compressed;
      else if (method === 8) content = await inflate(compressed);
      else throw new Error('This Excel workbook uses an unsupported compression format.');
      if (content.length !== uncompressedSize || crc32(content) !== expectedCrc) throw new Error('The Excel workbook archive is incomplete or damaged.');
      files.set(name, decoder.decode(content));
      offset += 46 + nameLength + extraLength + commentLength;
    }
    return files;
  }

  function parseXml(xml, description) {
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    if (document.querySelector('parsererror')) throw new Error(`Could not read the ${description} in this workbook.`);
    return document;
  }

  function parseWorksheet(xml, sharedStrings) {
    const document = parseXml(xml, 'worksheet');
    const rows = [];
    for (const row of document.getElementsByTagNameNS(namespace, 'row')) {
      const values = [];
      for (const cell of row.getElementsByTagNameNS(namespace, 'c')) {
        const reference = cell.getAttribute('r') || '';
        const letters = reference.match(/^[A-Z]+/i)?.[0];
        if (!letters) continue;
        const column = [...letters.toUpperCase()].reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0) - 1;
        const type = cell.getAttribute('t');
        const value = cell.getElementsByTagNameNS(namespace, 'v')[0]?.textContent || '';
        const inlineText = [...cell.getElementsByTagNameNS(namespace, 't')].map((node) => node.textContent || '').join('');
        values[column] = type === 'inlineStr' ? inlineText : type === 's' ? (sharedStrings[Number(value)] ?? '') : value;
      }
      rows.push(values);
    }
    return rows.filter((row) => row.some((value) => value !== undefined && value !== ''));
  }

  function parseSharedStrings(xml) {
    if (!xml) return [];
    const document = parseXml(xml, 'shared strings');
    return [...document.getElementsByTagNameNS(namespace, 'si')].map((item) =>
      [...item.getElementsByTagNameNS(namespace, 't')].map((node) => node.textContent || '').join('')
    );
  }

  function normalizeTarget(target) {
    const parts = [];
    for (const part of target.replace(/^\/+/, '').split('/')) {
      if (part === '..') parts.pop();
      else if (part && part !== '.') parts.push(part);
    }
    return target.startsWith('/') ? parts.join('/') : `xl/${parts.join('/')}`;
  }

  async function readWorkbook(file) {
    if (file.size > 25 * 1024 * 1024) throw new Error('Please choose an Excel workbook smaller than 25 MB.');
    const files = await unzip(await file.arrayBuffer());
    const workbookXml = files.get('xl/workbook.xml');
    const relsXml = files.get('xl/_rels/workbook.xml.rels');
    if (!workbookXml || !relsXml) throw new Error('This file does not look like an Excel workbook.');
    const workbook = parseXml(workbookXml, 'workbook');
    const rels = parseXml(relsXml, 'workbook links');
    const targets = new Map([...rels.getElementsByTagNameNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship')]
      .map((relationship) => [relationship.getAttribute('Id'), normalizeTarget(relationship.getAttribute('Target') || '')]));
    const sharedStrings = parseSharedStrings(files.get('xl/sharedStrings.xml'));
    const sheets = {};
    for (const sheet of workbook.getElementsByTagNameNS(namespace, 'sheet')) {
      const name = sheet.getAttribute('name');
      const relationshipId = sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const path = targets.get(relationshipId);
      if (name && path && files.has(path)) sheets[name] = parseWorksheet(files.get(path), sharedStrings);
    }
    return sheets;
  }

  window.creditLogExcel = { createWorkbook, readWorkbook };
})();
