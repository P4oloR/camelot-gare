// Un solo foglio OOXML. Le celle di testo sono inlineStr, mai formule.
function workbook(rows, title) {
  const xml = value => String(value).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relationships = (type, target) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/></Relationships>`;
  const header = Object.keys(rows[0] || {});
  if (rows.length >= 1048576) throw Error('Troppe righe');
  const sheet = [header,...rows.map(row => header.map(k => row[k]))].map(values =>
    '<row>' + values.map(value => {
      if (String(value).length > 32767) throw Error('Cella troppo lunga');
      return typeof value === 'number' && Number.isFinite(value)
        ? `<c><v>${value}</v></c>`
        : `<c t="inlineStr"><is><t xml:space="preserve">${xml(value)}</t></is></c>`;
    }).join('') + '</row>').join('');
  return zipStored({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    '_rels/.rels': relationships('officeDocument','xl/workbook.xml'),
    'xl/workbook.xml': `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="${xml(title)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': relationships('worksheet','worksheets/sheet1.xml'),
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${main}"><sheetData>${sheet}</sheetData></worksheet>`
  });
}

// ZIP senza compressione, nomi ASCII fissi, data DOS 01/01/1980.
function zipStored(files) {
  const encoder = new TextEncoder();
  const word = n => [n & 255, (n >>> 8) & 255];
  const dword = n => [...word(n), ...word(n >>> 16)];
  const chunks = [], directory = [];
  let offset = 0;
  for (const [path, content] of Object.entries(files)) {
    const name = encoder.encode(path), bytes = encoder.encode(content);
    let crc = -1;
    for (const b of bytes) {
      crc ^= b;
      for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0);
    }
    const fields = [20,0,0,0,0,0,0,0,33,0,...dword(~crc),...dword(bytes.length),
      ...dword(bytes.length),...word(name.length),0,0];
    const local = Uint8Array.of(80,75,3,4,...fields,...name);
    chunks.push(local,bytes);
    directory.push(80,75,1,2,20,0,...fields,0,0,0,0,0,0,0,0,0,0,...dword(offset),...name);
    offset += local.length + bytes.length;
  }
  const count = word(chunks.length / 2);
  chunks.push(Uint8Array.of(...directory,80,75,5,6,0,0,0,0,...count,...count,
    ...dword(directory.length),...dword(offset),0,0));
  return new Blob(chunks,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

function downloadXlsx(rows, title, filename) {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(workbook(rows,title));
  link.download = filename;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href),60000);
}
