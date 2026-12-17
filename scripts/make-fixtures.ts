import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import ExcelJS from 'exceljs';

function createTinyPng(): Buffer {
  // 4x4 solid blue RGBA PNG generated synthetically
  const width = 4;
  const height = 4;
  const raw = Buffer.alloc((width * 4 + 1) * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * (width * 4 + 1);
    raw[rowStart] = 0; // filter none
    for (let x = 0; x < width; x++) {
      const px = rowStart + 1 + x * 4;
      raw[px] = 31;
      raw[px + 1] = 78;
      raw[px + 2] = 120;
      raw[px + 3] = 255;
    }
  }

  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    crcTable[n] = c >>> 0;
  }
  function crc32(buf: Buffer): number {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function chunk(type: string, data: Buffer): Buffer {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const idat = zlib.deflateSync(raw);
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  return Buffer.concat([
    sig,
    chunk('IHDR', ihdr),
    chunk('IDAT', idat),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

async function buildTemplate(outPath: string): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Personel');

  // Logo image in top blank rows (rows 1-2)
  const logoId = wb.addImage({
    buffer: createTinyPng() as unknown as ExcelJS.Buffer,
    extension: 'png',
  });
  ws.addImage(logoId, {
    tl: { col: 0, row: 0 },
    ext: { width: 96, height: 32 },
  });

  // Two blank top rows (rows 1-2)
  ws.getRow(1).height = 20;
  ws.getRow(2).height = 20;

  // Custom widths
  const widths = [14, 24, 20, 18, 14];
  widths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  // Styled header on row 3
  const headers = ['Kod', 'Ad Soyad', 'Bölüm', 'Başlangıç Tarihi', 'Ücret'];
  const headerRow = ws.getRow(3);
  headerRow.height = 24;
  headers.forEach((h, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    };
  });

  // Two sample rows (rows 4 and 5)
  const samples = [
    ['00001', 'Örnek Kişi', 'Bilgi İşlem', new Date(Date.UTC(2026, 0, 15)), 15000],
    ['00002', 'İkinci Kişi', 'İnsan Kaynakları', new Date(Date.UTC(2026, 1, 20)), 18000],
  ];
  samples.forEach((vals, rIdx) => {
    const row = ws.getRow(4 + rIdx);
    row.height = 20;
    vals.forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF1A1A1A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F9FC' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
        bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
        left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
        right: { style: 'thin', color: { argb: 'FFD9D9D9' } },
      };
      if (cIdx === 0) {
        cell.numFmt = '@';
      } else if (cIdx === 3) {
        cell.numFmt = 'dd.mm.yyyy';
      } else if (cIdx === 4) {
        cell.numFmt = '#,##0.00';
      }
    });
  });

  // Totals row on row 6 with merge A6:D6
  const totalsRow = ws.getRow(6);
  totalsRow.height = 22;
  ws.mergeCells('A6:D6');
  const labelCell = totalsRow.getCell(1);
  labelCell.value = 'Toplam';
  labelCell.font = { name: 'Calibri', size: 11, bold: true };
  labelCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9EDF4' } };
  labelCell.alignment = { vertical: 'middle', horizontal: 'right' };

  const sumCell = totalsRow.getCell(5);
  sumCell.value = { formula: 'SUM(E4:E5)', result: 33000 };
  sumCell.font = { name: 'Calibri', size: 11, bold: true };
  sumCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9EDF4' } };
  sumCell.numFmt = '#,##0.00';

  await wb.xlsx.writeFile(outPath);
}

async function buildMessy(outPath: string): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Ham Veri');

  // Header shifted down (row 4) and right (col B = index 2)
  const headerRow = ws.getRow(4);
  headerRow.getCell(2).value = '  kod ';
  headerRow.getCell(3).value = 'Ad Soyad / Bölüm';
  headerRow.getCell(4).value = 'Başlangıç Tarihi';
  headerRow.getCell(5).value = 'Ücret';
  headerRow.getCell(6).value = 'Notlar'; // unknown column

  // Row 5: valid data, mixed case, leading-zero code, text date, formula
  const r5 = ws.getRow(5);
  r5.getCell(2).value = '00123';
  r5.getCell(3).value = '  ahmet yılmaz / bilgi işlem ';
  r5.getCell(4).value = '15.03.2026';
  r5.getCell(5).value = { formula: '10000+5000', result: 15000 };
  r5.getCell(6).value = 'Deneme not';

  // Row 6: blank row

  // Row 7: uppercase, ISO text date, leading-zero code
  const r7 = ws.getRow(7);
  r7.getCell(2).value = '00456';
  r7.getCell(3).value = 'AYŞE KAYA / İNSAN KAYNAKLARI';
  r7.getCell(4).value = '2026-04-05';
  r7.getCell(5).value = 18000;
  r7.getCell(6).value = 'Acil';

  // Row 8: ambiguous date, split overflow (3 parts for 2 targets)
  const r8 = ws.getRow(8);
  r8.getCell(2).value = '00789';
  r8.getCell(3).value = 'mehmet DEMİR / muhasebe / ekstra';
  r8.getCell(4).value = '03.04.2026';
  r8.getCell(5).value = 21000;
  r8.getCell(6).value = '';

  // Row 9: impossible date
  const r9 = ws.getRow(9);
  r9.getCell(2).value = '00999';
  r9.getCell(3).value = 'fatma ÇELİK / pazarlama';
  r9.getCell(4).value = '31.02.2026';
  r9.getCell(5).value = 24000;
  r9.getCell(6).value = 'Kontrol';

  await wb.xlsx.writeFile(outPath);
}

async function main(): Promise<void> {
  const fixturesDir = path.resolve(process.cwd(), 'fixtures');
  fs.mkdirSync(fixturesDir, { recursive: true });
  await buildTemplate(path.join(fixturesDir, 'template.xlsx'));
  await buildMessy(path.join(fixturesDir, 'messy.xlsx'));
  console.log('Fixtures generated in', fixturesDir);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
