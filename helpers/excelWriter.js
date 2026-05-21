import ExcelJS from 'exceljs';

export async function writeExcel(cardsArray, categoryRewardsArray, outputPath, fieldOrder, headerMap) {

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Card Scraper';
  wb.created = new Date();

  /* ================================================================ */
  /*  Cards sheet                                                      */
  /* ================================================================ */
  const ws = wb.addWorksheet('cards', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const headerRow = fieldOrder.map(key => headerMap[key] || key);
  const dataRows = cardsArray.map(card =>
    fieldOrder.map(key => (card[key] !== undefined ? card[key] : null))
  );

  /* ---- Header style ---- */
  const headerStyle = {
    font: { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Calibri' },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    border: {
      top:    { style: 'thin' },
      bottom: { style: 'thin' },
      left:   { style: 'thin' },
      right:  { style: 'thin' },
    },
  };

  const cellStyle = {
    font: { size: 10, name: 'Calibri' },
    alignment: { vertical: 'top', wrapText: true },
  };

  /* ---- Write header row ---- */
  const hRow = ws.getRow(1);
  headerRow.forEach((hdr, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = hdr;
    cell.style = headerStyle;
  });
  hRow.commit();

  /* ---- Write data rows ---- */
  const colMaxLen = headerRow.map(h => h.length);

  dataRows.forEach((row, ri) => {
    const excelRow = ws.getRow(ri + 2);
    row.forEach((val, ci) => {
      const cell = excelRow.getCell(ci + 1);
      cell.value = val !== null && val !== undefined ? val : null;
      cell.style = cellStyle;

      /* Track max length for column width */
      if (val !== null && val !== undefined) {
        const str = val.toString();
        const len = Math.min(str.length, 55);
        if (len > colMaxLen[ci]) colMaxLen[ci] = len;
      }
    });
    excelRow.commit();
  });

  /* ---- Set column widths ---- */
  colMaxLen.forEach((len, i) => {
    ws.getColumn(i + 1).width = Math.max(12, Math.min(len + 3, 55));
  });

  /* ================================================================ */
  /*  Category rewards sheet                                           */
  /* ================================================================ */
  if (categoryRewardsArray && categoryRewardsArray.length > 0) {
    const catWs = wb.addWorksheet('category_rewards', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });

    const catKeys = Object.keys(categoryRewardsArray[0]);
    const catRow = catWs.getRow(1);
    catKeys.forEach((key, i) => {
      const cell = catRow.getCell(i + 1);
      cell.value = key.replace(/_/g, ' ').replace(/\b\w/g, c => c.toUpperCase());
      cell.style = headerStyle;
    });
    catRow.commit();

    const catMaxLen = catKeys.map(k => k.length);

    categoryRewardsArray.forEach((item, ri) => {
      const row = catWs.getRow(ri + 2);
      catKeys.forEach((key, ci) => {
        const cell = row.getCell(ci + 1);
        const val = item[key];
        cell.value = val !== null && val !== undefined ? val : null;
        cell.style = cellStyle;
        if (val !== null && val !== undefined) {
          const len = Math.min(val.toString().length, 55);
          if (len > catMaxLen[ci]) catMaxLen[ci] = len;
        }
      });
      row.commit();
    });

    catMaxLen.forEach((len, i) => {
      catWs.getColumn(i + 1).width = Math.max(14, Math.min(len + 3, 65));
    });
  }

  /* ---- Write ---- */
  await wb.xlsx.writeFile(outputPath);
  console.log(`\nExcel saved → ${outputPath}`);
}
