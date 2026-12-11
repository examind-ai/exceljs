const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  describe('chart user shapes stored under xl/drawings', () => {
    it('loads a workbook whose chart has a picture placed inside it', async () => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile('./spec/integration/data/chart-user-shapes.xlsx');

      expect(wb.getWorksheet('Sheet1').getCell('A1').value).to.equal(1);
    });
  });
});
