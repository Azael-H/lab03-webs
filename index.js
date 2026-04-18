const http = require('http');
const ExcelJS = require('exceljs');

const server = http.createServer(async (req, res) => {

  if (req.url === '/reporte') {
    try {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Ventas');

      sheet.addRow(['Producto', 'Cantidad', 'Precio']);

      for (let i = 1; i <= 20; i++) {
        sheet.addRow([`Producto ${i}`, i * 2, i * 10]);
      }

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );

      res.setHeader(
        'Content-Disposition',
        'attachment; filename="reporte.xlsx"'
      );

      await workbook.xlsx.write(res);
      res.end();

    } catch (error) {
      res.statusCode = 500;
      res.end('Error al generar el Excel');
    }

  } else {
    res.end('Visita /reporte para descargar el Excel');
  }

});

server.listen(3000, () => {
  console.log('Servidor en http://localhost:3000');
});