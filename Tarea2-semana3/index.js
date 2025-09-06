const http = require('http');
const ExcelJS = require('exceljs');

const PORT = 3000;

const server = http.createServer(async (req, res) => {
  if (req.url === '/reporte') {
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Ventas');

      worksheet.columns = [
        { header: 'Producto', key: 'producto', width: 30 },
        { header: 'Cantidad', key: 'cantidad', width: 10 },
        { header: 'Precio', key: 'precio', width: 15 }
      ];

      for (let i = 1; i <= 20; i++) {
        worksheet.addRow({
          producto: `Producto ${i}`,
          cantidad: Math.floor(Math.random() * 100) + 1,
          precio: (Math.random() * 100).toFixed(2)
        });
      }

      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename=reporte_ventas.xlsx');

      await workbook.xlsx.write(res);

      res.end();

    } catch (error) {
      console.error('Error generando el Excel:', error);
      res.statusCode = 500;
      res.setHeader('Content-Type', 'text/plain');
      res.end('Error generando el archivo Excel');
    }
  } else {
    res.statusCode = 200;
    res.setHeader('Content-Type', 'text/plain');
    res.end('Visita /reporte para descargar el Excel');
  }
});

server.listen(PORT, () => {
  console.log(`Servidor corriendo en http://localhost:${PORT}`);
});
